# -*- coding: utf-8 -*-
"""
gen_gysdz.py —— 阳光优采数据大屏「供应商对账/结算/专区规模」真实数据源提取脚本

读取以下源文件，生成 dashboard-gysdz.json（写入 config.yaml 里 dataview 指向的目录），
供以下三个组件替换原先的假数据（MOCK / 硬编码常量）：
  - SettlementMetrics.vue    -> settlement（对账结算 4 指标）
  - ProfitDetailModal.vue    -> profitDetails（按供应商分组的结算期明细）
  - ZoneSupplierScale.vue    -> zoneScale（各专区本地/电商分布）

源文件（文件名与本项目管理保持一致）：
  - 供应商列表：Data/supplier_data.xlsx（有效数据在第一个 sheet）
      由 gys_export.py 从平台「阳光优采供应商审核」页导出审核通过的数据，并已剔除测试数据
  - 订单表：Data/source_data.xlsx（有效数据在第一个 sheet）
      由 xyt_export.py 导出，用于统计各专区「有订单的本地供应商数」
  - 结算表 / 电商入驻表 / 支付率：平台无法导出，为人工维护文件，同样放在 Data 目录，更新时替换同名文件
      - 阳光优采供应商结算.xlsx
      - 专区电商入驻表.xlsx
      - 专区支付率.txt（可选，缺失时所有专区按 100% 计）

数据口径：
  - 结算表：阳光优采供应商结算.xlsx（sheet「阳光优采对账结算」）
      已结算总金额 = 结算基数 在 (用印=已用 或 开票=已开) 的行求和
      结算基数合计 = 全部行结算基数求和（供应商收款总金额 / 总额）
      供应商收款比例 = 已结算总金额 / 结算基数合计
      新点收益 = 新点分成 全部行求和
      总结账期数 = 数据行数
      收益到账率 = 已到账期数 / 总结账期数
      用印/开票期数 = (用印=已用 或 开票=已开) 的行数
  - 供应商列表 + 订单表：
      各专区本地供应商总数（localTotal）= 供应商列表按「所属专区」的行数
      各专区有订单的本地供应商数（localOrdered）
          = 该专区供应商列表中的「单位名称」，出现在订单表同一专区、供应商类型为「本地供应商」的订单里
      各专区未产生订单的本地供应商数（localNoOrder）= localTotal - localOrdered
      订单表里标为本地供应商、但在该专区供应商列表里找不到的，记入 meta.unmatchedOrderedLocalSuppliers，不计入
  - 电商入驻表：专区电商入驻表.xlsx（sheet「Sheet1」）
      各专区电商入驻数 = 状态为「已入驻 / 需铺品（已入驻）」的单元格计数（在岗电商）
      电商在册数 = 状态含「已入驻 / 需铺品（已入驻）/ 需下架」的计数

专区名称对齐说明（重要）：
  三份文件的专区命名不完全一致（不同团队维护）。本脚本不做模糊匹配/前缀推断，
  仅通过下方 ZONE_ALIASES 显式别名表对齐。表中每一行都需人工确认是否为同一专区，
  如对齐有误，请直接修改该表；未匹配的电商专区会记入 meta.unmatchedEcomZones。

依赖：openpyxl、pyyaml
"""

import json
import os
import re
import calendar
import datetime
from collections import Counter, defaultdict
import openpyxl

# 项目根目录（weekDataCount/）
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_FILE = os.path.join(BASE_DIR, "config.yaml")

# 所有源文件统一放在项目的 Data 目录下
DATA_DIR = os.path.join(BASE_DIR, "Data")

# 供应商列表：由 gys_export.py 导出并过滤测试数据后生成
SUPPLIER_FILE_REL = os.path.join("Data", "supplier_data.xlsx")
SUPPLIER_FILE = os.path.join(BASE_DIR, SUPPLIER_FILE_REL)

# 订单表：由 xyt_export.py 导出（workflow 中再经 filter_test_data.py 剔除测试订单）
ORDER_FILE_REL = os.path.join("Data", "source_data.xlsx")
ORDER_FILE = os.path.join(BASE_DIR, ORDER_FILE_REL)

# 订单表「供应商类型」列里本地供应商的取值
LOCAL_SUPPLIER_TYPE = "本地供应商"

# 以下三份为人工维护文件（平台无法导出），更新时直接替换 Data 下的同名文件
SETTLEMENT_FILE = "阳光优采供应商结算.xlsx"
ECOM_FILE = "专区电商入驻表.xlsx"
PAY_FILE = "专区支付率.txt"   # 各专区「采购人支付率」(百分比 0-100)；文件未列出/缺省按 100% 计

SETTLEMENT_PATH = os.path.join(DATA_DIR, SETTLEMENT_FILE)
ECOM_PATH = os.path.join(DATA_DIR, ECOM_FILE)
PAY_PATH = os.path.join(DATA_DIR, PAY_FILE)

OUT_NAME = "dashboard-gysdz.json"


def resolve_output_dir():
    """输出目录：取 config.yaml 的 dataview；取不到则落到项目的 result 目录（与 _ext/loader.py 一致）"""
    try:
        import yaml
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f) or {}
        if "dataview" in cfg:
            return cfg["dataview"]
    except Exception:
        pass
    return os.path.join(BASE_DIR, "result")


OUT_PATH = os.path.join(resolve_output_dir(), OUT_NAME)


# 电商入驻表专区名 -> 供应商列表专区名（仅后缀差异，需人工确认是否为同一专区）
ZONE_ALIASES = {
    "泰安市e采通平台": "泰安市e采通",
    "湖南省招标公司阳光优采平台": "湖南省招标公司阳光优采",
    "新疆光正电子商城": "新疆光正阳光优采平台",
    "安徽省阳光采购电子商城": "安徽省阳光优采平台",
    "宣城市国有企业采购电子商城": "宣城市阳光优采商城",
    "郑州国企采购服务中心阳光优采平台": "郑州国企采购服务中心阳光优采",
}

ECOM_PRESENT = {"已入驻", "需铺品（已入驻）", "需下架"}   # 在册/在册待处理
ECOM_ORDERED = {"已入驻", "需铺品（已入驻）"}            # 在岗/有订单电商


def load(path):
    # 不用 read_only 模式：平台直接导出的 xlsx 工作表尺寸信息不完整，read_only 模式会只读出表头
    return openpyxl.load_workbook(path, data_only=True)


def parse_period(p):
    """'25.12-26.2' / '26.3' -> ('2025-12-01','2026-02-28')"""
    p = str(p).strip()
    if "-" in p:
        a, b = p.split("-", 1)
    else:
        a = b = p

    def md(s):
        s = s.strip()
        yy, mm = s.split(".")
        return int(yy) + 2000, int(mm)

    y1, m1 = md(a)
    y2, m2 = md(b)
    start = f"{y1:04d}-{m1:02d}-01"
    last = calendar.monthrange(y2, m2)[1]
    end = f"{y2:04d}-{m2:02d}-{last:02d}"
    return start, end


def build_settlement():
    wb = load(SETTLEMENT_PATH)
    ws = wb["阳光优采对账结算"]
    rows = list(ws.iter_rows(values_only=True))
    data = rows[1:]

    cur_name = None
    cur_cat = None
    groups = defaultdict(list)  # name -> [detail, ...]
    all_base = 0.0
    settled_base = 0.0
    new_profit = 0.0
    new_profit_arrived = 0.0   # 新点已收分成：仅「已到账」结算期的新点分成求和
    period_count = 0
    arrived_count = 0
    settled_periods = 0
    max_end = ""

    for r in data:
        if r[2] is None and r[3] is None:
            continue
        name = r[0] if r[0] else cur_name
        cat = r[1] if r[1] else cur_cat
        cur_name, cur_cat = name, cat

        start, end = parse_period(r[2])
        base = float(r[3] or 0)
        ratio = r[4]
        profit = float(r[5] or 0)
        sealed = r[6]   # 已用/待用
        invoiced = r[7]  # 已开/待开
        arrived = r[9]   # 已到账/暂未到账
        progress = r[10]
        cycle = r[11]
        remark = r[12]

        is_settled = sealed == "已用" or invoiced == "已开"
        all_base += base
        new_profit += profit
        period_count += 1
        if arrived == "已到账":
            arrived_count += 1
            new_profit_arrived += profit
        if is_settled:
            settled_base += base
            settled_periods += 1
        if end > max_end:
            max_end = end

        groups[name].append({
            "supplier": name,
            "category": cat,
            "start": start,
            "end": end,
            "base": round(base, 2),
            "ratio": ratio,
            "profit": round(profit, 2),
            "sealed": sealed,
            "invoiced": invoiced,
            "arrived": arrived,
            "progress": progress,
            "cycle": cycle,
            "remark": remark,
        })
    wb.close()

    profit_details = []
    for i, (name, details) in enumerate(groups.items()):
        base_total = round(sum(d["base"] for d in details), 2)
        profit_total = round(sum(d["profit"] for d in details), 2)
        arrived = sum(1 for d in details if d["arrived"] == "已到账")
        profit_details.append({
            "id": i,
            "name": name,
            "category": details[0]["category"],
            "ratioText": details[0]["ratio"],
            "count": len(details),
            "baseTotal": base_total,
            "profitTotal": profit_total,
            "arrivedCount": arrived,
            "details": details,
        })

    settled_amount = round(settled_base, 2)
    base_total_all = round(all_base, 2)
    settlement = {
        "settledAmount": settled_amount,
        "periodCount": period_count,
        "newProfit": round(new_profit, 2),
        "newProfitArrived": round(new_profit_arrived, 2),
        "arrivedCount": arrived_count,
        "arrivalRate": round(arrived_count / period_count * 100, 2) if period_count else 0,
        "settledPeriods": settled_periods,
        "baseTotal": base_total_all,
        "totalTradeAmount": base_total_all,
        "payRatio": round(settled_amount / base_total_all * 100, 2) if base_total_all else 0,
        "dataEndDate": max_end,
    }
    return settlement, profit_details


def build_local_ordered(local_names):
    """从订单表统计各专区「有订单的本地供应商数」，与供应商列表按单位名称匹配。

    local_names: 专区 -> 供应商列表里该专区的单位名称集合
    返回 (local_ordered, not_in_list)：
      local_ordered: 专区 -> 该专区供应商列表中有订单的本地供应商数量
      not_in_list:   订单里标为本地供应商、但在该专区供应商列表里找不到的 [{zone, supplier}]
    """
    if not os.path.exists(ORDER_FILE):
        raise FileNotFoundError(f"未找到订单数据 {ORDER_FILE}，请先运行 xyt_export.py 导出")

    # 一个订单有多个商品时占多行，只有首行带专区/供应商/供应商类型，取值时跳过空行即可
    wb = load(ORDER_FILE)
    ws = wb.worksheets[0]
    rows = ws.iter_rows(values_only=True)
    hdr = next(rows)
    zone_i = hdr.index("专区名称")
    supplier_i = hdr.index("供应商")
    type_i = hdr.index("供应商类型")

    # 订单表里：专区 -> 有订单的本地供应商名称集合
    ordered_names = defaultdict(set)
    for r in rows:
        if r[supplier_i] and r[zone_i] and r[type_i] == LOCAL_SUPPLIER_TYPE:
            ordered_names[str(r[zone_i])].add(str(r[supplier_i]).strip())
    wb.close()

    local_ordered = {}
    not_in_list = []
    for zone, names in ordered_names.items():
        registered = local_names.get(zone, set())
        local_ordered[zone] = len(names & registered)
        not_in_list.extend(
            {"zone": zone, "supplier": n} for n in sorted(names - registered)
        )
    return local_ordered, not_in_list


def build_zone_scale():
    # 本地供应商：供应商列表按所属专区计数
    # （Data/supplier_data.xlsx 由 gys_export.py 生成，有效数据在第一个 sheet）
    wb = load(SUPPLIER_FILE)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hdr = rows[0]
    data = rows[1:]
    zone_idx = hdr.index("所属专区")
    name_idx = hdr.index("单位名称")
    local = Counter(str(r[zone_idx]) for r in data)
    # 各专区的供应商名称集合，用于和订单表匹配
    local_names = defaultdict(set)
    for r in data:
        if r[name_idx]:
            local_names[str(r[zone_idx])].add(str(r[name_idx]).strip())
    wb.close()

    # 本地「有订单」：来自订单表
    local_ordered, ordered_not_in_list = build_local_ordered(local_names)

    # 电商入驻：sheet1，row0=说明, row1=专区+电商列, row2+ = 各专区状态矩阵
    wb = load(ECOM_PATH)
    ws = wb["Sheet1"]
    erows = list(ws.iter_rows(values_only=True))
    wb.close()
    supplier_cols = [c for c in erows[1][1:] if c is not None]
    ecom_raw = {}  # 原始专区名 -> (present, ordered)
    for r in erows[2:]:
        z = r[0]
        if z is None:
            continue
        present = sum(1 for c in r[1:] if c is not None and str(c) in ECOM_PRESENT)
        ordered = sum(1 for c in r[1:] if c is not None and str(c) in ECOM_ORDERED)
        ecom_raw[z] = (present, ordered)

    # 用显式别名对齐到本地专区名
    ecom_by_local = {}
    unmatched = []
    for z, (present, ordered) in ecom_raw.items():
        target = ZONE_ALIASES.get(z, z)
        if target in local:
            ecom_by_local[target] = (present, ordered)
        else:
            unmatched.append({"ecomZone": z, "present": present, "ordered": ordered})

    zone_scale = []
    for name, local_total in local.items():
        present, ordered = ecom_by_local.get(name, (0, 0))
        ordered_local = local_ordered.get(name, 0)
        zone_scale.append({
            "name": name,
            "localTotal": local_total,
            # 有订单的本地供应商数（供应商列表 ∩ 订单表）；未产生订单的 = localTotal - localOrdered
            "localOrdered": ordered_local,
            "localNoOrder": local_total - ordered_local,
            "ecomTotal": present,
            "ecomOrdered": ordered,
        })
    zone_scale.sort(key=lambda z: -z["localTotal"])

    return zone_scale, unmatched, ordered_not_in_list


def main():
    if not os.path.exists(SUPPLIER_FILE):
        raise FileNotFoundError(f"未找到供应商数据 {SUPPLIER_FILE}，请先运行 gys_export.py 导出")

    settlement, profit_details = build_settlement()
    zone_scale, unmatched, ordered_not_in_list = build_zone_scale()

    # 数据截至：供应商数据文件的最后导出日期（gys_export.py 每次导出都会重写该文件）
    zone_data_asof = datetime.date.fromtimestamp(os.path.getmtime(SUPPLIER_FILE)).isoformat()

    # 采购人支付率：读取专区支付率 txt（每行「专区名 百分比」，如「中国煤地电子商城 95.2」）
    # 文件未列出或不存在的专区，按 100% 计（用户约定：txt 中没有的即为 100%）
    pay_map = {}
    pay_path = PAY_PATH
    if os.path.exists(pay_path):
        with open(pay_path, encoding="utf-8") as pf:
            for line in pf:
                line = line.strip()
                if not line:
                    continue
                mm = re.match(r'^(.*?)\s*([0-9]+(?:\.[0-9]+)?)\s*%?\s*$', line)
                if mm:
                    pay_map[mm.group(1).strip()] = float(mm.group(2))
                else:
                    print("  [warn] 支付率行无法解析，已跳过:", line)
        for alias, target in ZONE_ALIASES.items():
            if alias in pay_map and target not in pay_map:
                pay_map[target] = pay_map[alias]
    for z in zone_scale:
        z["payRate"] = pay_map.get(z["name"], 100.0)
    unmatched_pay = [k for k in pay_map if k not in {z["name"] for z in zone_scale}]
    if unmatched_pay:
        print("  [warn] 支付率 txt 中有专区名未匹配到专区:", unmatched_pay)

    out = {
        "meta": {
            "generatedAt": datetime.datetime.now().isoformat(timespec="seconds"),
            "sources": {
                "supplierList": SUPPLIER_FILE_REL,
                "orders": ORDER_FILE_REL,
                "settlement": SETTLEMENT_FILE,
                "ecomEntry": ECOM_FILE,
            },
            "sourceDir": DATA_DIR,
            "notes": [
                "结算/新点收益数据取自《阳光优采供应商结算.xlsx》；供应商分组标签与明细均来自该表真实行。",
                "各专区本地供应商总数取自 Data/supplier_data.xlsx（gys_export.py 导出的审核通过供应商，已剔除测试数据）按「所属专区」真实计数。",
                "各专区电商入驻数取自《专区电商入驻表》，统计状态为「已入驻/需铺品（已入驻）」的单元格。",
                "各专区有订单的本地供应商数（localOrdered）= 该专区供应商列表中的单位名称，出现在订单表同专区、供应商类型为「本地供应商」的订单里；未产生订单的本地供应商数（localNoOrder）= localTotal - localOrdered。",
                "专区名称对齐仅经 ZONE_ALIASES 显式别名表，未做模糊匹配；未匹配电商专区见 unmatchedEcomZones。",
                "采购人支付率来自专区支付率.txt（百分比 0-100），由用户另行提供；txt 未列出的专区按 100% 计。",
            ],
            "zoneNameAliasesApplied": ZONE_ALIASES,
            "unmatchedEcomZones": unmatched,
            "unmatchedOrderedLocalSuppliers": ordered_not_in_list,
            "unmatchedPayZones": unmatched_pay,
            "payRateSource": PAY_FILE if os.path.exists(pay_path) else None,
            "zoneDataAsOf": zone_data_asof,
        },
        "settlement": settlement,
        "profitDetails": profit_details,
        "zoneScale": zone_scale,
    }

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    # 控制台摘要
    s = settlement
    print("生成成功 ->", OUT_PATH)
    print(f"  对账结算: 已结算={s['settledAmount']} 期数={s['periodCount']} 新点应收分成={s['newProfit']} "
          f"新点已收分成={s['newProfitArrived']} 到账率={s['arrivalRate']}% 收款比例={s['payRatio']}% 数据截至={s['dataEndDate']}")
    print(f"  供应商分组: {len(profit_details)} 家 / 结算期合计 {sum(p['count'] for p in profit_details)} 期")
    print(f"  专区规模: {len(zone_scale)} 个专区；本地合计 {sum(z['localTotal'] for z in zone_scale)} 家，"
          f"其中有订单 {sum(z['localOrdered'] for z in zone_scale)} 家、未产生订单 {sum(z['localNoOrder'] for z in zone_scale)} 家")
    if ordered_not_in_list:
        print(f"  订单里标为本地供应商、但供应商列表中找不到（未计入）: {len(ordered_not_in_list)} 家 -> "
              f"{[d['supplier'] for d in ordered_not_in_list]}")
    print(f"  未匹配电商专区(仅出现在入驻表): {len(unmatched)} 个 -> {[u['ecomZone'] for u in unmatched]}")


if __name__ == "__main__":
    main()
