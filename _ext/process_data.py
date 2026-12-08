import os
import pandas as pd
import json
import calendar
from datetime import datetime
from pathlib import Path

# 读取 Excel：两个路径的订单表都可用
#   1) 项目外 Data/source_data.xlsx（自动化流水线投放位置）
#   2) 项目内 src/assets/阳光优采交易订单.xlsx（项目自带，默认使用，数据最新）
#   3) 也可用环境变量 ORDER_SOURCE 显式指定，如 D:/dataView/源数据/source_data.xlsx
# 所有路径基于本脚本所在目录解析，不依赖运行时工作目录
_HERE = os.path.dirname(os.path.abspath(__file__))
_BASE = os.path.dirname(_HERE)
_PRIMARY = os.path.join(_BASE, 'Data', 'source_data.xlsx')
_FALLBACK = os.path.join(_HERE, 'src', 'assets', '阳光优采交易订单.xlsx')
_ENV_SOURCE = os.environ.get('ORDER_SOURCE', '').strip()
if _ENV_SOURCE and os.path.exists(_ENV_SOURCE):
    _SOURCE_PATH = _ENV_SOURCE
elif os.path.exists(_PRIMARY):
    _SOURCE_PATH = _PRIMARY
else:
    _SOURCE_PATH = _FALLBACK
df = pd.read_excel(_SOURCE_PATH)

# 按订单号去重，取订单首行金额
orders = df.drop_duplicates(subset='订单号', keep='first').copy()

# 基础时间
now = datetime.now()
data_end_date = (
    pd.to_datetime(orders['订单创建时间']).max().strftime('%Y-%m-%d')
    if len(orders) > 0
    else now.strftime('%Y-%m-%d')
)

# ============ KPI 指标 ============
total_amount = round(orders['订单金额（元）'].sum(), 2)
total_orders = len(orders)
avg_amount = round(total_amount / total_orders, 2) if total_orders > 0 else 0

# 本周数据（自然周，周一到周日）
if len(orders) > 0:
    orders['日期'] = pd.to_datetime(orders['订单创建时间'])
    max_date = orders['日期'].max()
    # 获取 max_date 所在周的周一 0点
    week_start = max_date - pd.Timedelta(days=max_date.weekday())
    week_start = week_start.replace(hour=0, minute=0, second=0, microsecond=0)
    week_orders = orders[orders['日期'] >= week_start]
    week_amount = round(week_orders['订单金额（元）'].sum(), 2)
    week_count = len(week_orders)

    # 今日数据
    today_start = max_date.replace(hour=0, minute=0, second=0, microsecond=0)
    today_orders = orders[orders['日期'] >= today_start]
    today_amount = round(today_orders['订单金额（元）'].sum(), 2)
    today_count = len(today_orders)

    # 月环比同期（本月1号到今天 vs 上月1号到上月同日）
    cur_month_start = max_date.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    cur_month_orders = orders[(orders['日期'] >= cur_month_start) & (orders['日期'] <= max_date)]
    cur_month_amount = round(cur_month_orders['订单金额（元）'].sum(), 2)
    cur_month_count = len(cur_month_orders)

    # 上月同期截止日（处理月份跨年和月末天数问题）
    prev_month_end_day = max_date.day
    if max_date.month == 1:
        prev_month = 12
        prev_year = max_date.year - 1
    else:
        prev_month = max_date.month - 1
        prev_year = max_date.year
    max_day_in_prev = calendar.monthrange(prev_year, prev_month)[1]
    prev_month_end_day = min(prev_month_end_day, max_day_in_prev)
    prev_month_start = max_date.replace(year=prev_year, month=prev_month, day=1, hour=0, minute=0, second=0, microsecond=0)
    prev_month_end = max_date.replace(year=prev_year, month=prev_month, day=prev_month_end_day, hour=23, minute=59, second=59, microsecond=999999)
    prev_month_orders = orders[(orders['日期'] >= prev_month_start) & (orders['日期'] <= prev_month_end)]
    prev_month_amount = round(prev_month_orders['订单金额（元）'].sum(), 2)

    if prev_month_amount > 0:
        mom_rate = round((cur_month_amount - prev_month_amount) / prev_month_amount * 100, 1)
    else:
        mom_rate = None
else:
    week_amount = 0
    week_count = 0
    today_amount = 0
    today_count = 0
    cur_month_amount = 0
    cur_month_count = 0
    prev_month_amount = 0
    mom_rate = None

# 活跃专区数
zone_count = orders['专区名称'].nunique()

# 采购企业数
buyer_count = orders['采购企业'].nunique()

# 采购人(下单个人)数
purchaser_count = orders['采购人'].nunique()

# 供应商数
supplier_count = orders['供应商'].nunique()

# ============ 专区排行 ============
zone_rank = orders.groupby('专区名称').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
zone_rank['amount'] = zone_rank['amount'].round(2)
zone_rank = zone_rank.sort_values('amount', ascending=False)
zone_rank_list = zone_rank.rename(columns={'专区名称': 'name'}).to_dict('records')

# ============ 供应商类型 ============
supplier_types = orders.groupby('供应商类型').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
supplier_types['amount'] = supplier_types['amount'].round(2)
supplier_types_list = supplier_types.rename(columns={'供应商类型': 'name'}).to_dict('records')

# ============ 月度趋势（最近6个月，按专区拆分） ============
if len(orders) > 0:
    max_date = orders['日期'].max()
    six_months_ago = max_date - pd.DateOffset(months=5)
    six_months_ago = six_months_ago.replace(day=1)
    month_data = orders[orders['日期'] >= six_months_ago].copy()
    month_data['月份'] = month_data['日期'].apply(lambda x: f"{x.year}年{x.month}月" if pd.notna(x) else "")

    # 保留所有专区，不再归为"其他"
    month_data['专区分组'] = month_data['专区名称']

    # 按月+专区汇总
    month_zone = month_data.groupby(['月份', '专区分组']).agg(
        amount=('订单金额（元）', 'sum'),
        count=('订单号', 'count')
    ).reset_index()
    month_zone['amount'] = month_zone['amount'].round(2)

    # 获取所有月份（排序）
    month_dates = month_data.groupby('月份')['日期'].min().sort_values()
    months_sorted = month_dates.index.tolist()

    # 获取所有专区（按金额排序）
    zones_sorted = month_zone.groupby('专区分组')['amount'].sum().sort_values(ascending=False).index.tolist()

    # 构建输出格式
    month_trend_list = []
    for month in months_sorted:
        month_zone_data = month_zone[month_zone['月份'] == month]
        zone_dict = dict(zip(month_zone_data['专区分组'], month_zone_data['amount']))
        item = {'label': month}
        item['count'] = int(month_zone_data['count'].sum())
        for zone in zones_sorted:
            item[zone] = zone_dict.get(zone, 0)
        month_trend_list.append(item)

    # 保存专区列表到全局数据
    month_trend_zones = zones_sorted

    # ============ 订单日历数据（按天汇总 - 覆盖全部历史数据） ============
    daily_summary = orders.groupby(orders['日期'].dt.strftime('%Y-%m-%d')).agg(
        amount=('订单金额（元）', 'sum'),
        count=('订单号', 'count')
    ).reset_index()
    calendar_data_list = [
        [row['日期'], round(row['amount'], 2), int(row['count'])]
        for _, row in daily_summary.iterrows()
    ]


    # ============ 本月新上量专区（基于所有历史数据） ============
    # 获取本月有订单的专区
    current_month_zones = orders[orders['日期'] >= cur_month_start]['专区名称'].unique()

    # 获取本月之前有订单的专区（所有历史数据）
    zones_with_history = orders[orders['日期'] < cur_month_start]['专区名称'].unique()

    # 筛选新上量专区：本月有订单，但之前没有任何历史订单
    new_zones_list = []
    for zone_name in current_month_zones:
        if zone_name not in zones_with_history:
            # 获取该专区本月的订单数据（金额 + 订单数）
            zone_orders = orders[(orders['专区名称'] == zone_name) & (orders['日期'] >= cur_month_start)]
            zone_amount = zone_orders['订单金额（元）'].sum()
            zone_count = int(zone_orders['订单号'].count())
            new_zones_list.append({
                'name': zone_name,
                'amount': round(zone_amount, 2),
                'count': zone_count
            })

    new_zones_list.sort(key=lambda x: x['amount'], reverse=True)

    # ============ 月度汇总（按月聚合所有历史订单，给订单日历卡片复制用） ============
    # 跟 monthTrend（最近 6 个月 + 按专区拆分）不同，这里是全量历史按月汇总，
    # 给前端的复制按钮输出「月份 / 销售额 / 订单数」三列月度小结。
    monthly_df = orders.copy()
    monthly_df['月份'] = monthly_df['日期'].apply(
        lambda x: f"{x.year}-{int(x.month)}" if pd.notna(x) else ""
    )
    monthly_summary = monthly_df.groupby('月份').agg(
        amount=('订单金额（元）', 'sum'),
        count=('订单号', 'count')
    ).reset_index()
    monthly_summary['amount'] = monthly_summary['amount'].round(2)
    # 过滤掉日期为空的行（orders['日期'] 列 NaN 会导致月份为 ""）
    monthly_summary = monthly_summary[monthly_summary['月份'] != ''].copy()
    # 月份不补 0 时字符串字典序不严格等于时间序（"2025-9" > "2025-10"），
    # 用 to_datetime 转回时间类型后再排，保证时间顺序稳定
    monthly_summary['_sort'] = pd.to_datetime(monthly_summary['月份'], errors='coerce')
    monthly_summary = monthly_summary.sort_values('_sort').drop(columns=['_sort'])
    monthly_summary_list = monthly_summary.to_dict('records')
    # 显示用段横杠（U+2013），Excel 里更美观；排序键仍用 ASCII -
    monthly_summary_list = [
        {**item, '月份': item['月份'].replace('-', '–')}
        for item in monthly_summary_list
    ]
else:
    month_trend_list = []
    month_trend_zones = []
    calendar_data_list = []
    new_zones_list = []
    monthly_summary_list = []

# ============ 近一周趋势（按专区拆分） ============
if len(orders) > 0:
    max_date = orders['日期'].max()
    week_start = max_date - pd.Timedelta(days=6)
    week_data = orders[orders['日期'] >= week_start].copy()
    week_data['日期标签'] = week_data['日期'].dt.month.astype(str) + '/' + week_data['日期'].dt.day.astype(str)
    week_data['专区分组'] = week_data['专区名称']

    # 按日期+专区汇总
    week_zone = week_data.groupby(['日期标签', '专区分组']).agg(
        amount=('订单金额（元）', 'sum'),
        count=('订单号', 'count')
    ).reset_index()
    week_zone['amount'] = week_zone['amount'].round(2)

    # 获取所有专区（按金额排序，复用月度趋势的专区列表）
    week_zones_sorted = week_zone.groupby('专区分组')['amount'].sum().sort_values(ascending=False).index.tolist()

    # 补全7天
    all_days = pd.date_range(week_start, max_date)
    all_days_labels = [f"{d.month}/{d.day}" for d in all_days]

    # 构建输出格式
    week_trend_list = []
    for day_label in all_days_labels:
        day_zone_data = week_zone[week_zone['日期标签'] == day_label]
        zone_dict = dict(zip(day_zone_data['专区分组'], day_zone_data['amount']))
        item = {'label': day_label}
        item['count'] = int(day_zone_data['count'].sum())
        item['amount'] = round(day_zone_data['amount'].sum(), 2)
        for zone in week_zones_sorted:
            item[zone] = zone_dict.get(zone, 0)
        week_trend_list.append(item)

    week_trend_zones = week_zones_sorted
else:
    week_trend_list = []
    week_trend_zones = []

# ============ 订单状态分布 ============
status_rank = orders.groupby('订单状态').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
status_rank['amount'] = status_rank['amount'].round(2)
status_rank = status_rank.sort_values('count', ascending=False)
status_rank_list = status_rank.rename(columns={'订单状态': 'name'}).to_dict('records')

# ============ 订单金额分层 ============
def amount_band(amount):
    if amount < 1000: return '1千以下'
    elif amount < 5000: return '1千-5千'
    elif amount < 10000: return '5千-1万'
    elif amount < 30000: return '1万-3万'
    elif amount < 50000: return '3万-5万'
    else: return '5万以上'

orders['金额区间'] = orders['订单金额（元）'].apply(amount_band)
amount_bands = orders.groupby('金额区间').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
amount_bands['amount'] = amount_bands['amount'].round(2)
band_order = ['1千以下', '1千-5千', '5千-1万', '1万-3万', '3万-5万', '5万以上']
amount_bands['sort_key'] = amount_bands['金额区间'].apply(lambda x: band_order.index(x))
amount_bands = amount_bands.sort_values('sort_key')
amount_bands_list = amount_bands.rename(columns={'金额区间': 'name'}).drop(columns=['sort_key']).to_dict('records')

# ============ 采购企业排行 ============
buyer_rank = orders.groupby('采购企业').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
buyer_rank['amount'] = buyer_rank['amount'].round(2)
buyer_rank = buyer_rank.sort_values('amount', ascending=False)
buyer_rank_list = buyer_rank.rename(columns={'采购企业': 'name'}).to_dict('records')

# ============ 供应商排行 ============
# 业务约束：每个供应商只有一种类型（电商/本地）。
# 但源数据的历史脏数据里有极个别订单被错标成另一种类型（3 笔：齐心/鑫方盛/怡亚通，
# 是「本地供应商」标签下的小金额笔），导致按 (供应商, 供应商类型) groupby 时
# 同供应商出现 2 行。常规处理：先给每个供应商算「主类型」(该供应商下笔数最多的类型)，
# 错标订单按其供应商的主类型归类，保证「一个供应商 = 一行」的展示形态。
_sup_type_count = orders.groupby(['供应商', '供应商类型'])['订单号'].count().reset_index(name='n')
_sup_main_type = _sup_type_count.loc[_sup_type_count.groupby('供应商')['n'].idxmax()][['供应商', '供应商类型']]
_sup_main_type = _sup_main_type.rename(columns={'供应商类型': '主类型'})
orders_with_main = orders.merge(_sup_main_type, on='供应商', how='left')

supplier_rank = orders_with_main.groupby(['供应商', '主类型']).agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
supplier_rank['amount'] = supplier_rank['amount'].round(2)
supplier_rank = supplier_rank.sort_values('amount', ascending=False)
supplier_rank_list = supplier_rank.rename(columns={'供应商': 'name', '主类型': 'type'}).to_dict('records')

# ============ 电商供应商 ============
ecommerce = orders[orders['供应商类型'] == '电商供应商']
ecommerce_suppliers = ecommerce.groupby('供应商').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
ecommerce_suppliers['amount'] = ecommerce_suppliers['amount'].round(2)
ecommerce_suppliers = ecommerce_suppliers.sort_values('amount', ascending=False)
ecommerce_suppliers_list = ecommerce_suppliers.rename(columns={'供应商': 'name'}).to_dict('records')

# ============ 本地供应商 ============
local = orders[orders['供应商类型'] == '本地供应商']
local_suppliers = local.groupby('供应商').agg(
    count=('订单号', 'count'),
    amount=('订单金额（元）', 'sum')
).reset_index()
local_suppliers['amount'] = local_suppliers['amount'].round(2)
local_suppliers = local_suppliers.sort_values('amount', ascending=False)
local_suppliers_list = local_suppliers.rename(columns={'供应商': 'name'}).to_dict('records')

# ============ 商品采购排行 ============
# 行级（不按订单号去重）：每个订单行 = 一个商品采购明细。
# 采购件数 = 商品数量 求和；金额 = 订单金额 按订单内行数均摊
# （订单金额同一订单内恒定，均摊可避免多行订单重复计总额，保证与全屏总额对账一致）。
# 兼容：不同批次订单表列可能略有差异，缺列时补空，保证后续聚合不崩。
_product_line = df.dropna(subset=['订单金额（元）']).copy()
_product_line['line_amount'] = _product_line['订单金额（元）'] / _product_line.groupby('订单号')['订单号'].transform('size')
if '商品数量' in _product_line.columns:
    _product_line['商品数量'] = _product_line['商品数量'].fillna(0)
else:
    _product_line['商品数量'] = 0
if '商品名称' not in _product_line.columns:
    _product_line['商品名称'] = ''
product_purchase = _product_line.groupby('商品名称').agg(
    quantity=('商品数量', 'sum'),
    amount=('line_amount', 'sum')
).reset_index()
product_purchase['amount'] = product_purchase['amount'].round(2)
product_purchase = product_purchase[
    product_purchase['商品名称'].notna() &
    (product_purchase['商品名称'].astype(str).str.strip() != '')
]
product_purchase_list = product_purchase.rename(columns={'商品名称': 'name'}).to_dict('records')

# ============ 三级类目排行（Top10） ============
# 行级（不按订单号去重）：按「商品目录名称」(三级类目) 聚合。
# 采购件数 = 商品数量 求和；金额 = 订单金额 按订单内行数均摊求和（与商品采购排行同口径，可对账）。
# 兼容：早期订单表没有「商品目录名称」列，此时该榜为空，不影响其余指标与报表区块。
if '商品目录名称' in _product_line.columns:
    category = _product_line.groupby('商品目录名称').agg(
        count=('商品数量', 'sum'),
        amount=('line_amount', 'sum')
    ).reset_index()
    category['amount'] = category['amount'].round(2)
    category = category[
        category['商品目录名称'].notna() &
        (category['商品目录名称'].astype(str).str.strip() != '')
    ]
    category = category.sort_values('amount', ascending=False).head(10)
    category_top10_list = [
        {'name': r['商品目录名称'], 'amount': float(r['amount']), 'count': int(r['count'])}
        for _, r in category.iterrows()
    ]
else:
    category_top10_list = []

# 电商/本地供应商数(有订单)
ecommerce_supplier_count = ecommerce['供应商'].nunique()
local_supplier_count = local['供应商'].nunique()

# ============ 集中度指标 ============
buyer_top10_share = round(buyer_rank.head(10)['amount'].sum() / total_amount, 6) if total_amount > 0 else 0
supplier_top10_share = round(supplier_rank.head(10)['amount'].sum() / total_amount, 6) if total_amount > 0 else 0

# ============ 专区销售明细报表（weekDataCount 同口径，供 /list 页使用） ============
# 时间口径：以订单数据最新日期为基准，动态生成 5 个区块
#   上周 = 最新日期所在周的上一整周（周一~周日）
#   本周 = 最新日期所在周（周一~最新日期）
#   上月 = 最新日期月份的前一自然月（整月）
#   本月 = 最新日期所在自然月（1号~最新日期）
#   全量 = 全部订单
# 每个区块统计两组：供应商类型 / 专区，均为订单号去重后按订单首行金额汇总。
def _build_report_group(frame, dim_col, dim_header, key, label):
    grouped = frame.groupby(dim_col).agg(
        orders=('订单号', 'count'),
        amount=('订单金额（元）', 'sum')
    ).reset_index()
    grouped['amount'] = grouped['amount'].round(2)
    grouped = grouped.sort_values('amount', ascending=False)
    rows = [
        {'name': str(r[dim_col]), 'orders': int(r['orders']), 'amount': float(r['amount'])}
        for _, r in grouped.iterrows()
    ]
    return {
        'key': key,
        'label': label,
        'dimHeader': dim_header,
        'rows': rows,
        'total': {
            'orders': int(frame['订单号'].nunique()),
            'amount': round(float(frame['订单金额（元）'].sum()), 2)
        }
    }


def _fmt_range(start, end):
    return f"{start.strftime('%Y-%m-%d')} ~ {end.strftime('%Y-%m-%d')}"


report_sections = []
if len(orders) > 0:
    _max_dt = orders['日期'].max()
    _this_week_mon = _max_dt - pd.Timedelta(days=_max_dt.weekday())
    _this_week_mon = _this_week_mon.replace(hour=0, minute=0, second=0, microsecond=0)
    _last_week_sun = _this_week_mon - pd.Timedelta(days=1)
    _last_week_mon = _last_week_sun - pd.Timedelta(days=_last_week_sun.weekday())
    _this_month_start = _max_dt.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    if _max_dt.month == 1:
        _prev_year, _prev_month = _max_dt.year - 1, 12
    else:
        _prev_year, _prev_month = _max_dt.year, _max_dt.month - 1
    _prev_month_start = _max_dt.replace(year=_prev_year, month=_prev_month, day=1, hour=0, minute=0, second=0, microsecond=0)
    _prev_month_end = (_this_month_start - pd.Timedelta(days=1)).replace(hour=23, minute=59, second=59, microsecond=999999)

    _periods = [
        ('上周', f"上周（{_fmt_range(_last_week_mon, _last_week_sun)}）",
         orders[(orders['日期'] >= _last_week_mon) & (orders['日期'] <= _last_week_sun + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1))]),
        ('本周', f"本周（{_fmt_range(_this_week_mon, _max_dt)}）",
         orders[orders['日期'] >= _this_week_mon]),
        ('上月', f"上月（{_prev_year}-{_prev_month:02d}）",
         orders[(orders['日期'] >= _prev_month_start) & (orders['日期'] <= _prev_month_end)]),
        ('本月', f"本月（{_max_dt.year}-{_max_dt.month:02d}）",
         orders[orders['日期'] >= _this_month_start]),
        ('全量', '全量', orders)
    ]
    for _period, _title, _frame in _periods:
        report_sections.append({
            'title': _title,
            'period': _period,
            'groups': [
                _build_report_group(_frame, '供应商类型', '供应商类型', 'supplier', '按供应商类型'),
                _build_report_group(_frame, '专区名称', '专区', 'zone', '按专区')
            ]
        })

# ============ 本月供应商 Top10 统计（gys_count.py 口径） ============
# 三张榜：服务采购人数 / 总销售额 / 总销售订单，均取本月数据、按供应商聚合
# 沿用 gys_count.py 的聚合口径：采购人 nunique、订单号 nunique、订单金额 sum
supplier_top10 = {}
if len(orders) > 0:
    _ref = orders['日期'].max()
    _month_df = orders[(orders['日期'].dt.year == _ref.year) & (orders['日期'].dt.month == _ref.month)].copy()

    def _top10(agg, sort_col, cols):
        g = agg.sort_values(sort_col, ascending=False).head(10).reset_index(drop=True)
        out = []
        for _, r in g.iterrows():
            item = {}
            for col in cols:
                v = r[col]
                if col == '供应商':
                    item[col] = str(v)
                elif col in ('服务采购人数', '订单数量'):
                    item[col] = int(v)
                else:
                    item[col] = round(float(v), 2)
            out.append(item)
        return out

    _agg_buyer = _month_df.groupby('供应商').agg(
        服务采购人数=('采购人', 'nunique'),
        订单总额=('订单金额（元）', 'sum'),
        订单数量=('订单号', 'nunique')
    ).reset_index()
    _agg_amount = _month_df.groupby('供应商').agg(
        订单总额=('订单金额（元）', 'sum'),
        订单数量=('订单号', 'nunique')
    ).reset_index()
    _agg_order = _month_df.groupby('供应商').agg(
        订单数量=('订单号', 'nunique'),
        订单总额=('订单金额（元）', 'sum')
    ).reset_index()

    supplier_top10 = {
        'month': f"{_ref.year}-{_ref.month:02d}",
        'top10Buyer': _top10(_agg_buyer, '服务采购人数', ['供应商', '服务采购人数', '订单总额', '订单数量']),
        'top10Amount': _top10(_agg_amount, '订单总额', ['供应商', '订单总额', '订单数量']),
        'top10Order': _top10(_agg_order, '订单数量', ['供应商', '订单数量', '订单总额'])
    }

# ============ 组装结果 ============
result = {
    "generatedAt": now.strftime('%Y-%m-%d %H:%M'),
    "dataEndDate": data_end_date,
    "source": os.path.basename(_SOURCE_PATH),
    "kpis": {
        "totalAmount": total_amount,
        "totalOrders": total_orders,
        "avgAmount": avg_amount,
        "zoneCount": zone_count,
        "weekAmount": week_amount,
        "weekOrders": week_count,
        "todayAmount": today_amount,
        "todayOrders": today_count,
        "buyerCount": buyer_count,
        "purchaserCount": purchaser_count,
        "supplierCount": supplier_count,
        "ecommerceSupplierCount": ecommerce_supplier_count,
        "localSupplierCount": local_supplier_count,
        "curMonthAmount": cur_month_amount,
        "curMonthOrders": cur_month_count,
        "prevMonthAmount": prev_month_amount,
        "momRate": mom_rate,
        "buyerTop10Share": buyer_top10_share,
        "supplierTop10Share": supplier_top10_share
    },
    "zoneRank": zone_rank_list,
    "supplierTypes": supplier_types_list,
    "monthTrend": month_trend_list,
    "monthTrendZones": month_trend_zones,
    "calendarData": calendar_data_list,
    "monthlySummary": monthly_summary_list,
    "weekTrend": week_trend_list,
    "weekTrendZones": week_trend_zones,
    "statusRank": status_rank_list,
    "amountBands": amount_bands_list,
    "buyerRank": buyer_rank_list,
    "supplierRank": supplier_rank_list,
    "ecommerceSuppliers": ecommerce_suppliers_list,
    "localSuppliers": local_suppliers_list,
    "productPurchase": product_purchase_list,
    "categoryTop10": category_top10_list,
    "newZones": new_zones_list,
    "reportSections": report_sections,
    "supplierTop10": supplier_top10
}

# 保存到 JSON（基于脚本目录，避免依赖运行时工作目录）
output_path = Path(_HERE) / 'src' / 'data' / 'dashboard.json'
output_path.parent.mkdir(parents=True, exist_ok=True)
with open(output_path, 'w', encoding='utf-8') as f:
    json.dump(result, f, ensure_ascii=False, indent=2)

print(f'数据源: {_SOURCE_PATH}')
print(f'数据已生成: {output_path}')
print(f'总订单数: {total_orders}')
print(f'总金额: {total_amount:,.2f}')
print(f'数据截至: {data_end_date}')
print(f'报表区块: {len(report_sections)} 个')
