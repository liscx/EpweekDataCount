# -*- coding: utf-8 -*-
"""
订单数据统计 workflow — 纯编排入口
周一 → monday_stats + feishu_sheet
日常 → normal_stats + feishu_sheet + email_notify + process_data
       （当天为周五时额外执行 gys_count；周五 15 点后额外执行 gys_export + _ext/gen_gysdz.py）

注：friday 模式已弃用（friday_stats 不再调用），周五按 normal 处理，
    供应商统计 gys_count 由 normal 分支内的周五判断触发。
"""
import sys
import os
import importlib
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

from notify.feishu_sheet import resolve_mode, update_online_sheet

# 周五 15 点后额外执行的统计：先重新导出供应商数据（gys_export.py），
# 再运行 FRIDAY_PM_SCRIPT 生成大屏的 dashboard-gysdz.json；每天只成功执行一次（失败则下次运行重试）
FRIDAY_PM_SCRIPT = os.path.join(BASE_DIR, "_ext", "gen_gysdz.py")
FRIDAY_PM_HOUR = 15
# 记录最近一次成功执行的日期（内容形如 2026-11-27），用于避免同一天重复执行
FRIDAY_PM_DONE_FILE = os.path.join(BASE_DIR, "friday_pm_done.txt")


def is_friday_after(hour):
    """今天是否为周五，且已过指定整点"""
    now = datetime.now()
    return now.weekday() == 4 and now.hour >= hour


def has_done_friday_pm(today):
    """周五额外统计在指定日期是否已成功执行过"""
    try:
        with open(FRIDAY_PM_DONE_FILE, "r", encoding="utf-8") as f:
            return f.read().strip() == today
    except OSError:
        return False


def mark_friday_pm_done(today):
    with open(FRIDAY_PM_DONE_FILE, "w", encoding="utf-8") as f:
        f.write(today)


def run_friday_pm_stats():
    """周五 15 点后执行额外统计，每天只成功执行一次；失败不阻断主流程

    这一步只生成大屏的 dashboard-gysdz.json，不发邮件、不更新飞书。
    邮件和飞书只处理综合统计（normal_stats）和供应商 Top10（gys_count）的 Excel。
    """
    if not is_friday_after(FRIDAY_PM_HOUR):
        return

    today = datetime.now().strftime("%Y-%m-%d")
    if has_done_friday_pm(today):
        print(f"\n[INFO] 周五额外统计今天（{today}）已成功执行过，跳过")
        return

    print(f"\n=== Step 2.6: 周五额外统计（供应商导出 + {os.path.basename(FRIDAY_PM_SCRIPT)}）===")
    try:
        # 分析脚本读取 gys_export.py 导出的供应商数据，先重新导出一次保证数据是最新的
        from gys_export import main as gys_export_main
        gys_export_main()

        # _ext 下的脚本不在模块搜索路径里，按文件路径加载（与 _ext/loader.py 一致）
        spec = importlib.util.spec_from_file_location("friday_pm_stats", FRIDAY_PM_SCRIPT)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        module.main()
    except Exception as e:
        print(f"[WARN] 周五额外统计执行失败，跳过（不影响主流程，下次运行会重试）: {e}")
        return

    mark_friday_pm_done(today)


def main(mode="auto"):
    resolved = resolve_mode(mode)

    # friday 模式已弃用：统一按综合统计（normal）处理
    if resolved == "friday":
        print("[INFO] friday 模式已弃用，转为 normal（综合统计）")
        resolved = "normal"

    # Step 1: 登录导出数据（失败重试最多2次，都失败则停止）
    print("=== Step 1: Login & Export ===")
    from xyt_export import main as login_export
    max_retries = 2
    for attempt in range(max_retries + 1):
        try:
            login_export()
            break  # 成功，跳出重试循环
        except Exception as e:
            if attempt < max_retries:
                print(f"[RETRY] 数据导出失败（第{attempt+1}次），正在重试...")
                print(f"[RETRY] 错误: {e}")
            else:
                print(f"[FATAL] 数据导出连续失败{max_retries+1}次，停止后续流程")
                print(f"[FATAL] 最后错误: {e}")
                sys.exit(1)

    # Step 1.5: 过滤测试数据
    print("\n=== Step 1.5: Filter Test Data ===")
    from filter_test_data import filter_test_data
    filter_test_data()

    # Step 2: 按模式执行统计
    print(f"\n=== Step 2: Data Processing ({resolved}) ===")
    gys_xlsx_path = None
    if resolved == "monday":
        from monday_stats import run
        result, xlsx_path = run()
    # [弃用] friday 模式，改为统一走 normal
    # elif resolved == "friday":
    #     from friday_stats import run
    #     result, xlsx_path = run()
    #     # 供应商统计 Top10（周五额外执行）
    #     print(f"\n=== Step 2.5: GYS Count ===")
    #     from gys_count import run as gys_run
    #     gys_result, gys_xlsx_path = gys_run()
    else:
        from normal_stats import run
        result, xlsx_path = run()
        # 供应商统计 Top10（综合模式 + 当天为周五时额外执行）
        if datetime.now().weekday() == 4:
            print(f"\n=== Step 2.5: GYS Count ===")
            try:
                from gys_count import run as gys_run
                gys_result, gys_xlsx_path = gys_run()
            except Exception as e:
                # 附属统计失败不阻断主流程（邮件/dashboard/飞书仍要正常走）
                gys_xlsx_path = None
                print(f"[WARN] 供应商统计执行失败，跳过（不影响主流程）: {e}")

        # 周五 15 点后额外执行（每天只成功执行一次，失败不阻断主流程）
        run_friday_pm_stats()

    # Step 3: 邮件通知（仅日常/综合模式）
    if resolved == "normal":
        print("\n=== Step 3: Email Notify ===")
        from notify.email_notify import send_email
        send_email(xlsx_path, result)

    # Step 4: 生成 dashboard.json（仅日常/综合模式）
    if resolved == "normal":
        print("\n=== Step 4: Process Data ===")
        from _ext.loader import run as process_data_run
        process_data_run()

    # Step 5: 更新飞书在线表格（所有模式都走）
    print("\n=== Step 5: Feishu Sheet ===")
    update_online_sheet(resolved, xlsx_path)
    # 供应商统计表（本次跑过 gys_count 才更新）
    if gys_xlsx_path:
        update_online_sheet("gys_count", gys_xlsx_path)

    print("\n=== All Done ===")


if __name__ == "__main__":
    mode = sys.argv[1] if len(sys.argv) > 1 else "auto"
    main(mode)
