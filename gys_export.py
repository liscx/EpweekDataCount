from playwright.sync_api import sync_playwright
import pandas as pd
import os
from openpyxl import Workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(BASE_DIR, 'Data')

# 供应商审核页的状态单选框取值：0 所有 / 1 编辑中 / 2 待审核 / 3 审核通过 / 4 审核不通过（页面默认选中「待审核」）
AUDIT_PASSED_VALUE = "3"

# 测试数据过滤规则（命中任一条即剔除）：
# 1. 所属专区为「tenantguid:暂未配置专区」
# 2. 单位名称包含「测试」
# 3. 单位名称包含「宝宝巴士」
UNCONFIGURED_ZONE = 'tenantguid:暂未配置专区'
ZONE_COL = '所属专区'
NAME_COL = '单位名称'
TEST_NAME_KEYWORDS = ('测试', '宝宝巴士')


def _write_df_to_sheet(ws, df):
    """将 DataFrame（含表头）写入 worksheet"""
    for col_idx, col_name in enumerate(df.columns, 1):
        ws.cell(row=1, column=col_idx, value=col_name)
    for row_idx, (_, row) in enumerate(df.iterrows(), 2):
        for col_idx, value in enumerate(row, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)


def filter_test_supplier(path):
    """过滤供应商测试数据：Sheet1 保留有效数据，命中的行移到「测试数据」sheet，返回有效数据"""
    print("=== 过滤供应商测试数据 ===")
    df = pd.read_excel(path)
    print(f"原始数据行数: {len(df)}")

    zone_mask = df[ZONE_COL].astype(str).str.strip() == UNCONFIGURED_ZONE
    name = df[NAME_COL].astype(str)
    keyword_masks = [name.str.contains(k, regex=False) for k in TEST_NAME_KEYWORDS]

    remove_mask = zone_mask
    for m in keyword_masks:
        remove_mask = remove_mask | m

    clean_data = df[~remove_mask]
    test_data = df[remove_mask]

    print(f"所属专区为「{UNCONFIGURED_ZONE}」的行数: {int(zone_mask.sum())}")
    for k, m in zip(TEST_NAME_KEYWORDS, keyword_masks):
        print(f"单位名称包含「{k}」的行数: {int(m.sum())}")
    print(f"剔除行数合计（多规则命中只算一次）: {len(test_data)}")
    print(f"有效数据行数: {len(clean_data)}")

    wb = Workbook()
    ws_clean = wb.active
    ws_clean.title = 'Sheet1'
    _write_df_to_sheet(ws_clean, clean_data)

    if len(test_data) > 0:
        ws_test = wb.create_sheet('测试数据')
        _write_df_to_sheet(ws_test, test_data)
        print("命中数据已保存到 '测试数据' sheet")

    wb.save(path)
    print(f"{os.path.basename(path)} 已更新，Sheet1 仅保留有效数据")

    return clean_data


def main():
    with sync_playwright() as p:
        # 启动浏览器，设置下载目录
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            accept_downloads=True
        )
        page = context.new_page()

        # 每次页面加载后设置缩放为75%
        page.add_init_script("""
            document.addEventListener('DOMContentLoaded', () => {
                document.body.style.zoom = '75%';
            });
        """)

        try:
            # 1. 登录
            print("[1/7] 打开登录页...")
            page.goto("https://xyt.etrading.cn/qytpframe/customframe4bid/login_TP")
            page.evaluate("document.body.style.zoom = '75%'")

            print("[2/7] 输入账号密码...")
            page.wait_for_selector("#txtUserName", timeout=180000)
            page.fill("#txtUserName", "ycyyzy")
            page.fill("#txtPwd", "Ep@2024Better")

            print("[3/7] 点击登录...")
            login_button = page.locator("#btn_submit")
            page.wait_for_timeout(3000)
            login_url = page.url

            for _ in range(30):
                try:
                    login_button.click()
                    break
                except Exception:
                    page.wait_for_timeout(2000)

            print("      等待页面跳转...")
            page.wait_for_url(lambda url: url != login_url, timeout=180000)

            # 2. 导航：供应商管理 -> 阳光优采供应商审核
            for label in ('供应商管理', '阳光优采供应商审核'):
                print(f"[4/7] 导航: {label}...")
                menu = page.locator(f"a.menu-link:has(span:text('{label}'))")
                page.wait_for_timeout(3000)
                for _ in range(30):
                    try:
                        menu.click()
                        break
                    except Exception:
                        page.wait_for_timeout(2000)

            # 3. 等待列表页加载完成（导出按钮出现）
            print("[5/7] 切换到「审核通过」...")
            iframe = page.frame_locator("iframe[src*='shigonginfo/unit_list']")
            export_button = iframe.locator("#dataexport")
            export_button.wait_for(timeout=180000)

            # 注意：页面缩放 75% 时 Playwright 的真实点击在该 iframe 内会一直等待直至超时，
            # iframe 内的点击一律用 JS 点击
            # 注意：id 里含 `$`，不能写成 #id 选择器，要用属性选择器
            audit_item = iframe.locator(".mini-radiobuttonlist-item:has(label:text-is('审核通过'))")
            audit_value = iframe.locator("[id='rblAuditstatus$value']")
            switched = False
            for _ in range(30):
                try:
                    audit_item.evaluate("el => el.click()")
                    page.wait_for_timeout(2000)
                    # 必须确认状态确实切过去了：导出接口按这个状态过滤数据，切错会导出别的状态
                    if audit_value.evaluate("el => el.value") == AUDIT_PASSED_VALUE:
                        switched = True
                        print("      已切换到「审核通过」")
                        break
                except Exception as e:
                    print(f"      切换失败: {e}")
                page.wait_for_timeout(2000)

            if not switched:
                raise RuntimeError("未能切换到「审核通过」状态，停止导出")

            # 4. 点击导出Excel（页面用 window.open 直接下载，不走异步导出任务）
            print("[6/7] 点击导出Excel...")
            with page.expect_download(timeout=180000) as download_info:
                for _ in range(30):
                    try:
                        export_button.evaluate("el => el.click()")
                        print("      导出按钮已点击")
                        break
                    except Exception as e:
                        print(f"      点击失败: {e}")
                        page.wait_for_timeout(2000)

            download = download_info.value
            target = os.path.join(DOWNLOAD_DIR, 'supplier_data.xlsx')
            download.save_as(target)
            print(f"文件已保存: {target}")

        finally:
            browser.close()

        # 5. 过滤测试数据
        print("[7/7] 过滤测试数据...")
        filter_test_supplier(target)


if __name__ == "__main__":
    main()
