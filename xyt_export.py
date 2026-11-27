from playwright.sync_api import sync_playwright, expect
import os
import glob
import time

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(BASE_DIR, 'Data')


def main():
    with sync_playwright() as p:
        # 启动浏览器，设置下载目录
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            accept_downloads=True
        )
        # 设置下载路径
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

            # 2. 导航：运营管理 -> 阳光优采订单查看
            print("      等待页面跳转...")
            page.wait_for_url(lambda url: url != login_url, timeout=180000)

            print("[4/7] 导航: 运营管理 -> 阳光优采订单查看...")
            stats_menu = page.locator("a.menu-link:has(span:text('运营管理'))")
            page.wait_for_timeout(3000)
            for _ in range(30):
                try:
                    stats_menu.click()
                    break
                except Exception:
                    page.wait_for_timeout(2000)

            dashboard_menu = page.locator("a.menu-link:has(span:text('阳光优采订单查看'))")
            page.wait_for_timeout(3000)
            for _ in range(30):
                try:
                    dashboard_menu.click()
                    break
                except Exception:
                    page.wait_for_timeout(2000)

            # 3. 等待iframe出现
            print("[5/7] 等待页面加载...")
            iframe = page.frame_locator("iframe[src*='order_xyt_zz_all']")
            print("      已定位到iframe")

            # 4. 记录已有文件，点击导出
            existing = set(glob.glob(os.path.join(DOWNLOAD_DIR, '*.xlsx')))
            print("[6/7] 点击导出订单...")

            # 新页面是异步导出：工具栏「导出看板订单」-> 弹窗「导出订单」（日期留空 = 导出全部订单），
            # 页面会轮询任务状态，Excel 生成后自动触发下载，无需手动点「下载 Excel」
            # 注意：页面缩放 75% 时 Playwright 的真实点击在该 iframe 内会一直等待直至超时，必须用 JS 点击
            with page.expect_download(timeout=180000) as download_info:
                for _ in range(30):
                    try:
                        iframe.locator(
                            ".fui-toolbar a.mini-button:has(span.mini-button-text:text-is('导出看板订单'))"
                        ).evaluate("el => el.click()")
                        export_window = iframe.locator("#dashboardOrderExport")
                        export_window.wait_for(state="visible", timeout=10000)
                        export_window.locator(
                            "a.mini-button:has(span.mini-button-text:text-is('导出订单'))"
                        ).evaluate("el => el.click()")
                        print("      导出按钮已点击")
                        break
                    except Exception as e:
                        print(f"      点击失败: {e}")
                        page.wait_for_timeout(2000)

            # 5. 等待新文件下载完成
            print("[7/7] 等待文件下载...")
            download = download_info.value
            # 保存到目标路径
            target = os.path.join(DOWNLOAD_DIR, 'source_data.xlsx')
            download.save_as(target)
            print(f"文件已保存: {target}")

        finally:
            browser.close()


if __name__ == "__main__":
    main()
