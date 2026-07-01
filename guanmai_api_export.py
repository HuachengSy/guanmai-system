"""
观麦 API 自动导出 — 直接调接口下载入库/出库明细
time_type=1 是按入库时间筛选
"""
from playwright.sync_api import sync_playwright
import json, time, os
from datetime import date, timedelta

PROFILE = r'C:\Users\Administrator\.hermes\browser_profiles\guanmai'
STATE = r'C:\Users\Administrator\.hermes\scripts\guanmai_state.json'
MONITOR_DIR = r'D:\观麦系统\进价监控\观麦_进价监控'
os.makedirs(MONITOR_DIR, exist_ok=True)

yesterday = (date.today() - timedelta(days=1)).strftime('%Y-%m-%d')
today_s = date.today().strftime('%Y-%m-%d')

def export_inbound_api():
    """通过 API 直接导出入库明细"""
    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            user_data_dir=PROFILE, headless=True, channel='chrome',
            viewport={'width':1400,'height':900}, locale='zh-CN', accept_downloads=True
        )
        cookies = json.load(open(STATE))
        browser.add_cookies(cookies)
        page = browser.new_page()

        # 先访问首页建立 session
        page.goto('https://station.guanmai.cn/station/new',
                  wait_until='domcontentloaded', timeout=30000)
        time.sleep(3)

        if 'login' in page.url.lower():
            print('❌ 登录过期')
            browser.close()
            return None

        # 监听下载
        downloaded = []
        def on_download(dl):
            fname = dl.suggested_filename or f'入库明细_{yesterday}.xlsx'
            path = os.path.join(MONITOR_DIR, fname)
            dl.save_as(path)
            downloaded.append(path)
            print(f'✅ 下载: {fname}')
        page.on('download', on_download)

        # 调 API 导出
        api_url = (f'https://station.guanmai.cn/stock/in_stock_sku'
                   f'?export=1&begin={yesterday}&end={yesterday}'
                   f'&find_type=1&time_type=1')

        print(f'调用 API: {api_url}')
        try:
            page.goto(api_url, wait_until='domcontentloaded', timeout=30000)
            time.sleep(5)
        except: pass

        # 等下载
        for i in range(20):
            time.sleep(3)
            if downloaded:
                browser.close()
                return downloaded[0]

        browser.close()
        return None

if __name__ == '__main__':
    result = export_inbound_api()
    if result:
        print(f'导出成功: {result}')
    else:
        print('导出失败，检查登录态')
