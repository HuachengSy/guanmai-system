"""
观麦全自动日报 — 每日导出入库+出库 → 比对 → 发报表
"""
import os, json, time, re, subprocess
from datetime import date, datetime
from collections import defaultdict
from playwright.sync_api import sync_playwright
import openpyxl

PROFILE = r'C:\Users\Administrator\.hermes\browser_profiles\guanmai'
STATE = r'C:\Users\Administrator\.hermes\scripts\guanmai_state.json'
MONITOR_DIR = r'D:\观麦系统\进价监控\观麦_进价监控'
OUTBOUND_DIR = r'D:\新建文件夹'
BASELINE_FILE = os.path.join(MONITOR_DIR, '基准价.json')
REPORT_DIR = r'D:\观麦系统\日报'

today = date.today()
today_s = today.strftime('%Y-%m-%d')

os.makedirs(MONITOR_DIR, exist_ok=True)
os.makedirs(OUTBOUND_DIR, exist_ok=True)
os.makedirs(REPORT_DIR, exist_ok=True)

def find_latest_download(pattern, dirs, date_filter=today_s):
    """Find most recent xlsx file matching pattern"""
    candidates = []
    for root in dirs:
        if not os.path.exists(root): continue
        for dirpath, _, filenames in os.walk(root):
            for f in filenames:
                if f.endswith('.xlsx') and not f.startswith('~$'):
                    fp = os.path.join(dirpath, f)
                    mtime = os.path.getmtime(fp)
                    fd = date.fromtimestamp(mtime)
                    if pattern in f:
                        candidates.append((mtime, fp, fd))
    if candidates:
        candidates.sort(reverse=True)
        return candidates[0]
    return None

def launch_browser(headless=True):
    """Launch browser with saved profile"""
    p = sync_playwright().start()
    browser = p.chromium.launch_persistent_context(
        user_data_dir=PROFILE, headless=headless,
        channel='chrome', viewport={'width': 1400, 'height': 900},
        locale='zh-CN', accept_downloads=True
    )
    if os.path.exists(STATE):
        cookies = json.load(open(STATE))
        browser.add_cookies(cookies)
    return p, browser

def export_inbound(browser):
    """Export today's inbound (入库) data from guanmai"""
    page = browser.new_page()
    print('[入库] 打开库存记录页...')
    page.goto('https://station.guanmai.cn/station/new#/sales_invoicing/inventory/stock_record',
              wait_until='domcontentloaded', timeout=30000)
    time.sleep(3)

    if 'login' in page.url.lower():
        print('[入库] ❌ 登录过期')
        page.close()
        return None

    # 设置日期筛选：切换为按入库时间，选今天
    try:
        # 找到时间筛选区域，点击"入库时间"tab
        time.sleep(2)
        # 观麦的日期筛选有两个 tab：提交时间 / 入库时间
        inbound_tab = page.locator('text=入库时间').first
        if inbound_tab.count() > 0:
            inbound_tab.click()
            print('[入库] ✅ 已切换为"入库时间"筛选')
            time.sleep(1)

        # 设置日期为今天
        today_input = page.locator('input[placeholder*="开始"]').first
        if today_input.count() > 0:
            today_input.fill(today_s)
            time.sleep(0.5)
        today_end = page.locator('input[placeholder*="结束"]').first
        if today_end.count() > 0:
            today_end.fill(today_s)
            time.sleep(0.5)

        # 点搜索
        search_btn = page.locator('button:has-text("搜索")').first
        if search_btn.count() > 0:
            search_btn.click()
            print('[入库] ✅ 已筛选今日数据')
            time.sleep(3)
    except Exception as e:
        print(f'[入库] ⚠️ 日期筛选跳过: {e}')

    # Scroll down and click export
    page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
    time.sleep(1)

    try:
        with page.expect_download(timeout=120000) as dl:
            page.locator('button:has-text("导出")').first.click(force=True, timeout=10000)
        download = dl.value
        fname = download.suggested_filename or f'入库明细_{today_s}.xlsx'
        save_path = os.path.join(MONITOR_DIR, fname)
        download.save_as(save_path)
        print(f'[入库] ✅ 导出成功: {fname} ({os.path.getsize(save_path)} bytes)')
        page.close()
        return save_path
    except Exception as e:
        print(f'[入库] ⚠️ 导出失败: {e}')
        page.close()
        return None

def export_outbound(browser):
    """Export outbound (出库) data - try multiple pages"""
    page = browser.new_page()
    print('[出库] 尝试导出...')

    # Try manage.guanmai.cn report page
    page.goto('https://manage.guanmai.cn/manage/new#/report',
              wait_until='domcontentloaded', timeout=30000)
    time.sleep(3)

    # Try to find and click outbound export
    try:
        # Look for 出库明细 link/button
        page.goto('https://manage.guanmai.cn/manage/new#/report/product_outbound',
                  wait_until='domcontentloaded', timeout=30000)
        time.sleep(3)

        # Try export
        page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
        time.sleep(1)

        with page.expect_download(timeout=120000) as dl:
            page.locator('button:has-text("导出")').first.click(force=True, timeout=10000)
        download = dl.value
        fname = download.suggested_filename or f'出库明细导出_{today_s}.xlsx'
        save_path = os.path.join(OUTBOUND_DIR, fname)
        download.save_as(save_path)
        print(f'[出库] ✅ 导出成功: {fname} ({os.path.getsize(save_path)} bytes)')
        page.close()
        return save_path
    except Exception as e:
        print(f'[出库] ⚠️ manage导出失败, 尝试station...')

    # Fallback: try station.guanmai.cn
    try:
        page.goto('https://station.guanmai.cn/station/new#/sales_invoicing/deliver/outbound',
                  wait_until='domcontentloaded', timeout=30000)
        time.sleep(3)
        page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
        time.sleep(1)
        with page.expect_download(timeout=120000) as dl:
            page.locator('button:has-text("导出")').first.click(force=True, timeout=10000)
        download = dl.value
        fname = download.suggested_filename or f'出库明细导出_{today_s}.xlsx'
        save_path = os.path.join(OUTBOUND_DIR, fname)
        download.save_as(save_path)
        print(f'[出库] ✅ station导出成功: {fname}')
        page.close()
        return save_path
    except Exception as e:
        print(f'[出库] ⚠️ station也失败: {e}')
        page.close()
        return None

def run_analysis(inbound_file, outbound_file):
    """Run profit analysis and generate report"""
    print('[分析] 对比入库出库数据...')

    # Load inbound prices
    wb = openpyxl.load_workbook(inbound_file, data_only=True)
    ws = wb.active
    inbound_avg = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[2]).strip() if row[2] else ''
            qty = float(row[6]) if row[6] else 0
            price = float(row[9]) if row[9] else 0
            if name and qty > 0:
                if name not in inbound_avg: inbound_avg[name] = {'qty': 0, 'cost': 0}
                inbound_avg[name]['qty'] += qty
                inbound_avg[name]['cost'] += price * qty
        except: pass
    wb.close()
    for name, d in inbound_avg.items():
        if d['qty'] > 0: inbound_avg[name] = d['cost'] / d['qty']

    # Load outbound
    wb = openpyxl.load_workbook(outbound_file, data_only=True)
    ws = wb.active
    cust = defaultdict(lambda: {'sales': 0, 'cost': 0})
    products = defaultdict(lambda: {'qty': 0, 'sales': 0, 'cost': 0})
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[3]).strip() if row[3] else ''
            customer = str(row[9]).strip() if row[9] else ''
            qty = float(row[14]) if row[14] else 0
            sales_amt = float(row[22]) if row[22] else 0
            system_cost = float(row[18]) if row[18] else 0
            if not name or qty <= 0: continue
            cost_per_unit = inbound_avg.get(name)
            actual_cost = (cost_per_unit * qty) if cost_per_unit else system_cost
            cust[customer]['sales'] += sales_amt
            cust[customer]['cost'] += actual_cost
            products[name]['qty'] += qty
            products[name]['sales'] += sales_amt
            products[name]['cost'] += actual_cost
        except: pass
    wb.close()

    return cust, products

def generate_excel(cust, products, report_date):
    """Generate Excel report"""
    from openpyxl.styles import Font, PatternFill
    owb = openpyxl.Workbook()
    hfill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    hfont = Font(bold=True, size=11, color='FFFFFF')

    total_sales = sum(d['sales'] for d in cust.values())
    total_cost = sum(d['cost'] for d in cust.values())
    total_profit = total_sales - total_cost

    # Sheet 1: 概览
    ws1 = owb.active
    ws1.title = '经营概览'
    ws1['A1'] = f'关脉经营日报 - {report_date}'
    ws1['A1'].font = Font(bold=True, size=16)
    for i, (k, v) in enumerate([
        ('客户数', len(cust)), ('商品数', len(products)),
        ('营业收入', f'¥{total_sales:,.2f}'), ('营业成本', f'¥{total_cost:,.2f}'),
        ('毛利', f'¥{total_profit:,.2f}'), ('毛利率', f'{total_profit/total_sales*100:.1f}%')
    ], 3):
        ws1.cell(row=i, column=1, value=k).font = Font(bold=True)
        ws1.cell(row=i, column=2, value=v)

    # Sheet 2: 客户利润
    ws2 = owb.create_sheet('客户利润排名')
    for j, h in enumerate(['排名','客户','销售额','成本','毛利','毛利率'], 1):
        c = ws2.cell(row=1, column=j, value=h); c.fill = hfill; c.font = hfont
    ranked = sorted(cust.items(), key=lambda x: -(x[1]['sales'] - x[1]['cost']))
    for i, (cn, d) in enumerate(ranked, 2):
        p = d['sales'] - d['cost']; m = p/d['sales']*100 if d['sales'] > 0 else 0
        for j, v in enumerate([i-1, cn, d['sales'], d['cost'], p, f'{m:.1f}%'], 1):
            ws2.cell(row=i, column=j, value=round(v,2) if isinstance(v,float) else v)

    # Sheet 3: 亏损预警
    ws3 = owb.create_sheet('亏损预警')
    for j, h in enumerate(['商品','销量','销售额','成本','亏损额','亏损率'], 1):
        c = ws3.cell(row=1, column=j, value=h); c.fill = hfill; c.font = hfont
    ranked_p = sorted(products.items(), key=lambda x: (x[1]['sales'] - x[1]['cost']))
    row = 2
    for name, d in ranked_p:
        p = d['sales'] - d['cost']
        if p < 0:
            m = p/d['sales']*100 if d['sales'] > 0 else 0
            for j, v in enumerate([name, d['qty'], d['sales'], d['cost'], abs(p), f'{m:.1f}%'], 1):
                ws3.cell(row=row, column=j, value=round(v,2) if isinstance(v,float) else v)
            row += 1

    out = os.path.join(REPORT_DIR, f'关脉日报_{report_date}.xlsx')
    owb.save(out)
    return out

def main():
    print(f'=== 关脉全自动日报 {today_s} ===')

    # 1. Export data
    p, browser = launch_browser(headless=False)  # 观麦拦截headless，用可见浏览器

    inbound_file = export_inbound(browser)
    if not inbound_file:
        # Try to find existing recent inbound file
        found = find_latest_download('入库明细', [MONITOR_DIR, r'D:\观麦系统\待导入订单'])
        inbound_file = found[1] if found else None
        print(f'[入库] 使用已有文件: {inbound_file}')

    outbound_file = export_outbound(browser)
    browser.close()
    p.stop()

    if not outbound_file:
        found = find_latest_download('出库明细导出', [OUTBOUND_DIR])
        outbound_file = found[1] if found else None
        print(f'[出库] 使用已有文件: {outbound_file}')

    if not inbound_file or not outbound_file:
        print('❌ 数据不齐全，退出')
        return None

    # 2. Run analysis
    cust, products = run_analysis(inbound_file, outbound_file)

    # 3. Generate and send report
    report_path = generate_excel(cust, products, today_s)
    print(f'✅ 日报: {report_path}')

    # 4. Send to WeChat
    cc = r'C:\Users\Administrator\AppData\Roaming\npm\cc-connect.cmd'
    result = subprocess.run(f'"{cc}" send --file "{report_path}"',
                          capture_output=True, text=True, shell=True)
    if result.returncode == 0:
        print('📤 已发送到微信')
    else:
        print(f'⚠️ 发送失败: {result.stderr}')

    return report_path

if __name__ == '__main__':
    main()
