"""
观麦老板日报 — 5个关键指标，每天一页看完
亏损品 | 进销平衡 | 价格异动 | 大客户毛利 | 异常标记
"""
import openpyxl, os, json
from collections import defaultdict
from datetime import date, datetime, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

MONITOR_DIR = r'D:\观麦系统\进价监控\观麦_进价监控'
OUTBOUND_DIR = r'D:\新建文件夹'
BASELINE_FILE = os.path.join(MONITOR_DIR, '基准价.json')
REPORT_DIR = r'D:\观麦系统\日报'
os.makedirs(REPORT_DIR, exist_ok=True)

today_str = date.today().strftime('%Y-%m-%d')
# 默认用昨天，如果没数据会自动降级到最近有数据的一天
report_date = (date.today() - timedelta(days=1)).strftime('%Y-%m-%d')

# Colors
RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
YELLOW_FILL = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
HEADER_FILL = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
HEADER_FONT = Font(bold=True, size=11, color='FFFFFF')
TITLE_FONT = Font(bold=True, size=14)
ALERT_FONT = Font(bold=True, size=16, color='C00000')
OK_FONT = Font(bold=True, size=16, color='006100')

def find_latest(pattern, dirs):
    candidates = []
    for d in dirs:
        if not os.path.exists(d): continue
        for dirpath, _, files in os.walk(d):
            for f in files:
                if f.endswith('.xlsx') and not f.startswith('~$') and pattern in f:
                    candidates.append((os.path.getmtime(os.path.join(dirpath, f)), os.path.join(dirpath, f)))
    return max(candidates)[1] if candidates else None

def load_inbound(filepath):
    data = {}
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[2]).strip() if row[2] else ''
            qty = float(row[6]) if row[6] else 0
            price = float(row[9]) if row[9] else 0
            supplier = str(row[20]).strip() if len(row) > 20 and row[20] else ''
            if name and qty > 0:
                if name not in data: data[name] = {'qty':0, 'cost':0, 'supplier':supplier}
                data[name]['qty'] += qty
                data[name]['cost'] += price * qty
                data[name]['supplier'] = supplier
        except: pass
    wb.close()
    for n, d in data.items():
        if d['qty'] > 0: d['price'] = d['cost'] / d['qty']
    return data

def load_baseline():
    if not os.path.exists(BASELINE_FILE): return {}
    with open(BASELINE_FILE, 'r', encoding='utf-8') as f:
        items = json.load(f)
    bl = {}
    for item in items:
        name = item.get('商品名', '').strip()
        price = item.get('最新进价')
        if name and price is not None: bl[name] = float(price)
    return bl

def load_outbound(filepath, inbound, target_date=None):
    cust = defaultdict(lambda: {'sales':0, 'cost':0, 'items':0})
    products = defaultdict(lambda: {'qty':0, 'sales':0, 'cost':0})
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[3]).strip() if row[3] else ''
            customer = str(row[9]).strip() if row[9] else ''
            qty = float(row[14]) if row[14] else 0
            sales = float(row[22]) if row[22] else 0
            sys_cost = float(row[18]) if row[18] else 0
            out_date = str(row[28]).strip()[:10] if row[28] else ''  # 收货日期
            # 日期过滤：只取当天
            if target_date and out_date != target_date:
                continue
            if not name or qty <= 0: continue
            cp = inbound.get(name, {}).get('price')
            ac = (cp * qty) if cp else sys_cost
            cust[customer]['sales'] += sales
            cust[customer]['cost'] += ac
            cust[customer]['items'] += 1
            products[name]['qty'] += qty
            products[name]['sales'] += sales
            products[name]['cost'] += ac
        except: pass
    wb.close()
    return dict(cust), dict(products)

def build_report():
    # Find files
    search = [OUTBOUND_DIR, r'D:\新建文件夹\01_生意\观麦数据', r'D:\新建文件夹\数据文件\观麦数据',
              MONITOR_DIR, r'D:\观麦系统\待导入订单']
    inbound_file = find_latest('入库明细', search)
    outbound_file = find_latest('出库明细导出', search) or find_latest('出库明细', search)

    if not inbound_file or not outbound_file:
        return None, "数据不全"

    inbound = load_inbound(inbound_file)
    baseline = load_baseline()
    # 试用 target_date 过滤，如果没数据就用整个文件中最新的日期
    target_date = report_date
    cust, products = load_outbound(outbound_file, inbound, target_date=target_date)
    if not cust:
        wb_tmp = openpyxl.load_workbook(outbound_file, data_only=True)
        ws_tmp = wb_tmp.active
        dates_in_file = set()
        for row in ws_tmp.iter_rows(min_row=2, max_row=1000, values_only=True):
            d = str(row[28]).strip()[:10] if row[28] else ''  # 收货日期
            if d: dates_in_file.add(d)
        wb_tmp.close()
        if dates_in_file:
            target_date = max(dates_in_file)
            print(f'日期 {report_date} 无数据，降级到最新: {target_date}')
            cust, products = load_outbound(outbound_file, inbound, target_date=target_date)

    total_sales = sum(d['sales'] for d in cust.values())
    total_cost = sum(d['cost'] for d in cust.values())

    # 自动核验：日销超50万或毛利超40%视为异常
    if total_sales > 500000 or ((total_sales - total_cost) / total_sales * 100) > 40 if total_sales > 0 else False:
        print(f'⚠️ 数据异常！日销¥{total_sales:,.0f}，已拦截不发送。请检查数据日期范围。')
        return None, '数据异常'

    # === 1. 亏损品（含供货商+要货单位） ===
    # 找出每个亏损品的供货商和最大亏损客户
    loss_supplier_cust = {}
    for name, pd in products.items():
        loss = pd['sales'] - pd['cost']
        if loss < -50:
            supplier = inbound.get(name, {}).get('supplier', '未知')
            loss_supplier_cust[name] = {'loss': loss, 'qty': pd['qty'], 'supplier': supplier}

    # 追溯亏损品的客户
    wb_out = openpyxl.load_workbook(outbound_file, data_only=True)
    ws_out = wb_out.active
    loss_customers = defaultdict(lambda: defaultdict(float))
    for row in ws_out.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[3]).strip() if row[3] else ''
            customer = str(row[9]).strip() if row[9] else ''
            qty = float(row[14]) if row[14] else 0
            sales = float(row[22]) if row[22] else 0
            sys_cost = float(row[18]) if row[18] else 0
            if not name or qty <= 0 or name not in loss_supplier_cust: continue
            cp = inbound.get(name, {}).get('price')
            ac = (cp * qty) if cp else sys_cost
            item_loss = sales - ac
            if item_loss < 0:
                loss_customers[name][customer] += item_loss
        except: pass
    wb_out.close()

    # Build loss list
    losses = []
    for name, info in loss_supplier_cust.items():
        # Find top losing customer
        top_cust = max(loss_customers[name].items(), key=lambda x: abs(x[1])) if loss_customers[name] else ('未知', 0)
        losses.append((name, info['loss'], info['qty'], info['supplier'], top_cust[0], top_cust[1]))

    losses.sort(key=lambda x: x[1])
    total_loss = sum(l[1] for l in losses)

    # === 2. 进销平衡 ===
    imbalance = []
    for name, ib in inbound.items():
        in_qty = ib['qty']
        out_qty = products.get(name, {}).get('qty', 0)
        if in_qty > 10 and out_qty == 0:
            is_stock = any(kw in name for kw in ['米','面','油','面粉','大米','食用油'])
            if not is_stock:
                imbalance.append((name, in_qty, 0, ib.get('supplier', '')))

    # === 3. 价格异动 ===
    price_changes = []
    for name, ib in inbound.items():
        if name in baseline:
            old = baseline[name]
            new = ib['price']
            if old > 0:
                pct = (new - old) / old * 100
                if abs(pct) > 10:
                    price_changes.append((name, old, new, pct, ib.get('supplier', '')))

    price_changes.sort(key=lambda x: -abs(x[3]))

    # === 4. 大客户毛利 ===
    cust_ranked = sorted(cust.items(), key=lambda x: -x[1]['sales'])[:10]
    big_cust = []
    for c, d in cust_ranked:
        p = d['sales'] - d['cost']
        m = (p / d['sales'] * 100) if d['sales'] > 0 else 0
        big_cust.append((c, d['sales'], p, m))

    # === 5. 异常标记 ===
    alerts = []
    if total_loss < -5000:
        alerts.append(f'🔴 亏损{len(losses)}个品，合计亏¥{abs(total_loss):,.0f}')
    if len(imbalance) > 5:
        alerts.append(f'🟡 {len(imbalance)}个品只进不出，可能漏录出库')
    if len(price_changes) > 10:
        alerts.append(f'🟡 {len(price_changes)}个品进价变动超10%')
    low_margin = [c for c, s, p, m in big_cust if m < 10 and s > 5000]
    if low_margin:
        alerts.append(f'🔴 {len(low_margin)}个大客户毛利率<10%')

    # Build Excel
    owb = openpyxl.Workbook()
    ws = owb.active
    ws.title = '老板日报'

    # Row 1: Title
    ws.merge_cells('A1:H1')
    ws['A1'] = f'📊 老板日报 — {report_date}'
    ws['A1'].font = TITLE_FONT

    # Row 2: Status
    status = '✅ 正常' if not alerts else '⚠️ 有异常需处理'
    ws.merge_cells('A2:H2')
    ws['A2'] = f'今日状态：{status}'
    ws['A2'].font = OK_FONT if not alerts else ALERT_FONT

    # Row 3: Quick stats
    stats = f'营收 ¥{total_sales:,.0f} | 毛利 ¥{total_sales-total_cost:,.0f} | 毛利率 {(total_sales-total_cost)/total_sales*100:.1f}% | {len(cust)}家客户'
    ws.merge_cells('A3:H3')
    ws['A3'] = stats

    row = 5

    # === Section 1: 亏损品 ===
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value=f'🔴 亏损预警（{len(losses)}个品，合计亏¥{abs(total_loss):,.0f}）')
    ws.cell(row=row, column=1).font = Font(bold=True, color='C00000', size=12)
    row += 1

    for j, h in enumerate(['商品','亏损额','销量','供货商','最大亏损客户','建议'], 1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = HEADER_FILL; c.font = HEADER_FONT
    row += 1

    for name, loss, qty, supplier, top_cust, cust_loss in losses[:10]:
        suggestion = '调价' if abs(loss/qty) > 5 else '查进价'
        ws.cell(row=row, column=1, value=name)
        ws.cell(row=row, column=2, value=round(abs(loss), 0))
        ws.cell(row=row, column=3, value=round(qty, 0))
        ws.cell(row=row, column=4, value=supplier[:20])
        ws.cell(row=row, column=5, value=f'{top_cust[:15]} ¥{abs(cust_loss):.0f}')
        ws.cell(row=row, column=6, value=suggestion)
        row += 1
    row += 2

    # === Section 2: 进销平衡 ===
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value=f'🟡 进销平衡（{len(imbalance)}个品只进不出，非米面油）')
    ws.cell(row=row, column=1).font = Font(bold=True, color='BF8F00', size=12)
    row += 1

    for j, h in enumerate(['商品','入库量','出库量','供应商','状态'], 1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = HEADER_FILL; c.font = HEADER_FONT
    row += 1

    for name, in_q, out_q, sup in imbalance[:10]:
        ws.cell(row=row, column=1, value=name)
        ws.cell(row=row, column=2, value=round(in_q, 0))
        ws.cell(row=row, column=3, value=round(out_q, 0))
        ws.cell(row=row, column=4, value=sup)
        ws.cell(row=row, column=5, value='⚠️ 未出库')
        row += 1
    row += 2

    # === Section 3: 价格异动 ===
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value=f'📈 价格异动（{len(price_changes)}个品进价变动>10%）')
    ws.cell(row=row, column=1).font = Font(bold=True, color='BF8F00', size=12)
    row += 1

    for j, h in enumerate(['商品','原进价','新进价','变动%','供应商'], 1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = HEADER_FILL; c.font = HEADER_FONT
    row += 1

    for name, old, new, pct, sup in price_changes[:10]:
        ws.cell(row=row, column=1, value=name)
        ws.cell(row=row, column=2, value=round(old, 2))
        ws.cell(row=row, column=3, value=round(new, 2))
        ws.cell(row=row, column=4, value=f'{pct:+.1f}%')
        ws.cell(row=row, column=5, value=sup)
        row += 1
    row += 2

    # === Section 4: 大客户毛利 ===
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value='👥 大客户毛利 TOP10')
    ws.cell(row=row, column=1).font = Font(bold=True, color='1F4E79', size=12)
    row += 1

    for j, h in enumerate(['客户','销售额','毛利','毛利率','状态'], 1):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = HEADER_FILL; c.font = HEADER_FONT
    row += 1

    for cname, s, p, m in big_cust:
        status = '✅' if m > 15 else ('⚠️' if m > 10 else '🔴')
        ws.cell(row=row, column=1, value=cname)
        ws.cell(row=row, column=2, value=round(s, 0))
        ws.cell(row=row, column=3, value=round(p, 0))
        ws.cell(row=row, column=4, value=f'{m:.1f}%')
        ws.cell(row=row, column=5, value=status)
        if m < 10: ws.cell(row=row, column=5).fill = RED_FILL
        elif m < 15: ws.cell(row=row, column=5).fill = YELLOW_FILL
        row += 1
    row += 2

    # === Section 5: 异常汇总 ===
    ws.merge_cells(f'A{row}:H{row}')
    ws.cell(row=row, column=1, value='📋 今日异常汇总')
    ws.cell(row=row, column=1).font = Font(bold=True, color='1F4E79', size=12)
    row += 1

    if alerts:
        for a in alerts:
            ws.merge_cells(f'A{row}:H{row}')
            ws.cell(row=row, column=1, value=a)
            row += 1
    else:
        ws.merge_cells(f'A{row}:H{row}')
        ws.cell(row=row, column=1, value='✅ 全部正常，继续加油！')
        ws.cell(row=row, column=1).fill = GREEN_FILL
        row += 1

    # Column widths
    ws.column_dimensions['A'].width = 30
    for l in 'BCDEFGH': ws.column_dimensions[l].width = 16

    out = os.path.join(REPORT_DIR, f'老板日报_{report_date}.xlsx')
    owb.save(out)
    return out, alerts

if __name__ == '__main__':
    result, alerts = build_report()
    if result:
        status = '⚠️有异常' if alerts else '✅正常'
        print(f'日报: {result} ({status})')
        import subprocess
        cc = r'C:\Users\Administrator\AppData\Roaming\npm\cc-connect.cmd'
        subprocess.run(f'"{cc}" send --file "{result}"', shell=True, capture_output=True)
    else:
        print(alerts)  # error message
