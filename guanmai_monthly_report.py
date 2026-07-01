"""
观麦月报表 — 每个客户的月销售额/毛利汇总
月底结账用
"""
import openpyxl, os, json, glob
from collections import defaultdict
from datetime import date, datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

MONITOR_DIR = r'D:\观麦系统\进价监控\观麦_进价监控'
OUTBOUND_DIR = r'D:\新建文件夹'
REPORT_DIR = r'D:\观麦系统\日报'

today = date.today()
month_str = today.strftime('%Y-%m')
os.makedirs(REPORT_DIR, exist_ok=True)

def load_inbound(filepath):
    data = {}
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[2]).strip() if row[2] else ''
            qty = float(row[6]) if row[6] else 0
            price = float(row[9]) if row[9] else 0
            if name and qty > 0:
                if name not in data: data[name] = {'qty': 0, 'cost': 0}
                data[name]['qty'] += qty
                data[name]['cost'] += price * qty
        except: pass
    wb.close()
    for n, d in data.items():
        if d['qty'] > 0: d['price'] = d['cost'] / d['qty']
    return data

def load_outbound(filepath, inbound_avg):
    cust = defaultdict(lambda: {'sales': 0, 'cost': 0, 'days': set(), 'product_count': 0})
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[3]).strip() if row[3] else ''
            customer = str(row[9]).strip() if row[9] else ''
            qty = float(row[14]) if row[14] else 0
            sales = float(row[22]) if row[22] else 0
            sys_cost = float(row[18]) if row[18] else 0
            out_date = str(row[29]).strip() if len(row) > 29 and row[29] else ''
            if not name or qty <= 0: continue
            cp = inbound_avg.get(name)
            ac = (cp * qty) if cp else sys_cost
            cust[customer]['sales'] += sales
            cust[customer]['cost'] += ac
            cust[customer]['product_count'] += 1
            if out_date: cust[customer]['days'].add(out_date[:10])
        except: pass
    wb.close()
    return dict(cust)

def main():
    # Find all outbound files for this month
    outbound_files = []
    search_dirs = [OUTBOUND_DIR, r'D:\新建文件夹\01_生意\观麦数据', r'D:\新建文件夹\数据文件\观麦数据']
    for d in search_dirs:
        if not os.path.exists(d): continue
        for f in os.listdir(d):
            fp = os.path.join(d, f)
            if not f.endswith('.xlsx') or f.startswith('~$'): continue
            if '出库明细' in f and ('2026-06' in f or '2026-07' in f):
                outbound_files.append((os.path.getmtime(fp), fp))

    if not outbound_files:
        # Fallback: use the single latest file
        for d in search_dirs:
            if not os.path.exists(d): continue
            for f in os.listdir(d):
                fp = os.path.join(d, f)
                if f.endswith('.xlsx') and '出库' in f and not f.startswith('~$'):
                    outbound_files.append((os.path.getmtime(fp), fp))

    if not outbound_files:
        print('未找到出库文件')
        return

    outbound_files.sort(reverse=True)
    print(f'找到 {len(outbound_files)} 个出库文件')

    # Load most recent inbound for pricing
    inbound_files = []
    for d in [MONITOR_DIR, r'D:\观麦系统\待导入订单']:
        if not os.path.exists(d): continue
        for f in os.listdir(d):
            fp = os.path.join(d, f)
            if f.endswith('.xlsx') and '入库' in f and not f.startswith('~$'):
                inbound_files.append((os.path.getmtime(fp), fp))

    if not inbound_files:
        print('未找到入库文件')
        return

    inbound_file = max(inbound_files)[1]
    print(f'入库价格来源: {os.path.basename(inbound_file)}')
    inbound_avg = load_inbound(inbound_file)
    print(f'入库商品数: {len(inbound_avg)}')

    # Process all outbound files
    all_cust = defaultdict(lambda: {'sales': 0, 'cost': 0, 'days': set(), 'product_count': 0})
    for _, fp in outbound_files:
        print(f'处理: {os.path.basename(fp)}')
        cust_data = load_outbound(fp, inbound_avg)
        for c, d in cust_data.items():
            all_cust[c]['sales'] += d['sales']
            all_cust[c]['cost'] += d['cost']
            all_cust[c]['days'].update(d['days'])
            all_cust[c]['product_count'] += d['product_count']

    # Generate Excel
    owb = openpyxl.Workbook()
    ws = owb.active
    ws.title = f'{month_str}月结账单'

    # Header style
    hfill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    hfont = Font(bold=True, size=11, color='FFFFFF')
    total_fill = PatternFill(start_color='002060', end_color='002060', fill_type='solid')
    total_font = Font(bold=True, size=12, color='FFFFFF')

    # Title
    ws.merge_cells('A1:H1')
    ws['A1'] = f'华城盛远 — {month_str}月度客户结账单'
    ws['A1'].font = Font(bold=True, size=16)

    # Headers
    headers = ['客户名称', '月销售额', '月成本', '月毛利', '毛利率', '配送天数', '商品数', '日平均销售额']
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.fill = hfill; c.font = hfont; c.alignment = Alignment(horizontal='center')

    # Data
    ranked = sorted(all_cust.items(), key=lambda x: -x[1]['sales'])
    total_sales = 0; total_cost = 0

    for i, (cname, d) in enumerate(ranked, 4):
        profit = d['sales'] - d['cost']
        margin = (profit / d['sales'] * 100) if d['sales'] > 0 else 0
        days = len(d['days']) if d['days'] else 1
        daily_avg = d['sales'] / days if days > 0 else d['sales']

        ws.cell(row=i, column=1, value=cname)
        ws.cell(row=i, column=2, value=round(d['sales'], 2))
        ws.cell(row=i, column=3, value=round(d['cost'], 2))
        ws.cell(row=i, column=4, value=round(profit, 2))
        ws.cell(row=i, column=5, value=f'{margin:.1f}%')
        ws.cell(row=i, column=6, value=days)
        ws.cell(row=i, column=7, value=d['product_count'])
        ws.cell(row=i, column=8, value=round(daily_avg, 0))

        total_sales += d['sales']
        total_cost += d['cost']

    # Total row
    tr = i + 1
    total_profit = total_sales - total_cost
    total_margin = (total_profit / total_sales * 100) if total_sales > 0 else 0

    ws.merge_cells(f'A{tr}:A{tr}')
    ws.cell(row=tr, column=1, value='合计')
    for j, v in enumerate([None, round(total_sales,2), round(total_cost,2), round(total_profit,2), f'{total_margin:.1f}%', '', '', ''], 1):
        if v:
            c = ws.cell(row=tr, column=j, value=v)
            c.fill = total_fill; c.font = total_font

    # Column widths
    ws.column_dimensions['A'].width = 35
    for l in 'BCDEFGH': ws.column_dimensions[l].width = 16

    # Save
    out = os.path.join(REPORT_DIR, f'月度结账单_{month_str}.xlsx')
    owb.save(out)

    # Print summary
    print(f'\n======== {month_str}月份 月度结账汇总 ========')
    print(f'客户数: {len(all_cust)}')
    print(f'总销售额: ¥{total_sales:,.2f}')
    print(f'总成本: ¥{total_cost:,.2f}')
    print(f'总毛利: ¥{total_profit:,.2f}')
    print(f'毛利率: {total_margin:.1f}%')
    print(f'\nTOP 10 客户:')
    for i, (cname, d) in enumerate(ranked[:10], 1):
        p = d['sales'] - d['cost']
        s = d['sales']; pr = p
        print(f'  {i}. {cname[:25]}: ¥{s:,.0f} (利¥{pr:,.0f})')
    print(f'\n报表: {out}')

if __name__ == '__main__':
    main()
