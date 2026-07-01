"""
观麦库存预警 — 检测进多出少的商品
除了米面油外，其余商品每天应该进销平衡
"""
import openpyxl, json, os
from collections import defaultdict
from datetime import date, datetime

today = date.today()
today_s = today.strftime('%Y-%m-%d')

# 允许有合理库存的品类
ALLOW_STOCK_CATEGORIES = ['米面粮油', '米面', '粮油', '大米', '面粉', '食用油']

def load_inbound(filepath):
    """加载入库数据：{商品名: {total_qty, total_cost, unit}}"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    data = defaultdict(lambda: {'qty':0, 'cost':0, 'unit':'', 'category':''})
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[2]).strip() if row[2] else ''
            qty = float(row[6]) if row[6] else 0
            price = float(row[9]) if row[9] else 0
            unit = str(row[8]).strip() if len(row) > 8 and row[8] else '斤'
            cat = str(row[3]).strip() if len(row) > 3 and row[3] else ''
            if name and qty > 0:
                data[name]['qty'] += qty
                data[name]['cost'] += price * qty
                data[name]['unit'] = unit
                data[name]['category'] = cat
        except: pass
    wb.close()
    # Convert to avg price
    for n, d in data.items():
        if d['qty'] > 0:
            d['price'] = d['cost'] / d['qty']
    return dict(data)

def load_outbound(filepath):
    """加载出库数据：{商品名: {total_qty, total_sales}}"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    data = defaultdict(lambda: {'qty':0, 'sales':0})
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            name = str(row[3]).strip() if row[3] else ''
            qty = float(row[14]) if row[14] else 0
            sales = float(row[22]) if row[22] else 0
            if name and qty > 0:
                data[name]['qty'] += qty
                data[name]['sales'] += sales
        except: pass
    wb.close()
    return dict(data)

def check_balance(inbound, outbound):
    """对比进销，找出异常"""
    alerts = []
    all_products = set(list(inbound.keys()) + list(outbound.keys()))

    for name in all_products:
        in_qty = inbound.get(name, {}).get('qty', 0)
        out_qty = outbound.get(name, {}).get('qty', 0)
        cat = inbound.get(name, {}).get('category', '')
        unit = inbound.get(name, {}).get('unit', '斤')

        if in_qty == 0 and out_qty == 0:
            continue

        # 计算差异
        diff = in_qty - out_qty
        if in_qty > 0:
            pct = diff / in_qty * 100
        else:
            pct = 0 if out_qty == 0 else -100

        # 米面油允许库存
        is_allowed = any(kw in cat for kw in ALLOW_STOCK_CATEGORIES) or \
                     any(kw in name for kw in ['米','面','油','面粉','大米','食用油','花生油','菜籽油','大豆油'])

        # 异常判定：非米面油 + 进多出少超过20%
        if not is_allowed and diff > 0 and pct > 20 and in_qty > 5:
            alerts.append({
                'name': name,
                'category': cat,
                'in_qty': round(in_qty, 1),
                'out_qty': round(out_qty, 1),
                'diff': round(diff, 1),
                'diff_pct': round(pct, 1),
                'unit': unit,
                'risk': 'HIGH' if pct > 50 else 'MEDIUM'
            })

        # 只出不进也可能有问题
        if in_qty == 0 and out_qty > 20:
            # 可能是入库没录
            pass  # 不算异常，可能进的早出的晚

    alerts.sort(key=lambda x: -x['diff'])
    return alerts

def main():
    # Find latest files
    import glob

    inbound_candidates = []
    outbound_candidates = []

    search_dirs = [
        r'D:\观麦系统\待导入订单',
        r'D:\观麦系统\进价监控\观麦_进价监控',
        r'D:\新建文件夹',
        r'D:\新建文件夹\01_生意\观麦数据',
        r'D:\新建文件夹\数据文件\观麦数据',
    ]

    for d in search_dirs:
        if not os.path.exists(d): continue
        for f in os.listdir(d):
            fp = os.path.join(d, f)
            if not f.endswith('.xlsx') or f.startswith('~$'): continue
            if '入库' in f and '明细' in f:
                inbound_candidates.append((os.path.getmtime(fp), fp))
            if '出库' in f and '明细' in f:
                outbound_candidates.append((os.path.getmtime(fp), fp))

    if not inbound_candidates or not outbound_candidates:
        print('❌ 数据不全，请先导出观麦入库和出库明细')
        return

    inbound_file = max(inbound_candidates)[1]
    outbound_file = max(outbound_candidates)[1]

    print(f'入库: {os.path.basename(inbound_file)}')
    print(f'出库: {os.path.basename(outbound_file)}')
    print()

    inbound = load_inbound(inbound_file)
    outbound = load_outbound(outbound_file)
    alerts = check_balance(inbound, outbound)

    if not alerts:
        print('✅ 进销平衡，无异样')
        return

    print(f'⚠️ 发现 {len(alerts)} 个异常商品：\n')
    print('商品                   入库     出库     差额    差异%   风险')
    print('-' * 65)

    for a in alerts[:20]:
        risk = '🔴' if a['risk'] == 'HIGH' else '🟡'
        unit = a['unit']
        print(f'{a["name"]:<20s} {a["in_qty"]:>6.0f}{unit} {a["out_qty"]:>6.0f}{unit} {a["diff"]:>6.0f}{unit} {a["diff_pct"]:>6.1f}% {risk}')

    # Save report
    out = r'D:\观麦系统\日报\库存预警_{}.md'.format(today_s)
    with open(out, 'w', encoding='utf-8') as f:
        f.write(f'# 库存进销预警 — {today_s}\n\n')
        f.write(f'入库: {os.path.basename(inbound_file)}\n')
        f.write(f'出库: {os.path.basename(outbound_file)}\n\n')
        f.write(f'共 {len(alerts)} 个异常商品\n\n')
        f.write('| 商品 | 入库 | 出库 | 差额 | 差异% |\n')
        f.write('|------|------|------|------|-------|\n')
        for a in alerts[:30]:
            f.write('| {} | {} | {} | {} | {}% |\n'.format(a['name'], a['in_qty'], a['out_qty'], a['diff'], a['diff_pct']))

    print(f'\n报告: {out}')

if __name__ == '__main__':
    main()
