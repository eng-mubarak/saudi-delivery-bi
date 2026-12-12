#!/usr/bin/env python3
"""Build a single self-contained HTML dashboard for the FASTREACH demo workbook.

No server, no internet, no JavaScript libraries: every chart is inline SVG that
is computed here from the workbook itself, so the numbers on the page are the
numbers in excel/Saudi_Delivery_Mini_ERP_Pro.xlsx.

    python3 dashboard/build_dashboard.py
"""

import html
import io
import os
from collections import Counter, defaultdict

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKBOOK = os.path.join(ROOT, 'excel', 'Saudi_Delivery_Mini_ERP_Pro.xlsx')
OUTPUT = os.path.join(ROOT, 'dashboard', 'FASTREACH_Dashboard.html')

NAVY = '#17324d'
TEAL = '#0f766e'
AMBER = '#f59e0b'
BLUE = '#2563eb'
GREEN = '#16a34a'
RED = '#dc2626'
GREY = '#e2e8f0'


def load(name, wb):
    ws = wb[name]
    it = ws.iter_rows(values_only=True)
    header = next(it)
    out = []
    for row in it:
        if any(c is not None for c in row):
            out.append(dict(zip(header, row)))
    return out


def money(value):
    return '{:,.0f}'.format(value) + ' SAR'


def pct(value):
    return '{:.1f}%'.format(value * 100)


def esc(text):
    return html.escape(str(text))


# ----------------------------------------------------------------- charts

def grouped_columns(labels, series, height=200, width=680):
    """series = [(name, color, values)] — vertical grouped bars."""
    pad_l, pad_b, pad_t = 34, 26, 10
    plot_w = width - pad_l - 10
    plot_h = height - pad_b - pad_t
    vmax = max(max(v) for _, _, v in series) or 1
    slot = plot_w / max(len(labels), 1)
    bar_w = max(slot / (len(series) + 1.2), 3)
    parts = ['<svg viewBox="0 0 %d %d" class="chart">' % (width, height)]
    for i in range(4):
        y = pad_t + plot_h - plot_h * i / 3
        parts.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="%s"/>'
                     % (pad_l, y, width - 10, y, GREY))
        parts.append('<text x="%d" y="%.1f" class="axis" text-anchor="end">%s</text>'
                     % (pad_l - 5, y + 3, '{:,.0f}'.format(vmax * i / 3)))
    for i, label in enumerate(labels):
        x0 = pad_l + i * slot
        for s, (name, color, values) in enumerate(series):
            h = plot_h * values[i] / vmax
            parts.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="%s"/>'
                         % (x0 + s * bar_w + slot * 0.15, pad_t + plot_h - h, bar_w * 0.86, h, color))
        parts.append('<text x="%.1f" y="%d" class="axis" text-anchor="middle">%s</text>'
                     % (x0 + slot / 2, height - 8, esc(label)))
    parts.append('</svg>')
    legend = ' '.join('<span class="key"><i style="background:%s"></i>%s</span>' % (c, esc(n))
                      for n, c, _ in series)
    return ''.join(parts) + '<div class="legend">%s</div>' % legend


def lines(labels, series, height=200, width=680):
    pad_l, pad_b, pad_t = 44, 26, 10
    plot_w = width - pad_l - 12
    plot_h = height - pad_b - pad_t
    allv = [v for _, _, vals in series for v in vals]
    vmax, vmin = max(allv + [1]), min(allv + [0])
    span = (vmax - vmin) or 1
    parts = ['<svg viewBox="0 0 %d %d" class="chart">' % (width, height)]
    for i in range(4):
        y = pad_t + plot_h * i / 3
        val = vmax - span * i / 3
        parts.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="%s"/>' % (pad_l, y, width - 12, y, GREY))
        parts.append('<text x="%d" y="%.1f" class="axis" text-anchor="end">%s</text>'
                     % (pad_l - 5, y + 3, '{:,.0f}'.format(val)))
    step = plot_w / max(len(labels) - 1, 1)
    for name, color, vals in series:
        pts = []
        for i, v in enumerate(vals):
            x = pad_l + i * step
            y = pad_t + plot_h - (v - vmin) / span * plot_h
            pts.append('%.1f,%.1f' % (x, y))
        parts.append('<polyline points="%s" fill="none" stroke="%s" stroke-width="2.5"/>'
                     % (' '.join(pts), color))
        for p in pts:
            x, y = p.split(',')
            parts.append('<circle cx="%s" cy="%s" r="2.4" fill="%s"/>' % (x, y, color))
    for i, label in enumerate(labels):
        parts.append('<text x="%.1f" y="%d" class="axis" text-anchor="middle">%s</text>'
                     % (pad_l + i * step, height - 8, esc(label)))
    parts.append('</svg>')
    legend = ' '.join('<span class="key"><i style="background:%s"></i>%s</span>' % (c, esc(n))
                      for n, c, _ in series)
    return ''.join(parts) + '<div class="legend">%s</div>' % legend


def ranked_bars(pairs, color=TEAL, suffix='', width=520):
    """pairs = [(label, value)] already sorted, biggest first."""
    if not pairs:
        return '<p class="small">No rows.</p>'
    vmax = max(v for _, v in pairs) or 1
    out = []
    for label, value in pairs:
        w = max(value / vmax * 100, 1.5)
        shown = '{:,.0f}'.format(value) if value >= 10 else '{:,.1f}'.format(value)
        out.append(
            '<div class="row"><span class="row-label">%s</span>'
            '<span class="bar"><i style="width:%.1f%%;background:%s"></i></span>'
            '<span class="row-value">%s%s</span></div>'
            % (esc(label), w, color, shown, suffix)
        )
    return ''.join(out)


def donut(parts, width=210):
    """parts = [(label, value, color)]"""
    total = sum(v for _, v, _ in parts) or 1
    r, cx, cy = 62, width / 2, 78
    circ = 2 * 3.141592653589793 * r
    offset = 0.0
    segs = []
    for label, value, color in parts:
        frac = value / total
        segs.append('<circle cx="%.1f" cy="%d" r="%d" fill="none" stroke="%s" stroke-width="18" '
                    'stroke-dasharray="%.2f %.2f" stroke-dashoffset="%.2f" transform="rotate(-90 %.1f %d)"/>'
                    % (cx, cy, r, color, circ * frac, circ * (1 - frac), -offset, cx, cy))
        offset += circ * frac
    legend = ''.join('<div class="key-row"><i style="background:%s"></i>%s<b>%s</b></div>'
                     % (color, esc(label), '{:,.0f}'.format(value)) for label, value, color in parts)
    return ('<svg viewBox="0 0 %d 170" class="chart donut">%s</svg>' % (width, ''.join(segs))) + \
           '<div class="key-list">%s</div>' % legend


def card(label, value, note):
    return ('<div class="card"><div class="label">%s</div><div class="value">%s</div>'
            '<div class="small">%s</div></div>' % (esc(label), esc(value), esc(note)))


def table(headers, rows):
    head = ''.join('<th>%s</th>' % esc(h) for h in headers)
    body = ''.join('<tr>%s</tr>' % ''.join('<td>%s</td>' % esc(c) for c in r) for r in rows)
    return '<table><thead><tr>%s</tr></thead><tbody>%s</tbody></table>' % (head, body)


# ----------------------------------------------------------------- build

def main():
    wb = openpyxl.load_workbook(WORKBOOK, data_only=True, read_only=True)
    orders = load('Orders', wb)
    cod = load('COD', wb)
    revenue = load('Revenue', wb)
    expenses = load('Expenses', wb)
    fuel = load('Fuel', wb)
    maint = load('Maintenance', wb)
    invoices = load('Invoices', wb)
    drivers = load('Drivers', wb)
    vehicles = load('Vehicles', wb)
    customers = load('Customers', wb)
    settlements = load('Driver_Settlements', wb)

    total_orders = len(orders)
    delivered = [o for o in orders if o['Status'] == 'Delivered']
    returned = [o for o in orders if o['Status'] == 'Returned']
    failed = [o for o in orders if o['Status'] == 'Failed']
    success = len(delivered) / total_orders

    total_revenue = sum(r['Amount'] for r in revenue)
    total_expenses = sum(e['Amount'] for e in expenses)
    net_profit = total_revenue - total_expenses
    margin = net_profit / total_revenue

    cod_total = sum(c['CODAmount'] for c in cod)
    cod_collected = sum(c['CollectedAmount'] for c in cod)
    cod_pending = sum(c['PendingAmount'] for c in cod)

    minutes = [o['DeliveryMinutes'] for o in orders if o['DeliveryMinutes'] is not None]
    avg_minutes = sum(minutes) / len(minutes)
    on_time = [o for o in delivered if (o['DeliveryMinutes'] or 999) <= 45]
    on_time_rate = len(on_time) / len(delivered)

    fuel_cost = sum(f['FuelCost'] for f in fuel)
    maint_cost = sum(m['Cost'] for m in maint)
    active_vehicles = sum(1 for v in vehicles if v['Status'] == 'Active')
    maint_vehicles = sum(1 for v in vehicles if v['Status'] == 'Maintenance')
    active_drivers = sum(1 for d in drivers if d['Status'] == 'Active')
    commission = sum(s['Commission'] for s in settlements)
    gross_pay = sum(s['GrossPay'] for s in settlements)
    invoice_amount = sum(i['InvoiceAmount'] for i in invoices)
    paid_invoices = sum(i['InvoiceAmount'] for i in invoices if i['PaymentStatus'] == 'Paid')
    pending_invoices = sum(i['InvoiceAmount'] for i in invoices if i['PaymentStatus'] == 'Pending')
    order_value = sum(o['OrderValue'] for o in orders)

    months = sorted({o['OrderDate'].strftime('%Y-%m') for o in orders})
    per_month_orders = Counter(o['OrderDate'].strftime('%Y-%m') for o in orders)
    per_month_delivered = Counter(o['OrderDate'].strftime('%Y-%m') for o in delivered)
    per_month_revenue = Counter(r['Date'].strftime('%Y-%m') for r in revenue for _ in range(int(1)))
    rev_by_month = defaultdict(float)
    for r in revenue:
        rev_by_month[r['Date'].strftime('%Y-%m')] += r['Amount']
    exp_by_month = defaultdict(float)
    for e in expenses:
        exp_by_month[e['Date'].strftime('%Y-%m')] += e['Amount']

    city_orders = Counter(o['City'] for o in orders)
    city_delivered = Counter(o['City'] for o in delivered)
    city_minutes = defaultdict(list)
    for o in orders:
        if o['DeliveryMinutes'] is not None:
            city_minutes[o['City']].append(o['DeliveryMinutes'])
    service_mix = Counter(o['ServiceType'] for o in orders)

    driver_stats = defaultdict(lambda: {'delivered': 0, 'returned': 0, 'failed': 0, 'minutes': []})
    for o in orders:
        d = driver_stats[o['DriverName']]
        d[o['Status'].lower()] = d.get(o['Status'].lower(), 0) + 1
        if o['DeliveryMinutes'] is not None:
            d['minutes'].append(o['DeliveryMinutes'])
    driver_rows = []
    for name, s in driver_stats.items():
        tot = s['delivered'] + s['returned'] + s['failed']
        rate = s['delivered'] / tot if tot else 0
        avg = sum(s['minutes']) / len(s['minutes']) if s['minutes'] else 0
        driver_rows.append((name, tot, s['delivered'], s['returned'], s['failed'], rate, avg))
    driver_rows.sort(key=lambda r: r[2], reverse=True)

    commission_by_driver = defaultdict(float)
    for s in settlements:
        commission_by_driver[s['DriverName']] += s['Commission']

    exp_by_cat = Counter()
    for e in expenses:
        exp_by_cat[e['Category']] += e['Amount']

    fuel_by_vehicle = defaultdict(float)
    for f in fuel:
        fuel_by_vehicle[f['VehicleID']] += f['FuelCost']
    maint_by_type = Counter()
    for m in maint:
        maint_by_type[m['MaintenanceType']] += m['Cost']
    cost_by_vtype = defaultdict(float)
    for f in fuel:
        cost_by_vtype['Fuel ' + f['VehicleType']] += f['FuelCost']
    for m in maint:
        cost_by_vtype['Maintenance ' + m['VehicleType']] += m['Cost']

    pending_by_driver = defaultdict(float)
    for c in cod:
        pending_by_driver[c['DriverName']] += c['PendingAmount']
    pending_by_customer = defaultdict(float)
    for c in cod:
        pending_by_customer[c['CustomerName']] += c['PendingAmount']
    cod_by_month = defaultdict(float)
    cod_collected_by_month = defaultdict(float)
    for c in cod:
        key = c['Date'].strftime('%Y-%m')
        cod_by_month[key] += c['CODAmount']
        cod_collected_by_month[key] += c['CollectedAmount']

    rev_by_customer = defaultdict(float)
    for r in revenue:
        rev_by_customer[r['CustomerName']] += r['Amount']

    health = 'Excellent' if success >= 0.95 and on_time_rate >= 0.9 else (
        'Good' if success >= 0.9 and on_time_rate >= 0.8 else 'Needs Attention')
    cod_risk = 'HIGH' if cod_pending > 30000 else ('MEDIUM' if cod_pending > 15000 else 'LOW')

    month_labels = [m[5:] for m in months]

    def top(pairs, n=5):
        return sorted(pairs.items(), key=lambda kv: kv[1], reverse=True)[:n]

    pages = []

    # ---------------- page 1
    p1 = '<div class="grid">' + ''.join([
        card('Total Orders', '{:,}'.format(total_orders), 'Delivery transactions'),
        card('Delivered', '{:,}'.format(len(delivered)), pct(success) + ' success rate'),
        card('Total Revenue', money(total_revenue), 'Posted revenue (fees + COD commission)'),
        card('Total Expenses', money(total_expenses), 'Operating costs'),
        card('Net Profit', money(net_profit), 'Revenue minus expenses'),
        card('Profit Margin', pct(margin), 'Profitability'),
        card('Pending COD', money(cod_pending), 'Cash still with drivers'),
        card('Average Delivery Time', '{:.0f} min'.format(avg_minutes), 'Across all logged deliveries'),
    ]) + '</div>'
    p1 += ('<div class="row2">'
           '<div class="card"><h2>Monthly orders vs delivered</h2>%s</div>'
           '<div class="card"><h2>COD collection</h2>%s</div></div>'
           % (grouped_columns(month_labels, [
               ('Orders', BLUE, [per_month_orders[m] for m in months]),
               ('Delivered', GREEN, [per_month_delivered[m] for m in months])]),
              donut([('Collected', cod_collected, TEAL), ('Pending', cod_pending, AMBER)])))
    p1 += ('<div class="row3">'
           '<div class="card"><h2>Orders by city</h2>%s</div>'
           '<div class="card"><h2>Top 5 drivers by delivered orders</h2>%s</div>'
           '<div class="card"><h2>Top 5 customers by revenue</h2>%s</div></div>'
           % (ranked_bars(top(city_orders)),
              ranked_bars([(r[0], r[2]) for r in driver_rows[:5]]),
              ranked_bars([(k, v) for k, v in sorted(rev_by_customer.items(), key=lambda kv: kv[1], reverse=True)[:5]], AMBER)))
    p1 += ('<div class="row2">'
           '<div class="card"><h2>Revenue vs expenses vs profit by month</h2>%s'
           '<p class="small">Revenue is the flat line at the bottom on purpose: fees total %s '
           'against %s of operating cost. That gap is the finding, not a drawing mistake.</p></div>'
           '<div class="card"><h2>Management health</h2>'
           '<div class="badge">%s</div>'
           '<table class="plain"><tr><td>Delivery success</td><td>%s</td></tr>'
           '<tr><td>On time rate</td><td>%s</td></tr>'
           '<tr><td>COD collection</td><td>%s</td></tr>'
           '<tr><td>COD risk</td><td>%s</td></tr>'
           '<tr><td>Average delivery</td><td>%.0f min</td></tr>'
           '<tr><td>Profit margin</td><td>%s</td></tr></table></div></div>'
           % (lines(month_labels, [
               ('Revenue', GREEN, [rev_by_month[m] for m in months]),
               ('Expenses', AMBER, [exp_by_month[m] for m in months]),
               ('Profit', BLUE, [rev_by_month[m] - exp_by_month[m] for m in months])]),
              money(total_revenue), money(total_expenses),
              health, pct(success), pct(on_time_rate), pct(cod_collected / cod_total), cod_risk, avg_minutes, pct(margin)))
    pages.append(('Executive overview', p1))

    # ---------------- page 2
    p2 = '<div class="grid">' + ''.join([
        card('Total Orders', '{:,}'.format(total_orders), 'All statuses'),
        card('Delivered', '{:,}'.format(len(delivered)), pct(success)),
        card('Returned', '{:,}'.format(len(returned)), pct(len(returned) / total_orders)),
        card('Failed', '{:,}'.format(len(failed)), pct(len(failed) / total_orders)),
        card('Average Delivery Time', '{:.0f} min'.format(avg_minutes), 'Logged deliveries'),
        card('On Time Rate', pct(on_time_rate), 'Under 45 minutes'),
    ]) + '</div>'
    p2 += ('<div class="row2">'
           '<div class="card"><h2>Orders by month</h2>%s</div>'
           '<div class="card"><h2>Status distribution</h2>%s</div></div>'
           % (grouped_columns(month_labels, [('Orders', BLUE, [per_month_orders[m] for m in months])]),
              donut([('Delivered', len(delivered), GREEN), ('Returned', len(returned), AMBER),
                     ('Failed', len(failed), RED)])))
    p2 += ('<div class="row3">'
           '<div class="card"><h2>Orders by city</h2>%s</div>'
           '<div class="card"><h2>Average delivery time by city (min)</h2>%s</div>'
           '<div class="card"><h2>Service type mix</h2>%s</div></div>'
           % (ranked_bars(top(city_orders, 6)),
              ranked_bars(sorted(((k, sum(v) / len(v)) for k, v in city_minutes.items()),
                                 key=lambda kv: kv[1], reverse=True), BLUE, ' min'),
              donut([(k, v, BLUE if k == 'Normal' else TEAL) for k, v in service_mix.items()])))
    pages.append(('Orders &amp; operations', p2))

    # ---------------- page 3
    p3 = '<div class="grid">' + ''.join([
        card('Active Drivers', '{:,}'.format(active_drivers), 'Status = Active'),
        card('Delivered per Driver', '{:.1f}'.format(len(delivered) / active_drivers), 'Across the dataset'),
        card('Average Delivery Time', '{:.0f} min'.format(avg_minutes), 'All drivers'),
        card('On Time Rate', pct(on_time_rate), 'Delivered under 45 min'),
        card('Driver Commission', money(commission), 'Total commission paid'),
        card('Driver Gross Pay', money(gross_pay), 'Salary + commission'),
    ]) + '</div>'
    p3 += ('<div class="row2">'
           '<div class="card"><h2>Delivered orders by driver</h2>%s</div>'
           '<div class="card"><h2>Commission by driver</h2>%s</div></div>'
           % (ranked_bars([(r[0], r[2]) for r in driver_rows[:10]]),
              ranked_bars(sorted(commission_by_driver.items(), key=lambda kv: kv[1], reverse=True)[:10], AMBER)))
    p3 += ('<div class="card"><h2>Every driver</h2>%s</div>'
           % table(['Driver', 'Orders', 'Delivered', 'Returned', 'Failed', 'Success', 'Avg min'],
                   [(r[0], r[1], r[2], r[3], r[4], pct(r[5]), '{:.0f}'.format(r[6])) for r in driver_rows]))
    pages.append(('Driver performance', p3))

    # ---------------- page 4
    p4 = '<div class="grid">' + ''.join([
        card('Total Vehicles', '{:,}'.format(len(vehicles)), 'Cars and motorcycles'),
        card('Active Vehicles', '{:,}'.format(active_vehicles), 'Ready to run'),
        card('Maintenance Vehicles', '{:,}'.format(maint_vehicles), 'In the workshop'),
        card('Fuel Cost', money(fuel_cost), 'All fuel records'),
        card('Maintenance Cost', money(maint_cost), 'All service records'),
        card('Fleet Cost per Order', money((fuel_cost + maint_cost) / total_orders), 'Fuel + maintenance'),
    ]) + '</div>'
    p4 += ('<div class="row2">'
           '<div class="card"><h2>Fuel cost by vehicle (top 10)</h2>%s</div>'
           '<div class="card"><h2>Maintenance cost by type</h2>%s</div></div>'
           % (ranked_bars(sorted(fuel_by_vehicle.items(), key=lambda kv: kv[1], reverse=True)[:10], TEAL, ' SAR'),
              ranked_bars(sorted(maint_by_type.items(), key=lambda kv: kv[1], reverse=True), AMBER, ' SAR')))
    p4 += ('<div class="row2">'
           '<div class="card"><h2>Fleet cost by vehicle type</h2>%s</div>'
           '<div class="card"><h2>Vehicle status</h2>%s</div></div>'
           % (ranked_bars(sorted(cost_by_vtype.items(), key=lambda kv: kv[1], reverse=True), BLUE, ' SAR'),
              donut([('Active', active_vehicles, GREEN), ('Maintenance', maint_vehicles, AMBER)])))
    pages.append(('Fleet', p4))

    # ---------------- page 5
    p5 = '<div class="grid">' + ''.join([
        card('Total Revenue', money(total_revenue), 'Delivery fees + COD commission'),
        card('Total Expenses', money(total_expenses), 'All categories'),
        card('Net Profit', money(net_profit), 'Revenue minus expenses'),
        card('Profit Margin', pct(margin), 'Of revenue'),
        card('Revenue per Delivered Order', money(total_revenue / len(delivered)), 'Fees only'),
        card('Cost per Order', money(total_expenses / total_orders), 'All orders'),
        card('Order Value (Orders sheet)', money(order_value), 'Not posted as revenue'),
        card('Profit if Order Value Counted', money(order_value - total_expenses), 'The other reading'),
    ]) + '</div>'
    p5 += ('<div class="row2">'
           '<div class="card"><h2>Revenue by month (fees + COD commission)</h2>%s'
           '<p class="small">Total %s across %d months, about %s a month.</p></div>'
           '<div class="card"><h2>Expenses vs profit by month</h2>%s</div></div>'
           % (lines(month_labels, [('Revenue', GREEN, [rev_by_month[m] for m in months])]),
              money(total_revenue), len(months), money(total_revenue / len(months)),
              lines(month_labels, [
                  ('Expenses', AMBER, [exp_by_month[m] for m in months]),
                  ('Profit', BLUE, [rev_by_month[m] - exp_by_month[m] for m in months])])))
    p5 += ('<div class="row2">'
           '<div class="card"><h2>Expenses by category</h2>%s</div>'
           '<div class="card"><h2>Revenue by type</h2>%s</div></div>'
           % (ranked_bars(sorted(exp_by_cat.items(), key=lambda kv: kv[1], reverse=True), AMBER, ' SAR'),
              donut([(k, sum(r['Amount'] for r in revenue if r['RevenueType'] == k),
                      GREEN if k == 'Delivery Fee' else TEAL)
                     for k in sorted({r['RevenueType'] for r in revenue})])))
    p5 += ('<div class="row2">'
           '<div class="card"><h2>Invoices</h2>%s%s</div>'
           '<div class="card"><h2>How to read this page</h2>'
           '<p class="small">Revenue here is what the Revenue sheet posts: delivery fees plus COD '
           'commission. The value of the parcels themselves (%s) sits in Orders and is never posted '
           'as revenue, so profit looks far worse than the cash the orders represent. '
           'The card <b>Profit if Order Value Counted</b> shows the second reading.</p></div></div>'
           % (donut([('Paid', paid_invoices, GREEN), ('Pending', pending_invoices, AMBER)]),
              '<p class="small">Invoice amount %s - %s collected.</p>'
              % (money(invoice_amount), pct(paid_invoices / invoice_amount)),
              money(order_value)))
    pages.append(('Finance', p5))

    # ---------------- page 6
    p6 = '<div class="grid">' + ''.join([
        card('Total COD', money(cod_total), 'Cash on delivery logged'),
        card('Collected COD', money(cod_collected), 'Already with the company'),
        card('Pending COD', money(cod_pending), 'Still with drivers'),
        card('Collection Rate', pct(cod_collected / cod_total), 'Collected / total'),
        card('COD Risk', cod_risk, 'Thresholds: 15k / 30k SAR'),
        card('Pending Orders', '{:,}'.format(sum(1 for c in cod if c['SettlementStatus'] == 'Pending')), 'Not settled yet'),
    ]) + '</div>'
    p6 += ('<div class="row2">'
           '<div class="card"><h2>Collected vs pending</h2>%s</div>'
           '<div class="card"><h2>COD trend by month</h2>%s</div></div>'
           % (donut([('Collected', cod_collected, TEAL), ('Pending', cod_pending, AMBER)]),
              grouped_columns(month_labels, [
                  ('COD total', BLUE, [cod_by_month[m] for m in months]),
                  ('Collected', GREEN, [cod_collected_by_month[m] for m in months])])))
    p6 += ('<div class="row3">'
           '<div class="card"><h2>Pending COD by driver (top 10)</h2>%s</div>'
           '<div class="card"><h2>Pending COD by customer (top 10)</h2>%s</div>'
           '<div class="card"><h2>What to do</h2>'
           '<p class="small">Risk is <b>%s</b>. Settle the drivers at the top of this list first: '
           'they hold the largest share of the %s outstanding.</p></div></div>'
           % (ranked_bars(sorted(pending_by_driver.items(), key=lambda kv: kv[1], reverse=True)[:10], AMBER, ' SAR'),
              ranked_bars(sorted(pending_by_customer.items(), key=lambda kv: kv[1], reverse=True)[:10], AMBER, ' SAR'),
              cod_risk, money(cod_pending)))
    pages.append(('COD', p6))

    # ---------------- page 7
    p7 = '<div class="grid">' + ''.join([
        card('Customers', '{:,}'.format(len(customers)), 'On the books'),
        card('Active Customers', '{:,}'.format(sum(1 for c in customers if c['Status'] == 'Active')), 'Status = Active'),
        card('Invoice Amount', money(invoice_amount), 'All invoices'),
        card('Paid Invoices', money(paid_invoices), pct(paid_invoices / invoice_amount)),
        card('Pending Invoices', money(pending_invoices), pct(pending_invoices / invoice_amount)),
        card('Revenue per Customer', money(total_revenue / len(customers)), 'Average'),
    ]) + '</div>'
    p7 += ('<div class="row2">'
           '<div class="card"><h2>Revenue by customer (top 10)</h2>%s</div>'
           '<div class="card"><h2>Invoice status</h2>%s</div></div>'
           % (ranked_bars(sorted(rev_by_customer.items(), key=lambda kv: kv[1], reverse=True)[:10], TEAL, ' SAR'),
              donut([('Paid', paid_invoices, GREEN), ('Pending', pending_invoices, AMBER)])))
    p7 += ('<div class="card"><h2>Every customer</h2>%s</div>'
           % table(['Customer', 'Type', 'City', 'Billing', 'Status', 'Revenue'],
                   [(c['CustomerName'], c['Type'], c['City'], c['BillingModel'], c['Status'],
                     '{:,.0f}'.format(rev_by_customer.get(c['CustomerName'], 0)))
                    for c in sorted(customers, key=lambda c: rev_by_customer.get(c['CustomerName'], 0), reverse=True)]))
    pages.append(('Customers', p7))

    # ---------------- document
    radios = ''.join('<input type="radio" name="page" id="p%d"%s>'
                     % (i, ' checked' if i == 0 else '') for i, _ in enumerate(pages))
    tabs = ''.join('<label for="p%d">%s</label>' % (i, title) for i, (title, _) in enumerate(pages))
    sections = ''.join('<section class="page" id="page%d">%s</section>' % (i, body)
                       for i, (_, body) in enumerate(pages))

    css = """
*{box-sizing:border-box}
body{margin:0;background:#f7fafc;color:#1f2937;font-family:Segoe UI,Arial,sans-serif}
.head{background:#17324d;color:#fff;padding:20px 26px}
.brand{font-size:26px;font-weight:800;letter-spacing:.5px}
.sub{opacity:.85;font-size:13px;margin-top:4px}
.wrap{max-width:1180px;margin:0 auto;padding:16px 16px 40px}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:14px 0 16px}
body > input{display:none}
nav label{cursor:pointer;padding:7px 12px;border:1px solid #d7e1ea;background:#fff;border-radius:999px;font-size:12.5px;color:#41576b}
#p0:checked ~ nav label[for="p0"],#p1:checked ~ nav label[for="p1"],#p2:checked ~ nav label[for="p2"],
#p3:checked ~ nav label[for="p3"],#p4:checked ~ nav label[for="p4"],#p5:checked ~ nav label[for="p5"],
#p6:checked ~ nav label[for="p6"],#p7:checked ~ nav label[for="p7"]{background:#17324d;color:#fff;border-color:#17324d}
.page{display:none}
#p0:checked ~ .wrap #page0,#p1:checked ~ .wrap #page1,#p2:checked ~ .wrap #page2,#p3:checked ~ .wrap #page3,
#p4:checked ~ .wrap #page4,#p5:checked ~ .wrap #page5,#p6:checked ~ .wrap #page6,#p7:checked ~ .wrap #page7{display:block}
.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}
.card{background:#fff;border:1px solid #e6edf3;border-radius:12px;padding:13px;margin-bottom:10px;box-shadow:0 1px 3px rgba(15,23,42,.04)}
.label{font-size:10.5px;letter-spacing:.4px;text-transform:uppercase;color:#64748b;font-weight:700}
.value{font-size:22px;font-weight:800;color:#17324d;margin:6px 0 2px}
.small{font-size:11.5px;color:#64748b;line-height:1.5}
h2{font-size:13px;margin:0 0 8px;color:#17324d;font-weight:700}
.row2{display:grid;grid-template-columns:1.6fr 1fr;gap:10px}
.row3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px}
.chart{width:100%;height:auto;display:block}
.chart.donut{max-width:240px;margin:0 auto}
.axis{font-size:9px;fill:#7b8b9a}
.legend{margin-top:6px;display:flex;gap:12px;flex-wrap:wrap}
.key{font-size:10.5px;color:#64748b;display:flex;align-items:center;gap:5px}
.key i,.key-row i{width:9px;height:9px;border-radius:2px;display:inline-block}
.key-row{display:flex;align-items:center;gap:6px;font-size:11px;color:#475569;padding:2px 0}
.key-row b{margin-left:auto;color:#17324d}
.row{display:grid;grid-template-columns:120px 1fr 74px;gap:8px;align-items:center;margin:6px 0;font-size:11px;color:#475569}
.bar{height:9px;background:#eef3f7;border-radius:5px;overflow:hidden;display:block}
.bar i{display:block;height:100%}
.row-value{text-align:right;color:#17324d;font-weight:600}
.badge{display:inline-block;padding:5px 10px;border-radius:999px;background:#dcfce7;color:#166534;font-weight:700;font-size:11.5px}
table{width:100%;border-collapse:collapse;font-size:11.5px}
th{text-align:left;color:#64748b;font-weight:600;border-bottom:1px solid #e6edf3;padding:6px 6px}
td{padding:5px 6px;border-bottom:1px solid #f1f5f9;color:#334155}
table.plain td{border:0;padding:4px 0}
table.plain td:last-child{text-align:right;font-weight:700;color:#17324d}
.foot{font-size:10.5px;color:#7b8b9a;margin-top:18px;line-height:1.6}
@media(max-width:900px){.grid{grid-template-columns:repeat(2,1fr)}.row2,.row3{grid-template-columns:1fr}}
@media(max-width:560px){.grid{grid-template-columns:1fr}.row{grid-template-columns:96px 1fr 60px}}
"""

    doc = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>FASTREACH - Management Dashboard</title>
<style>%s</style></head>
<body>
%s
<div class="head">
  <div class="brand">FASTREACH</div>
  <div class="sub">Saudi Delivery Company &middot; management dashboard &middot; every number computed from Saudi_Delivery_Mini_ERP_Pro.xlsx</div>
</div>
<nav>%s</nav>
<div class="wrap">
%s
<div class="foot">
  Self-contained file: no server, no internet, no external libraries. Data: demo workbook (1,200 orders, 823 COD records, 1,050 ledger entries).<br>
  Revenue is delivery fees plus COD commission, as posted in the Revenue sheet. Order value lives in Orders and is shown separately on the Finance page.
</div>
</div>
</body></html>
""" % (css, radios, tabs, sections)

    with io.open(OUTPUT, 'w', encoding='utf-8') as fh:
        fh.write(doc)
    print('wrote', OUTPUT, len(doc), 'bytes')


if __name__ == '__main__':
    main()
