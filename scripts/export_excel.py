#!/usr/bin/env python3
"""Export current CRM JSON into an editable workbook with a monthly cash summary."""
import json
from datetime import date
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'data'
OUT = ROOT / 'CRM_ассенизатор_учет.xlsx'

def read(name):
    path = DATA / name
    return json.loads(path.read_text(encoding='utf-8')) if path.exists() else []

clients, orders = read('clients.json'), read('orders.json')
incomes, expenses = read('incomes.json'), read('expenses.json')

wb = Workbook()
summary = wb.active
summary.title = 'Сводка'
client_ws = wb.create_sheet('Клиенты')
order_ws = wb.create_sheet('Заказы')
income_ws = wb.create_sheet('Поступления')
expense_ws = wb.create_sheet('Расходы')

DARK = '17352B'; GREEN = '14805D'; PALE = 'E9F4EE'; LIGHT = 'F4F7F5'; WHITE = 'FFFFFF'; MUTED = '687A70'; GOLD = 'FFF2D5'
thin = Side(style='thin', color='DDE6E0')

# Summary dashboard
summary.merge_cells('A1:D1')
summary['A1'] = 'УЧЕТ БИЗНЕСА · АССЕНИЗАТОР'
summary['A1'].font = Font(name='Arial', size=16, bold=True, color=WHITE)
summary['A1'].fill = PatternFill('solid', fgColor=DARK)
summary['A1'].alignment = Alignment(vertical='center')
summary.row_dimensions[1].height = 32
summary['A3'] = 'Месяц отчета'
summary['A3'].font = Font(bold=True, color=DARK)
summary['B3'] = date.today().replace(day=1)
summary['B3'].number_format = 'mmmm yyyy'
summary['B3'].fill = PatternFill('solid', fgColor=GOLD)
summary['B3'].font = Font(bold=True)
summary['A4'] = 'Измените дату в B3, чтобы переключить месяц.'
summary['A4'].font = Font(italic=True, color=MUTED, size=9)
summary.merge_cells('A4:D4')

metrics = [
    ('Поступило денег', '=SUMIFS(Поступления!$D:$D,Поступления!$A:$A,">="&EOMONTH($B$3,-1)+1,Поступления!$A:$A,"<="&EOMONTH($B$3,0))'),
    ('Оплачено расходов', '=SUMIFS(Расходы!$C:$C,Расходы!$A:$A,">="&EOMONTH($B$3,-1)+1,Расходы!$A:$A,"<="&EOMONTH($B$3,0))'),
    ('Движение денег за период', '=B6-B7'),
    ('Количество выездов', '=COUNTIFS(Заказы!$B:$B,">="&EOMONTH($B$3,-1)+1,Заказы!$B:$B,"<="&EOMONTH($B$3,0))'),
]
for row, (label, formula) in enumerate(metrics, start=6):
    summary.cell(row, 1, label)
    summary.cell(row, 1).font = Font(bold=True, color=DARK)
    summary.cell(row, 2, formula)
    summary.cell(row, 2).font = Font(size=13, bold=True, color=GREEN if row in (6, 8) else DARK)
    summary.cell(row, 2).number_format = '#,##0.00 [$₽-ru-RU]'
    summary.cell(row, 1).fill = PatternFill('solid', fgColor=LIGHT)
    summary.cell(row, 2).fill = PatternFill('solid', fgColor=PALE)
    summary.cell(row, 1).border = Border(bottom=thin)
    summary.cell(row, 2).border = Border(bottom=thin)
summary['B9'].number_format = '0'
summary['A12'] = 'ВАЖНО'
summary['A12'].font = Font(bold=True, color=WHITE)
summary['A12'].fill = PatternFill('solid', fgColor=GREEN)
summary.merge_cells('A12:D12')
summary['A13'] = 'Налоги пока не учитываются. Цена заказа — история работы; в поступления вносите только деньги, реально полученные. Расход записывайте по дате оплаты. Движение денег не равно чистой прибыли: например, полный бак 100 л отражается расходом 4 700 ₽ при покупке, хотя топливо будет расходоваться позже. Начальный баланс, личные переводы и долги не учтены.'
summary['A13'].alignment = Alignment(wrap_text=True, vertical='top')
summary['A13'].font = Font(color=MUTED, size=10)
summary.merge_cells('A13:D15')
summary.row_dimensions[13].height = 36
summary['A17'] = 'Расходы по категориям за выбранный месяц'
summary['A17'].font = Font(bold=True, color=DARK, size=12)
categories = ['Топливо', 'Утилизация ЖБО', 'Реклама', 'Ремонт / запчасти', 'Страхование', 'ТО / обслуживание', 'Связь / интернет', 'Комиссия за заказы', 'Прочее']
for r, category in enumerate(categories, start=18):
    summary.cell(r, 1, category)
    summary.cell(r, 2, f'=SUMIFS(Расходы!$C:$C,Расходы!$B:$B,A{r},Расходы!$A:$A,">="&EOMONTH($B$3,-1)+1,Расходы!$A:$A,"<="&EOMONTH($B$3,0))')
    summary.cell(r, 2).number_format = '#,##0.00 [$₽-ru-RU]'

# Data sheets and styles

def prepare(ws, headers, widths):
    ws.append(headers)
    ws.freeze_panes = 'A2'
    ws.sheet_view.showGridLines = False
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64+i)].width = width
    for cell in ws[1]:
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill('solid', fgColor=DARK)
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[1].height = 30

def add_table(ws, name):
    end = max(ws.max_row, 2)
    tab = Table(displayName=name, ref=f'A1:{chr(64+ws.max_column)}{end}')
    tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium4', showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)

def dval(value):
    if not value:
        return None
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value)[:10])

prepare(client_ws, ['ID', 'Имя', 'Телефон', 'Адрес', 'Район', 'Тип системы', 'Объем, м³', 'Источник', 'Заметки', 'Первый заказ', 'Последний заказ', 'Следующий выезд', 'Заказов', 'Сумма заказов, ₽'], [8, 22, 20, 28, 18, 20, 13, 18, 34, 15, 15, 18, 12, 18])
for c in clients:
    client_ws.append([c.get('id'), c.get('name'), c.get('phone'), c.get('address'), c.get('district'), c.get('septic_type'), c.get('volume_m3'), c.get('source'), c.get('notes'), dval(c.get('first_order_date')), dval(c.get('last_order_date')), dval(c.get('next_service_date')), c.get('total_orders', 0), c.get('total_spent', 0)])
for row in client_ws.iter_rows(min_row=2):
    for idx in (10, 11, 12): row[idx-1].number_format = 'dd.mm.yyyy'
    row[13].number_format = '#,##0.00 [$₽-ru-RU]'
add_table(client_ws, 'Clients')

prepare(order_ws, ['ID', 'Дата работы', 'ID клиента', 'Клиент', 'Цена заказа, ₽', 'Объем, м³', 'Пробег, км', 'Топливо по замеру, л', 'Заметки', 'Оплачено по связанным поступлениям, ₽', 'Статус оплаты'], [8, 16, 12, 22, 18, 13, 13, 20, 36, 28, 20])
client_names = {c.get('id'): c.get('name', '') for c in clients}
for o in orders:
    order_ws.append([o.get('id'), dval(o.get('date')), o.get('client_id'), client_names.get(o.get('client_id'), ''), o.get('check', 0), o.get('volume_m3'), o.get('distance_km'), o.get('fuel_liters'), o.get('notes'), f'=SUMIF(Поступления!$H:$H,A{order_ws.max_row+1},Поступления!$D:$D)', f'=IF(E{order_ws.max_row+1}="","",IF(J{order_ws.max_row+1}>=E{order_ws.max_row+1},"Оплачен",IF(J{order_ws.max_row+1}=0,"Ожидает оплаты","Частично")))'])
for r in range(2, max(order_ws.max_row, 2)+1):
    order_ws.cell(r, 2).number_format = 'dd.mm.yyyy'
    for col in (5, 10): order_ws.cell(r, col).number_format = '#,##0.00 [$₽-ru-RU]'
add_table(order_ws, 'Orders')

prepare(income_ws, ['Дата получения', 'Кто заплатил', 'За что', 'Сумма, ₽', 'Способ получения', 'ID клиента', 'ID заказа', 'Комментарий'], [18, 24, 22, 16, 20, 13, 13, 38])
for x in incomes:
    income_ws.append([dval(x.get('date')), x.get('payer'), 'Оплата услуги' if x.get('category') == 'service' else x.get('category', 'Другое'), x.get('amount', 0), x.get('payment_method'), x.get('client_id'), x.get('order_id'), x.get('notes')])
for row in income_ws.iter_rows(min_row=2):
    row[0].number_format = 'dd.mm.yyyy'
    row[3].number_format = '#,##0.00 [$₽-ru-RU]'
add_table(income_ws, 'Incomes')

prepare(expense_ws, ['Дата оплаты', 'Категория', 'Сумма, ₽', 'Кому / где', 'Способ оплаты', 'Назначение / комментарий', 'Литры (если топливо)'], [18, 24, 16, 25, 20, 42, 20])
for x in expenses:
    expense_ws.append([dval(x.get('date')), {'fuel':'Топливо','disposal':'Утилизация ЖБО','ads':'Реклама','repairs':'Ремонт / запчасти','insurance':'Страхование','maintenance':'ТО / обслуживание','communication':'Связь / интернет','commission':'Комиссия за заказы','other':'Прочее'}.get(x.get('category'), x.get('category')), x.get('amount', 0), x.get('vendor'), x.get('payment_method'), x.get('notes'), x.get('liters')])
for row in expense_ws.iter_rows(min_row=2):
    row[0].number_format = 'dd.mm.yyyy'
    row[2].number_format = '#,##0.00 [$₽-ru-RU]'
add_table(expense_ws, 'Expenses')

# Keep the summary first and make the workbook comfortable on phones and desktops.
summary.sheet_view.showGridLines = False
for col, width in {'A':38, 'B':23, 'C':22, 'D':22}.items(): summary.column_dimensions[col].width = width
summary.freeze_panes = 'A5'
for ws in wb.worksheets:
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.sheet_view.zoomScale = 90
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
wb.calculation.calcMode = 'auto'
wb.save(OUT)
print(OUT)
