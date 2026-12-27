#!/usr/bin/env python3
"""Create a human-readable PDF snapshot of current CRM records."""
import json
from datetime import date, datetime
from pathlib import Path
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'data'
OUT = ROOT / 'CRM_учет_сейчас.pdf'
FONT = Path('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf')
BOLD = Path('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf')
pdfmetrics.registerFont(TTFont('DV', str(FONT)))
pdfmetrics.registerFont(TTFont('DVB', str(BOLD)))

NAVY = colors.HexColor('#17352B')
GREEN = colors.HexColor('#14805D')
PALE = colors.HexColor('#E9F4EE')
GRAY = colors.HexColor('#687A70')
LINE = colors.HexColor('#DDE6E0')


def read(name):
    p = DATA / name
    return json.loads(p.read_text(encoding='utf-8')) if p.exists() else []

def d(s):
    if not s:
        return '—'
    try:
        return datetime.fromisoformat(str(s)[:10]).strftime('%d.%m.%Y')
    except ValueError:
        return str(s)

def money(x):
    return f'{float(x or 0):,.0f} ₽'.replace(',', ' ')

def para(text, style):
    return Paragraph(str(text).replace('&', '&amp;').replace('<', '&lt;'), style)

clients, orders = read('clients.json'), read('orders.json')
incomes, expenses = read('incomes.json'), read('expenses.json')
client_by_id = {c.get('id'): c for c in clients}
revenue = sum(float(x.get('amount') or 0) for x in incomes if x.get('category') == 'service')
expense_total = sum(float(x.get('amount') or 0) for x in expenses)
net = revenue - expense_total

styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name='TitleRu', fontName='DVB', fontSize=19, leading=24, textColor=NAVY, spaceAfter=4))
styles.add(ParagraphStyle(name='SubRu', fontName='DV', fontSize=9, leading=13, textColor=GRAY, spaceAfter=12))
styles.add(ParagraphStyle(name='HeadRu', fontName='DVB', fontSize=12, leading=16, textColor=NAVY, spaceBefore=10, spaceAfter=6))
styles.add(ParagraphStyle(name='BodyRu', fontName='DV', fontSize=8.5, leading=12, textColor=NAVY))
styles.add(ParagraphStyle(name='SmallRu', fontName='DV', fontSize=7.5, leading=10, textColor=GRAY))
styles.add(ParagraphStyle(name='WarnRu', fontName='DVB', fontSize=8, leading=12, textColor=NAVY))

def make_table(rows, widths=None):
    converted = []
    for i, row in enumerate(rows):
        converted.append([para(x, styles['BodyRu']) for x in row])
    t = Table(converted, colWidths=widths, repeatRows=1, hAlign='LEFT')
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), NAVY),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'DVB'),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, PALE]),
        ('GRID', (0,0), (-1,-1), .35, LINE),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
    ]))
    return t

doc = SimpleDocTemplate(str(OUT), pagesize=A4, rightMargin=16*mm, leftMargin=16*mm, topMargin=14*mm, bottomMargin=14*mm, title='CRM — текущий учет')
story = [
    Paragraph('Клиенты и денежный учет', styles['TitleRu']),
    Paragraph(f'Работа на ассенизаторе · Снимок на {date.today().strftime("%d.%m.%Y")} · Налоги пока не учитываются', styles['SubRu']),
]
summary_rows = [
    ['Показатель', 'Сейчас'],
    ['Клиенты', str(len(clients))],
    ['Заказы / выезды', str(len(orders))],
    ['Фактически поступило', money(revenue)],
    ['Оплачено расходов', money(expense_total)],
    ['Движение денег за период', money(net)],
]
story += [make_table(summary_rows, [95*mm, 65*mm]), Spacer(1, 6*mm)]
story += [Paragraph('Важно: движение денег не равно чистой прибыли. Полная заправка на 4 700 ₽ отражена платежом в дату покупки, хотя топливо израсходуется позже. Начальный остаток денег и другие незаписанные расходы не учтены.', styles['WarnRu'])]
story += [Paragraph('Как вести', styles['HeadRu']), Paragraph('1. Клиент и заказ: кто, где, когда и цена услуги. 2. Поступление: записать фактическое получение денег и, если возможно, связать с заказом. 3. Расход: отдельная запись на каждый платеж с категорией, датой и назначением. Сумма заказа сама по себе не является поступлением.', styles['BodyRu'])]

story += [Paragraph('Клиенты', styles['HeadRu'])]
client_rows = [['Имя', 'Телефон', 'Адрес', 'Заказов', 'Сумма заказов']]
for c in clients:
    client_rows.append([c.get('name',''), c.get('phone',''), c.get('address',''), str(c.get('total_orders',0)), money(c.get('total_spent',0))])
if len(client_rows) == 1: client_rows.append(['Нет записей', '', '', '', ''])
story.append(make_table(client_rows, [34*mm, 35*mm, 45*mm, 20*mm, 28*mm]))

story += [Paragraph('Заказы / выезды', styles['HeadRu'])]
order_rows = [['Дата', 'Клиент', 'Цена заказа', 'Объем', 'Статус оплаты']]
for o in orders:
    c = client_by_id.get(o.get('client_id'), {})
    paid = sum(float(x.get('amount') or 0) for x in incomes if str(x.get('order_id')) == str(o.get('id')))
    amount = float(o.get('check') or 0)
    status = 'Оплачен' if paid >= amount else ('Частично' if paid > 0 else 'Ожидает')
    order_rows.append([d(o.get('date')), c.get('name',''), money(amount), (str(o.get('volume_m3'))+' м³') if o.get('volume_m3') else '—', status])
if len(order_rows) == 1: order_rows.append(['Нет записей', '', '', '', ''])
story.append(make_table(order_rows, [26*mm, 38*mm, 31*mm, 25*mm, 42*mm]))

story += [PageBreak(), Paragraph('Денежный журнал', styles['TitleRu']), Paragraph('Налоги исключены по текущему решению владельца.', styles['SubRu'])]
story += [Paragraph('Поступления', styles['HeadRu'])]
income_rows = [['Дата', 'От кого', 'За что', 'Способ', 'Сумма', 'Заказ']]
for x in incomes:
    income_rows.append([d(x.get('date')), x.get('payer',''), 'Оплата услуги' if x.get('category')=='service' else x.get('category','Другое'), x.get('payment_method') or 'Не указан', money(x.get('amount')), str(x.get('order_id') or '—')])
if len(income_rows) == 1: income_rows.append(['Нет записей', '', '', '', '', ''])
story.append(make_table(income_rows, [24*mm, 31*mm, 32*mm, 27*mm, 24*mm, 20*mm]))
story += [Paragraph('Расходы', styles['HeadRu'])]
expense_rows = [['Дата', 'Категория', 'Сумма', 'Кому / где', 'Назначение']]
category_names = {'fuel':'Топливо','disposal':'Утилизация ЖБО','ads':'Реклама','repairs':'Ремонт / запчасти','insurance':'Страхование','maintenance':'ТО / обслуживание','communication':'Связь / интернет','commission':'Комиссия за заказы','other':'Прочее'}
for x in expenses:
    note = x.get('notes','')
    if x.get('liters'):
        note = (note + '; ' if note else '') + f"{x['liters']} л"
    expense_rows.append([d(x.get('date')), category_names.get(x.get('category'), x.get('category','')), money(x.get('amount')), x.get('vendor') or '—', note or '—'])
if len(expense_rows) == 1: expense_rows.append(['Нет записей', '', '', '', ''])
story.append(make_table(expense_rows, [25*mm, 37*mm, 25*mm, 31*mm, 40*mm]))
story += [Spacer(1, 8*mm), Paragraph('Файлы для дальнейшего учета: CRM_ассенизатор_учет.xlsx (редактируемая таблица) и JSON-файлы в папке data проекта. Изменения в Excel не синхронизируются автоматически: пришлите обновленный файл или сообщите операции в чате.', styles['SmallRu'])]

def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont('DV', 7)
    canvas.setFillColor(GRAY)
    canvas.drawString(16*mm, 8*mm, 'Управленческий учет · до налогов')
    canvas.drawRightString(A4[0]-16*mm, 8*mm, f'{doc.page}')
    canvas.restoreState()

doc.build(story, onFirstPage=footer, onLaterPages=footer)
print(OUT)
