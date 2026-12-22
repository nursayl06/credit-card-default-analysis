"""Build the presentation (dashboard/presentation_37375.pptx) with python-pptx.

The script does not calculate anything: every number comes from dashboard/slide_numbers.json
and every chart from reports/figures/presentation/. Both are made by notebooks/06_presentation.ipynb.

Run: python src/build_presentation.py   (after notebook 06)
"""
import json
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
DASH = ROOT / 'dashboard'
FIGS = ROOT / 'reports' / 'figures' / 'presentation'
OUT = DASH / 'presentation_37375.pptx'

FONT = 'Calibri'
DARK = RGBColor(0x2B, 0x2B, 0x2B)
TEXT = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x6B, 0x6B, 0x6B)
LIGHT = RGBColor(0xD9, 0xD9, 0xD9)
CARD = RGBColor(0xF6, 0xF1, 0xEE)
ORANGE = RGBColor(0xEB, 0x68, 0x34)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FOOTER = 'Aitkul Nurassyl · ID 37375 · ANL6301 · Финальный проект'


def ru(x, d=1):
    """Russian number format: non-breaking space between thousands, comma for decimals."""
    return f'{x:,.{d}f}'.replace(',', '\u00a0').replace('.', ',').replace('-', '−')


# ---------- small drawing helpers ----------

def add_text(slide, x, y, w, h, paragraphs, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, space_after=6):
    """paragraphs: list of (text, size, bold, color) or lists of such runs for mixed formatting."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, par in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        runs = par if isinstance(par, list) else [par]
        for text, size, bold, color in runs:
            r = p.add_run()
            r.text = text
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color
    return box


def bullets(slide, x, y, w, h, items, size=17, color=TEXT, space_after=10):
    """Simple list: each item is 'text' or ('bold lead', 'text')."""
    pars = []
    for it in items:
        if isinstance(it, tuple):
            pars.append([('• ' + it[0] + (' ' if it[1] else ''), size, True, color), (it[1], size, False, color)])
        else:
            pars.append(('• ' + it, size, False, color))
    return add_text(slide, x, y, w, h, pars, space_after=space_after)


def card(slide, x, y, w, h, big, label, note=None, big_size=38, fill=CARD, big_color=ORANGE, text_color=TEXT):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.adjustments[0] = 0.08
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    shape.shadow.inherit = False
    pars = [(big, big_size, True, big_color), (label, 16, True, text_color)]
    if note:
        pars.append((note, 14, False, MUTED if fill == CARD else LIGHT))
    add_text(slide, x + 0.25, y + 0.2, w - 0.5, h - 0.4, pars, anchor=MSO_ANCHOR.MIDDLE, space_after=4)
    return shape


def text_card(slide, x, y, w, h, title, lines, fill=CARD):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    shape.shadow.inherit = False
    pars = [(title, 20, True, ORANGE)] + [(line, 17, False, TEXT) for line in lines]
    add_text(slide, x + 0.3, y + 0.25, w - 0.6, h - 0.5, pars, space_after=6)


def picture(slide, name, x, y, max_w, max_h):
    """Insert a chart, keeping its proportions and centring it in the box."""
    path = FIGS / name
    with Image.open(path) as im:
        ratio = im.width / im.height
    w, h = max_w, max_w / ratio
    if h > max_h:
        h, w = max_h, max_h * ratio
    left, top = x + (max_w - w) / 2, y + (max_h - h) / 2
    slide.shapes.add_picture(str(path), Inches(left), Inches(top), Inches(w), Inches(h))


def new_slide(prs, title=None, subtitle=None, dark=False, number=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = DARK if dark else WHITE
    if title:
        add_text(slide, 0.6, 0.4, 12.1, 0.8, [(title, 30, True, WHITE if dark else TEXT)], anchor=MSO_ANCHOR.TOP)
    if subtitle:
        add_text(slide, 0.6, 1.15, 12.1, 0.5, [(subtitle, 17, False, LIGHT if dark else MUTED)])
    if number:
        add_text(slide, 0.6, 7.0, 8, 0.3, [(FOOTER, 11, False, LIGHT if dark else MUTED)])
        add_text(slide, 11.73, 7.0, 1.0, 0.3, [(str(number), 11, False, LIGHT if dark else MUTED)], align=PP_ALIGN.RIGHT)
    return slide


def arrow(slide, x, y, w=0.6, h=0.5):
    a = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    a.fill.solid()
    a.fill.fore_color.rgb = LIGHT
    a.line.fill.background()
    a.shadow.inherit = False


# ---------- the deck ----------

def fp(p):
    """p-value in Russian format."""
    return 'p < 0,001' if p < 0.001 else f'p = {ru(p, 3)}'


def notes(slide, text):
    """Speaker notes: what to say (about 30–50 seconds) and likely questions."""
    slide.notes_slide.notes_text_frame.text = text.strip()


def build_presentation():
    J = json.loads((DASH / 'slide_numbers.json').read_text(encoding='utf-8'))
    q, s, m, seg, risk = J['quality'], J['inference'], J['models'], J['segments'], J['risk']
    pay = J['pay_status']
    a_seg, lo, hi = seg['Все клиенты'], seg['Лимит ≤ 100 тыс.'], seg['Лимит > 100 тыс.']
    late, ok = 'опоздал в сентябре', 'не опоздал в сентябре'
    ratios = [part[late] / part[ok] for part in (a_seg, lo, hi)]
    per10 = round(m['found_rule_n'] / m['budget'] * 10)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    n = 0

    def nxt():
        nonlocal n
        n += 1
        return n

    # 1. Title
    sl = new_slide(prs, dark=True)
    nxt()
    add_text(sl, 0.8, 0.9, 11.5, 0.5, [('Введение в науку о данных (ANL6301) · Финальный проект', 18, False, ORANGE)])
    add_text(sl, 0.8, 1.5, 11.5, 1.9, [('Проверять меньше — терять меньше', 44, True, WHITE),
                                      ('Как найти клиентов, которые не заплатят по кредитной карте', 26, False, LIGHT)],
             space_after=10)
    add_text(sl, 0.8, 3.65, 11.5, 1.0, [[('Вопрос: ', 20, True, ORANGE),
                                        ('какие признаки помогают банку заранее найти клиентов, которые не заплатят '
                                         'в следующем месяце?', 20, False, WHITE)]])
    add_text(sl, 0.8, 4.75, 11.5, 0.5,
             [(f"Default of Credit Card Clients (UCI): {ru(q['rows'], 0)} клиентов банка на Тайване, апрель–сентябрь 2005",
               16, False, LIGHT)])
    add_text(sl, 0.8, 5.6, 11.5, 1.2, [('Aitkul Nurassyl Yerzhanuly · ID 37375 · 4 курс, IT2-2307 · МУИТ', 18, True, WHITE),
                                      (J['report_date'], 16, False, LIGHT)])
    notes(sl, f"""
Что сказать (≈30 сек):
Здравствуйте. Меня зовут Айткул Нурасыл, группа IT2-2307. Тема проекта — «Проверять меньше — терять меньше». Я работал
с открытым набором данных о {ru(q['rows'], 0)} клиентах банка на Тайване и искал ответ на вопрос: какие признаки помогают
банку заранее найти клиентов, которые не заплатят по кредитной карте в следующем месяце.

Возможный вопрос: почему этот набор данных?
Ответ: он открытый, в нём {ru(q['rows'], 0)} клиентов, понятная цель (заплатил или нет) и история платежей за 6 месяцев,
поэтому на нём можно показать все этапы курса: очистку, EDA, тесты и модели.
""")

    # 2. Question and stake
    sl = new_slide(prs, 'Вопрос проекта и для кого он', number=nxt())
    add_text(sl, 0.6, 1.5, 6.6, 1.6, [('Какие признаки помогают банку заранее найти клиентов, которые не заплатят '
                                      'в следующем месяце?', 24, True, TEXT)])
    bullets(sl, 0.6, 3.3, 6.4, 3.4, [
        ('Для кого:', 'кредитный отдел банка — решает, кому позвонить до даты платежа.'),
        ('Проблема:', 'проверить всех клиентов дорого, поэтому важно, кого проверять первым.'),
        ('Критерий успеха:', 'при том же числе проверок найти больше неплательщиков, чем случайный выбор.'),
    ])
    card(sl, 7.7, 1.5, 4.9, 1.6, ru(q['rows'], 0), 'клиентов в данных')
    card(sl, 7.7, 3.3, 4.9, 1.6, f"{ru(s['share'])}%", 'не заплатили в следующем месяце', 'примерно каждый пятый')
    card(sl, 7.7, 5.1, 4.9, 1.6, '6 месяцев', 'истории платежей', 'апрель–сентябрь 2005')
    notes(sl, f"""
Что сказать (≈40 сек):
Заказчик — кредитный отдел банка. Ему нужно решить, кому позвонить до даты платежа. Проверить всех клиентов дорого,
поэтому главный вопрос — кого проверять первым. Критерий успеха: при одинаковом числе проверок найти больше
неплательщиков, чем при случайном выборе. Базовый уровень — {ru(s['share'])}% клиентов не заплатили, это примерно каждый
пятый. С этим числом я сравниваю все группы дальше.

Возможный вопрос: почему не «предсказать всех неплательщиков»?
Ответ: у банка ограниченное число сотрудников, поэтому важнее правильно выбрать, кого проверить первым.
""")

    # 3. Data and quality
    sl = new_slide(prs, 'Данные и их качество', 'Чистку я делал в 02_clean.ipynb и не удалил ни одной строки',
                   number=nxt())
    bullets(sl, 0.6, 1.9, 5.2, 4.8, [
        ('Источник:', 'UCI Machine Learning Repository (Yeh & Lien, 2009), скачан ' + J['download_date'] + '.'),
        ('Одна строка = один клиент.', ''),
        ('Период:', 'апрель–сентябрь 2005; цель — не заплатил ли клиент в октябре 2005 (default = 1).'),
        ('Размер:', f"{ru(q['rows'], 0)} строк × {q['columns']} столбцов, одна таблица — merge не нужен."),
        ('Сырой файл', 'не меняется, результат чистки пишет код в data/processed/.'),
    ], size=17)
    rows = ru(q['rows'], 0)
    cards = [(f'{rows} → {rows}', 'строк до и после чистки'),
             (f"{q['missing']} и {q['repeated_ids']}", 'пропусков и повторов ID'),
             (f"{ru(q['education_unknown'], 0)} → «другое»", 'коды образования 0, 5, 6'),
             (f"{ru(q['marriage_unknown'], 0)} → «другое»", 'семейное положение 0'),
             (ru(q['limit_outliers'], 0), 'выбросов лимита (IQR) — оставил с пометкой'),
             (ru(q['negative_bills'], 0), 'отрицательных счетов — переплата, долг = 0')]
    for i, (big, label) in enumerate(cards):
        cx, cy = 6.2 + (i % 2) * 3.3, 1.9 + (i // 2) * 1.65
        card(sl, cx, cy, 3.1, 1.45, big, label, big_size=24)
    notes(sl, f"""
Что сказать (≈50 сек):
Одна строка — один клиент. Данные за апрель–сентябрь 2005, цель — не заплатил ли клиент в октябре. Пропусков и повторов
ID нет. {q['education_unknown']} неизвестных кодов образования (0, 5, 6) и {q['marriage_unknown']} кода семейного положения 0
я перевёл в «другое». {q['limit_outliers']} выбросов лимита по правилу IQR я не удалял, а пометил: высокий лимит — это реальный
клиент. {q['negative_bills']} отрицательных счетов — это переплата; я их оставил, а в денежном сценарии считал долг равным 0.
В итоге не удалено ни одной строки.

Возможный вопрос: почему не удалили выбросы?
Ответ: это реальные клиенты с большим лимитом, а не ошибки. Я проверил: без них разница в лимите почти та же (48 и 47 тыс.).
Возможный вопрос: а одинаковые строки?
Ответ: 35 строк повторяют другую строку, кроме ID, и у 86% из них все счета и платежи равны 0. У них разные ID, поэтому
я считаю их разными клиентами без активности и оставил.
""")

    # 4. KPI
    sl = new_slide(prs, 'Главные цифры', 'Все интервалы — 95%', number=nxt())
    kpis = [(f"{ru(s['share'])}%", 'не заплатили', f"ДИ {ru(s['share_low'])}–{ru(s['share_high'])}%"),
            (f"{ru(s['limit_mean'])}", 'средний лимит, тыс. NT$', f"медиана {ru(s['limit_median'], 0)}"),
            (f"{ru(s['bill_median'])}", 'медианный счёт за сентябрь, тыс. NT$',
             f"бутстреп ДИ {ru(s['bill_med_low'])}–{ru(s['bill_med_high'])}"),
            (f"{ru(s['late_sep_share'])}%", 'опоздали с оплатой в сентябре', 'главный признак риска')]
    for i, (big, label, note) in enumerate(kpis):
        card(sl, 0.6 + i * 3.1, 2.0, 2.9, 2.9, big, label, note, big_size=40)
    add_text(sl, 0.6, 5.4, 12.1, 1.2, [('Счёт сильно скошен (среднее ' + ru(s['bill_mean']) + ' тыс., медиана '
                                       + ru(s['bill_median']) + ' тыс.), поэтому для счёта я показываю медиану.',
                                       17, False, TEXT)])
    notes(sl, f"""
Что сказать (≈40 сек):
Не заплатили {ru(s['share'])}% клиентов, 95% доверительный интервал {ru(s['share_low'])}–{ru(s['share_high'])}%. Интервал узкий,
потому что клиентов много. Средний лимит — {ru(s['limit_mean'])} тыс. NT$. Счёт скошен вправо: среднее {ru(s['bill_mean'])} тыс.,
а медиана {ru(s['bill_median'])} тыс., поэтому для счёта я беру медиану. Для медианы нет простой формулы интервала, поэтому
я посчитал его бутстрепом. В сентябре опоздали {ru(s['late_sep_share'])}% клиентов.

Возможный вопрос: что значит 95% доверительный интервал?
Ответ: если много раз брать такую выборку и строить интервал тем же способом, примерно 95% интервалов накроют
настоящее значение.
Возможный вопрос: что такое бутстреп?
Ответ: я много раз брал случайную выборку с возвращением из своих данных, считал медиану и смотрел, где лежат 95%
этих медиан.
""")

    # 5. Main finding
    late2, late3, ontime = round(pay['late 2 months']), round(pay['late 3+ months']), round(pay['paid on time'])
    sl = new_slide(prs, 'После просрочки на 2+ месяца не платят 7 из 10 клиентов', number=nxt())
    picture(sl, 'p01_pay_status.png', 0.5, 1.4, 7.9, 5.4)
    bullets(sl, 8.8, 1.7, 4.0, 5.0, [
        ('Опоздал на 2 и 3+ месяца:', f'{late2}% и {late3}% не заплатили.'),
        ('Оплатил вовремя:', f"{ontime}% — примерно 1 из 6."),
        ('Коды −2 и 0', 'в описании не объяснены, поэтому я оставил их как коды.'),
        ('Отсюда гипотеза H1.', ''),
    ], size=17)
    notes(sl, f"""
Что сказать (≈40 сек):
Это главный график. По оси X — статус оплаты в сентябре, по оси Y — доля клиентов, которые не заплатили в октябре.
Пунктир — средний уровень {ru(s['share'], 0)}%. После просрочки на 2 месяца не заплатили {late2}%, на 3 месяца и больше —
{late3}%, то есть примерно 7 из 10. Кто платил вовремя — {ontime}%. Оранжевым отмечены группы риска. Отсюда гипотеза H1:
неплатёж связан с опозданием в прошлом месяце.

Возможный вопрос: что такое коды −2 и 0?
Ответ: в описании данных они не объяснены. Я не стал их угадывать и оставил как отдельные коды; их доля неоплаты
(около 13%) близка к «оплатил вовремя».
""")

    # 6. Risk map
    sl = new_slide(prs, 'Карта риска: просрочки важнее лимита',
                   'Доля неоплаты в октябре 2005, %; просрочки — за апрель–сентябрь 2005', number=nxt())
    picture(sl, 'p02_risk_map.png', 0.5, 1.6, 7.9, 5.2)
    bullets(sl, 8.8, 1.9, 4.0, 4.8, [
        ('Без просрочек:', f"{ru(risk['no_late_min'], 0)}–{ru(risk['no_late_max'], 0)}% при любом лимите."),
        ('4–6 месяцев с просрочкой:', f"{ru(risk['late_4_6_min'], 0)}–{ru(risk['late_4_6_max'], 0)}%."),
        'Вниз по строкам цвет меняется сильнее, чем вправо по столбцам: число просрочек важнее лимита.',
    ], size=17)
    notes(sl, f"""
Что сказать (≈40 сек):
Это сводная таблица (pivot_table) из ноутбука 03. Строки — сколько месяцев из шести клиент опаздывал, столбцы — пять групп
лимита, в каждой по 20% клиентов (qcut). Если идти вниз, доля неоплаты растёт с {ru(risk['no_late_min'], 0)}–{ru(risk['no_late_max'], 0)}%
до {ru(risk['late_4_6_min'], 0)}–{ru(risk['late_4_6_max'], 0)}%. Если идти вправо, меняется намного меньше. Значит, история
платежей важнее лимита.

Возможный вопрос: почему группы лимита такие неровные (10–50, 50–100 …)?
Ответ: я делил по квантилям, чтобы в каждой группе было примерно одинаковое число клиентов.
""")

    # 7. Segments (instead of a filter)
    sl = new_slide(prs, 'Срезы по лимиту: вывод тот же',
                   'Вместо фильтра — три готовых среза; «опоздал» = просрочка в сентябре 2005', number=nxt())
    picture(sl, 'p03_segments.png', 0.6, 1.7, 12.1, 4.2)
    add_text(sl, 0.6, 6.0, 12.1, 0.9, [(
        f"При маленьком лимите риск выше в обеих группах ({ru(lo[ok], 0)}% и {ru(lo[late], 0)}%), при большом — ниже "
        f"({ru(hi[ok], 0)}% и {ru(hi[late], 0)}%). Но в каждом срезе опоздавшие не платят в "
        f"{ru(min(ratios), 0)}–{ru(max(ratios), 0)} раза чаще.", 16, False, TEXT)])
    notes(sl, f"""
Что сказать (≈40 сек):
В статичной презентации нельзя сделать фильтр, поэтому, как советует методичка, я показал серию срезов: все клиенты
({ru(a_seg['клиентов'], 0)}), лимит до 100 тыс. ({ru(lo['клиентов'], 0)}) и больше 100 тыс. ({ru(hi['клиентов'], 0)}). При маленьком
лимите риск выше в обеих группах, но в каждом срезе опоздавшие в сентябре не платят примерно в {ru(min(ratios), 0)}–{ru(max(ratios), 0)}
раза чаще. Значит, вывод H1 не зависит от лимита.

Возможный вопрос: почему граница 100 тыс.?
Ответ: это круглое число рядом с медианой лимита ({ru(s['limit_median'], 0)} тыс.), так обе группы получаются большими.
""")

    # 8. H1 and H2
    sl = new_slide(prs, 'H1 и H2: обе нулевые гипотезы отвергнуты', number=nxt())
    add_text(sl, 0.6, 1.3, 5.9, 0.9, [('H1. Опоздание в сентябре связано с неоплатой', 19, True, TEXT),
                                     (f"χ²-тест: χ² = {ru(s['chi2_h1'], 0)}, p < 0,001", 15, False, MUTED)])
    picture(sl, 'p04_h1.png', 0.6, 2.3, 5.9, 3.5)
    add_text(sl, 0.6, 5.95, 5.9, 0.9, [(f"Риск выше в {ru(s['rr'])} раза, V Крамера = {ru(s['v_late'], 2)} — "
                                       'сильная связь.', 16, False, TEXT)])
    add_text(sl, 6.9, 1.3, 5.9, 0.9, [('H2. Лимит у плательщиков и неплательщиков разный', 19, True, TEXT),
                                     (f"t-тест Уэлча: t = {ru(s['t_h2'])}, p < 0,001; Манн–Уитни тоже", 15, False, MUTED)])
    picture(sl, 'p05_h2.png', 6.9, 2.3, 5.9, 3.5)
    add_text(sl, 6.9, 5.95, 5.9, 0.9, [(f"Разница {ru(s['lim_diff'], 0)} тыс. NT$ (ДИ {ru(s['lim_diff_low'], 0)}–"
                                       f"{ru(s['lim_diff_high'], 0)}), d Коэна = {ru(s['cohen_d'], 2)} — небольшой эффект.",
                                       16, False, TEXT)])
    notes(sl, f"""
Что сказать (≈60 сек):
H1. H0: неоплата не зависит от того, опоздал ли клиент в сентябре. Обе переменные — категории, поэтому хи-квадрат.
χ² = {ru(s['chi2_h1'], 0)}, p < 0,001, H0 отвергаю. Среди опоздавших не заплатили {ru(s['p_late'])}%, среди остальных {ru(s['p_not'])}%,
риск выше в {ru(s['rr'])} раза. Черточки — 95% интервалы, они узкие.
H2. H0: средний лимит одинаковый. Группы разного размера и разброса, поэтому t-тест Уэлча; лимит скошен, поэтому я добавил
Манна–Уитни. t = {ru(s['t_h2'])}, p < 0,001, H0 отвергаю. Разница {ru(s['lim_diff'], 0)} тыс. NT$, но d Коэна {ru(s['cohen_d'], 2)} —
эффект небольшой.

Возможный вопрос: что такое p-value?
Ответ: это вероятность получить такую или ещё бо́льшую разницу, если H0 верна. p < 0,001 — так бывает очень редко,
поэтому H0 отвергаем. Это не вероятность того, что H0 верна.
Возможный вопрос: ошибки I и II рода?
Ответ: I рода — отвергнуть верную H0 (её вероятность — уровень 0,05); II рода — не отвергнуть ложную. Я показал её
на 200 случайных клиентах: там тест по полу не нашёл разницы, хотя на всех данных она есть.
Возможный вопрос: значит, низкий лимит — причина неплатежа?
Ответ: нет, это связь, а не причина. Возможно, банк сам даёт меньший лимит тем, кого считает более рискованным.
""")

    # 9. H3
    sl = new_slide(prs, 'H3: всё «значимо», но сильная только история платежей', number=nxt())
    picture(sl, 'p06_ladder.png', 0.5, 1.4, 7.9, 5.4)
    bullets(sl, 8.8, 1.7, 4.0, 5.0, [
        ("χ²-тест:", f"пол χ² = {ru(s['chi2_sex'])} ({fp(s['p_sex'])}), образование χ² = {ru(s['chi2_education'])} "
                      f"({fp(s['p_education'])}) — H0 отвергаю."),
        f"При {ru(q['rows'], 0)} клиентов даже слабая связь даёт маленькое p.",
        'Поэтому я смотрю и на размер эффекта — V Крамера.',
        f"Пол — {ru(s['v_sex'], 2)}, образование — {ru(s['v_edu'], 2)}, а статус оплаты — {ru(s['v_status'], 2)}.",
    ], size=17)
    notes(sl, f"""
Что сказать (≈45 сек):
H3: связаны ли с неоплатой пол и образование. Хи-квадрат: оба p < 0,001, то есть формально связь есть. Но при 30 000
клиентов даже очень слабая связь становится «значимой». Поэтому я смотрю на размер эффекта — V Крамера: пол {ru(s['v_sex'], 2)},
образование {ru(s['v_edu'], 2)}, а статус оплаты {ru(s['v_status'], 2)}. Пунктир 0,1 — граница слабой связи. Вывод: значимо —
не значит важно; главное — история платежей.

Возможный вопрос: вы делали несколько тестов — поправка?
Ответ: да, поправка Бонферрони для 5 тестов: 0,05 / 5 = 0,01. Все p меньше 0,001, поэтому решения не меняются.
""")

    # 10. Unusual phenomena
    sl = new_slide(prs, 'Четыре необычных явления, которые я проверил', number=nxt())
    phen = [
        ('1. Возраст: U-образная связь',
         [f"Молодые и старшие не платят чаще: {ru(s['age_young'])}% и {ru(s['age_old'])}% против "
          f"{ru(s['age_min'])}% в середине.",
          f"После учёта лимита возраст² не значим (p = {ru(s['age2_p_with_limit'], 2)}) — эффект в основном из-за лимита."]),
        ('2. Образование и лимит',
         [f"Школа против магистратуры: OR {ru(s['or_hs_crude'], 2)} → {ru(s['or_hs_adj'], 2)} с учётом лимита.",
          'Образование связано с лимитом, а лимит — с неоплатой (смешение).']),
        ('3. Пропущенная переменная',
         [f"У неплательщиков лимит ниже на {ru(m['reg_pct'], 0)}%, а с числом просрочек в модели — на "
          f"{ru(m['reg_pct_n_late'], 0)}%.",
          'Повторяется и на обучающей, и на тестовой части.']),
        ('4. Мультиколлинеарность счетов',
         [f"VIF шести счетов {ru(m['vif_bills_min'])}–{ru(m['vif_bills_max'])}, у других — до "
          f"{ru(m['vif_other_max'])}.",
          'Коэффициенты счетов по отдельности читать нельзя; на прогноз это почти не влияет.']),
    ]
    for i, (title, lines) in enumerate(phen):
        text_card(sl, 0.6 + (i % 2) * 6.2, 1.4 + (i // 2) * 2.75, 5.95, 2.55, title, lines)
    notes(sl, f"""
Что сказать (≈90 сек, по 20 сек на явление):
1. Возраст. Молодые (21–25) и старшие (61+) не платят чаще, чем люди в середине. Я проверил это квадратом возраста в
логистической регрессии, а потом добавил лимит: квадрат возраста перестал быть значимым (p = {ru(s['age2_p_with_limit'], 2)}).
Значит, эффект в основном идёт через лимит: у молодых и старших лимит меньше.
2. Образование. Без лимита у школы шансы неплатежа в {ru(s['or_hs_crude'], 2)} раза выше, чем у магистратуры, а с лимитом —
только в {ru(s['or_hs_adj'], 2)}. Это смешение: образование связано с лимитом. Это не парадокс Симпсона, знак не меняется.
3. В регрессии для H2 не было числа просрочек. Когда я его добавил, разница в лимите уменьшилась с {ru(m['reg_pct'], 0)}% до
{ru(m['reg_pct_n_late'], 0)}%, и это повторяется на обучающей и тестовой частях.
4. Счета за 6 месяцев почти одинаковые (VIF до {ru(m['vif_bills_max'])}), поэтому коэффициент одного счёта может даже сменить
знак. На качество прогноза это почти не влияет.

Возможный вопрос: что такое VIF?
Ответ: показывает, насколько признак объясняется другими признаками. Больше 10 — сильная мультиколлинеарность.
""")

    # 11. Model vs rule
    sl = new_slide(prs, 'Модели не лучше простого правила', f"Одинаковый бюджет: {ru(m['budget'], 0)} проверок из "
                   f"{ru(m['test_clients'], 0)} клиентов тестовой части", number=nxt())
    picture(sl, 'p07_same_budget.png', 0.5, 1.7, 7.9, 5.1)
    side = [(f"{ru(m['auc_log'], 2)} / {ru(m['auc_tree'], 2)}", 'ROC-AUC: логистическая / дерево'),
            (ru(m['dummy_accuracy'], 2), 'accuracy у модели «все платят» — поэтому не accuracy'),
            (f"R² = {ru(m['reg_r2'], 2)}", f"регрессия лимита: у неплательщиков на {ru(m['reg_pct'], 0)}% ниже"),
            (f"{ru(m['missed_no_late'], 0)}%", 'пропущенных неплательщиков не опаздывали ни разу')]
    for i, (big, label) in enumerate(side):
        card(sl, 8.8, 1.75 + i * 1.29, 3.95, 1.16, big, label, big_size=24)
    notes(sl, f"""
Что сказать (≈60 сек):
Все способы сравниваются при одинаковом бюджете — {ru(m['budget'], 0)} проверок, столько клиентов отбирает правило.
Случайный выбор находит 10% неплательщиков, правило «2+ месяца просрочки» — {ru(m['rule_found'])}%, логистическая регрессия —
{ru(m['found_log'])}%, дерево — {ru(m['found_tree'])}%. ROC-AUC обеих моделей {ru(m['auc_log'], 2)}. Accuracy не подходит: модель
«все платят» даёт {ru(m['dummy_accuracy'], 2)}, но не находит ни одного неплательщика. Регрессия для лимита объясняет только
{ru(m['reg_r2'] * 100, 0)}% (R² = {ru(m['reg_r2'], 2)}): в данных нет дохода. Главное ограничение моделей:
{ru(m['missed_no_late'], 0)}% пропущенных неплательщиков вообще не опаздывали, по истории платежей их не найти.

Возможный вопрос: как вы избежали утечки?
Ответ: default, ID и loss не входят в признаки. Сначала разбил данные на train и test (стратифицированно), потом подбирал
параметры GridSearchCV с 5 фолдами только на train. Масштабирование и one-hot — внутри Pipeline.
Возможный вопрос: почему дерево нашло столько же, сколько правило?
Ответ: его первое разбиение — PAY_1 > 1,5, то есть то же самое правило.
""")

    # 12. Recommendations
    sl = new_slide(prs, 'Что делать банку: 5 рекомендаций', number=nxt())
    steps = [(ru(m['test_clients'], 0), 'клиентов в тестовой части'),
             (ru(m['budget'], 0), f"с просрочкой 2+ месяца — {ru(m['rule_checked'])}% всех"),
             (ru(m['found_rule_n'], 0), f"из них не заплатили — примерно {per10} из 10")]
    for i, (big, label) in enumerate(steps):
        x = 0.6 + i * 4.25
        card(sl, x, 1.35, 3.6, 1.55, big, label, big_size=34,
             fill=ORANGE if i == 2 else CARD, big_color=WHITE if i == 2 else ORANGE, text_color=WHITE if i == 2 else TEXT)
        if i < 2:
            arrow(sl, x + 3.68, 1.88)
    recs = [
        ('1. Начать с простого правила:', 'звонить клиентам, у которых просрочка уже 2 месяца или больше '
                                          '(пример: не заплатил ни в августе, ни в сентябре).'),
        ('2. Если сотрудников хватает,', f"добавить всех, кто опоздал в прошлом месяце: {ru(m['second_rule_checked_train'], 0)}% "
                                         f"проверок, находит {ru(m['second_rule_found_train'], 0)}% неплательщиков (обучающая часть)."),
        ('3. Не выбирать клиентов', 'по полу, образованию или возрасту: это почти ничего не даёт и может быть несправедливо.'),
        ('4. Пока не строить сложную модель:', 'сейчас она не лучше правила, а правило легче объяснить.'),
        ('5. Посчитать экономию с настоящей стоимостью проверки:', f"в сценарии правило экономит {ru(m['rule_saving'])} млн NT$, "
                                                                     f"проверка всех — {ru(m['everyone_saving'])} млн."),
    ]
    add_text(sl, 0.6, 3.2, 12.1, 3.7, [[(lead + ' ', 16, True, TEXT), (text, 16, False, TEXT)] for lead, text in recs],
             space_after=9)
    notes(sl, f"""
Что сказать (≈60 сек):
Главная рекомендация — простое правило: звонить клиентам, у которых просрочка уже 2 месяца или больше. Например, клиент
не заплатил ни в августе, ни в сентябре — он попадает в список. На тестовой части правило отобрало {ru(m['budget'], 0)} клиентов
из {ru(m['test_clients'], 0)}, примерно каждого десятого, и {ru(m['found_rule_n'], 0)} из них действительно не заплатили — примерно
{per10} из 10. Если сотрудников больше, список можно расширить. По полу, образованию и возрасту отбирать не нужно. Сложная
модель пока не нужна. И экономию нужно пересчитать с настоящей стоимостью проверки: мои {ru(m['rule_saving'])} млн NT$ —
это сценарий с допущениями (стоимость проверки и эффект взяты из учебника), а не наблюдаемый факт.

Возможный вопрос: какую рекомендацию одной фразой?
Ответ: кредитному отделу — каждый месяц звонить клиентам с просрочкой 2+ месяца, это примерно каждый десятый клиент.
""")

    # 13. Limitations and how to check
    sl = new_slide(prs, 'Ограничения и как проверить мои результаты', dark=True, number=nxt())
    add_text(sl, 0.6, 1.4, 6.3, 0.5, [('Чему не стоит доверять слишком сильно', 20, True, ORANGE)])
    bullets(sl, 0.6, 2.0, 6.3, 4.8, [
        'Данные 2005 года, один банк на Тайване — на другой банк переносить осторожно.',
        'Связь — не причина: просрочка — это сигнал риска, а не его причина.',
        f"{ru(m['missed_no_late'], 0)}% пропущенных неплательщиков не имели ни одной просрочки — правило их не видит.",
        'Экономия зависит от допущения о стоимости проверки.',
        'Правило выбрано после того, как я посмотрел на данные, — его нужно проверить на новом периоде.',
    ], size=16, color=WHITE)
    add_text(sl, 7.4, 1.4, 5.4, 0.5, [('Как воспроизвести', 20, True, ORANGE)])
    add_text(sl, 7.4, 2.0, 5.4, 3.0, [
        ('pip install -r requirements.txt', 16, False, WHITE),
        ('python src/run_notebooks.py', 16, False, WHITE),
        ('Ноутбуки 01–06 выполняются по порядку, SEED = 42. Все цифры на слайдах берутся из dashboard/slide_numbers.json '
         '(ноутбук 06), поэтому совпадают с отчётом.', 16, False, LIGHT),
    ], space_after=10)
    add_text(sl, 7.4, 5.4, 5.4, 0.8, [('Спасибо! Вопросы?', 28, True, WHITE)])
    notes(sl, """
Что сказать (≈40 сек):
Ограничения: данные одного банка за 2005 год; я нашёл связи, а не причины; больше половины пропущенных неплательщиков
не опаздывали, и правило их не видит; экономия — расчётный сценарий; правило я выбрал, уже посмотрев на данные, поэтому
его нужно проверить на новом периоде. Чтобы получить те же числа, достаточно установить пакеты и запустить
python src/run_notebooks.py — все шесть ноутбуков выполнятся по порядку. Спасибо, готов ответить на вопросы.

Возможный вопрос: что должен сделать одногруппник, чтобы получить те же числа?
Ответ: распаковать архив, выполнить pip install -r requirements.txt и python src/run_notebooks.py. Сырой файл не меняется,
seed везде 42, пути строятся через pathlib.
""")

    DASH.mkdir(exist_ok=True)
    prs.save(OUT)
    return OUT


if __name__ == '__main__':
    print('saved:', build_presentation())
