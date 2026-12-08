import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]
wb = Workbook()

F = "Arial"
BLUE = Font(name=F, color="0000FF")
BLUEB = Font(name=F, color="0000FF", bold=True)
BLACK = Font(name=F)
BOLD = Font(name=F, bold=True)
GREEN = Font(name=F, color="008000")
TITLE = Font(name=F, bold=True, size=14)
H2 = Font(name=F, bold=True, size=11, color="FFFFFF")
YELLOW = PatternFill("solid", fgColor="FFFF00")
HEAD = PatternFill("solid", fgColor="7A4E7E")
SUB = PatternFill("solid", fgColor="F2E6F3")
TOT = PatternFill("solid", fgColor="E8E8E8")
thin = Side(style="thin", color="BBBBBB")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)

KZT = '#,##0" ₸";(#,##0" ₸");"–"'
NUM = '#,##0;(#,##0);"–"'
NUM1 = '#,##0.0;(#,##0.0);"–"'
PCT = '0.0%;(0.0%);"–"'
CNYF = '0.00" ¥"'


def style_all(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, bold=c.font.bold if c.font else False,
                              color=c.font.color if c.font else None,
                              size=c.font.size if c.font else 11)


def header(ws, r, text, ncols):
    ws.cell(r, 1, text).font = H2
    for c in range(1, ncols + 1):
        ws.cell(r, c).fill = HEAD


# ------------------------------------------------------------------ Вводные
wi = wb.active
wi.title = "Вводные"
wi["A1"] = "ВВОДНЫЕ ДАННЫЕ (меняйте только синие ячейки — всё остальное пересчитается)"
wi["A1"].font = TITLE
wi["A2"] = ("Синий текст = вводные. Жёлтая заливка = ключевые допущения, которые нужно уточнить. "
            "Пример: если закупочная цена наволочки стала 1 600 ₸ — поменяйте ячейку B21.")
wi["A2"].font = Font(name=F, italic=True, color="555555")

IN = {}
r = 4


def section(title):
    global r
    r += 1
    header(wi, r, title, 4)
    r += 1


def inp(key, label, value, fmt, note, key_assump=False, unit=""):
    global r
    wi.cell(r, 1, label).font = BLACK
    c = wi.cell(r, 2, value)
    c.font = BLUE
    c.number_format = fmt
    if key_assump:
        c.fill = YELLOW
    wi.cell(r, 3, unit).font = BLACK
    wi.cell(r, 4, note).font = Font(name=F, color="555555")
    IN[key] = f"Вводные!$B${r}"
    r += 1


def calc(key, label, formula, fmt, note, unit=""):
    global r
    wi.cell(r, 1, label).font = BLACK
    c = wi.cell(r, 2, formula)
    c.font = BLACK
    c.number_format = fmt
    wi.cell(r, 3, unit).font = BLACK
    wi.cell(r, 4, note).font = Font(name=F, color="555555")
    IN[key] = f"Вводные!$B${r}"
    r += 1


wi.cell(4, 1, "Параметр").font = BOLD
wi.cell(4, 2, "Значение").font = BOLD
wi.cell(4, 3, "Ед.").font = BOLD
wi.cell(4, 4, "Источник / комментарий").font = BOLD
r = 4

section("1. Продажи")
inp("pillows", "Продажи подушек всех видов", 70, NUM, "От вас: в среднем 70 шт/мес (все виды вместе)", unit="шт/мес")
inp("mix_o", "Доля: ортопедическая с шёлковой наволочкой", 0.30, PCT, "Допущение — уточните по Kaspi", True)
inp("mix_b", "Доля: «бабочка» (полиэстер-чехол)", 0.40, PCT, "Допущение — уточните по Kaspi", True)
inp("mix_w", "Доля: «волна» (без наволочки)", 0.30, PCT, "Допущение — уточните по Kaspi", True)
calc("mix_chk", "Проверка: сумма долей", f"={IN['mix_o']}+{IN['mix_b']}+{IN['mix_w']}", PCT, "Должно быть 100%")
inp("attach", "Доля покупателей подушки, берущих бокс (базовый сценарий)", 0.20, PCT,
    "От вас: 15–20% реалистично, 50% — оптимистично. Сценарии — на листе «Сценарии»", True)
inp("combo", "Из них берут бокс В ТОМ ЖЕ заказе (комбо)", 0.60, PCT,
    "Допущение. Остальные 40% докупают бокс позже отдельным заказом", True)
inp("refill", "Отдельные покупки сменной наволочки (% от продаж подушек)", 0.10, PCT,
    "Допущение: 1 из 10 покупателей в месяц возвращается за 2-й наволочкой", True)
inp("kaspi_sh", "Доля продаж через Kaspi", 0.80, PCT, "Допущение. Остальное — Instagram", True)
calc("ig_sh", "Доля продаж через Instagram", f"=1-{IN['kaspi_sh']}", PCT, "")
inp("pillow_profit", "Чистая прибыль с 1 подушки (для сравнения)", 2500, KZT, "От вас: +2–3 тыс. ₸ с подушки, берём середину")

section("2. Цены продажи")
inp("p_box", "Бокс отдельно (наволочка + маска + 2 резинки + коробка)", 9990, KZT,
    "Ниже 10 000 ₸ — чтобы не попасть в дорогой тариф Kaspi Доставки (1 299 ₸ + НДС)", True)
inp("p_combo", "Бокс в комбо с подушкой (доплата к подушке)", 7990, KZT,
    "Комбо-скидка 2 000 ₸ = «выгода» для клиента; доставка уже оплачена подушкой", True)
inp("p_case", "Сменная шёлковая наволочка отдельно (бабочка / волна / орто)", 4990, KZT,
    "Ниже 5 000 ₸ — тариф доставки 199 ₸ вместо 799 ₸", True)
inp("p_case_now", "Текущая цена наволочки (для сравнения)", 3000, KZT, "От вас: продаёте сейчас ~3 000 ₸")

section("3. Себестоимость (в привозе, ₸ за 1 шт)")
inp("cny", "Курс юаня", 71, '0.0" ₸"', "Допущение на дек-2026, обновляйте перед заказом", True)
inp("c_case_o", "Наволочка шёлковая для орто-подушки", 1750, KZT, "От вас: 1 500–2 000 ₸ в привозе (поставщик подушек)", True)
inp("c_case_b", "Наволочка шёлковая «бабочка»", 1750, KZT, "От вас / допущение — тот же поставщик", True)
inp("c_case_w", "Наволочка шёлковая «волна»", 1900, KZT, "Допущение: сложная форма, +150 ₸ к пошиву", True)
inp("mask_cny", "Маска для сна (сатин), Китай", 4.5, CNYF,
    "Оценка по оптовым ценам 1688 / Alibaba: 3–6 ¥ за сатиновую маску с резинкой", True)
inp("scr_cny", "Резинка-scrunchie (сатин), Китай", 1.5, CNYF, "Оценка 1688: 1–2 ¥ за шт", True)
inp("scr_qty", "Резинок в боксе", 2, NUM, "2 шт (разной ширины) — копейки в себестоимости, + к ценности", unit="шт")
inp("box_cny", "Подарочная коробка с логотипом (жёсткая, магнит, с перегородками)", 11, CNYF,
    "Оценка 1688: 5–12 ¥ коробка + 2–3 ¥ картонный вкладыш-перегородки (как на референсе Pinterest)", True)
inp("filler", "Наполнение: тишью-бумага, открытка, наклейка, лента", 150, KZT, "Допущение")
inp("logist", "Карго Китай → Алматы на 1 комплект (маска+резинки+коробка)", 300, KZT,
    "Допущение: ~0,3–0,4 кг объёмного веса × 3–5 $/кг", True)
inp("zip", "Упаковка отдельной наволочки: картонная коробочка с окошком", 150, KZT, "Допущение: ~2 ¥ (формат как у Kitsch на референсе)")

section("4. Kaspi и налоги")
inp("comm", "Комиссия Kaspi Магазина (с НДС)", 0.125, PCT,
    "10,9% без НДС / 12,5% с НДС — «дом и сад», «красота» (тарифы 2026, konabayev.com со ссылкой на Kaspi Гид). Проверьте в кабинете")
inp("vat", "НДС, начисляемый на тариф доставки", 0.16, PCT, "Ставка НДС РК с 01.01.2026")
inp("t1", "Доставка: граница 1", 1000, KZT, "Тарифы Kaspi Доставки с 01.01.2026 (без НДС), по Казахстану")
inp("d1", "  тариф до границы 1", 49, KZT, "")
inp("t2", "Доставка: граница 2", 3000, KZT, "")
inp("d2", "  тариф до границы 2", 149, KZT, "")
inp("t3", "Доставка: граница 3", 5000, KZT, "")
inp("d3", "  тариф до границы 3", 199, KZT, "")
inp("t4", "Доставка: граница 4", 10000, KZT, "")
inp("d4", "  тариф до границы 4", 799, KZT, "5 000–10 000 ₸ (по городу 699 ₸)")
inp("d5", "  тариф от 10 000 ₸ (до 5 кг)", 1299, KZT, "по городу 1 099 ₸")
inp("acq", "Эквайринг / Kaspi Pay в Instagram-продажах", 0.0095, PCT, "Допущение: 0,95% (Kaspi QR)")
inp("tax", "Налог ИП (упрощённая декларация)", 0.04, PCT, "Базовая ставка 4% от дохода по НК РК 2026; акимат может менять ±50%")
inp("reserve", "Резерв на брак / возвраты", 0.03, PCT, "Допущение")

section("5. Административные и косвенные расходы ЛИНЕЙКИ боксов (в месяц)")
inp("a_kaspi", "Реклама карточек боксов на Kaspi", 10000, KZT, "Допущение: ставка за клик от 3 ₸")
inp("a_ig", "Таргет / сторис в Instagram под боксы", 10000, KZT, "Допущение — доп. бюджет сверх текущего; основной трафик — уже существующие покупатели подушек", True)
inp("a_content", "Контент (съёмка рилс, фото)", 5000, KZT, "Допущение: снимаете сами на телефон, бюджет на реквизит")
inp("a_give_q", "Боксов на конкурсы / блогерам", 2, NUM, "Допущение", unit="шт/мес")
inp("a_give_ship", "Отправка 1 подарочного бокса", 1500, KZT, "Допущение")
inp("a_other", "Прочее (упаковка для отправок, связь, мелочи)", 5000, KZT, "Допущение")

section("6. Старт и первая закупка")
inp("s_samples", "Образцы из Китая (2–3 поставщика) + доставка образцов", 30000, KZT, "Допущение")
inp("s_design", "Дизайн коробки, логотипа, открытки", 30000, KZT, "Допущение")
inp("s_photo", "Предметная съёмка для карточек Kaspi и Instagram", 40000, KZT, "Допущение")
inp("s_cert", "Декларация соответствия ЕАЭС (текстиль) для Kaspi", 60000, KZT,
    "Допущение. Уточните у поставщика — у него может быть своя")
inp("cover", "Первая закупка покрывает, мес", 3, NUM, "", unit="мес")
inp("safety", "Запас сверх прогноза", 0.15, PCT, "")
inp("moq_box", "Минимальный заказ коробок (MOQ)", 100, NUM, "Тестовая партия: 100 шт (логотип тиснением/наклейкой). Печать под заказ — обычно от 200–500 шт", True, unit="шт")
inp("moq_mask", "MOQ масок", 100, NUM, "Типично 50–100 шт на цвет", unit="шт")
inp("moq_scr", "MOQ резинок", 200, NUM, "", unit="шт")
inp("moq_case", "MOQ наволочек на 1 вид (у вашего поставщика)", 30, NUM, "Уточните", unit="шт")
inp("reorder", "Дозаказ: на сколько месяцев вперёд", 2, NUM, "Для ДДС: когда склад < следующего месяца", unit="мес")

wi["A2"] = wi["A2"].value.replace("B21", IN["c_case_o"].split("$")[-2] + IN["c_case_o"].split("$")[-1])
wi.column_dimensions["A"].width = 62
wi.column_dimensions["B"].width = 14
wi.column_dimensions["C"].width = 9
wi.column_dimensions["D"].width = 95


def deliv(price):
    return (f"IF({price}<{IN['t1']},{IN['d1']},IF({price}<{IN['t2']},{IN['d2']},"
            f"IF({price}<{IN['t3']},{IN['d3']},IF({price}<{IN['t4']},{IN['d4']},{IN['d5']}))))*(1+{IN['vat']})")


# ------------------------------------------------------------------ Юнит
wu = wb.create_sheet("Юнит-экономика")
wu["A1"] = "ЮНИТ-ЭКОНОМИКА: сколько зарабатываем с 1 штуки (₸)"
wu["A1"].font = TITLE
wu["A2"] = "Kaspi-расходы взвешены по доле каналов (Kaspi / Instagram). «Комбо» = бокс в одном заказе с подушкой: доставка не доплачивается."
wu["A2"].font = Font(name=F, italic=True, color="555555")
cols = {"C": "Бокс в КОМБО\nс подушкой", "D": "Бокс\nОТДЕЛЬНО", "E": "Наволочка\n«бабочка»",
        "F": "Наволочка\n«волна»", "G": "Наволочка\nорто-шёлк", "H": "Наволочка\nсредняя по миксу",
        "I": "Наволочка по\nТЕКУЩЕЙ цене 3 000"}
wu.cell(4, 1, "Статья").font = BOLD
for col, t in cols.items():
    c = wu[f"{col}4"]
    c.value = t
    c.font = H2
    c.fill = HEAD
    c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
wu["A4"].fill = HEAD
wu["A4"].font = H2
wu.row_dimensions[4].height = 34

case_w = f"({IN['mix_o']}*{IN['c_case_o']}+{IN['mix_b']}*{IN['c_case_b']}+{IN['mix_w']}*{IN['c_case_w']})"
rows = [
    (5, "Цена продажи", "price"),
    (6, "Себестоимость: шёлковая наволочка", "case"),
    (7, "Себестоимость: маска (сатин)", "mask"),
    (8, "Себестоимость: резинки (сатин)", "scr"),
    (9, "Себестоимость: коробка", "box"),
    (10, "Себестоимость: наполнение", "fill"),
    (11, "Себестоимость: карго из Китая", "log"),
    (12, "Себестоимость: пакет для наволочки", "zip"),
    (13, "ИТОГО себестоимость", "cogs"),
    (14, "Валовая маржа, ₸", "gm"),
    (15, "Валовая маржа, % от цены", "gmp"),
    (16, "Наценка на себестоимость, %", "mu"),
    (17, "Комиссия Kaspi", "comm"),
    (18, "Доставка Kaspi", "del"),
    (19, "Эквайринг Instagram", "acq"),
    (20, "Налог 4%", "tax"),
    (21, "Резерв брак/возвраты", "res"),
    (22, "ИТОГО прямые расходы на продажу", "dir"),
    (23, "ЧИСТАЯ ПРИБЫЛЬ С 1 ШТ", "np"),
    (24, "Чистая прибыль, % от цены", "npp"),
    (26, "Чистая прибыль с 1 подушки (для сравнения)", "pp"),
    (27, "Во сколько раз больше/меньше подушки", "ratio"),
    (28, "Правило «Бургер Кинга»: доп ≥ подушки?", "rule"),
]
spec = {
    "C": dict(price=IN["p_combo"], case=case_w, kit=True, zip=False, dlv=False),
    "D": dict(price=IN["p_box"], case=case_w, kit=True, zip=False, dlv=True),
    "E": dict(price=IN["p_case"], case=IN["c_case_b"], kit=False, zip=True, dlv=True),
    "F": dict(price=IN["p_case"], case=IN["c_case_w"], kit=False, zip=True, dlv=True),
    "G": dict(price=IN["p_case"], case=IN["c_case_o"], kit=False, zip=True, dlv=True),
    "I": dict(price=IN["p_case_now"], case=case_w, kit=False, zip=True, dlv=True),
}
for rr, label, key in rows:
    wu.cell(rr, 1, label).font = BOLD if key in ("cogs", "dir", "np", "rule") else BLACK
    for col in "CDEFGHI":
        if col == "H":
            f = f"={IN['mix_b']}*E{rr}+{IN['mix_w']}*F{rr}+{IN['mix_o']}*G{rr}"
        else:
            s = spec[col]
            p = f"{col}$5"
            f = {
                "price": "=" + s["price"],
                "case": "=" + s["case"],
                "mask": f"={IN['mask_cny']}*{IN['cny']}" if s["kit"] else "=0",
                "scr": f"={IN['scr_cny']}*{IN['cny']}*{IN['scr_qty']}" if s["kit"] else "=0",
                "box": f"={IN['box_cny']}*{IN['cny']}" if s["kit"] else "=0",
                "fill": f"={IN['filler']}" if s["kit"] else "=0",
                "log": f"={IN['logist']}" if s["kit"] else "=0",
                "zip": f"={IN['zip']}" if s["zip"] else "=0",
                "cogs": None, "gm": None, "gmp": None, "mu": None,
                "comm": f"={p}*{IN['comm']}*{IN['kaspi_sh']}",
                "del": (f"={deliv(p)}*{IN['kaspi_sh']}" if s["dlv"] else "=0"),
                "acq": f"={p}*{IN['acq']}*{IN['ig_sh']}",
                "tax": f"={p}*{IN['tax']}",
                "res": f"={p}*{IN['reserve']}",
            }.get(key)
        common = {
            "cogs": f"=SUM({col}6:{col}12)",
            "gm": f"={col}5-{col}13",
            "gmp": f"=IF({col}5=0,0,{col}14/{col}5)",
            "mu": f"=IF({col}13=0,0,{col}14/{col}13)",
            "dir": f"=SUM({col}17:{col}21)",
            "np": f"={col}14-{col}22",
            "npp": f"=IF({col}5=0,0,{col}23/{col}5)",
            "pp": f"={IN['pillow_profit']}",
            "ratio": f"=IF({col}26=0,0,{col}23/{col}26)",
            "rule": f'=IF({col}23>={col}26,"ДА ✔","НЕТ ✘")',
        }
        if key in common:
            f = common[key]
        c = wu[f"{col}{rr}"]
        c.value = f
        c.font = GREEN if (f and "Вводные!" in f and key in ("price", "pp")) else BLACK
        c.number_format = PCT if key in ("gmp", "mu", "npp") else ('0.00"x"' if key == "ratio" else KZT)
        c.border = BOX
        if key in ("cogs", "dir"):
            c.fill = TOT
        if key == "np":
            c.fill = YELLOW
            c.font = BOLD
        if key == "rule":
            c.alignment = Alignment(horizontal="center")
            c.font = BOLD
wu.column_dimensions["A"].width = 46
for col in "CDEFGHI":
    wu.column_dimensions[col].width = 17
wu.column_dimensions["B"].width = 2
wu["A30"] = ("Вывод: при цене 3 000 ₸ наволочка почти ничего не приносит — комиссия, доставка и налог съедают маржу. "
             "При 4 990 ₸ (порог доставки до 5 000 ₸) она становится прибыльной.")
wu["A30"].font = Font(name=F, italic=True)

# ------------------------------------------------------------------ ОПиУ (12 месяцев)
wp = wb.create_sheet("ОПиУ 12 мес")
months = ["Янв 27", "Фев 27", "Мар 27", "Апр 27", "Май 27", "Июн 27",
          "Июл 27", "Авг 27", "Сен 27", "Окт 27", "Ноя 27", "Дек 27"]
season = [0.9, 1.1, 1.3, 0.9, 0.9, 0.8, 0.8, 0.9, 1.0, 1.0, 1.2, 1.4]
ramp = [0.5, 0.75] + [1.0] * 10
wp["A1"] = "ОПиУ (отчёт о прибылях и убытках) линейки боксов и наволочек — базовый сценарий, ₸"
wp["A1"].font = TITLE
wp["A2"] = ("Сезонность: пики — 8 Марта и Новый год (подарочный спрос), спад летом. "
            "Разгон: в первые 2 месяца бокс только запускается. Синие строки можно менять.")
wp["A2"].font = Font(name=F, italic=True, color="555555")
wp.cell(3, 1, "Статья").font = H2
wp.cell(3, 1).fill = HEAD
MC = [get_column_letter(3 + i) for i in range(12)]  # C..N
for i, m in enumerate(months):
    c = wp.cell(3, 3 + i, m)
    c.font = H2
    c.fill = HEAD
    c.alignment = Alignment(horizontal="center")
c = wp.cell(3, 15, "ИТОГО год")
c.font = H2
c.fill = HEAD

U = "'Юнит-экономика'!"
P = {}


def prow(rr, label, fn, fmt=KZT, total="sum", bold=False, fill=None, inputs=None):
    P[label] = rr
    wp.cell(rr, 1, label).font = BOLD if bold else BLACK
    for i, col in enumerate(MC):
        c = wp[f"{col}{rr}"]
        if inputs is not None:
            c.value = inputs[i]
            c.font = BLUE
        else:
            c.value = "=" + fn(col)
            c.font = BOLD if bold else BLACK
        c.number_format = fmt
        c.border = BOX
        if fill:
            c.fill = fill
    t = wp[f"O{rr}"]
    if total == "sum":
        t.value = f"=SUM(C{rr}:N{rr})"
    elif total:
        t.value = "=" + total
    t.number_format = fmt
    t.font = BOLD
    t.border = BOX
    if fill:
        t.fill = fill


prow(4, "Сезонность (коэф.)", None, '0.00', total=None, inputs=season)
prow(5, "Разгон запуска (коэф.)", None, PCT, total=None, inputs=ramp)
prow(6, "Продажи подушек, шт", lambda c: f"{IN['pillows']}*{c}4", NUM1)
prow(7, "Боксов продано, шт", lambda c: f"{c}6*{IN['attach']}*{c}5", NUM1)
prow(8, "  в т.ч. в комбо с подушкой", lambda c: f"{c}7*{IN['combo']}", NUM1)
prow(9, "  в т.ч. отдельным заказом", lambda c: f"{c}7-{c}8", NUM1)
prow(10, "Сменных наволочек продано, шт", lambda c: f"{c}6*{IN['refill']}*{c}5", NUM1)
wp.cell(11, 1, "ВЫРУЧКА").font = BOLD
prow(12, "Выручка: боксы в комбо", lambda c: f"{c}8*{U}$C$5")
prow(13, "Выручка: боксы отдельно", lambda c: f"{c}9*{U}$D$5")
prow(14, "Выручка: сменные наволочки", lambda c: f"{c}10*{U}$H$5")
prow(15, "ВЫРУЧКА ИТОГО", lambda c: f"SUM({c}12:{c}14)", bold=True, fill=TOT)
prow(16, "Себестоимость проданных товаров", lambda c: f"{c}8*{U}$C$13+{c}9*{U}$D$13+{c}10*{U}$H$13")
prow(17, "ВАЛОВАЯ ПРИБЫЛЬ (маржа)", lambda c: f"{c}15-{c}16", bold=True, fill=TOT)
prow(18, "Валовая маржа, %", lambda c: f"IF({c}15=0,0,{c}17/{c}15)", PCT, total="IF(O15=0,0,O17/O15)")
wp.cell(19, 1, "ОПЕРАЦИОННЫЕ (прямые) расходы на продажу").font = BOLD
prow(20, "Комиссия Kaspi", lambda c: f"{c}8*{U}$C$17+{c}9*{U}$D$17+{c}10*{U}$H$17")
prow(21, "Доставка Kaspi", lambda c: f"{c}8*{U}$C$18+{c}9*{U}$D$18+{c}10*{U}$H$18")
prow(22, "Эквайринг Instagram", lambda c: f"{c}8*{U}$C$19+{c}9*{U}$D$19+{c}10*{U}$H$19")
prow(23, "Резерв брак/возвраты", lambda c: f"{c}8*{U}$C$21+{c}9*{U}$D$21+{c}10*{U}$H$21")
prow(24, "Итого операционные расходы", lambda c: f"SUM({c}20:{c}23)", bold=True, fill=TOT)
prow(25, "МАРЖИНАЛЬНЫЙ ДОХОД", lambda c: f"{c}17-{c}24", bold=True)
wp.cell(26, 1, "АДМИНИСТРАТИВНЫЕ (косвенные) расходы").font = BOLD
prow(27, "Реклама на Kaspi", lambda c: f"{IN['a_kaspi']}")
prow(28, "Таргет / сторис Instagram", lambda c: f"{IN['a_ig']}")
prow(29, "Контент", lambda c: f"{IN['a_content']}")
prow(30, "Конкурсы и блогеры (боксы + отправка)", lambda c: f"{IN['a_give_q']}*({U}$D$13+{IN['a_give_ship']})")
prow(31, "Прочее", lambda c: f"{IN['a_other']}")
prow(32, "Итого административные расходы", lambda c: f"SUM({c}27:{c}31)", bold=True, fill=TOT)
prow(33, "ПРИБЫЛЬ ДО НАЛОГА", lambda c: f"{c}25-{c}32", bold=True)
prow(34, "Налог 4% от выручки", lambda c: f"{c}15*{IN['tax']}")
prow(35, "ЧИСТАЯ ПРИБЫЛЬ линейки боксов", lambda c: f"{c}33-{c}34", bold=True, fill=YELLOW)
prow(36, "Рентабельность по чистой прибыли, %", lambda c: f"IF({c}15=0,0,{c}35/{c}15)", PCT,
     total="IF(O15=0,0,O35/O15)")
wp.cell(37, 1, "ДЛЯ СРАВНЕНИЯ").font = BOLD
prow(38, "Прибыль с подушек (70 шт × 2 500 ₸ × сезон)", lambda c: f"{c}6*{IN['pillow_profit']}")
prow(39, "Общая прибыль: подушки + боксы", lambda c: f"{c}38+{c}35", bold=True)
prow(40, "Прирост прибыли бизнеса за счёт боксов, %", lambda c: f"IF({c}38=0,0,{c}35/{c}38)", PCT,
     total="IF(O38=0,0,O35/O38)")
wp.column_dimensions["A"].width = 46
for col in MC + ["O"]:
    wp.column_dimensions[col].width = 12
wp.column_dimensions["B"].width = 2
wp.freeze_panes = "C4"

# ------------------------------------------------------------------ Сценарии
ws = wb.create_sheet("Сценарии")
ws["A1"] = "СЦЕНАРИИ: средний «спокойный» месяц после запуска (без сезонности), ₸"
ws["A1"].font = TITLE
ws["A2"] = "Меняется только доля покупателей подушки, которые берут бокс. Всё остальное — с листа «Вводные»."
ws["A2"].font = Font(name=F, italic=True, color="555555")
heads = {"C": "Осторожный\n15%", "D": "Базовый\n20%", "E": "Оптимистичный\n50%"}
ws.cell(4, 1, "Показатель").font = H2
ws.cell(4, 1).fill = HEAD
for col, t in heads.items():
    c = ws[f"{col}4"]
    c.value = t
    c.font = H2
    c.fill = HEAD
    c.alignment = Alignment(wrap_text=True, horizontal="center")
ws.row_dimensions[4].height = 32
srows = [
    (5, "Доля покупателей, берущих бокс", None, PCT),
    (6, "Продажи подушек, шт", "={p}".format(p=IN['pillows']), NUM1),
    (7, "Боксов, шт", "={c}6*{c}5", NUM1),
    (8, "  в комбо", "={c}7*" + IN['combo'], NUM1),
    (9, "  отдельно", "={c}7-{c}8", NUM1),
    (10, "Сменных наволочек, шт", "={c}6*" + IN['refill'], NUM1),
    (11, "Выручка", "={c}8*" + U + "$C$5+{c}9*" + U + "$D$5+{c}10*" + U + "$H$5", KZT),
    (12, "Себестоимость", "={c}8*" + U + "$C$13+{c}9*" + U + "$D$13+{c}10*" + U + "$H$13", KZT),
    (13, "Валовая прибыль", "={c}11-{c}12", KZT),
    (14, "Валовая маржа, %", "=IF({c}11=0,0,{c}13/{c}11)", PCT),
    (15, "Операционные расходы (Kaspi, эквайринг, резерв)",
     "={c}8*(" + U + "$C$17+" + U + "$C$18+" + U + "$C$19+" + U + "$C$21)+{c}9*(" + U + "$D$17+" + U + "$D$18+" + U +
     "$D$19+" + U + "$D$21)+{c}10*(" + U + "$H$17+" + U + "$H$18+" + U + "$H$19+" + U + "$H$21)", KZT),
    (16, "Маржинальный доход", "={c}13-{c}15", KZT),
    (17, "Административные расходы", "='ОПиУ 12 мес'!$C$32", KZT),
    (18, "Налог 4%", "={c}11*" + IN['tax'], KZT),
    (19, "ЧИСТАЯ ПРИБЫЛЬ в месяц", "={c}16-{c}17-{c}18", KZT),
    (20, "Рентабельность по чистой прибыли", "=IF({c}11=0,0,{c}19/{c}11)", PCT),
    (21, "Чистая прибыль за год (×12)", "={c}19*12", KZT),
    (22, "Прибыль с подушек в месяц", "={c}6*" + IN['pillow_profit'], KZT),
    (23, "Боксы добавляют к прибыли бизнеса", "=IF({c}22=0,0,{c}19/{c}22)", PCT),
]
vals = {"C": 0.15, "D": 0.20, "E": 0.50}
for rr, label, f, fmt in srows:
    ws.cell(rr, 1, label).font = BOLD if rr in (11, 19) else BLACK
    for col in "CDE":
        c = ws[f"{col}{rr}"]
        if f is None:
            c.value = vals[col]
            c.font = BLUEB
            c.fill = YELLOW
        else:
            c.value = f.replace("{c}", col)
            c.font = BOLD if rr in (19,) else BLACK
        c.number_format = fmt
        c.border = BOX
        if rr == 19:
            c.fill = YELLOW
ws["A25"] = "Точка безубыточности линейки: минимальная доля покупателей, берущих бокс"
ws["A25"].font = BOLD
# per-box after-tax profit weighted by combo share; refills cover part of fixed costs
ws["C25"] = (f"=MAX(0,(D17-D10*{U}$H$23)/(D6*({IN['combo']}*{U}$C$23+(1-{IN['combo']})*{U}$D$23)))")
ws["C25"].number_format = PCT
ws["C25"].font = BOLD
ws["C25"].fill = YELLOW
ws["A26"] = "То есть боксов в месяц не меньше"
ws["C26"] = "=C25*D6"
ws["C26"].number_format = NUM1
ws.column_dimensions["A"].width = 55
for col in "CDE":
    ws.column_dimensions[col].width = 18
ws.column_dimensions["B"].width = 2

# ------------------------------------------------------------------ Закупка
wz = wb.create_sheet("Первая закупка")
wz["A1"] = "ПЕРВАЯ ЗАКУПКА: сколько заказать (Китай + ваш поставщик наволочек)"
wz["A1"].font = TITLE
wz["A2"] = "Потребность = прогноз первых N месяцев из ОПиУ + запас; количество не ниже минимального заказа (MOQ)."
wz["A2"].font = Font(name=F, italic=True, color="555555")
hz = ["Позиция", "Откуда", "Потребность, шт", "MOQ, шт", "Заказать, шт", "Цена за шт", "Сумма"]
for i, t in enumerate(hz):
    c = wz.cell(4, 1 + i, t)
    c.font = H2
    c.fill = HEAD
OP = "'ОПиУ 12 мес'!"
boxes_need = f"(SUM({OP}C7:INDEX({OP}C7:N7,{IN['cover']}))+{IN['a_give_q']}*{IN['cover']})*(1+{IN['safety']})"
refill_need = f"SUM({OP}C10:INDEX({OP}C10:N10,{IN['cover']}))*(1+{IN['safety']})"
zrows = [
    ("Коробки с логотипом", "Китай", boxes_need, IN['moq_box'], f"{IN['box_cny']}*{IN['cny']}"),
    ("Маски для сна (сатин)", "Китай", boxes_need, IN['moq_mask'], f"{IN['mask_cny']}*{IN['cny']}"),
    ("Резинки (сатин)", "Китай", f"{boxes_need}*{IN['scr_qty']}", IN['moq_scr'], f"{IN['scr_cny']}*{IN['cny']}"),
    ("Карго Китай → Алматы (на комплект)", "Карго", "E5", "0", IN['logist']),
    ("Наполнение (тишью, открытка, лента)", "Казахстан", boxes_need, "0", IN['filler']),
    ("Наволочки для орто-подушки", "Ваш поставщик", f"({boxes_need}+{refill_need})*{IN['mix_o']}", IN['moq_case'], IN['c_case_o']),
    ("Наволочки «бабочка»", "Ваш поставщик", f"({boxes_need}+{refill_need})*{IN['mix_b']}", IN['moq_case'], IN['c_case_b']),
    ("Наволочки «волна»", "Ваш поставщик", f"({boxes_need}+{refill_need})*{IN['mix_w']}", IN['moq_case'], IN['c_case_w']),
    ("Коробочки с окошком для отдельных наволочек", "Казахстан", refill_need, "50", IN['zip']),
]
for i, (name, src, need, moq, price) in enumerate(zrows):
    rr = 5 + i
    wz.cell(rr, 1, name).font = BLACK
    wz.cell(rr, 2, src).font = BLACK
    c = wz.cell(rr, 3, "=" + need)
    c.number_format = NUM
    c = wz.cell(rr, 4, "=" + moq)
    c.number_format = NUM
    c = wz.cell(rr, 5, f"=MAX(D{rr},ROUNDUP(C{rr},0))")
    c.number_format = NUM
    c.font = BOLD
    c = wz.cell(rr, 6, "=" + price)
    c.number_format = KZT
    c = wz.cell(rr, 7, f"=E{rr}*F{rr}")
    c.number_format = KZT
    for k in range(1, 8):
        wz.cell(rr, k).border = BOX
last = 5 + len(zrows) - 1
wz.cell(last + 1, 1, "ИТОГО первая закупка товара").font = BOLD
c = wz.cell(last + 1, 7, f"=SUM(G5:G{last})")
c.number_format = KZT
c.font = BOLD
c.fill = YELLOW
ZTOT = f"'Первая закупка'!$G${last + 1}"
wz.cell(last + 2, 1, "  в т.ч. Китай (коробки, маски, резинки, карго)").font = BLACK
c = wz.cell(last + 2, 7, "=SUM(G5:G8)")
c.number_format = KZT
wz.cell(last + 3, 1, "Стартовые вложения (образцы, дизайн, съёмка, декларация)").font = BLACK
c = wz.cell(last + 3, 7, f"={IN['s_samples']}+{IN['s_design']}+{IN['s_photo']}+{IN['s_cert']}")
c.number_format = KZT
STARTTOT = f"'Первая закупка'!$G${last + 3}"
wz.cell(last + 4, 1, "ВСЕГО нужно денег на запуск").font = BOLD
c = wz.cell(last + 4, 7, f"=G{last + 1}+G{last + 3}")
c.number_format = KZT
c.font = BOLD
c.fill = YELLOW
wz.cell(last + 6, 1, ("Совет: если коробок по MOQ 200 шт слишком много для теста — первые 50–100 боксов соберите в "
                      "готовые крафт-коробки с вашей наклейкой, а печатную коробку закажите после проверки спроса.")).font = Font(name=F, italic=True)
wz.column_dimensions["A"].width = 44
wz.column_dimensions["B"].width = 16
for col in "CDEFG":
    wz.column_dimensions[col].width = 16

# ------------------------------------------------------------------ ДДС
wd = wb.create_sheet("ДДС 12 мес")
wd["A1"] = "ДДС (движение денежных средств) линейки боксов — базовый сценарий, ₸"
wd["A1"].font = TITLE
wd["A2"] = ("Kaspi перечисляет деньги за 1–2 дня — выручка = поступление в том же месяце. Китай — 100% предоплата. "
            "Налог по упрощёнке платится раз в полгода: за 1-е полугодие — в августе, за 2-е — в феврале следующего года.")
wd["A2"].font = Font(name=F, italic=True, color="555555")
dcols = [get_column_letter(3 + i) for i in range(13)]  # C (month0) .. O
dhead = ["Дек 26 (старт)"] + months
wd.cell(3, 1, "Статья").font = H2
wd.cell(3, 1).fill = HEAD
for i, t in enumerate(dhead):
    c = wd.cell(3, 3 + i, t)
    c.font = H2
    c.fill = HEAD
    c.alignment = Alignment(horizontal="center")
c = wd.cell(3, 16, "ИТОГО")
c.font = H2
c.fill = HEAD


def opc(i):
    # ОПиУ column for month i (1..12)
    return get_column_letter(2 + i)


labels = {
    4: "Деньги на начало месяца",
    5: "ПОСТУПЛЕНИЯ: выручка от продаж",
    6: "ВЫПЛАТЫ: закуп товара",
    7: "ВЫПЛАТЫ: Kaspi (комиссия, доставка), эквайринг, возвраты",
    8: "ВЫПЛАТЫ: административные расходы",
    9: "ВЫПЛАТЫ: стартовые вложения",
    10: "ВЫПЛАТЫ: налог по упрощёнке",
    11: "Итого выплаты",
    12: "ЧИСТЫЙ ДЕНЕЖНЫЙ ПОТОК месяца",
    13: "Деньги на конец месяца (накопительно)",
    15: "Справочно: товар на складе на начало, ₸ (по себестоимости)",
    16: "Справочно: товар на складе на конец, ₸",
    17: "Справочно: месяц вышли в плюс? (1 = да)",
}
for rr, t in labels.items():
    wd.cell(rr, 1, t).font = BOLD if rr in (5, 11, 12, 13) else BLACK
for i, col in enumerate(dcols):
    prev = get_column_letter(2 + i) if i > 0 else None
    o = opc(i) if i > 0 else None
    nxt = opc(min(i + 1, 12))
    f = {}
    f[4] = "=0" if i == 0 else f"={prev}13"
    f[5] = "=0" if i == 0 else f"={OP}{o}15"
    if i == 0:
        f[6] = f"={ZTOT}"
    else:
        f[6] = f"=IF({col}15-{OP}{o}16<{OP}{nxt}16,{OP}{nxt}16*{IN['reorder']},0)"
    f[7] = "=0" if i == 0 else f"={OP}{o}24"
    f[8] = "=0" if i == 0 else f"={OP}{o}32"
    f[9] = f"={STARTTOT}" if i == 0 else "=0"
    f[10] = f"=SUM({OP}C34:{OP}H34)" if i == 8 else "=0"
    f[11] = f"=SUM({col}6:{col}10)"
    f[12] = f"={col}5-{col}11"
    f[13] = f"={col}4+{col}12"
    f[15] = "=0" if i == 0 else f"={prev}16"
    f[16] = f"={col}15+{col}6" if i == 0 else f"={col}15+{col}6-{OP}{o}16"
    f[17] = "=0" if i == 0 else f"=IF({col}13>=0,1,0)"
    for rr, v in f.items():
        c = wd[f"{col}{rr}"]
        c.value = v
        c.number_format = NUM if rr == 17 else KZT
        c.border = BOX
        c.font = BOLD if rr in (12, 13) else BLACK
        if rr == 13:
            c.fill = YELLOW
        if rr == 11:
            c.fill = TOT
for rr in (5, 6, 7, 8, 9, 10, 11, 12):
    c = wd[f"P{rr}"]
    c.value = f"=SUM(C{rr}:O{rr})"
    c.number_format = KZT
    c.font = BOLD
    c.border = BOX
wd["A19"] = "Максимальная потребность в деньгах (самая глубокая «яма»)"
wd["A19"].font = BOLD
wd["C19"] = "=-MIN(0,MIN(C13:O13))"
wd["C19"].number_format = KZT
wd["C19"].font = BOLD
wd["C19"].fill = YELLOW
wd["A20"] = "Окупаемость вложений (первый месяц, когда деньги ≥ 0)"
wd["A20"].font = BOLD
wd["C20"] = '=IFERROR(INDEX(D3:O3,MATCH(1,D17:O17,0)),"не окупается за 12 мес")'
wd["C20"].font = BOLD
wd["C20"].fill = YELLOW
wd["A21"] = "Налог за 2-е полугодие 2027 к уплате в феврале 2028"
wd["C21"] = f"=SUM({OP}I34:{OP}N34)"
wd["C21"].number_format = KZT
wd["A22"] = "Деньги на конец года минус будущий налог и плюс товар на складе"
wd["C22"] = "=O13-C21+O16"
wd["C22"].number_format = KZT
wd.column_dimensions["A"].width = 58
for col in dcols + ["P"]:
    wd.column_dimensions[col].width = 13
wd.column_dimensions["B"].width = 2
wd.freeze_panes = "C4"

# ------------------------------------------------------------------ Сводка (первый лист)
wsum = wb.create_sheet("Сводка", 0)
wsum["A1"] = "СВОДКА: шёлковые боксы и сменные наволочки — стоит ли запускать"
wsum["A1"].font = TITLE
wsum["A2"] = "Все цифры ниже ссылаются на другие листы. Меняйте вводные на листе «Вводные»."
wsum["A2"].font = Font(name=F, italic=True, color="555555")
items = [
    ("ЮНИТ-ЭКОНОМИКА (с 1 шт)", None, None),
    ("Чистая прибыль с подушки (ваша цифра)", f"={IN['pillow_profit']}", KZT),
    ("Чистая прибыль с бокса в комбо (7 990 ₸)", f"={U}C23", KZT),
    ("Чистая прибыль с бокса отдельно (9 990 ₸)", f"={U}D23", KZT),
    ("Себестоимость бокса в привозе", f"={U}D13", KZT),
    ("Наценка на бокс (отдельно)", f"={U}D16", PCT),
    ("Чистая прибыль с наволочки при 4 990 ₸", f"={U}H23", KZT),
    ("Чистая прибыль с наволочки при текущих 3 000 ₸", f"={U}I23", KZT),
    ("СЦЕНАРИИ: чистая прибыль линейки в месяц", None, None),
    ("15% покупателей берут бокс", "=Сценарии!C19", KZT),
    ("20% (базовый)", "=Сценарии!D19", KZT),
    ("50% (оптимистичный)", "=Сценарии!E19", KZT),
    ("Точка безубыточности: доля покупателей с боксом", "=Сценарии!C25", PCT),
    ("ГОД (базовый, с сезонностью и разгоном)", None, None),
    ("Выручка линейки за год", f"={OP}O15", KZT),
    ("Чистая прибыль линейки за год", f"={OP}O35", KZT),
    ("Рост прибыли всего бизнеса за счёт боксов", f"={OP}O40", PCT),
    ("ДЕНЬГИ", None, None),
    ("Первая закупка товара", f"={ZTOT}", KZT),
    ("Всего денег на запуск (закупка + старт)", f"='Первая закупка'!G{last + 4}", KZT),
    ("Максимальная «яма» по деньгам", "='ДДС 12 мес'!C19", KZT),
    ("Окупаемость", "='ДДС 12 мес'!C20", None),
]
rr = 4
for label, f, fmt in items:
    if f is None:
        header(wsum, rr, label, 2)
    else:
        wsum.cell(rr, 1, label).font = BLACK
        c = wsum.cell(rr, 2, f)
        c.font = GREEN
        if fmt:
            c.number_format = fmt
        c.border = BOX
    rr += 1
wsum.column_dimensions["A"].width = 55
wsum.column_dimensions["B"].width = 20

wb.save(OUT)
print("saved", OUT)
