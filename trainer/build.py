import random, datetime as dt, statistics, sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(42)
# Usage: python build.py [test] [demo] [--out PATH]
TEST = "test" in sys.argv[1:]
DEMO = "demo" in sys.argv[1:]  # free edition: only the Port island
OUT = sys.argv[sys.argv.index("--out") + 1] if "--out" in sys.argv else None
D = dt.date
ISLANDS = ["Солнечный", "Туманный", "Коралловый", "Драконий", "Лунный"]

# ---------------- PORT ----------------
CARGO = ["Специи", "Шёлк", "Древесина", "Руда", "Рыба"]
SHIPS = ["Чайка", "Буревестник", "Морская дева", "Северный ветер", "Золотой лев", "Странник",
         "Аврора", "Кракен", "Сирена", "Звезда юга", "Вепрь", "Призрак", "Лазурь", "Гроза"]
port = []
for i in range(150):
    d = D(2026, 1, 1) + dt.timedelta(days=random.randint(0, 180))
    w = random.randint(20, 160)
    if i in (17, 64, 120):
        w = random.randint(700, 950)  # outliers
    delay = random.choice([0, 0, 1, 2, 3, 5, 8, None]) if i % 9 else None
    port.append([d, random.choice(SHIPS), random.choice(ISLANDS), random.choice(CARGO),
                 w, random.randint(8, 60), delay])
port.sort(key=lambda r: r[0])

# ---------------- MARKET ----------------
GOODS = {"Шафран": 95, "Перец": 18, "Корица": 26, "Ваниль": 70, "Гвоздика": 33}
TRADERS = ["Арвен", "Борис Медный", "Велена", "Гарт", "Дария", "Ёрик", "Зоя Шёлковая", "Ильмар"]
market = []
for i in range(239):
    d = D(2026, 1, 1) + dt.timedelta(days=random.randint(0, 364))
    g = random.choice(list(GOODS))
    q = random.randint(5, 60)
    p = round(GOODS[g] * random.uniform(0.85, 1.2))
    market.append([d, random.choice(ISLANDS), random.choice(TRADERS), g, q, p, q * p])
# boundary rows for September trap
market[5][0] = D(2026, 9, 30); market[6][0] = D(2026, 10, 1); market[7][0] = D(2026, 9, 1)
# dirty "Перец " rows (trailing space)
dirty = 0
for r in market:
    if r[3] == "Перец" and dirty < 3:
        r[3] = "Перец "; dirty += 1
# unique top revenue row
market.append([D(2026, 11, 14), "Драконий", "Зоя Шёлковая", "Шафран", 80, 118, 80 * 118])
market.sort(key=lambda r: r[0])
# R6 needs at least one Гарт deal in July: add it BEFORE any answer is computed
if not any(r[2] == "Гарт" and D(2026, 7, 1) <= r[0] < D(2026, 8, 1) for r in market):
    market.append([D(2026, 7, 9), "Туманный", "Гарт", "Корица", 34, 27, 34 * 27]); market.sort(key=lambda r: r[0])

# ---------------- MERCS ----------------
NAMES = ["Аран", "Бруна", "Вейл", "Гест", "Дор", "Эльза", "Жар", "Зира", "Ивор", "Каэль", "Лира",
         "Мор", "Нея", "Орм", "Пайра", "Рун", "Сейра", "Тал", "Ульф", "Фрея"]
SURN = ["Камнелом", "Быстрая", "Тень", "Серый", "Огнива", "Ветер", "Клык", "Звезда"]
CLASSES = ["Воин", "Лучник", "Маг", "Разбойник"]
STAGES = ["Отклик", "Испытание", "Собеседование", "Контракт"]
sources = ["Таверна"] * 30 + ["Доска объявлений"] * 28 + ["Гильдия магов"] * 18 + ["Рекомендация"] * 4
random.shuffle(sources)
stage_w = {"Таверна": [0.45, 0.25, 0.15, 0.15], "Доска объявлений": [0.55, 0.2, 0.15, 0.10],
           "Гильдия магов": [0.3, 0.25, 0.2, 0.25]}
mercs = []
for i, src in enumerate(sources):
    mid = f"M-{i+1:03d}"
    st = random.choices(STAGES, stage_w.get(src, [0.25] * 4))[0]
    cls = "Маг" if src == "Гильдия магов" and random.random() < 0.7 else random.choice(CLASSES)
    d = D(2026, 3, 1) + dt.timedelta(days=random.randint(0, 120))
    mercs.append([mid, f"{random.choice(NAMES)} {random.choice(SURN)}", src, d, cls, st,
                  random.randint(4, 30) * 10])
# force recommendation: 2 of 4 contracts (small-sample trap)
rec = [m for m in mercs if m[2] == "Рекомендация"]
for j, m in enumerate(rec):
    m[5] = "Контракт" if j < 2 else "Отклик"
mid_of = {m[0]: m for m in mercs}
mid_of["M-011"][5] = "Испытание"  # not in archive
mid_of["M-052"][5] = "Контракт"
SQUADS = {"Железный кулак": "Командир Хальд", "Серебряные стрелы": "Командир Ирса",
          "Пепельный круг": "Командир Морвен", "Ночные тени": "Командир Ракс"}
archive = []
for m in mercs:
    if m[5] in ("Собеседование", "Контракт"):
        sq = random.choice(list(SQUADS))
        archive.append([m[0], sq, SQUADS[sq]])

# ---------------- ANSWERS ----------------
def rows(data, cond): return [r for r in data if cond(r)]
A = {}
# Port
A["P1"] = len(port)
A["P2"] = len(rows(port, lambda r: r[2] == "Драконий"))
A["P3"] = len(rows(port, lambda r: r[2] == "Туманный" and r[3] == "Шёлк"))
A["P4"] = statistics.mean(r[4] for r in port)
A["P5"] = statistics.median(r[4] for r in port)
A["P6"] = sum(1 for r in port if r[6] is None)
A["P7"] = len(rows(port, lambda r: D(2026, 3, 1) <= r[0] < D(2026, 4, 1)))
A["P8"] = max(r[5] for r in port if r[3] == "Руда")
# Market
A["R1"] = sum(r[6] for r in market)
A["R2"] = sum(r[6] for r in market if r[3] == "Шафран")
A["R3"] = sum(r[6] for r in market if r[3] == "Корица" and r[1] == "Лунный")
A["R4"] = statistics.mean(r[5] for r in market if r[3] == "Ваниль")
A["R5"] = sum(r[6] for r in market if D(2026, 4, 1) <= r[0] < D(2026, 7, 1))
jul = [r[4] for r in market if r[2] == "Гарт" and D(2026, 7, 1) <= r[0] < D(2026, 8, 1)]
A["R6"] = statistics.mean(jul)
isl_rev = {i: sum(r[6] for r in market if r[1] == i) for i in ISLANDS}
A["R7"] = max(isl_rev, key=isl_rev.get)
A["R8"] = sum(r[6] for r in market if r[3].strip() == "Перец")
A["R9"] = A["R2"] / A["R1"]
A["R10"] = sum(r[6] for r in market if D(2026, 9, 1) <= r[0] < D(2026, 10, 1))
# Mercs
A["N1"] = len(rows(mercs, lambda r: r[5] != "Отклик"))
A["N2"] = len(rows(mercs, lambda r: r[5] == "Контракт")) / len(mercs)
A["N3"] = len(rows(mercs, lambda r: r[4] == "Лучник" and r[2] == "Таверна"))
A["N4"] = statistics.mean(r[6] for r in mercs if r[4] == "Маг" and r[5] == "Контракт")
rate = {}
for s in set(sources):
    g = [m for m in mercs if m[2] == s]
    if len(g) >= 10: rate[s] = sum(m[5] == "Контракт" for m in g) / len(g)
A["N5"] = max(rate, key=rate.get)
A["N6"] = mid_of["M-037"][5]
A["N7"] = next(a[2] for a in archive if a[0] == "M-052")
A["N8"] = "Не найден"
# Tower
A["B1"] = max(market, key=lambda r: r[6])[2]
A["B2"] = len(rows(port, lambda r: r[2] == "Коралловый" and r[3] == "Рыба"))
assert len(set(round(v, 4) for v in rate.values())) == len(rate), rate

NP, NM, NN, NA = len(port) + 1, len(market) + 1, len(mercs) + 1, len(archive) + 1
P = lambda c: f"Порт!${c}$2:${c}${NP}"
M = lambda c: f"Рынок!${c}$2:${c}${NM}"
N = lambda c: f"Наёмники!${c}$2:${c}${NN}"
AR = lambda c: f"Архив!${c}$2:${c}${NA}"

# ---------------- TASKS ----------------
# id, island, text, fmt, kind(num/pct/text), tol, hint1, hint2, solution
T = [
 ("P1", "⚓ Порт", "Начальник порта спрашивает: сколько всего заходов в порт было за полгода? Каждая строка листа «Порт» — один заход, и один корабль мог зайти несколько раз.", "число", "num", 0,
  "COUNTA / СЧЁТЗ", "COUNTA(диапазон) — считает непустые ячейки. Заголовок в диапазон не входит.",
  f"=COUNTA({P('B')})"),
 ("P2", "⚓ Порт", "Сколько заходов было с Драконьего острова?", "число", "num", 0,
  "COUNTIF / СЧЁТЕСЛИ", "COUNTIF(диапазон, условие)", f'=COUNTIF({P("C")},"Драконий")'),
 ("P3", "⚓ Порт", "Сколько заходов с Туманного острова привезли шёлк?", "число", "num", 0,
  "COUNTIFS / СЧЁТЕСЛИМН", "COUNTIFS(диапазон1, условие1, диапазон2, условие2)",
  f'=COUNTIFS({P("C")},"Туманный",{P("D")},"Шёлк")'),
 ("P4", "⚓ Порт", "Какой средний вес груза за один заход (т)?", "число (можно с дробью)", "num", 0.01,
  "AVERAGE / СРЗНАЧ", "AVERAGE(диапазон)", f"=AVERAGE({P('E')})"),
 ("P5", "⚓ Порт", "А медианный вес? Сравни со средним: почему они так отличаются? (ответ себе в голове 🙂)", "число", "num", 0.01,
  "MEDIAN / МЕДИАНА", "MEDIAN(диапазон). Подсказка к «почему»: отсортируй вес и посмотри на самые большие значения.",
  f"=MEDIAN({P('E')})"),
 ("P6", "⚓ Порт", "У скольких записей не заполнена задержка?", "число", "num", 0,
  "COUNTBLANK / СЧИТАТЬПУСТОТЫ", "COUNTBLANK(диапазон) — только по одному столбцу!", f"=COUNTBLANK({P('G')})"),
 ("P7", "⚓ Порт", "🪤 Сколько заходов в порт было в марте 2026?", "число", "num", 0,
  "COUNTIFS + DATE / СЧЁТЕСЛИМН + ДАТА", 'Окно дат: ">="&DATE(год,месяц,день) и "<"&DATE(…следующий месяц…). Дата — НЕ внутри кавычек. DATE: год, месяц, день.',
  f'=COUNTIFS({P("A")},">="&DATE(2026,3,1),{P("A")},"<"&DATE(2026,4,1))'),
 ("P8", "⚓ Порт", "Какой самый большой экипаж был среди заходов с рудой?", "число", "num", 0,
  "MAXIFS / МАКСЕСЛИ (новая!)", "MAXIFS(диапазон_максимума, диапазон_условия, условие) — как SUMIFS: «что считаем» стоит ПЕРВЫМ.",
  f'=MAXIFS({P("F")},{P("D")},"Руда")'),

 ("R1", "🌶️ Рынок специй", "Казначей гильдии: какая общая выручка рынка за год?", "число", "num", 0,
  "SUM / СУММ", "SUM(диапазон)", f"=SUM({M('G')})"),
 ("R2", "🌶️ Рынок специй", "Сколько выручки принёс шафран?", "число", "num", 0,
  "SUMIF / СУММЕСЛИ", "SUMIF(диапазон_условия, условие, диапазон_суммы) — у SUMIF сумма ПОСЛЕДНЕЙ.",
  f'=SUMIF({M("D")},"Шафран",{M("G")})'),
 ("R3", "🌶️ Рынок специй", "Выручка от корицы на Лунном острове?", "число", "num", 0,
  "SUMIFS / СУММЕСЛИМН", "SUMIFS(диапазон_суммы, диапазон1, условие1, диапазон2, условие2) — у SUMIFS сумма ПЕРВОЙ.",
  f'=SUMIFS({M("G")},{M("D")},"Корица",{M("B")},"Лунный")'),
 ("R4", "🌶️ Рынок специй", "Какая средняя цена за кг ванили? Считай простое среднее по столбцу «Цена_кг» в сделках с ванилью, без учёта проданных кг.", "число (можно с дробью)", "num", 0.01,
  "AVERAGEIF / СРЗНАЧЕСЛИ", "AVERAGEIF(диапазон_условия, условие, диапазон_среднего) — порядок как у SUMIF.",
  f'=AVERAGEIF({M("D")},"Ваниль",{M("F")})'),
 ("R5", "🌶️ Рынок специй", "Выручка за 2-й квартал (апрель–июнь)?", "число", "num", 0,
  "SUMIFS + DATE", 'Две пары по ОДНОМУ и тому же столбцу дат: ">="&DATE(2026,4,1) и "<"&DATE(2026,7,1).',
  f'=SUMIFS({M("G")},{M("A")},">="&DATE(2026,4,1),{M("A")},"<"&DATE(2026,7,1))'),
 ("R6", "🌶️ Рынок специй", "Сколько кг в среднем продавал торговец Гарт за одну сделку в июле? (столбец «Продано_кг»)", "число (можно с дробью)", "num", 0.01,
  "AVERAGEIFS / СРЗНАЧЕСЛИМН", "AVERAGEIFS(диапазон_среднего, диапазон1, условие1, …) + окно дат июля.",
  f'=AVERAGEIFS({M("E")},{M("C")},"Гарт",{M("A")},">="&DATE(2026,7,1),{M("A")},"<"&DATE(2026,8,1))'),
 ("R7", "🌶️ Рынок специй", "Какой остров принёс рынку больше всего выручки? Впиши название острова.", "текст", "text", 0,
  "SUMIF для каждого острова, потом сравнить", "Сделай рядом маленькую табличку: остров | SUMIF(…). Потом MAX или просто глазами.",
  f'например в пустой ячейке: =SUMIF({M("B")},"Драконий",{M("G")}) — и так для всех 5 островов'),
 ("R8", "🌶️ Рынок специй", "🪤 Какая общая выручка от перца? Проверь себя: сойдётся ли сумма по всем товарам с общей выручкой?", "число", "num", 0,
  "SUMIF … и внимательный взгляд на данные", "Если сумма по товарам не равна общей — где-то «грязное» значение. Попробуй UNIQUE по столбцу «Товар».",
  f'=SUMIF({M("D")},"Перец*",{M("G")})   (в 3 строках записано "Перец " с пробелом в конце; звёздочка * ловит и их)'),
 ("R9", "🌶️ Рынок специй", "Какую долю общей выручки дал шафран? Ответ в % (можно 0.25 или 25).", "%", "pct", 0,
  "SUMIF / SUM", "Часть / целое. Потом формат % (кнопка % на панели).",
  f'=SUMIF({M("D")},"Шафран",{M("G")})/SUM({M("G")})'),
 ("R10", "🌶️ Рынок специй", "🪤 Выручка за сентябрь?", "число", "num", 0,
  "SUMIFS + DATE", "Сколько дней в сентябре? Надёжнее граница «меньше 1 октября».",
  f'=SUMIFS({M("G")},{M("A")},">="&DATE(2026,9,1),{M("A")},"<"&DATE(2026,10,1))'),

 ("N1", "⚔️ Гильдия наёмников", "🪤 Сколько кандидатов дошли ХОТЯ БЫ до испытания? (накопительная воронка)", "число", "num", 0,
  "COUNTA и COUNTIF", "«Дошли хотя бы до…» = все, кроме тех, кто застрял на «Отклик». Или сумма COUNTIF по трём этапам.",
  f'=COUNTA({N("A")})-COUNTIF({N("F")},"Отклик")'),
 ("N2", "⚔️ Гильдия наёмников", "Какая конверсия из отклика в контракт? Ответ в %.", "%", "pct", 0,
  "COUNTIF / COUNTA", "Контракты / все кандидаты.",
  f'=COUNTIF({N("F")},"Контракт")/COUNTA({N("A")})'),
 ("N3", "⚔️ Гильдия наёмников", "Сколько лучников пришло из Таверны?", "число", "num", 0,
  "COUNTIFS", "Две пары: класс и источник.", f'=COUNTIFS({N("E")},"Лучник",{N("C")},"Таверна")'),
 ("N4", "⚔️ Гильдия наёмников", "Сколько золота в среднем просят маги, подписавшие контракт?", "число (можно с дробью)", "num", 0.01,
  "AVERAGEIFS", "AVERAGEIFS(что_усредняем, класс, \"Маг\", этап, \"Контракт\")",
  f'=AVERAGEIFS({N("G")},{N("E")},"Маг",{N("F")},"Контракт")'),
 ("N5", "⚔️ Гильдия наёмников", "🪤 Какой источник даёт лучший % контрактов? Учитывай только источники, где не меньше 10 кандидатов. Впиши название.", "текст", "text", 0,
  "COUNTIFS / COUNTIF для каждого источника", "Табличка: источник | кандидатов | контрактов | %. Сравнивай проценты, а не количество. И смотри на размер выборки!",
  f'для каждого источника: =COUNTIFS({N("C")},"Таверна",{N("F")},"Контракт")/COUNTIF({N("C")},"Таверна")'),
 ("N6", "⚔️ Гильдия наёмников", "На каком этапе сейчас кандидат M-037? Впиши этап.", "текст", "text", 0,
  "XLOOKUP / ПРОСМОТРX", "XLOOKUP(что_ищем, где_ищем, что_вернуть)",
  f'=XLOOKUP("M-037",{N("A")},{N("F")})'),
 ("N7", "⚔️ Гильдия наёмников", "Кто командир отряда, куда попал кандидат M-052? (данные на листе «Архив»)", "текст", "text", 0,
  "XLOOKUP по другому листу", "Ищем в Архив!A, возвращаем Архив!C. Имя листа без пробелов — кавычки не нужны.",
  f'=XLOOKUP("M-052",{AR("A")},{AR("C")})'),
 ("N8", "⚔️ Гильдия наёмников", "Найди командира для M-011. Если в Архиве его нет, формула должна вернуть «Не найден».", "текст", "text", 0,
  "XLOOKUP с 4-м аргументом", "4-й аргумент — что вернуть, если не нашлось: \"Не найден\".",
  f'=XLOOKUP("M-011",{AR("A")},{AR("C")},"Не найден")'),

 ("B1", "🗺️ Башня картографа", "БЕЗ формул: отсортируй лист «Рынок» по столбцу «Выручка» по убыванию через меню. Кто торговец в первой строке данных?", "текст", "text", 0,
  "Меню, а не функция", "Google Таблицы: выдели таблицу → Данные → Сортировка диапазона → «Данные со строкой заголовка» → Выручка, Я→А. Excel: Данные → Сортировка.",
  "Сортировка через меню. Сверка формулой: =XLOOKUP(MAX(Рынок!G:G),Рынок!G:G,Рынок!C:C)"),
 ("B2", "🗺️ Башня картографа", "БЕЗ формул: включи фильтр на листе «Порт» и оставь только остров «Коралловый» и груз «Рыба». Сколько строк осталось видно?", "число", "num", 0,
  "Меню: фильтр", "Google Таблицы: Данные → Создать фильтр → значок в заголовке. Excel: Данные → Фильтр. Потом сними фильтр!",
  f'Фильтр через меню. Сверка: =COUNTIFS({P("C")},"Коралловый",{P("D")},"Рыба")'),
]

if DEMO:
    T = [t for t in T if t[1] == "⚓ Порт"]

# ---------------- WORKBOOK ----------------
wb = Workbook()
HDR = PatternFill("solid", fgColor="1F3A5F"); HF = Font(bold=True, color="FFFFFF")
ANS = PatternFill("solid", fgColor="FFF4C2"); thin = Side(style="thin", color="BBBBBB")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

def as_text(cell):
    """Keep a value like '=SUMIF(...)' as visible text instead of a live formula."""
    cell.data_type = "s"; return cell

def header(ws, cols, widths):
    ws.append(cols)
    for i, w in enumerate(widths, 1):
        c = ws.cell(1, i); c.fill = HDR; c.font = HF; c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

# Start
ws = wb.active; ws.title = "Старт"
ws.column_dimensions["A"].width = 30; ws.column_dimensions["B"].width = 40; ws.column_dimensions["C"].width = 40
lines = [
 ("⚔️ АЭЛОРИЯ: ГИЛЬДИЯ АНАЛИТИКОВ", None),
 ("Ты — новый аналитик торговой гильдии архипелага. Острова присылают поручения: найди ответ в данных.", None),
 ("", None),
 ("КАК ИГРАТЬ", None),
 ("1. Открой лист «Задания». В жёлтую ячейку «Твой ответ» пиши ФОРМУЛУ, которая ссылается на листы с данными.", None),
 ("2. В столбце «Проверка» сразу появится ✅ или ❌.", None),
 ("3. Застрял? Лист «Подсказки»: сначала только функция, потом синтаксис. «Решения» — в самом конце.", None),
 ("4. 🪤 — в задании ловушка. Где именно, не скажу 🙂", None),
 ("5. Задания «Башни картографа» делаются через меню, без формул.", None),
 ("6. Лист «Ключ» скрыт — не подглядывай, это нечестно по отношению к себе.", None),
 ("", None),
 *([("🎁 Это бесплатная демо-версия: остров ⚓ Порт, 8 заданий. В полной версии ещё Рынок специй, Гильдия наёмников, Башня картографа и новые острова.", None),
    ("Понравилось или что-то сломалось? Напиши: [ссылка на форму отзыва]", None), ("", None)] if DEMO else []),
 ("ПРАВИЛО САМОПРОВЕРКИ: части должны сходиться с итогом, % не бывает больше 100, а одно число полезно посчитать двумя способами.", None),
 ("", None),
 ("ШПАРГАЛКА: НАЗВАНИЯ ФУНКЦИЙ", None),
]
for t, _ in lines: ws.append([t])
ws["A1"].font = Font(bold=True, size=16, color="1F3A5F")
for r in ((4, 17) if DEMO else (4, 14)): ws.cell(r, 1).font = Font(bold=True, size=12)
ws.append(["English", "Русский", "Что делает"])
hr = ws.max_row
for i in range(1, 4):
    c = ws.cell(hr, i); c.fill = HDR; c.font = HF
FUN = [("SUM", "СУММ", "сумма"), ("COUNTA", "СЧЁТЗ", "непустые ячейки"), ("COUNTIF(S)", "СЧЁТЕСЛИ(МН)", "счёт по условию(ям)"),
       ("SUMIF", "СУММЕСЛИ", "сумма по условию — сумма ПОСЛЕДНЕЙ"), ("SUMIFS", "СУММЕСЛИМН", "сумма по условиям — сумма ПЕРВОЙ"),
       ("AVERAGE", "СРЗНАЧ", "среднее"), ("AVERAGEIF(S)", "СРЗНАЧЕСЛИ(МН)", "среднее по условию(ям)"),
       ("MEDIAN", "МЕДИАНА", "медиана"), ("MAXIFS", "МАКСЕСЛИ", "максимум по условию"),
       ("COUNTBLANK", "СЧИТАТЬПУСТОТЫ", "пустые ячейки"), ("DATE", "ДАТА", "ДАТА(год, месяц, день)"),
       ("XLOOKUP", "ПРОСМОТРX", "поиск значения в другом столбце/листе"), ("UNIQUE", "УНИК", "уникальные значения"),
       ("TRIM", "СЖПРОБЕЛЫ", "убрать лишние пробелы")]
for f in FUN: ws.append(list(f))
ws.append([]); ws.append(["РАЗДЕЛИТЕЛИ"]); ws.cell(ws.max_row, 1).font = Font(bold=True, size=12)
ws.append(["Английский регион", "=SUMIF(A2:A10, \"x\", B2:B10)", "аргументы через запятую ,"])
ws.append(["Русский/украинский регион", "=СУММЕСЛИ(A2:A10; \"x\"; B2:B10)", "аргументы через точку с запятой ;"])
ws.append(["Всегда", "A2:A10", "двоеточие : — это диапазон, а не разделитель!"])
as_text(ws.cell(ws.max_row - 2, 2)); as_text(ws.cell(ws.max_row - 1, 2))
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = Alignment(wrap_text=False, vertical="top")

# Tasks
wt = wb.create_sheet("Задания")
header(wt, ["№", "Остров", "Поручение", "Формат ответа", "Твой ответ (формула)", "Проверка"], [6, 20, 70, 16, 26, 10])
key = wb.create_sheet("Ключ")
key.append(["№", "Ответ", "Тип"])
for i, t in enumerate(T, start=2):
    tid, isl, text, fmt, kind, tol = t[:6]
    wt.append([tid, isl, text, fmt, None, None])
    ans = A[tid]
    key.append([tid, round(ans, 6) if isinstance(ans, float) else ans, kind])
    e = f"E{i}"; k = f"Ключ!B{i}"
    if kind == "num":
        f = f'=IF({e}="","",IFERROR(IF(ABS({e}-{k})<={max(tol, 0.0001)},"✅","❌"),"❌"))'
    elif kind == "pct":
        f = f'=IF({e}="","",IFERROR(IF(OR(ABS({e}-{k})<0.0005,ABS({e}/100-{k})<0.0005),"✅","❌"),"❌"))'
    else:
        f = f'=IF({e}="","",IF(LOWER(TRIM({e}))=LOWER({k}),"✅","❌"))'
    wt.cell(i, 6, f)
    if TEST:
        sol = t[8]
        if tid == "R7": sol = f'="{A[tid]}"'
        if tid == "N5": sol = f'="{A[tid]}"'
        if tid in ("N6", "N7", "N8"):  # LibreOffice 24.2 has no XLOOKUP
            sol = {"N6": f'=INDEX({N("F")},MATCH("M-037",{N("A")},0))',
                   "N7": f'=INDEX({AR("C")},MATCH("M-052",{AR("A")},0))',
                   "N8": f'=IFERROR(INDEX({AR("C")},MATCH("M-011",{AR("A")},0)),"Не найден")'}[tid]
        if tid == "B1": sol = f'="{A[tid]}"'
        if tid == "B2": sol = f'=COUNTIFS({P("C")},"Коралловый",{P("D")},"Рыба")'
        if tid == "R8": sol = sol.split("   ")[0]
        sol = sol.replace("MAXIFS(", "_xlfn.MAXIFS(")  # newer functions need the _xlfn. prefix in the file
        wt.cell(i, 5, sol)
    for c in range(1, 7):
        cell = wt.cell(i, c); cell.alignment = WRAP; cell.border = BOX
    wt.cell(i, 5).fill = ANS
    if kind == "pct": wt.cell(i, 5).number_format = "0.00%"
    wt.cell(i, 6).alignment = Alignment(horizontal="center", vertical="top")
    wt.cell(i, 6).font = Font(size=14)
key.sheet_state = "hidden"

# Hints / solutions
wh = wb.create_sheet("Подсказки")
header(wh, ["№", "Ступень 1: какая функция", "Ступень 2: синтаксис"], [6, 34, 90])
wsol = wb.create_sheet("Решения")
header(wsol, ["№", "Решение (английский регион, запятые). В русском регионе меняй , на ;"], [6, 120])
for t in T:
    wh.append([t[0], t[6], t[7]]); wsol.append([t[0], t[8]]); as_text(wsol.cell(wsol.max_row, 2))
for w in (wh, wsol):
    for row in w.iter_rows(min_row=2):
        for c in row: c.alignment = WRAP

# Progress
wp = wb.create_sheet("Прогресс")
header(wp, ["Остров", "Заданий", "Решено ✅", "Прогресс"], [26, 12, 12, 12])
isl_list = ["⚓ Порт"] if DEMO else ["⚓ Порт", "🌶️ Рынок специй", "⚔️ Гильдия наёмников", "🗺️ Башня картографа"]
for j, isl in enumerate(isl_list, start=2):
    wp.append([isl, f'=COUNTIF(Задания!$B$2:$B${len(T)+1},A{j})',
               f'=COUNTIFS(Задания!$B$2:$B${len(T)+1},A{j},Задания!$F$2:$F${len(T)+1},"✅")', f"=IF(B{j}=0,0,C{j}/B{j})"])
    wp.cell(j, 4).number_format = "0%"
t = len(isl_list) + 2
wp.append(["ВСЕГО", f"=SUM(B2:B{t-1})", f"=SUM(C2:C{t-1})", f"=IF(B{t}=0,0,C{t}/B{t})"])
wp.cell(t, 4).number_format = "0%"
for c in range(1, 5): wp.cell(t, c).font = Font(bold=True)
if DEMO: wp.append([]); wp.append(["В полной версии: 🌶️ Рынок специй · ⚔️ Гильдия наёмников · 🗺️ Башня картографа"])
wp.append([]); wp.append(["Скоро откроются: 📜 Архив (VLOOKUP, INDEX+MATCH) · 🛃 Таможня (IF, IFS, AND/OR) · 🌫️ Грязная гавань · 🔭 Обсерватория · 🏛️ Совет гильдии (QUERY)"])

# Data sheets
def data_sheet(name, cols, widths, data, datecol=1):
    w = wb.create_sheet(name); header(w, cols, widths)
    for r in data: w.append(r)
    for row in w.iter_rows(min_row=2, min_col=datecol, max_col=datecol):
        for c in row: c.number_format = "yyyy-mm-dd"
    w.auto_filter.ref = None
    return w
data_sheet("Порт", ["Дата", "Корабль", "Остров", "Груз", "Вес_т", "Экипаж", "Задержка_ч"], [12, 18, 14, 12, 8, 9, 11], port)
if not DEMO:
  data_sheet("Рынок", ["Дата", "Остров", "Торговец", "Товар", "Продано_кг", "Цена_кг", "Выручка"], [12, 14, 16, 12, 11, 9, 10], market)
  data_sheet("Наёмники", ["ID", "Имя", "Источник", "Дата_отклика", "Класс", "Этап", "Запрос_золота"], [8, 20, 18, 13, 11, 15, 14], mercs, datecol=4)
  w = wb.create_sheet("Архив"); header(w, ["ID", "Отряд", "Командир"], [8, 20, 20])
  for r in archive: w.append(r)

wb.move_sheet("Ключ", offset=10)
# Default: save next to this script. Override with --out PATH.
here = os.path.dirname(os.path.abspath(__file__))
out = OUT or os.path.join(here, ("test-demo.xlsx" if DEMO else "test.xlsx") if TEST
    else "Aeloria - Free Demo (Port).xlsx" if DEMO else "Aeloria Guild Analytics - Excel Trainer.xlsx")
wb.save(out); print("saved", out, len(T), "tasks")
