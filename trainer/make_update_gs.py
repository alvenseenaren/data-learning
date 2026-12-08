"""Make update_trainer.gs: a Google Apps Script that brings a player's copy of the trainer
up to date with the released .xlsx (task texts, hints, solutions, answer key, column headers)
without touching the player's answers (column E on «Задания») or any other cell.

Usage:
  python make_update_gs.py                      # from «Aeloria Guild Analytics - Excel Trainer.xlsx»
  python make_update_gs.py "Aeloria - Free Demo (Port).xlsx" --out update_demo.gs

On every release that changes wording or headers: rebuild the .xlsx, add header renames to
RENAMES below, run this script, commit the new .gs.
"""
import json, os, sys
from openpyxl import load_workbook

# Header renames on data sheets, oldest first: (sheet, old name, new name).
# Only cells in row 1 that still hold the OLD name are changed.
RENAMES = [
    ("Рынок", "Кол_во_кг", "Продано_кг"),  # PR 6, 2026-12-07
]

# Sheet -> {column letter: what it holds}. Rows are matched by the task ID in column A.
SYNC = {
    "Задания": {"C": "текст поручения", "D": "формат ответа"},
    "Подсказки": {"B": "подсказка 1", "C": "подсказка 2"},
    "Решения": {"B": "решение"},
    "Ключ": {"B": "ответ"},
}

here = os.path.dirname(os.path.abspath(__file__))
args = [a for a in sys.argv[1:]]
out = os.path.join(here, "update_trainer.gs")
if "--out" in args:
    i = args.index("--out"); out = os.path.join(here, args[i + 1]); del args[i:i + 2]
src = os.path.join(here, args[0] if args else "Aeloria Guild Analytics - Excel Trainer.xlsx")

wb = load_workbook(src)  # formulas as text, not computed values
data = {}
for sheet, cols in SYNC.items():
    ws = wb[sheet]
    rows = {}
    for r in range(2, ws.max_row + 1):
        tid = ws[f"A{r}"].value
        if not tid: continue
        rows[str(tid)] = {c: ws[f"{c}{r}"].value for c in cols}
    data[sheet] = rows
renames = [list(x) for x in RENAMES if x[0] in wb.sheetnames]

version = os.path.basename(src)
js = f"""/**
 * Аэлория: обновление твоей копии тренажёра до новой версии.
 * Сгенерировано из «{version}» скриптом make_update_gs.py. Руками не правь.
 *
 * Что меняет: тексты поручений и формат ответа (лист «Задания», столбцы C и D),
 *   подсказки, решения, скрытый «Ключ», переименованные заголовки на листах с данными.
 * Что НЕ трогает: твои ответы (столбец E), проверку (F), любые твои ячейки и листы.
 * Строки ищутся по номеру задания (P1, R6 …) в столбце A, а не по номеру строки.
 *
 * Запуск: в таблице меню «Аэлория → Обновить тексты» (появится после F5),
 *   или здесь выбери функцию updateTrainer и нажми «Выполнить».
 * Сначала можно запустить previewTrainer: он только покажет, что поменяется.
 *
 * @OnlyCurrentDoc
 */

const SYNC = {json.dumps(SYNC, ensure_ascii=False, indent=2)};

const RENAMES = {json.dumps(renames, ensure_ascii=False)};

const DATA = {json.dumps(data, ensure_ascii=False, indent=1)};

// Меню «Аэлория» в самой таблице: появляется после обновления страницы таблицы (F5).
function onOpen() {{
  SpreadsheetApp.getUi().createMenu('Аэлория')
    .addItem('Предпросмотр обновления', 'previewTrainer')
    .addItem('Обновить тексты', 'updateTrainer')
    .addToUi();
}}

function previewTrainer() {{ runTrainerUpdate_(false); }}
function updateTrainer() {{ runTrainerUpdate_(true); }}

function runTrainerUpdate_(write) {{
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = [];
  const missing = [];

  // 1. Тексты по номеру задания
  for (const sheetName in SYNC) {{
    const sh = ss.getSheetByName(sheetName);
    if (!sh) {{ missing.push('лист «' + sheetName + '»'); continue; }}
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
    const wanted = DATA[sheetName];
    for (const id in wanted) {{
      const row = ids.indexOf(id) + 1;
      if (row < 2) {{ missing.push(sheetName + ': задание ' + id); continue; }}
      for (const col in SYNC[sheetName]) {{
        const cell = sh.getRange(col + row);
        const want = wanted[id][col];
        if (same_(cell.getValue(), want)) continue;
        log.push(sheetName + '!' + col + row + ' (' + id + ', ' + SYNC[sheetName][col] + ')');
        if (write) setText_(cell, want);
      }}
    }}
  }}

  // 2. Переименованные заголовки (только строка 1, только если там старое имя)
  for (const [sheetName, oldName, newName] of RENAMES) {{
    const sh = ss.getSheetByName(sheetName);
    if (!sh) {{ missing.push('лист «' + sheetName + '»'); continue; }}
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    head.forEach((v, i) => {{
      if (String(v).trim() !== oldName) return;
      log.push(sheetName + '!' + sh.getRange(1, i + 1).getA1Notation() + ': «' + oldName + '» → «' + newName + '»');
      if (!write) return;
      try {{ sh.getRange(1, i + 1).setValue(newName); }}
      catch (e) {{ missing.push(sheetName + '!' + sh.getRange(1, i + 1).getA1Notation() +
        ': не смог переименовать (лист превращён в «Таблицу»?), впиши «' + newName + '» руками'); }}
    }});
  }}

  const title = write ? 'Аэлория: обновление готово' : 'Аэлория: предпросмотр (ничего не изменено)';
  let msg = (log.length ? (write ? 'Изменено ячеек: ' : 'Будет изменено ячеек: ') + log.length + '\\n\\n' + log.join('\\n')
                        : 'Всё уже актуально, менять нечего.');
  if (missing.length) msg += '\\n\\nНе нашёл (пропущено): ' + missing.join('; ');
  Logger.log(title + '\\n' + msg);
  try {{ SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK); }} catch (e) {{}}
}}

function same_(have, want) {{
  if (want === null || want === '') return have === '' || have === null;
  if (typeof want === 'number') return typeof have === 'number' && Math.abs(have - want) < 1e-9;
  return String(have) === String(want);
}}

function setText_(cell, value) {{
  if (value === null) {{ cell.setValue(''); return; }}
  if (typeof value === 'number') {{ cell.setValue(value); return; }}
  const s = String(value);
  // Текст, который начинается с = + - @, иначе станет формулой. Апостроф делает его текстом.
  cell.setValue(/^[=+\\-@]/.test(s) ? "'" + s : s);
}}
"""
with open(out, "w", encoding="utf-8") as f:
    f.write(js)
print("saved", out, "from", version, sum(len(v) for v in data.values()), "rows")
