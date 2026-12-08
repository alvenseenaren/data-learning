/**
 * Аэлория: обновление твоей копии тренажёра до новой версии.
 * Сгенерировано из «Aeloria - Free Demo (Port).xlsx» скриптом make_update_gs.py. Руками не правь.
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

const SYNC = {
  "Задания": {
    "C": "текст поручения",
    "D": "формат ответа"
  },
  "Подсказки": {
    "B": "подсказка 1",
    "C": "подсказка 2"
  },
  "Решения": {
    "B": "решение"
  },
  "Ключ": {
    "B": "ответ"
  }
};

const RENAMES = [];

const DATA = {
 "Задания": {
  "P1": {
   "C": "Начальник порта спрашивает: сколько всего заходов в порт было за полгода? Каждая строка листа «Порт» — один заход, и один корабль мог зайти несколько раз.",
   "D": "число"
  },
  "P2": {
   "C": "Сколько заходов было с Драконьего острова?",
   "D": "число"
  },
  "P3": {
   "C": "Сколько заходов с Туманного острова привезли шёлк?",
   "D": "число"
  },
  "P4": {
   "C": "Какой средний вес груза за один заход (т)?",
   "D": "число (можно с дробью)"
  },
  "P5": {
   "C": "А медианный вес? Сравни со средним: почему они так отличаются? (ответ себе в голове 🙂)",
   "D": "число"
  },
  "P6": {
   "C": "У скольких записей не заполнена задержка?",
   "D": "число"
  },
  "P7": {
   "C": "🪤 Сколько заходов в порт было в марте 2026?",
   "D": "число"
  },
  "P8": {
   "C": "Какой самый большой экипаж был среди заходов с рудой?",
   "D": "число"
  }
 },
 "Подсказки": {
  "P1": {
   "B": "COUNTA / СЧЁТЗ",
   "C": "COUNTA(диапазон) — считает непустые ячейки. Заголовок в диапазон не входит."
  },
  "P2": {
   "B": "COUNTIF / СЧЁТЕСЛИ",
   "C": "COUNTIF(диапазон, условие)"
  },
  "P3": {
   "B": "COUNTIFS / СЧЁТЕСЛИМН",
   "C": "COUNTIFS(диапазон1, условие1, диапазон2, условие2)"
  },
  "P4": {
   "B": "AVERAGE / СРЗНАЧ",
   "C": "AVERAGE(диапазон)"
  },
  "P5": {
   "B": "MEDIAN / МЕДИАНА",
   "C": "MEDIAN(диапазон). Подсказка к «почему»: отсортируй вес и посмотри на самые большие значения."
  },
  "P6": {
   "B": "COUNTBLANK / СЧИТАТЬПУСТОТЫ",
   "C": "COUNTBLANK(диапазон) — только по одному столбцу!"
  },
  "P7": {
   "B": "COUNTIFS + DATE / СЧЁТЕСЛИМН + ДАТА",
   "C": "Окно дат: \">=\"&DATE(год,месяц,день) и \"<\"&DATE(…следующий месяц…). Дата — НЕ внутри кавычек. DATE: год, месяц, день."
  },
  "P8": {
   "B": "MAXIFS / МАКСЕСЛИ (новая!)",
   "C": "MAXIFS(диапазон_максимума, диапазон_условия, условие) — как SUMIFS: «что считаем» стоит ПЕРВЫМ."
  }
 },
 "Решения": {
  "P1": {
   "B": "=COUNTA(Порт!$B$2:$B$151)"
  },
  "P2": {
   "B": "=COUNTIF(Порт!$C$2:$C$151,\"Драконий\")"
  },
  "P3": {
   "B": "=COUNTIFS(Порт!$C$2:$C$151,\"Туманный\",Порт!$D$2:$D$151,\"Шёлк\")"
  },
  "P4": {
   "B": "=AVERAGE(Порт!$E$2:$E$151)"
  },
  "P5": {
   "B": "=MEDIAN(Порт!$E$2:$E$151)"
  },
  "P6": {
   "B": "=COUNTBLANK(Порт!$G$2:$G$151)"
  },
  "P7": {
   "B": "=COUNTIFS(Порт!$A$2:$A$151,\">=\"&DATE(2026,3,1),Порт!$A$2:$A$151,\"<\"&DATE(2026,4,1))"
  },
  "P8": {
   "B": "=MAXIFS(Порт!$F$2:$F$151,Порт!$D$2:$D$151,\"Руда\")"
  }
 },
 "Ключ": {
  "P1": {
   "B": 150
  },
  "P2": {
   "B": 40
  },
  "P3": {
   "B": 4
  },
  "P4": {
   "B": 98.9
  },
  "P5": {
   "B": 83
  },
  "P6": {
   "B": 36
  },
  "P7": {
   "B": 23
  },
  "P8": {
   "B": 59
  }
 }
};

// Меню «Аэлория» в самой таблице: появляется после обновления страницы таблицы (F5).
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Аэлория')
    .addItem('Предпросмотр обновления', 'previewTrainer')
    .addItem('Обновить тексты', 'updateTrainer')
    .addToUi();
}

function previewTrainer() { runTrainerUpdate_(false); }
function updateTrainer() { runTrainerUpdate_(true); }

function runTrainerUpdate_(write) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = [];
  const missing = [];

  // 1. Тексты по номеру задания
  for (const sheetName in SYNC) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) { missing.push('лист «' + sheetName + '»'); continue; }
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
    const wanted = DATA[sheetName];
    for (const id in wanted) {
      const row = ids.indexOf(id) + 1;
      if (row < 2) { missing.push(sheetName + ': задание ' + id); continue; }
      for (const col in SYNC[sheetName]) {
        const cell = sh.getRange(col + row);
        const want = wanted[id][col];
        if (same_(cell.getValue(), want)) continue;
        log.push(sheetName + '!' + col + row + ' (' + id + ', ' + SYNC[sheetName][col] + ')');
        if (write) setText_(cell, want);
      }
    }
  }

  // 2. Переименованные заголовки (только строка 1, только если там старое имя)
  for (const [sheetName, oldName, newName] of RENAMES) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) { missing.push('лист «' + sheetName + '»'); continue; }
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    head.forEach((v, i) => {
      if (String(v).trim() !== oldName) return;
      log.push(sheetName + '!' + sh.getRange(1, i + 1).getA1Notation() + ': «' + oldName + '» → «' + newName + '»');
      if (!write) return;
      try { sh.getRange(1, i + 1).setValue(newName); }
      catch (e) { missing.push(sheetName + '!' + sh.getRange(1, i + 1).getA1Notation() +
        ': не смог переименовать (лист превращён в «Таблицу»?), впиши «' + newName + '» руками'); }
    });
  }

  const title = write ? 'Аэлория: обновление готово' : 'Аэлория: предпросмотр (ничего не изменено)';
  let msg = (log.length ? (write ? 'Изменено ячеек: ' : 'Будет изменено ячеек: ') + log.length + '\n\n' + log.join('\n')
                        : 'Всё уже актуально, менять нечего.');
  if (missing.length) msg += '\n\nНе нашёл (пропущено): ' + missing.join('; ');
  Logger.log(title + '\n' + msg);
  try { SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {}
}

function same_(have, want) {
  if (want === null || want === '') return have === '' || have === null;
  if (typeof want === 'number') return typeof have === 'number' && Math.abs(have - want) < 1e-9;
  return String(have) === String(want);
}

function setText_(cell, value) {
  if (value === null) { cell.setValue(''); return; }
  if (typeof value === 'number') { cell.setValue(value); return; }
  const s = String(value);
  // Текст, который начинается с = + - @, иначе станет формулой. Апостроф делает его текстом.
  cell.setValue(/^[=+\-@]/.test(s) ? "'" + s : s);
}
