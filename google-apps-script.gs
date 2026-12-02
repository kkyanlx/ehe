/**
 * Приём ответов с сайта-приглашения в Google Таблицу.
 * Вставьте этот код целиком в Расширения → Apps Script (см. ИНСТРУКЦИЯ.md).
 *
 * Лист «Хоруйдар»: Время | Имя | Ответ | Сколько с ним | Всего человек | id
 * Справа сводка: сколько всего придёт, сколько ответили, сколько не придут.
 * Если человек меняет ответ с того же телефона — его строка обновляется, а не дублируется.
 */
const SHEET_NAME = 'Хоруйдар';
const HEAD = ['Время', 'Имя', 'Ответ', 'Сколько с ним', 'Всего человек', 'id'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    let name = String(d.name || '').replace(/\s+/g, ' ').trim().slice(0, 120);
    if (!name) return json_({ ok: false, error: 'name' });
    if (/^[=+\-@]/.test(name)) name = "'" + name;          // защита от формул в ячейке
    const coming = d.coming === 'yes' || d.coming === true;
    const extra = coming ? Math.max(0, Math.min(20, parseInt(d.extra, 10) || 0)) : 0;
    const total = coming ? 1 + extra : 0;
    const id = String(d.id || '').slice(0, 64);
    const row = [new Date(), name, coming ? 'Кэлэр' : 'Кэлбэт', extra, total, id];

    const sh = sheet_();
    // последняя заполненная строка по столбцу «Имя» (блок «Итого» справа не мешает)
    const colB = sh.getRange('B:B').getValues();
    let last = colB.length;
    while (last > 1 && colB[last - 1][0] === '') last--;
    let target = 0;
    if (id && last > 1) {
      const ids = sh.getRange(2, 6, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) { target = i + 2; break; }
    }
    sh.getRange(target || last + 1, 1, 1, HEAD.length).setValues([row]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Открыв адрес скрипта в браузере, увидите «ok» — значит, развёрнуто правильно.
function doGet() {
  sheet_();
  return ContentService.createTextOutput('ok');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (sh) return sh;
  sh = ss.insertSheet(SHEET_NAME, 0);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#244230').setFontColor('#f3ecdc');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 240); sh.setColumnWidth(6, 60);
  sh.getRange('A2:A').setNumberFormat('dd.MM HH:mm');
  sh.hideColumns(6);
  // сводка
  sh.getRange('H1:I1').setValues([['Итого', '']]).setFontWeight('bold');
  sh.getRange('H2:H5').setValues([['Придут, всего человек'], ['Ответили «Кэлэр»'], ['Ответили «Кэлбэт»'], ['Всего ответов']]);
  // setFormulas понимает английскую запись с запятыми при любом языке таблицы
  sh.getRange('I2:I5').setFormulas([['=SUM(E2:E)'], ['=COUNTIF(C2:C,"Кэлэр")'], ['=COUNTIF(C2:C,"Кэлбэт")'], ['=COUNTA(B2:B)']]);
  sh.getRange('I2').setFontWeight('bold').setFontSize(14);
  sh.setColumnWidth(8, 200);
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Можно запустить вручную (кнопка ▶ «Выполнить» с выбранной функцией setup),
// чтобы сразу создать лист и выдать разрешения.
function setup() { sheet_(); }
