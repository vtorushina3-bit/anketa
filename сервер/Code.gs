/**
 * Сервер онлайн-анкеты v4 (Google Apps Script).
 * Принимает ответы со страницы анкеты и:
 *  - сохраняет их в Google Таблицу (одна строка на заказчика; повторная отправка обновляет строку);
 *  - кладёт голосовые ответы в папку на Google Диске;
 *  - отправляет письмо дизайнеру и копию ответов заказчику со ссылкой «дополнить анкету».
 * Все данные остаются в вашем Google-аккаунте.
 *
 * Установка — см. «Инструкция.txt» в папке «Онлайн-анкета v4».
 */

// Куда присылать уведомления. Пусто — на почту владельца этого скрипта (вашу).
const NOTIFY_EMAIL = '';
// Подпись в письмах заказчику
const STUDIO_NAME = 'Дизайн-проект интерьера';

const SHEET_NAME = 'Ответы';
const VOICE_FOLDER = 'Голосовые ответы (онлайн-анкета v4)';
const FIXED = ['Номер анкеты', 'Обновлено', 'Статус', 'Голосовые', '_данные'];

/** Запустите один раз вручную: создаст таблицу и папку и попросит разрешения. */
function setup() {
  const ss = getSs_();
  getFolder_();
  MailApp.getRemainingDailyQuota();
  Logger.log('ГОТОВО. Таблица с ответами: ' + ss.getUrl());
  Logger.log('Письма будут приходить на: ' + ownerEmail_());
  Logger.log('Теперь: «Начать развёртывание» → «Новое развёртывание» → Веб-приложение (см. инструкцию).');
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'load') return json_(load_(String(p.id || '')));
  return ContentService.createTextOutput('Сервер онлайн-анкеты работает.');
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  if (!/^[a-z0-9]{8,40}$/.test(String(d.id || ''))) return json_({ ok: false, error: 'bad id' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.action === 'voice') return json_(saveVoice_(d));
    if (d.action === 'submit') return json_(submit_(d));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- голосовые
function saveVoice_(d) {
  const data = Utilities.base64Decode(String(d.data || ''));
  if (data.length > 40 * 1024 * 1024) return { ok: false, error: 'файл слишком большой' };
  const root = getFolder_();
  const sub = subfolder_(root, d.id, d.name);
  const fname = safe_(String(d.key || 'ответ')).slice(0, 80) + ' ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm') + '.' + safe_(String(d.ext || 'webm'));
  const file = sub.createFile(Utilities.newBlob(data, String(d.mime || 'audio/webm'), fname));
  return { ok: true, url: file.getUrl() };
}

function subfolder_(root, id, name) {
  const it = root.getFolders();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(id) >= 0) return f;
  }
  return root.createFolder((safe_(String(name || '')) || 'Заказчик') + ' — ' + id);
}

// ---------------------------------------------------------------- ответы
function submit_(d) {
  const sh = getSs_().getSheetByName(SHEET_NAME);
  const rows = Array.isArray(d.rows) ? d.rows : [];
  // заголовки: фиксированные + вопросы; новые вопросы дописываются справа
  let headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const add = [];
  rows.forEach(r => { const h = String(r[1]); if (headers.indexOf(h) < 0 && add.indexOf(h) < 0) add.push(h); });
  if (add.length) {
    sh.getRange(1, headers.length + 1, 1, add.length).setValues([add]).setFontWeight('bold');
    headers = headers.concat(add);
  }
  // строка этого заказчика
  const n = sh.getLastRow();
  let rowIdx = -1;
  if (n > 1) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === d.id) { rowIdx = i + 2; break; }
  }
  const isNew = rowIdx < 0;
  if (isNew) rowIdx = n + 1;
  const line = rowIdx <= n ? sh.getRange(rowIdx, 1, 1, headers.length).getValues()[0] : headers.map(() => '');
  while (line.length < headers.length) line.push('');
  const voices = rows.filter(r => /голосовой ответ$/.test(r[1]) && /^https?:/.test(String(r[2]))).map(r => r[2]);
  line[0] = d.id;
  line[1] = new Date();
  line[2] = d.status === 'полностью' ? 'Заполнена полностью' : 'Заполнена частично';
  line[3] = voices.length ? voices.length + ' шт. — ' + getFolder_().getUrl() : '';
  line[4] = String(d.raw || '').slice(0, 49000);
  rows.forEach(r => { line[headers.indexOf(String(r[1]))] = String(r[2] == null ? '' : r[2]).slice(0, 49000); });
  // текст, похожий на формулу, не должен считаться формулой
  for (let i = 5; i < line.length; i++) if (/^[=+\-@]/.test(String(line[i]))) line[i] = "'" + line[i];
  sh.getRange(rowIdx, 1, 1, headers.length).setValues([line]);

  sendMails_(d, rows, isNew, sh.getParent().getUrl());
  return { ok: true };
}

function load_(id) {
  if (!/^[a-z0-9]{8,40}$/.test(id)) return { ok: false };
  const sh = getSs_().getSheetByName(SHEET_NAME);
  const n = sh.getLastRow();
  if (n < 2) return { ok: false };
  const vals = sh.getRange(2, 1, n - 1, 5).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]) === id) return { ok: true, raw: String(vals[i][4] || '{}') };
  return { ok: false };
}

// ---------------------------------------------------------------- письма
function sendMails_(d, rows, isNew, sheetUrl) {
  const name = String(d.name || 'Заказчик');
  const status = d.status === 'полностью' ? 'заполнена полностью' : 'заполнена частично';
  const table = htmlAnswers_(rows);
  const owner = NOTIFY_EMAIL || ownerEmail_();

  // дизайнеру
  const toOwner = {
    to: owner,
    subject: (isNew ? 'Новая анкета: ' : 'Анкета обновлена: ') + name + ' (' + status + ')',
    htmlBody: '<p><b>' + esc_(name) + '</b> — анкета ' + status + '.</p>' +
      '<p><a href="' + sheetUrl + '">Таблица с ответами</a>' +
      (rows.some(r => /голосовой ответ$/.test(r[1])) ? ' · <a href="' + getFolder_().getUrl() + '">Голосовые ответы</a>' : '') + '</p>' + table,
    name: 'Онлайн-анкета',
  };
  if (isEmail_(d.email)) toOwner.replyTo = d.email;   // «Ответить» в письме — сразу заказчику
  MailApp.sendEmail(toOwner);

  // заказчику — копия
  if (isEmail_(d.email)) {
    MailApp.sendEmail({
      to: d.email,
      subject: 'Ваши ответы: опросный лист — ' + STUDIO_NAME,
      htmlBody: '<p>Здравствуйте, ' + esc_(name) + '!</p>' +
        '<p>Спасибо, анкета получена. Ниже — копия ваших ответов.</p>' +
        '<p>Дополнить или изменить ответы можно по ссылке: <a href="' + esc_(d.link) + '">' + esc_(d.link) + '</a><br>' +
        '<small>Ссылка личная — не пересылайте её посторонним.</small></p>' +
        table.replace(/<a [^>]*>Голосовой ответ<\/a>/g, 'голосовой ответ записан') +
        '<p>Дизайнер свяжется с вами, чтобы обсудить ответы и назначить выезд на обмеры.<br>' + esc_(STUDIO_NAME) + '</p>',
      replyTo: owner,
      name: STUDIO_NAME,
    });
  }
}

function htmlAnswers_(rows) {
  let html = '', sec = '';
  rows.forEach(r => {
    const v = String(r[2] == null ? '' : r[2]);
    if (!v) return;
    if (r[0] !== sec) {
      if (sec) html += '</table>';
      sec = r[0];
      html += '<h3 style="font-family:Arial;margin:18px 0 6px">' + esc_(sec) + '</h3><table cellpadding="5" style="border-collapse:collapse;font-family:Arial;font-size:14px">';
    }
    const val = /^https?:\/\//.test(v) ? '<a href="' + esc_(v) + '">Голосовой ответ</a>' : esc_(v).replace(/\n/g, '<br>');
    html += '<tr><td style="border-bottom:1px solid #eee;color:#777;vertical-align:top;width:40%">' + esc_(r[1]) +
      '</td><td style="border-bottom:1px solid #eee">' + val + '</td></tr>';
  });
  return html + (sec ? '</table>' : '');
}

// ---------------------------------------------------------------- помощники
function getSs_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('Ответы — онлайн-анкета v4');
  const sh = ss.getSheets()[0];
  sh.setName(SHEET_NAME);
  sh.getRange(1, 1, 1, FIXED.length).setValues([FIXED]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  sh.hideColumns(5);   // служебная колонка для «дополнить анкету»
  props.setProperty('SS_ID', ss.getId());
  return ss;
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(VOICE_FOLDER);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function ownerEmail_() { return Session.getEffectiveUser().getEmail(); }
function isEmail_(s) { return /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(String(s || '')); }
function safe_(s) { return s.replace(/[\\\/:*?"<>|\n\r]+/g, ' ').trim(); }
function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
