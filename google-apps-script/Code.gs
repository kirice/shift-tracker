const PROP_KEY = 'SHIFT_TRACKER_SHEET_ID';

function doGet(e) {
  const p = e && e.parameter ? e.parameter : {};
  const action = p.action || 'get';
  const callback = /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(p.callback || '') ? p.callback : '';
  let result;
  try {
    const payload = p.payload ? JSON.parse(p.payload) : {};
    result = handle_(action, payload);
  } catch (err) {
    result = { ok: false, error: String(err && err.message || err) };
  }
  const body = callback ? callback + '(' + JSON.stringify(result) + ');' : JSON.stringify(result);
  return ContentService.createTextOutput(body).setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function handle_(action, p) {
  const ss = getSpreadsheet_();
  if (action === 'init') return { ok: true, spreadsheetUrl: ss.getUrl(), data: readAll_(ss) };
  if (action === 'get') return { ok: true, spreadsheetUrl: ss.getUrl(), data: readAll_(ss) };
  if (action === 'saveStaff') {
    const sh = ss.getSheetByName('Сотрудники');
    const id = String(p.id || Utilities.getUuid());
    const rows = sh.getDataRange().getValues();
    let row = rows.findIndex((r, i) => i > 0 && String(r[0]) === id);
    const values = [id, String(p.name || '').trim(), Number(p.rate || 0), p.active !== false, new Date()];
    if (!values[1]) throw new Error('Укажите имя сотрудника');
    if (row < 0) sh.appendRow(values); else sh.getRange(row + 1, 1, 1, values.length).setValues([values]);
    const shiftSheet = ss.getSheetByName('Смены');
    const shiftRows = shiftSheet.getDataRange().getValues();
    for (let i = 1; i < shiftRows.length; i++) if (String(shiftRows[i][2]) === id) shiftSheet.getRange(i + 1, 4).setValue(values[1]);
    return { ok: true, data: readAll_(ss) };
  }
  if (action === 'deleteStaff') {
    const sh = ss.getSheetByName('Сотрудники');
    const rows = sh.getDataRange().getValues();
    const row = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(p.id));
    if (row > 0) sh.getRange(row + 1, 4).setValue(false);
    return { ok: true, data: readAll_(ss) };
  }
  if (action === 'saveShift') {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sh = ss.getSheetByName('Смены');
      const date = String(p.date || '');
      const staffId = String(p.staffId || '');
      const hours = Number(p.hours);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !staffId || !Number.isFinite(hours) || hours <= 0) throw new Error('Проверьте дату и часы');
      const rows = sh.getDataRange().getValues();
      const sameEmployee = rows.slice(1).some(r => String(r[1]) === date && String(r[2]) === staffId && String(r[0]) !== String(p.id || ''));
      if (sameEmployee) throw new Error('У этого сотрудника уже есть смена на выбранную дату');
      const others = rows.slice(1).filter(r => String(r[1]) === date && String(r[0]) !== String(p.id || ''));
      const used = others.reduce((s, r) => s + Number(r[4] || 0), 0);
      if (used + hours > 52) throw new Error('Дневной лимит 52 часа будет превышен');
      const id = String(p.id || Utilities.getUuid());
      const idx = rows.findIndex((r, i) => i > 0 && String(r[0]) === id);
      const values = [id, date, staffId, String(p.name || ''), hours, new Date()];
      if (idx < 0) sh.appendRow(values); else sh.getRange(idx + 1, 1, 1, values.length).setValues([values]);
      return { ok: true, data: readAll_(ss) };
    } finally { lock.releaseLock(); }
  }
  if (action === 'deleteShift') {
    const sh = ss.getSheetByName('Смены');
    const rows = sh.getDataRange().getValues();
    const idx = rows.findIndex((r, i) => i > 0 && String(r[0]) === String(p.id));
    if (idx > 0) sh.deleteRow(idx + 1);
    return { ok: true, data: readAll_(ss) };
  }
  if (action === 'import') {
    const current = readAll_(ss);
    if (current.staff.length || current.shifts.length) throw new Error('В общей таблице уже есть данные. Импорт остановлен, чтобы ничего не перезаписать.');
    const staff = Array.isArray(p.staff) ? p.staff : [];
    const records = p.records && typeof p.records === 'object' ? p.records : {};
    const shStaff = ss.getSheetByName('Сотрудники');
    const shShifts = ss.getSheetByName('Смены');
    const ids = {};
    staff.forEach(name => {
      const id = Utilities.getUuid(); ids[name] = id;
      shStaff.appendRow([id, String(name), 0, true, new Date()]);
    });
    Object.keys(records).sort().forEach(date => {
      (records[date] || []).forEach(entry => {
        if (!ids[entry.name]) { const id = Utilities.getUuid(); ids[entry.name] = id; shStaff.appendRow([id, String(entry.name), 0, true, new Date()]); }
        shShifts.appendRow([Utilities.getUuid(), date, ids[entry.name], String(entry.name), Number(entry.hours), new Date()]);
      });
    });
    return { ok: true, imported: true, data: readAll_(ss) };
  }
  throw new Error('Неизвестная команда');
}

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(PROP_KEY);
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { id = null; }
  }
  if (!id) {
    ss = SpreadsheetApp.create('Shift Tracker — кофейня');
    props.setProperty(PROP_KEY, ss.getId());
    const staff = ss.getSheets()[0];
    staff.setName('Сотрудники');
    staff.appendRow(['ID', 'Имя', 'Ставка за час', 'Активен', 'Обновлено']);
    const shifts = ss.insertSheet('Смены');
    shifts.getRange('B:B').setNumberFormat('@');
    shifts.appendRow(['ID', 'Дата', 'ID сотрудника', 'Имя', 'Часы', 'Обновлено']);
    staff.setFrozenRows(1); shifts.setFrozenRows(1);
    staff.getRange('C:C').setNumberFormat('0.00');
    shifts.getRange('E:E').setNumberFormat('0.0');
  }
  return ss;
}

function readAll_(ss) {
  const staffRows = ss.getSheetByName('Сотрудники').getDataRange().getValues().slice(1);
  const shiftRows = ss.getSheetByName('Смены').getDataRange().getValues().slice(1);
  return {
    staff: staffRows.filter(r => r[0]).map(r => ({ id: String(r[0]), name: String(r[1]), rate: Number(r[2] || 0), active: r[3] !== false })),
    shifts: shiftRows.filter(r => r[0]).map(r => ({ id: String(r[0]), date: (typeof r[1] === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(r[1])) ? r[1] : Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), 'yyyy-MM-dd'), staffId: String(r[2]), name: String(r[3]), hours: Number(r[4] || 0) }))
  };
}