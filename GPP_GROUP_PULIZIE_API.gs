/** GPP GROUP - API Pulizie (sola lettura)
 * Collega questa Web App al foglio DIARIO.
 * Configura in Proprietà script le chiavi TOKEN_MARIANA, TOKEN_ANDREEA,
 * TOKEN_SAMIRA, TOKEN_KHADJA. I valori sono segreti e NON vanno inseriti nell'HTML.
 */
const SPREADSHEET_ID = '1TBSElPao1PRat1NddN3PJMb7YujkqSvsq0P7WhluRXQ';
const SHEET_GID = 846080686;
const TIMEZONE = 'Europe/Rome';
const STAFF = {
  'mariana': { name: 'Mariana', property: 'TOKEN_MARIANA' },
  'andreea': { name: 'Andreea', property: 'TOKEN_ANDREEA' },
  'samira':  { name: 'Samira',  property: 'TOKEN_SAMIRA' },
  'khadja':  { name: 'Khadja',  property: 'TOKEN_KHADJA' }
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  const person = String(p.person || '').toLowerCase();
  const callback = String(p.callback || '');
  const staff = STAFF[person];
  let payload;
  try {
    if (!staff) throw new Error('Link non valido');
    const expected = PropertiesService.getScriptProperties().getProperty(staff.property);
    if (!expected || !safeEqual(String(p.key || ''), expected)) throw new Error('Accesso non autorizzato');

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheets().find(s => s.getSheetId() === SHEET_GID);
    if (!sheet) throw new Error('Scheda DIARIO non trovata');
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) {
      payload = { ok: true, name: staff.name, tasks: [] };
    } else {
      const headers = values[0].map(v => norm(v));
      const ixDate = headers.indexOf(norm('Data partenza'));
      const ixHouse = headers.indexOf(norm('casa di...'));
      const ixGuests = headers.indexOf(norm('ospiti'));
      const ixCleaner = headers.indexOf(norm('cleaner'));
      if ([ixDate, ixHouse, ixGuests, ixCleaner].some(i => i < 0)) throw new Error('Intestazioni richieste non trovate');
      const today = new Date();
      const start = new Date(Utilities.formatDate(today, TIMEZONE, 'yyyy-MM-dd') + 'T00:00:00');
      const end = new Date(start); end.setDate(end.getDate() + 29);
      const tasks = [];
      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        if (norm(row[ixCleaner]) !== person) continue;
        const d = parseSheetDate(row[ixDate]);
        if (!d || d < start || d > end) continue;
        const house = String(row[ixHouse] || '').trim();
        if (!house) continue;
        const guests = row[ixGuests];
        tasks.push({ date: Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd'), house: house,
          guests: guests === '' || guests == null ? '?' : String(guests).replace(/\\.0$/, '') });
      }
      tasks.sort((a,b) => a.date.localeCompare(b.date) || a.house.localeCompare(b.house));
      payload = { ok: true, name: staff.name, tasks: tasks,
        from: Utilities.formatDate(start, TIMEZONE, 'yyyy-MM-dd'),
        to: Utilities.formatDate(end, TIMEZONE, 'yyyy-MM-dd'),
        updated: Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss") };
    }
  } catch (err) {
    payload = { ok: false, error: err.message || 'Errore' };
  }
  const json = JSON.stringify(payload);
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function norm(v) {
  return String(v == null ? '' : v).toLowerCase().normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, '');
}
function parseSheetDate(v) {
  if (v instanceof Date && !isNaN(v)) return new Date(Utilities.formatDate(v, TIMEZONE, 'yyyy-MM-dd') + 'T00:00:00');
  if (typeof v === 'string' && v.trim()) {
    const m = v.trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
    if (m) return new Date(Number(m[3]), Number(m[2])-1, Number(m[1]));
    const d = new Date(v); if (!isNaN(d)) return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }
  return null;
}
function safeEqual(a, b) {
  if (a.length !== b.length) return false;
  let out = 0; for (let i = 0; i < a.length; i++) out |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return out === 0;
}
