
/**
 * GPP GROUP - API Pulizie (sola lettura)
 * Ospiti letti dalla PRIMA prenotazione BOOKING in arrivo
 * nella stessa casa, con arrivo uguale o successivo alla partenza OUT.
 */

const SPREADSHEET_ID = '1TBSElPao1PRat1NddN3PJMb7YujkqSvsq0P7WhluRXQ';
const SHEET_GID = 846080686;
const TIMEZONE = 'Europe/Rome';

const STAFF = {
  'mariana': { name: 'Mariana', property: 'TOKEN_MARIANA' },
  'andreea': { name: 'Andreea', property: 'TOKEN_ANDREEA' },
  'samira':  { name: 'Samira', property: 'TOKEN_SAMIRA' },
  'khadja':  { name: 'Khadja', property: 'TOKEN_KHADJA' }
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  const person = String(p.person || '').toLowerCase();
  const callback = String(p.callback || '');
  const staff = STAFF[person];

  let payload;

  try {
    if (!staff) throw new Error('Link non valido');

    const expected = PropertiesService.getScriptProperties()
      .getProperty(staff.property);

    if (!expected || !safeEqual(String(p.key || ''), expected)) {
      throw new Error('Accesso non autorizzato');
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheets().find(s => s.getSheetId() === SHEET_GID);

    if (!sheet) throw new Error('Scheda DIARIO non trovata');

    const values = sheet.getDataRange().getValues();

    if (values.length < 2) {
      payload = { ok: true, name: staff.name, tasks: [] };
    } else {
      const headers = values[0].map(v => norm(v));

      const ixGuests = headers.indexOf(norm('ospiti'));
      const ixArrival = headers.indexOf(norm('Data arrivo'));
      const ixDate = headers.indexOf(norm('Data partenza'));
      const ixHouse = headers.indexOf(norm('casa di...'));
      const ixCleaner = headers.indexOf(norm('cleaner'));

      if ([ixGuests, ixArrival, ixDate, ixHouse, ixCleaner].some(i => i < 0)) {
        throw new Error('Intestazioni richieste non trovate');
      }

      // Intervallo dei prossimi 30 giorni
      const todayKey = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
      const start = todayKey;
      const end = addDays(todayKey, 29);

      // Indicizza tutte le prenotazioni in ingresso per appartamento
      const bookingsByHouse = {};

      for (let i = 1; i < values.length; i++) {
        const row = values[i];

        // Le righe OUT non sono prenotazioni in ingresso
        if (norm(row[0]) !== 'booking') continue;

        const house = norm(row[ixHouse]);
        const arrival = parseSheetDate(row[ixArrival]);

        if (!house || !arrival) continue;

        if (!bookingsByHouse[house]) {
          bookingsByHouse[house] = [];
        }

        bookingsByHouse[house].push({
          arrival: arrival,
          guests: row[ixGuests]
        });
      }

      // Ordina gli ingressi per data di arrivo
      Object.keys(bookingsByHouse).forEach(house => {
        bookingsByHouse[house].sort((a, b) =>
          a.arrival.localeCompare(b.arrival)
        );
      });

      const tasks = [];

      // Legge le uscite assegnate alla collaboratrice
      for (let i = 1; i < values.length; i++) {
        const row = values[i];

        if (norm(row[0]) !== 'out') continue;
        if (norm(row[ixCleaner]) !== norm(person)) continue;

        const departure = parseSheetDate(row[ixDate]);

        if (!departure || departure < start || departure > end) continue;

        const houseName = String(row[ixHouse] || '').trim();
        const houseKey = norm(houseName);

        if (!houseKey) continue;

        // Cerca il primo ingresso utile nella stessa casa
        const bookings = bookingsByHouse[houseKey] || [];

        const nextBooking = bookings.find(b =>
          b.arrival >= departure
        );

        // Gli ospiti arrivano dalla riga BOOKING successiva
        let guests = '?';

        if (nextBooking) {
          const value = nextBooking.guests;

          if (value !== '' && value != null) {
            guests = String(value).replace(/\.0$/, '');
          }
        }

        tasks.push({
          date: departure,
          house: houseName,
          guests: guests
        });
      }

      tasks.sort((a, b) =>
        a.date.localeCompare(b.date) ||
        a.house.localeCompare(b.house)
      );

      payload = {
        ok: true,
        name: staff.name,
        tasks: tasks,
        from: start,
        to: end,
        updated: Utilities.formatDate(
          new Date(),
          TIMEZONE,
          "yyyy-MM-dd'T'HH:mm:ss"
        )
      };
    }

  } catch (err) {
    payload = {
      ok: false,
      error: err.message || 'Errore'
    };
  }

  const json = JSON.stringify(payload);

  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}


// Normalizza intestazioni e nomi delle case
function norm(v) {
  return String(v == null ? '' : v)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}


// Converte le date del foglio nel formato yyyy-MM-dd
function parseSheetDate(v) {
  if (v instanceof Date && !isNaN(v)) {
    return Utilities.formatDate(v, TIMEZONE, 'yyyy-MM-dd');
  }

  if (typeof v === 'string' && v.trim()) {
    const s = v.trim();

    // Formato gg/mm/aaaa, gg-mm-aaaa o gg.mm.aaaa
    let m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);

    if (m) {
      const day = Number(m[1]);
      const month = Number(m[2]);
      const year = Number(m[3]);

      const d = new Date(Date.UTC(year, month - 1, day));

      if (
        d.getUTCFullYear() === year &&
        d.getUTCMonth() === month - 1 &&
        d.getUTCDate() === day
      ) {
        return year + '-' +
          String(month).padStart(2, '0') + '-' +
          String(day).padStart(2, '0');
      }

      return null;
    }

    // Formato aaaa-mm-gg
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);

    if (m) {
      return m[1] + '-' +
        String(Number(m[2])).padStart(2, '0') + '-' +
        String(Number(m[3])).padStart(2, '0');
    }
  }

  return null;
}


// Aggiunge giorni senza problemi di fuso orario
function addDays(dateKey, days) {
  const parts = dateKey.split('-').map(Number);
  const d = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));

  d.setUTCDate(d.getUTCDate() + days);

  return d.toISOString().slice(0, 10);
}


// Confronto sicuro dei token
function safeEqual(a, b) {
  if (a.length !== b.length) return false;

  let out = 0;

  for (let i = 0; i < a.length; i++) {
    out |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }

  return out === 0;
}

