// Hogwarts-Quizze: Spielstatistik und Bestenliste.
// In Google Sheets: Erweiterungen > Apps Script, diesen Code einfügen, speichern,
// dann Bereitstellen > Neue Bereitstellung > Web-App (Ausführen als: ich, Zugriff: Jeder).

const SHEET = 'Runden';
const HEAD = ['Zeit', 'Runde', 'Spieler-ID', 'Name', 'Quiz', 'Board', 'Wertung', 'Punkte', 'Sekunden', 'Gewonnen', 'Bestenliste', 'Details', 'Version', 'Hilfen', 'Mit Hilfen', 'Haus'];
const LOW = 'weniger ist besser';

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(HEAD); s.setFrozenRows(1); }
  else if (s.getLastColumn() < HEAD.length) s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  return s;
}

// Text kürzen; führendes = + - @ entschärfen, damit nichts als Formel läuft
function clean_(x, n) {
  x = String(x == null ? '' : x).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n);
  return /^[=+\-@]/.test(x) ? "'" + x : x;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const s = sheet_();
    if (d.t === 'name') {
      // Spieler legt seinen Namen fest oder ändert ihn: gilt für alle seine Runden
      const n = s.getLastRow();
      if (n > 1) {
        const ids = s.getRange(2, 3, n - 1, 1).getValues(), names = s.getRange(2, 4, n - 1, 1).getValues();
        const name = clean_(d.name, 24);
        const houses = s.getRange(2, 16, n - 1, 1).getValues(), house = clean_(d.house, 12);
        for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(d.pid)) { names[i][0] = name; if (d.house !== undefined) houses[i][0] = house; }
        s.getRange(2, 4, n - 1, 1).setValues(names);
        s.getRange(2, 16, n - 1, 1).setValues(houses);
      }
    } else {
      s.appendRow([new Date(), clean_(d.rid, 24), clean_(d.pid, 24), clean_(d.name, 24), clean_(d.quiz, 80),
        clean_(d.board, 40), d.lower ? LOW : 'mehr ist besser', Number(d.score) || 0,
        Math.round(Number(d.sec) || 0), d.won ? 'ja' : 'nein', d.lb ? 'ja' : 'nein', clean_(d.details, 5000), clean_(d.v, 12), Number(d.helps) || 0, d.hm ? 'ja' : 'nein', clean_(d.house, 12)]);
    }
    CacheService.getScriptCache().remove('lb');
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

// Liefert pro Board die ganze Rangliste: bester Wert pro Name, unbenannte Runden als "Anonym"
// (bester Wert pro Spieler-ID, nur wenn dieser Spieler dort keinen Namen eingetragen hat).
// Rangfolge: Punkte, dann weniger Hilfen, dann ohne Hilfen vor mit Hilfen, dann schnellere Zeit
// Pro Spieler bleibt das beste Ergebnis ohne und das beste mit Hilfen erhalten (für den Filter).
function cmp_(low, x, y) { return (low ? x.s - y.s : y.s - x.s) || (x.h - y.h) || ((x.m ? 1 : 0) - (y.m ? 1 : 0)) || (x.t - y.t); }

function doGet(e) {
  const cache = CacheService.getScriptCache();
  let out = cache.get('lb');
  if (!out) {
    const v = sheet_().getDataRange().getValues();
    const B = {};
    const named = {}; // board|pid -> true
    for (let i = 1; i < v.length; i++) {
      const r = v[i];
      if (r[10] === 'ja' && String(r[3]).trim()) named[r[5] + '|' + r[2]] = true;
    }
    for (let i = 1; i < v.length; i++) {
      const r = v[i];
      if (r[10] !== 'ja') continue;
      const name = String(r[3]).trim();
      const board = r[5];
      if (!name && named[board + '|' + r[2]]) continue;
      const m = r[14] === 'ja';
      const key = (name ? 'n:' + name.toLowerCase() : 'p:' + r[2]) + (m ? '|h' : '');
      const low = r[6] === LOW;
      const b = B[board] = B[board] || { label: r[4], low: low, rows: {}, all: 0 };
      b.all++;
      const s = Number(r[7]), t = Number(r[8]), h = Number(r[13]) || 0, cur = b.rows[key];
      const e = { n: name || '', p: String(r[2]), s: s, h: h, m: m, t: t };
      if (!cur || cmp_(low, e, cur) < 0) b.rows[key] = e;
    }
    const res = {};
    for (const k in B) {
      const b = B[k], rows = Object.keys(b.rows).map(x => b.rows[x]);
      rows.sort((x, y) => cmp_(b.low, x, y));
      res[k] = { label: b.label, low: b.low, rounds: b.all, all: rows };
    }
    out = JSON.stringify(res);
    cache.put('lb', out, 60);
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}
