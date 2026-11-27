/* Google Apps Script backend. Bind to your Google Sheet (Extensions > Apps Script). */
const ADMIN_KEY = 'change-this-admin-key', NEG = 0.25, SALT = 'dav#exam#salt';
const S = () => SpreadsheetApp.getActiveSpreadsheet(), sh = n => S().getSheetByName(n);
const HASH = p => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, p + SALT).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
const shuf = a => { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };
const pub = d => ({ id: d[0], name: d[1], cls: d[2], sec: d[3], school: d[4], mobile: d[5], email: d[6], t: d[7], photo: d[8] });
const T = v => String(v).trim();

function setup() { // Run once: creates the 3 sheets with headers + sample questions
  const mk = (n, h, rows) => { let s = sh(n) || S().insertSheet(n); s.clear(); s.appendRow(h); s.setFrozenRows(1); if (rows) s.getRange(2, 1, rows.length, h.length).setValues(rows); return s; };
  mk('Students', ['Id','Name','Class','Section','School','Mobile','Email','PassHash','Photo','Created']).getRange('F:F').setNumberFormat('@');
  mk('Results', ['Date','StudentId','Name','Class','Subject','Chapter','Total','Attempted','Correct','Wrong','Negative','Score','Percent']);
  mk('Questions', ['Class','Subject','Chapter','Question','OptionA','OptionB','OptionC','OptionD','Answer'], [
    ['8','Science','Light','Which phenomenon causes a rainbow?','Reflection only','Dispersion of light','Absorption','Diffraction','B'],
    ['8','Maths','Squares and Roots','The square root of 144 is','10','11','12','14','C']]).getRange('A:C').setNumberFormat('@');
}

function doPost(e) {
  let out;
  try { const r = JSON.parse(e.postData.contents); if (!H[r.a]) throw new Error('Bad request'); out = H[r.a](r); }
  catch (err) { out = { ok: 0, msg: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('Exam API running'); }

function user(r) {
  const d = sh('Students').getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (T(d[i][0]) === T(r.id) && d[i][7] === r.t) return { row: i + 1, d: d[i] };
  throw new Error('Session expired. Please login again.');
}

const H = {
  register(r) {
    const s = sh('Students'), d = s.getDataRange().getValues();
    if (d.slice(1).some(x => T(x[5]) === T(r.mobile))) throw new Error('Mobile already registered');
    const row = ['S' + Date.now(), T(r.name), T(r.cls), T(r.sec), r.school, T(r.mobile), T(r.email), HASH(r.pass), '', new Date()];
    s.appendRow(row); return { ok: 1, u: pub(row) };
  },
  login(r) {
    const d = sh('Students').getDataRange().getValues();
    const x = d.slice(1).find(x => T(x[5]) === T(r.mobile) && x[7] === HASH(r.pass));
    if (!x) throw new Error('Invalid mobile or password'); return { ok: 1, u: pub(x) };
  },
  photo(r) { const u = user(r); sh('Students').getRange(u.row, 9).setValue(r.p); return { ok: 1 }; },
  meta(r) {
    user(r); const d = sh('Questions').getDataRange().getValues().slice(1).filter(x => x[3]);
    return { ok: 1, m: [...new Set(d.map(x => JSON.stringify([T(x[0]), T(x[1]), T(x[2])])))].map(JSON.parse) };
  },
  start(r) {
    user(r); const d = sh('Questions').getDataRange().getValues(), L = [];
    for (let i = 1; i < d.length; i++) if (T(d[i][0]) === T(r.c) && T(d[i][1]) === T(r.s) && T(d[i][2]) === T(r.ch) && d[i][3]) L.push(i + 1);
    const q = shuf(L).slice(0, Math.min(+r.n || 40, 60)).map(n => { const x = d[n - 1];
      return { id: n, q: x[3], o: shuf([['A', x[4]], ['B', x[5]], ['C', x[6]], ['D', x[7]]].filter(o => T(o[1]))) }; });
    return { ok: 1, q };
  },
  submit(r) {
    const u = user(r), d = sh('Questions').getDataRange().getValues(); let c = 0, w = 0, a = 0;
    r.ids.forEach(id => { const k = r.ans[id]; if (!k || !d[id - 1]) return; a++; T(d[id - 1][8]).toUpperCase() === k ? c++ : w++; });
    const n = r.ids.length, sc = c - (r.neg ? NEG * w : 0), p = n ? Math.max(0, sc) / n * 100 : 0;
    sh('Results').appendRow([new Date(), u.d[0], u.d[1], r.c, r.s, r.ch, n, a, c, w, r.neg ? 'Yes' : 'No', sc, p]);
    return { ok: 1, total: n, attempted: a, correct: c, wrong: w, score: sc, percent: p };
  },
  results(r) {
    const u = user(r), d = sh('Results').getDataRange().getValues().slice(1).filter(x => T(x[1]) === T(u.d[0]));
    return { ok: 1, r: d.reverse().map(x => [new Date(x[0]).toISOString(), x[1], x[4], x[5], x[6], x[7], x[8], x[9], x[10], x[11], x[12]]) };
  },
  import(r) {
    if (r.k !== ADMIN_KEY) throw new Error('Wrong admin key');
    const s = sh('Questions'); if (r.rp && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 9).clearContent();
    const rows = r.rows.map(x => { x = x.slice(0, 9); while (x.length < 9) x.push(''); x[8] = T(x[8]).toUpperCase(); return x; });
    s.getRange(s.getLastRow() + 1, 1, rows.length, 9).setValues(rows); return { ok: 1 };
  }
};
