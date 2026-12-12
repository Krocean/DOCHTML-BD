// Tests of the script every page gets (scripts/js/word-bridge.js), with stand-ins for the browser and for Word.
// Node.js alone, no packages:   node tests/js/run.js
// Two worlds are played through: a page in Word for Windows (a WebView2 that answers) and a page in a browser
// (Word for Mac opens it there; the values of the document come as a script).
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const US = '\x1f', RS = '\x1e';
const code = fs.readFileSync(path.join(__dirname, '..', '..', 'scripts', 'js', 'word-bridge.js'), 'utf8');
let fails = 0, count = 0;
function check(name, ok, detail) {
  count++;
  if (ok) { console.log('  ok    ' + name); } else { fails++; console.log('  FAIL  ' + name + (detail !== undefined ? '   ' + JSON.stringify(detail) : '')); }
}
const tick = () => new Promise((r) => setTimeout(r, 5));

// A window with as much of a browser as the script touches.
function makeWindow(opts) {
  const styles = {};
  const listeners = {};
  const doc = {
    readyState: 'complete',
    documentElement: { style: { setProperty(k, v) { styles[k] = v; } }, hasAttribute() { return false; } },
    body: { hasAttribute() { return false; }, scrollHeight: 300, offsetHeight: 300, getBoundingClientRect() { return { bottom: 300 }; } },
    head: { appendChild() {} },
    currentScript: null,
    visibilityState: 'visible',
    activeElement: null,
    querySelectorAll() { return []; },
    addEventListener() {},
    createElement() { return { remove() {}, appendChild() {}, style: {} }; }
  };
  const win = {
    document: doc,
    location: { pathname: '/index.html' },
    localStorage: { map: {}, setItem(k, v) { this.map[k] = String(v); }, getItem(k) { return k in this.map ? this.map[k] : null; } },
    addEventListener(n, f) { (listeners[n] = listeners[n] || []).push(f); },
    dispatchEvent() {},
    setTimeout, clearTimeout, setInterval() { return 0; }, Promise, JSON, Math, Date, parseInt, parseFloat, String, Number, Array, Object, Error,
    Event: function () {}
  };
  win.window = win;
  win.top = win;
  win.self = win;
  const sent = [];
  let onMessage = null;
  if (opts.live) {
    win.chrome = { webview: { postMessage(m) { sent.push(m); }, addEventListener(n, f) { if (n === 'message') { onMessage = f; } } } };
    win.__dochtml = opts.boot;
  } else if (opts.snapshot) {
    win.__dochtml_snapshot = opts.snapshot;
  }
  vm.runInNewContext(code, win, { filename: 'word-bridge.js' });
  return { win, word: win.word, sent, styles, post(m) { onMessage({ data: m }); } };
}
function parse(m) {
  const k = m.indexOf('\n');
  return { cmd: m.slice(0, k), args: m.slice(k + 1).split(US) };
}

(async function () {
  // ------------------------------------------------------------------ in Word for Windows
  console.log('a page in Word for Windows');
  const theme = { font: 'Calibri', fontEA: 'Malgun Gothic', size: 11, color: '#000000', accents: ['#111111', '#222222'], link: '#0563c1' };
  const L = makeWindow({ live: true, boot: { live: true, n: 2, ver: '0.1.0', mode: 'canvas', doc: { name: 'report.docm' }, theme: theme } });
  const w = L.word;
  check('the page knows it runs in the document', w.live === true && w.page === 2 && w.version === '0.1.0' && w.doc.name === 'report.docm');
  check('the look of the document is there as CSS variables', L.styles['--word-font'] === '"Calibri", "Malgun Gothic", sans-serif' && L.styles['--word-font-size'] === '11pt' && L.styles['--word-accent-2'] === '#222222' && L.styles['--word-accent-6'] === '#808080', L.styles);

  let got;
  const p1 = w.get('customer').then((v) => { got = v; });
  let m = parse(L.sent[L.sent.length - 1]);
  check('get asks Word', m.cmd === 'wd.get' && m.args[1] === 'customer', m);
  L.post('r' + US + m.args[0] + US + '1' + US + '1' + US + 'Contoso');
  await p1;
  check('and gets the value', got === 'Contoso', got);
  const p2 = w.get('nothing').then((v) => { got = v; });
  m = parse(L.sent[L.sent.length - 1]);
  L.post('r' + US + m.args[0] + US + '1' + US + '0');
  await p2;
  check('a thing the document does not have is null', got === null, got);

  let err = null;
  const p3 = w.set('approved', true).catch((e) => { err = e; });
  m = parse(L.sent[L.sent.length - 1]);
  check('set sends true as "true"', m.cmd === 'wd.set' && m.args[1] === 'approved' && m.args[2] === 'true', m);
  L.post('r' + US + m.args[0] + US + '0' + US + 'this part of the document is protected');
  await p3;
  check('a write Word refused is an error with its reason', err && /protected/.test(err.message), err && err.message);

  // one look of Word for a thing, however many parts of the page follow it
  const seenA = [], seenB = [];
  const before = L.sent.length;
  const stopA = w.watch('total', (v) => seenA.push(v));
  const stopB = w.watch('total', (v) => seenB.push(v));
  const asked = L.sent.slice(before).map(parse).filter((x) => x.cmd === 'wd.watch');
  check('two watchers of one thing are one watch in Word', asked.length === 1 && asked[0].args[1] === 'v' && asked[0].args[2] === 'total', asked);
  const id = asked[0].args[0];
  L.post('w' + US + id + US + '1' + US + '1200');
  check('both are told', seenA.join() === '1200' && seenB.join() === '1200', [seenA, seenB]);
  L.post('w' + US + id + US + '1' + US + '1200');
  check('the same value again is not told twice', seenA.length === 1);
  const seenC = [];
  w.watch('total', (v) => seenC.push(v));
  await tick();
  check('a later watcher gets the value Word already gave', seenC.join() === '1200' && L.sent.slice(before).map(parse).filter((x) => x.cmd === 'wd.watch').length === 1, seenC);
  stopA();
  check('one watcher less: Word still looks', L.sent.slice(before).map(parse).filter((x) => x.cmd === 'wd.unwatch').length === 0);
  stopB();
  L.post('w' + US + id + US + '1' + US + '1300');
  check('the others are still told', seenC.join() === '1200,1300' && seenA.length === 1, seenC);

  let rows = null;
  w.watchTable('sales', (r) => { rows = r; });
  m = parse(L.sent[L.sent.length - 1]);
  L.post('w' + US + m.args[0] + US + '1' + US + ['Quarter' + US + 'Revenue', 'Q1' + US + '1200'].join(RS));
  check('a table arrives as rows of cells', rows && rows.length === 2 && rows[1][1] === '1200', rows);
  let heads = null;
  w.watchHeadings((h) => { heads = h; });
  m = parse(L.sent[L.sent.length - 1]);
  L.post('w' + US + m.args[0] + US + ['1' + US + 'Report', '2' + US + 'Sales'].join(RS));
  check('headings arrive with level, text and number', heads && heads.length === 2 && heads[1].level === 2 && heads[1].text === 'Sales' && heads[1].index === 2, heads);
  let st = null;
  w.watchStats((s) => { st = s; });
  m = parse(L.sent[L.sent.length - 1]);
  L.post('w' + US + m.args[0] + US + ['402', '2100', '2500', '20', '3'].join(US));
  check('the numbers of the document', st && st.words === 402 && st.pages === 3 && st.paragraphs === 20, st);

  w.goto({ heading: 3 });
  m = parse(L.sent[L.sent.length - 1]);
  check('goto a heading', m.cmd === 'wd.goto' && m.args[1] === 'heading:3', m);
  w.goto({ bookmark: 'total' });
  check('goto a bookmark', parse(L.sent[L.sent.length - 1]).args[1] === 'bm:total');
  w.insert({ table: [['a', 'b'], ['1', '2']], id: 'summary' });
  m = parse(L.sent[L.sent.length - 1]);
  check('insert a table', m.cmd === 'wd.insert' && m.args[1] === 'table' && m.args[2] === 'below' && m.args[3] === 'summary', m);
  w.insert({ text: 'two\nlines', at: 'end', style: 'Quote' });
  m = parse(L.sent[L.sent.length - 1]);
  check('insert text at the end with a style', m.args[1] === 'text' && m.args[2] === 'end' && m.args[4] === 'Quote' && m.args[5] === 'two\nlines', m);
  w.setCell('sales', 2, 3, 'x' + US + 'y');
  m = parse(L.sent[L.sent.length - 1]);
  check('a cell, row and column from 1', m.cmd === 'wd.setcell' && m.args[2] === '2' && m.args[3] === '3', m);
  w.resize(412.4);
  check('resize asks for whole CSS px', parse(L.sent[L.sent.length - 1]).args[1] === '412');
  w.saveState({ step: 2 });
  m = parse(L.sent[L.sent.length - 1]);
  check('the state of a page goes into the document', m.cmd === 'wd.state' && m.args[1] === '{"step":2}' && w.loadState().step === 2, m);
  let shown = 0, hidden = 0;
  w.onShow(() => shown++);
  w.onHide(() => hidden++);
  L.post('vis' + US + '0');
  L.post('vis' + US + '1');
  check('the page is told when it goes out of sight and comes back', hidden === 1 && shown === 1 && w.visible === true);
  check('what the page read is remembered for a browser', w.__used().indexOf('v|customer') >= 0 && w.__used().indexOf('t|sales') >= 0 && w.__used().indexOf('h') >= 0 && w.__used().indexOf('s') >= 0, w.__used());

  // ------------------------------------------------------------------ in a browser (Word for Mac)
  console.log('a page in a browser (the way of Word for Mac)');
  const snap = { live: false, n: 1, ver: '0.1.0', mode: 'fluid', doc: { name: 'report.docm' }, theme: theme,
    vals: { customer: 'Contoso', approved: 'false' }, tables: { sales: [['Quarter', 'Revenue'], ['Q1', '1200']] },
    headings: [[1, 'Report'], [2, 'Sales']], stats: { words: 402, chars: 2100, charsWithSpaces: 2500, paragraphs: 20, pages: 3 }, state: '{"step":5}' };
  const B = makeWindow({ live: false, snapshot: snap });
  const b = B.word;
  check('the page knows it has no document to write to', b.live === false && b.mode === 'fluid');
  check('get gives what the document had', (await b.get('customer')) === 'Contoso' && (await b.get('nothing')) === null);
  check('a table and the headings too', (await b.table('sales'))[1][1] === '1200' && (await b.headings())[1].text === 'Sales' && (await b.stats()).words === 402);
  const vals = [];
  b.watch('customer', (v) => vals.push(v));
  await tick();
  check('a watcher gets the value once', vals.join() === 'Contoso', vals);
  check('set answers false and keeps the value for the page itself', (await b.set('customer', 'Fabrikam')) === false);
  await tick();
  check('the parts of the page stay in step', vals.join() === 'Contoso,Fabrikam' && (await b.get('customer')) === 'Fabrikam', vals);
  check('writes into the document answer false', (await b.insert({ text: 'x' })) === false && (await b.appendRow('sales', ['a'])) === false && (await b.goto('total')) === false && (await b.resize(100)) === false);
  check('the state the document carried is there', b.loadState().step === 5);
  // Word wrote the values again (word-snapshot.js loads and calls this)
  const again = JSON.parse(JSON.stringify(snap));
  again.vals.customer = 'Northwind';
  B.win.__dochtml_snapshot = again;
  B.win.__dochtml_onsnap();
  check('the page follows when Word writes the values again', vals[vals.length - 1] === 'Northwind', vals);
  check('the look of the document is there too', B.styles['--word-link'] === '#0563c1');

  // ------------------------------------------------------------------ opened as a plain file, with nothing
  console.log('a page opened as a plain file');
  const P = makeWindow({ live: false });
  check('the page still runs: nothing of a document, no errors', P.word.live === false && (await P.word.get('customer')) === null && (await P.word.table('sales')) === null && (await P.word.headings()).length === 0);

  console.log('');
  console.log('passed ' + (count - fails) + ', failed ' + fails);
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.log('the tests stopped: ' + (e && e.stack || e)); process.exit(1); });
