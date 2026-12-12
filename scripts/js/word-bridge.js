/* doc-html: the "word" object of a page in a Word document (https://github.com/Krocean/DOCHTML-BD, MIT).
   In Word on Windows the page runs in the document and "word" is the document itself, both ways.
   In a browser (Word for Mac opens the page there) "word" holds the values the document had, read only. */
(function () {
  'use strict';
  if (window.word && window.word.__dochtml) { return; }
  var US = '\x1f', RS = '\x1e';
  var boot = window.__dochtml || null;
  var wv = null;
  try { wv = (window.top === window && window.chrome && window.chrome.webview) ? window.chrome.webview : null; } catch (e) { wv = null; }
  var live = !!(boot && boot.live && wv);
  var data = live ? boot : (window.__dochtml_snapshot || boot || {});
  var used = [];
  var seq = 0, pending = {}, watches = {}, shared = {}, localWatches = [];
  var visible = true, showFns = [], hideFns = [];

  function use(k) { if (used.indexOf(k) < 0) { used.push(k); } }
  function clean(s) { return String(s === null || s === undefined ? '' : s).replace(/[\x1e\x1f]/g, ' '); }
  function own(o, k) { return !!o && Object.prototype.hasOwnProperty.call(o, k); }
  function later(fn) { Promise.resolve().then(fn); }
  function call(fn) { try { fn.apply(null, Array.prototype.slice.call(arguments, 1)); } catch (e) { setTimeout(function () { throw e; }, 0); } }

  function send(cmd, args) { wv.postMessage(cmd + '\n' + args.join(US)); }
  function ask(cmd, args) {
    return new Promise(function (resolve, reject) {
      var id = String(++seq);
      pending[id] = [resolve, reject];
      send(cmd, [id].concat(args));
    });
  }
  function cut(s, n) {
    var out = [], from = 0, k;
    while (out.length < n - 1) {
      k = s.indexOf(US, from);
      if (k < 0) { break; }
      out.push(s.slice(from, k));
      from = k + 1;
    }
    out.push(s.slice(from));
    return out;
  }
  function rowsOf(s) {
    if (!s) { return []; }
    return s.split(RS).map(function (r) { return r.split(US); });
  }
  function headingsOf(s) {
    if (!s) { return []; }
    return s.split(RS).map(function (r, i) {
      var k = r.indexOf(US);
      return { level: parseInt(r.slice(0, k), 10) || 1, text: r.slice(k + 1), index: i + 1 };
    });
  }
  function headingsOfArr(a) {
    return (a || []).map(function (h, i) { return { level: h[0] || 1, text: String(h[1] || ''), index: i + 1 }; });
  }
  function statsOf(s) {
    var p = String(s || '').split(US).map(function (x) { return parseInt(x, 10) || 0; });
    return { words: p[0] || 0, chars: p[1] || 0, charsWithSpaces: p[2] || 0, paragraphs: p[3] || 0, pages: p[4] || 0 };
  }
  function found(payload) {
    var p = cut(payload, 2);
    return p[0] === '1' ? (p[1] || '') : null;
  }
  function decode(kind, payload) {
    if (kind === 'v') { return found(payload); }
    if (kind === 't') { var p = cut(payload, 2); return p[0] === '1' ? rowsOf(p[1]) : null; }
    if (kind === 'h') { return headingsOf(payload); }
    if (kind === 's') { return statsOf(payload); }
    if (kind === 'sel') { var q = cut(payload, 3); return { start: parseInt(q[0], 10) || 0, end: parseInt(q[1], 10) || 0, text: q[2] || '' }; }
    return payload;
  }

  if (live) {
    wv.addEventListener('message', function (e) {
      var d = e.data, p, w, entry;
      if (typeof d !== 'string') { return; }
      if (d.charAt(0) === 'r' && d.charAt(1) === US) {
        p = cut(d, 4);
        entry = pending[p[1]];
        if (!entry) { return; }
        delete pending[p[1]];
        if (p[2] === '1') { entry[0](p[3] || ''); } else { entry[1](new Error(p[3] || 'Word could not do this')); }
      } else if (d.charAt(0) === 'w' && d.charAt(1) === US) {
        p = cut(d, 3);
        w = watches[p[1]];
        if (!w || (w.has && w.last === p[2])) { return; }
        w.last = p[2];
        w.has = true;
        w.items.slice().forEach(function (it) { call(it.fn, decode(w.kind, p[2]), w.key); });
      } else if (d.slice(0, 4) === 'vis' + US) {
        setVisible(d.charAt(4) === '1');
      }
    });
  }

  function setVisible(v) {
    if (v === visible) { return; }
    visible = v;
    (v ? showFns : hideFns).forEach(function (fn) { call(fn); });
    try { window.dispatchEvent(new Event(v ? 'wordshow' : 'wordhide')); } catch (e) { /* an old browser */ }
  }

  // ---- what the document had when the page started (a page in a browser has nothing else)
  function snapValue(kind, key) {
    if (kind === 'v') { return own(data.vals, key) ? String(data.vals[key]) : null; }
    if (kind === 't') { return own(data.tables, key) ? data.tables[key] : null; }
    if (kind === 'h') { return headingsOfArr(data.headings); }
    if (kind === 's') { return data.stats || { words: 0, chars: 0, charsWithSpaces: 0, paragraphs: 0, pages: 0 }; }
    return null;
  }

  function watch(kind, key, fn) {
    var id, w, first;
    if (typeof fn !== 'function') { return function () {}; }
    use(kind === 'v' || kind === 't' ? kind + '|' + key : kind);
    if (live) {
      // one look of Word for every thing of the document, however many parts of the page follow it
      var name = kind + US + key, item = { fn: fn };
      w = shared[name];
      if (!w) {
        id = 'w' + (++seq);
        w = shared[name] = watches[id] = { id: id, kind: kind, key: key, last: null, has: false, items: [] };
        send('wd.watch', [id, kind, clean(key)]);
      } else if (w.has) {
        later(function () { if (w.items.indexOf(item) >= 0) { call(fn, decode(kind, w.last), key); } });
      }
      w.items.push(item);
      return function () {
        var i = w.items.indexOf(item);
        if (i < 0) { return; }
        w.items.splice(i, 1);
        if (!w.items.length && shared[name] === w) {
          delete shared[name];
          delete watches[w.id];
          send('wd.unwatch', [w.id]);
        }
      };
    }
    w = { kind: kind, key: key, fn: fn, sig: null };
    localWatches.push(w);
    if (kind !== 'sel') {
      first = snapValue(kind, key);
      w.sig = JSON.stringify(first);
      later(function () { call(fn, first, key); });
    }
    return function () { var i = localWatches.indexOf(w); if (i >= 0) { localWatches.splice(i, 1); } };
  }
  function refreshLocal() {
    localWatches.slice().forEach(function (w) {
      var v, sig;
      if (w.kind === 'sel') { return; }
      v = snapValue(w.kind, w.key);
      sig = JSON.stringify(v);
      if (sig !== w.sig) { w.sig = sig; call(w.fn, v, w.key); }
    });
  }

  // ---- the look of the document, as CSS variables of the page
  function family(a, b) {
    var out = [];
    [a, b].forEach(function (n) { if (n && out.indexOf('"' + n + '"') < 0) { out.push('"' + String(n).replace(/["\\]/g, '') + '"'); } });
    out.push('sans-serif');
    return out.join(', ');
  }
  var themeWait = null;
  function applyTheme(t) {
    var s, i;
    if (!t) { return; }
    if (!document.documentElement) {
      // the script runs before the page has its first element (in Word it is there before everything else):
      // the variables are set the moment <html> is there, before anything is drawn
      if (!themeWait && window.MutationObserver) {
        themeWait = new MutationObserver(function () {
          if (document.documentElement) { themeWait.disconnect(); themeWait = null; applyTheme(word.theme); }
        });
        themeWait.observe(document, { childList: true });
      }
      return;
    }
    s = document.documentElement.style;
    s.setProperty('--word-font', family(t.font, t.fontEA));
    s.setProperty('--word-font-size', (t.size || 11) + 'pt');
    s.setProperty('--word-color', t.color || '#000000');
    s.setProperty('--word-heading-font', family(t.headingFont || t.font, t.headingFontEA || t.fontEA));
    s.setProperty('--word-heading-color', t.headingColor || t.color || '#000000');
    for (i = 0; i < 6; i++) { s.setProperty('--word-accent-' + (i + 1), (t.accents && t.accents[i]) || '#808080'); }
    s.setProperty('--word-link', t.link || '#0563c1');
    s.setProperty('--word-dark-2', t.dark2 || '#44546a');
    s.setProperty('--word-light-2', t.light2 || '#e7e6e6');
  }

  function stateKey() { return 'dochtml-state:' + location.pathname; }

  var word = {
    __dochtml: true,
    __used: function () { return used.slice(); },
    version: (data && data.ver) || '',
    page: (data && data.n) || 0,
    mode: (data && data.mode) || 'canvas',
    live: live,
    doc: (data && data.doc) || {},
    theme: (data && data.theme) || null,

    get: function (key) {
      key = String(key);
      use('v|' + key);
      if (!live) { return Promise.resolve(snapValue('v', key)); }
      return ask('wd.get', [clean(key)]).then(found);
    },
    set: function (key, value) {
      key = String(key);
      value = (value === true) ? 'true' : (value === false) ? 'false' : String(value === null || value === undefined ? '' : value);
      if (!live) {
        // no document to write to: the page itself keeps the value, so that its own parts stay in step
        data.vals = data.vals || {};
        data.vals[key] = value;
        later(refreshLocal);
        return Promise.resolve(false);
      }
      return ask('wd.set', [clean(key), value]).then(function () { return true; });
    },
    watch: function (key, fn) { return watch('v', String(key), fn); },

    table: function (key) {
      key = String(key);
      use('t|' + key);
      if (!live) { return Promise.resolve(snapValue('t', key)); }
      return ask('wd.table', [clean(key)]).then(function (p) { return decode('t', p); });
    },
    watchTable: function (key, fn) { return watch('t', String(key), fn); },
    setCell: function (key, row, col, value) {
      if (!live) { return Promise.resolve(false); }
      return ask('wd.setcell', [clean(key), String(row | 0), String(col | 0), String(value === null || value === undefined ? '' : value)]).then(function () { return true; });
    },
    appendRow: function (key, cells) {
      if (!live) { return Promise.resolve(false); }
      return ask('wd.addrow', [clean(key)].concat((cells || []).map(clean))).then(function () { return true; });
    },

    headings: function () {
      use('h');
      if (!live) { return Promise.resolve(snapValue('h')); }
      return ask('wd.headings', []).then(headingsOf);
    },
    watchHeadings: function (fn) { return watch('h', '', fn); },
    stats: function () {
      use('s');
      if (!live) { return Promise.resolve(snapValue('s')); }
      return ask('wd.stats', []).then(statsOf);
    },
    watchStats: function (fn) { return watch('s', '', fn); },

    selection: function () {
      if (!live) { return Promise.resolve(null); }
      return ask('wd.sel', []).then(function (p) { return decode('sel', p); }, function () { return null; });
    },
    onSelect: function (fn) { return watch('sel', '', fn); },

    // word.goto('total') | {heading: 3} | {page: 2} | {table: 'sales'} | 'start' | 'end'
    goto: function (target) {
      var t = target;
      if (t && typeof t === 'object') {
        t = t.heading ? 'heading:' + (t.heading | 0) : t.page ? 'page:' + (t.page | 0) : t.bookmark ? 'bm:' + t.bookmark : t.control ? 'cc:' + t.control : t.table ? String(t.table) : '';
      }
      if (!live || !t) { return Promise.resolve(false); }
      return ask('wd.goto', [clean(t)]).then(function () { return true; }, function () { return false; });
    },

    // word.insert({text: '...'}) | {table: [[..],[..]]} | {html: '<p>..</p>'}; at: 'below' (default) | 'end' | 'cursor';
    // id: a name - what was written under that name before is replaced; style: a style of the document
    insert: function (o) {
      var kind, payload;
      o = o || {};
      if (o.table) {
        kind = 'table';
        payload = o.table.map(function (r) { return (r || []).map(clean).join(US); }).join(RS);
      } else if (o.html !== undefined) {
        kind = 'html';
        payload = String(o.html);
      } else {
        kind = 'text';
        payload = String(o.text === undefined ? '' : o.text);
      }
      if (!live) { return Promise.resolve(false); }
      return ask('wd.insert', [kind, clean(o.at || 'below'), clean(o.id || ''), clean(o.style || ''), payload]).then(function () { return true; });
    },

    // what the page keeps in the document: it travels with the file
    saveState: function (value) {
      var s = JSON.stringify(value === undefined ? null : value);
      data.state = s;
      if (!live) {
        try { window.localStorage.setItem(stateKey(), s); } catch (e) { /* no storage for a file */ }
        return Promise.resolve(false);
      }
      return ask('wd.state', [s]).then(function () { return true; });
    },
    loadState: function () {
      var s = data.state;
      if ((s === null || s === undefined) && !live) {
        try { s = window.localStorage.getItem(stateKey()); } catch (e) { s = null; }
      }
      if (s === null || s === undefined || s === '') { return null; }
      try { return JSON.parse(s); } catch (e) { return null; }
    },

    // the height of the page in the document (CSS px of the page): the text below moves with it
    resize: function (height) {
      if (!live) { return Promise.resolve(false); }
      return ask('wd.resize', [String(Math.round(height))]).then(function () { return true; }, function () { return false; });
    },
    fit: function () {
      var b = document.body, h;
      if (!b) { return Promise.resolve(false); }
      h = Math.ceil(Math.max(b.scrollHeight, b.offsetHeight, b.getBoundingClientRect().bottom + window.scrollY));
      return word.resize(h);
    },
    autoFit: function () {
      var timer = 0, last = 0, ro;
      function run() {
        timer = 0;
        var b = document.body, h;
        if (!b) { return; }
        h = Math.ceil(Math.max(b.scrollHeight, b.offsetHeight));
        if (Math.abs(h - last) < 2) { return; }
        last = h;
        word.resize(h);
      }
      function soon() { if (!timer) { timer = setTimeout(run, 120); } }
      if (!live) { return function () {}; }
      if (window.ResizeObserver && document.body) {
        ro = new ResizeObserver(soon);
        ro.observe(document.body);
      }
      window.addEventListener('load', soon);
      soon();
      return function () { if (ro) { ro.disconnect(); } };
    },

    refreshTheme: function () {
      if (!live) { return Promise.resolve(word.theme); }
      return ask('wd.theme', []).then(function (p) {
        try { word.theme = JSON.parse(p); applyTheme(word.theme); } catch (e) { /* keeps the old one */ }
        return word.theme;
      });
    },
    focusDocument: function () { if (live) { send('wd.focus', ['']); } },
    onShow: function (fn) { if (typeof fn === 'function') { showFns.push(fn); } },
    onHide: function (fn) { if (typeof fn === 'function') { hideFns.push(fn); } }
  };
  Object.defineProperty(word, 'visible', { get: function () { return visible; } });
  window.word = word;
  applyTheme(word.theme);

  // ---- parts of the page that name a thing of the document in their markup
  function truthy(s) { return /^(true|1|yes|on)$/i.test(String(s || '').trim()); }
  function bindValue(el) {
    var key = el.getAttribute('data-word'), tag = el.tagName, isField = (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT');
    var box = isField && (el.type === 'checkbox' || el.type === 'radio');
    if (!key) { return; }
    word.watch(key, function (v) {
      if (v === null) { return; }
      if (box) { el.checked = el.type === 'radio' ? (el.value === v) : truthy(v); }
      else if (isField) { if (el.value !== v && document.activeElement !== el) { el.value = v; } }
      else { el.textContent = v; }
    });
    if (isField) {
      el.addEventListener('change', function () {
        var v = box ? (el.type === 'radio' ? el.value : (el.checked ? 'true' : 'false')) : el.value;
        if (box && el.type === 'radio' && !el.checked) { return; }
        word.set(key, v).catch(function () { /* the document did not take it */ });
      });
    }
  }
  function bindTable(el) {
    var key = el.getAttribute('data-word-table'), head = el.getAttribute('data-header') !== 'none';
    if (!key) { return; }
    word.watchTable(key, function (rows) {
      var thead, tbody, i;
      if (!rows) { return; }
      thead = el.tHead;
      tbody = el.tBodies[0] || el.appendChild(document.createElement('tbody'));
      function fill(parent, list, cellTag) {
        while (parent.firstChild) { parent.removeChild(parent.firstChild); }
        list.forEach(function (r) {
          var tr = document.createElement('tr');
          r.forEach(function (c) { var td = document.createElement(cellTag); td.textContent = c; tr.appendChild(td); });
          parent.appendChild(tr);
        });
      }
      if (head && rows.length) {
        if (!thead) { thead = el.createTHead(); }
        fill(thead, [rows[0]], 'th');
        i = 1;
      } else { i = 0; }
      fill(tbody, rows.slice(i), 'td');
    });
  }
  function bindHeadings(el) {
    var max = parseInt(el.getAttribute('data-max-level'), 10) || 9;
    word.watchHeadings(function (list) {
      while (el.firstChild) { el.removeChild(el.firstChild); }
      (list || []).forEach(function (h) {
        var li, a;
        if (h.level > max) { return; }
        li = document.createElement(el.tagName === 'OL' || el.tagName === 'UL' ? 'li' : 'div');
        li.className = 'word-heading word-heading-' + h.level;
        a = document.createElement('a');
        a.textContent = h.text;
        a.href = '#';
        a.addEventListener('click', function (e) { e.preventDefault(); word.goto({ heading: h.index }); });
        li.appendChild(a);
        el.appendChild(li);
      });
    });
  }
  function bindStat(el) {
    var what = el.getAttribute('data-word-stat');
    word.watchStats(function (s) {
      var v = what === 'minutes' ? Math.max(1, Math.ceil((s.words || 0) / 200)) : s[what];
      if (v !== undefined) { el.textContent = Number(v).toLocaleString(); }
    });
  }
  function bindAll() {
    var each = function (sel, fn) { Array.prototype.forEach.call(document.querySelectorAll(sel), function (el) { if (!el.__dochtml) { el.__dochtml = 1; fn(el); } }); };
    each('[data-word]', bindValue);
    each('table[data-word-table]', bindTable);
    each('[data-word-headings]', bindHeadings);
    each('[data-word-stat]', bindStat);
    each('[data-word-selection]', function (el) { word.onSelect(function (s) { el.textContent = s ? s.text : ''; }); });
  }
  word.bind = bindAll;
  word.ready = new Promise(function (resolve) {
    function go() {
      bindAll();
      // <body data-word-fit>: the place in the document is as high as the content of the page, also later
      if (word.mode === 'fluid' && document.body && (document.body.hasAttribute('data-word-fit') || document.documentElement.hasAttribute('data-word-fit'))) { word.autoFit(); }
      resolve(word);
    }
    if (document.readyState === 'loading') { document.addEventListener('DOMContentLoaded', go); } else { go(); }
  });

  if (live) {
    // Esc gives the keyboard back to the text of the document; Ctrl+Shift+H shows the picture for moving
    window.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && !e.defaultPrevented) { send('wd.focus', ['']); }
      else if (e.ctrlKey && e.shiftKey && (e.key === 'H' || e.key === 'h')) { e.preventDefault(); send('wd.toggle', ['']); }
    });
  } else {
    // in a browser: Word writes the values of the document into word-snapshot.js again when they change
    var here = '';
    try { here = document.currentScript && document.currentScript.src ? document.currentScript.src.replace(/[^\/]*$/, '') : ''; } catch (e) { here = ''; }
    var misses = 0;
    window.__dochtml_onsnap = function () {
      var s = window.__dochtml_snapshot;
      if (!s) { return; }
      misses = 0;
      data = s;
      if (s.theme && JSON.stringify(s.theme) !== JSON.stringify(word.theme)) { word.theme = s.theme; applyTheme(s.theme); }
      refreshLocal();
    };
    if (here && window.__dochtml_snapshot) {
      setInterval(function () {
        var el;
        if (document.visibilityState === 'hidden' || misses > 5) { return; }
        el = document.createElement('script');
        el.src = here + 'word-snapshot.js?t=' + Date.now();
        el.onload = function () { el.remove(); };
        el.onerror = function () { misses++; el.remove(); };
        document.head.appendChild(el);
      }, 1000);
    }
  }
})();
