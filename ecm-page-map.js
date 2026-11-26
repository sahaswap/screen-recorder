/*
  ECM Page Map
  Lists where things are on ECM's case pages, to decide what the ECM to Tool panel should pick up:
    - every field with a label: the label, the element id, the kind of box, what kind of value it
      holds (text, number, date, amount, email, phone) and how long it is;
    - every table or grid: the heading above it, its column headers, how many rows, and for each
      column the kinds of values and how many are filled;
    - the tabs, and the buttons that export or download.
  Two ways to run it (buttons in its panel):
    - "This page": maps the page you are on, as it is on screen - open the page (for example the
      Statistics page, with its grid showing) and run it there;
    - "All case pages": opens Requirements, Customer Info, Statistics, Research and Entity
      Relations (and any other case page linked from here) one after another in a hidden frame.
  Things that are not on screen (hidden menus, pop-ups) are listed last, marked "(hidden)".
  It never shows what a field or cell says - only labels, headers, kinds, lengths and counts - and
  any run of 5 or more digits is shown as #. Wait for "Done." before copying the report.
*/
(function () {
  if (document.getElementById('__ecmPageMap')) return;

  var VERSION = '2026-11-26c';
  var PAGE_TIMEOUT_MS = 90000;
  var SETTLE_MS = 2000;          /* after a page has loaded, time for its own scripts to fill it */
  var FRAME_CSS = 'position:fixed;left:-10000px;top:0;width:1400px;height:900px;border:0;opacity:0;pointer-events:none';
  var DEFAULT_PAGES = ['/ECM/Case/Requirements.aspx', '/ECM/Case/CustomerInfo.aspx', '/ECM/Case/Statistics.aspx',
    '/ECM/Case/Research.aspx', '/ECM/Case/EntityRelations.aspx'];
  var BOX = 'textarea, select, input:not([type=hidden]):not([type=button]):not([type=submit]):not([type=checkbox]):not([type=radio])';
  var out = [];

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  function mask(s) { return clean(s).replace(/\d{5,}/g, '#'); }
  function short(s, n) { s = mask(s); return s.length > n ? s.slice(0, n) + '...' : s; }
  function line(s) { out.push(s); }
  function isLogin(url) { return /\/Login/i.test(url); }
  function shown(el) { try { return el.getClientRects().length > 0; } catch (e) { return false; } }

  /* ---- The panel */
  var panel = document.createElement('div');
  panel.id = '__ecmPageMap';
  panel.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483647;width:580px;box-sizing:border-box;' +
    'background:#1f2937;color:#f9fafb;padding:12px;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.4);' +
    'font:13px/1.4 Segoe UI,Arial,sans-serif;text-align:left';
  var btnCss = 'all:unset;text-align:center;height:30px;line-height:30px;border-radius:6px;cursor:pointer;';
  panel.innerHTML =
    '<div style="display:flex;justify-content:space-between;align-items:center;margin:0 0 8px">' +
    '<b style="font-size:14px">ECM Page Map <span style="font-weight:400;font-size:11px;color:#9ca3af">v' + VERSION + '</span></b>' +
    '<span class="__mapNote" style="font-size:12px;color:#fbbf24">Pick what to map</span></div>' +
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin:0 0 8px">' +
    '<button class="__mapThis" style="' + btnCss + 'background:#2563eb;color:#fff;font-weight:600">This page</button>' +
    '<button class="__mapAll" style="' + btnCss + 'background:#2563eb;color:#fff;font-weight:600">All case pages</button></div>' +
    '<textarea readonly rows="20" style="display:block;width:100%;box-sizing:border-box;margin:0;padding:6px 8px;' +
    'border:1px solid #4b5563;border-radius:6px;background:#111827;color:#e5e7eb;font:12px/1.45 Consolas,monospace;' +
    'white-space:pre;resize:vertical"></textarea>' +
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin:8px 0 0">' +
    '<button class="__mapCopy" style="' + btnCss + 'background:#e5e7eb;color:#111827;font-weight:600">Copy report</button>' +
    '<button class="__mapClose" style="' + btnCss + 'background:#e5e7eb;color:#111827">Close</button></div>' +
    '<div style="margin:8px 0 0;font-size:12px;color:#9ca3af">Labels, headers, kinds, lengths and counts only - never what ' +
    'a field or cell says. Wait for "Done." before copying, and read it through before sending it.</div>';
  var ta = panel.querySelector('textarea'), note = panel.querySelector('.__mapNote');
  var running = false;
  function show() { ta.value = out.join('\n'); ta.scrollTop = ta.scrollHeight; }
  panel.querySelector('.__mapClose').onclick = function (e) { e.preventDefault(); panel.remove(); };
  panel.querySelector('.__mapCopy').onclick = function (e) {
    e.preventDefault();
    if (running) { note.textContent = 'Still mapping - wait for Done.'; return; }
    var done = function () { note.textContent = 'Copied.'; };
    var fallback = function () { ta.select(); document.execCommand('copy'); done(); };
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(ta.value).then(done, fallback); else fallback();
  };
  panel.querySelector('.__mapThis').onclick = function (e) { e.preventDefault(); start('this'); };
  panel.querySelector('.__mapAll').onclick = function (e) { e.preventDefault(); start('all'); };
  document.body.appendChild(panel);

  /* ---- What kind of value something holds (the value itself is never kept) */
  function kindOf(v) {
    v = clean(v);
    if (!v) return 'empty';
    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)) return 'email';
    if (/^[-(]?\s*[$€£₹]?\s*-?\d{1,3}(,\d{3})*\.\d{2}\)?$/.test(v) || /^[$€£₹]/.test(v)) return 'amount';
    if (/^\d{1,4}[\/\-.]\d{1,2}[\/\-.]\d{1,4}\b/.test(v) || /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d/i.test(v)) return 'date';
    if (/^-?\d+(\.\d+)?%?$/.test(v)) return 'number';
    if (/^[+\d\s().\-x]+$/i.test(v) && (v.match(/\d/g) || []).length >= 7) return 'phone';
    return 'text';
  }
  function boxValue(el) {
    if (el.tagName === 'SELECT') {
      var o = el.options[el.selectedIndex];
      return o && o.value !== '' && !/^\s*(--|select\b)/i.test(o.text) ? o.text : '';
    }
    return el.value || '';
  }
  function desc(el) {
    var s = el.tagName.toLowerCase();
    if (el.tagName === 'INPUT' && el.type) s += '[' + el.type + ']';
    if (el.id) s += ' id="' + mask(el.id) + '"';
    return s;
  }
  function val(v) { v = clean(v); return kindOf(v) + ', ' + v.length + ' characters'; }

  /* ---- A page's labelled fields */
  function fields(doc) {
    var list = [], seen = {};
    function add(label, el, where, v, isShown) {
      label = short(label.replace(/[:*\s]+$/, '').replace(/^\*+/, ''), 60);
      if (!label) return;
      var key = label + '|' + where;
      if (seen[key]) return;
      seen[key] = 1;
      list.push({ shown: isShown, text: '  "' + label + '" -> ' + where + ', ' + val(v) + (isShown ? '' : '   (hidden)') });
    }
    var boxes = doc.querySelectorAll(BOX);
    /* Requirements: "..._ReqLabel_N", and the box whose id starts the same and ends in _N. */
    Array.prototype.forEach.call(doc.querySelectorAll('[id*="ReqLabel_"]'), function (lab) {
      var m = /^(.*)ReqLabel_(\d+)$/.exec(lab.id), box = null;
      if (!m) return;
      Array.prototype.some.call(boxes, function (el) {
        var i = el.id || '';
        if (i.indexOf(m[1]) === 0 && i.slice(-(m[2].length + 1)) === '_' + m[2]) { box = el; return true; }
        return false;
      });
      if (box) add(lab.textContent, box, desc(box), boxValue(box), shown(lab));
      else add(lab.textContent, lab, 'text', '', shown(lab));
    });
    /* Customer Info: "..._lblText_N" and its panel "..._pnlControl..._N" (its text less the label). */
    Array.prototype.forEach.call(doc.querySelectorAll('[id*="lblText_"]'), function (lab) {
      var n = /_(\d+)$/.exec(lab.id), p = null, box, t, l;
      if (!n) return;
      Array.prototype.some.call(doc.querySelectorAll('[id*="pnlControl"]'), function (x) {
        if (new RegExp('_' + n[1] + '$').test(x.id)) { p = x; return true; }
        return false;
      });
      if (!p) return;
      box = p.querySelector(BOX);
      if (box) { add(lab.textContent, box, desc(box), boxValue(box), shown(lab)); return; }
      t = clean(p.textContent);
      l = clean(lab.textContent);
      if (l && t.indexOf(l) === 0) t = t.slice(l.length);
      add(l, p, 'text', t.replace(/^[\s:]+/, ''), shown(lab));
    });
    /* <label for=...> on a text box, list or text area (not tick boxes or option buttons). */
    Array.prototype.forEach.call(doc.querySelectorAll('label[for]'), function (lab) {
      var box = doc.getElementById(lab.getAttribute('for'));
      if (box && box.matches && box.matches(BOX)) add(lab.textContent, box, desc(box), boxValue(box), shown(box));
    });
    /* Two-cell rows: a label and its value. */
    Array.prototype.forEach.call(doc.querySelectorAll('tr'), function (tr) {
      if (tr.cells.length !== 2 || tr.querySelector('table')) return;
      var l = clean(tr.cells[0].textContent), box = tr.cells[1].querySelector(BOX);
      if (!l || l.length > 50 || !(/:$/.test(l) || tr.cells[0].tagName === 'TH')) return;
      if (box) add(l, box, desc(box), boxValue(box), shown(tr));
      else add(l, tr.cells[1], 'text', tr.cells[1].textContent, shown(tr));
    });
    /* "Label: value" written in one element. */
    Array.prototype.forEach.call(doc.querySelectorAll('span,div,p,li,td,dd,b,strong'), function (el) {
      if (el.children.length || /ReqLabel_|FaqLabel_|lblText_/.test(el.id || '')) return;
      var m = /^([^:]{2,40}):\s*(\S.*)$/.exec(clean(el.textContent));
      if (m && m[2].length < 300) add(m[1], el, 'text', m[2], shown(el));
    });
    var s = list.filter(function (x) { return x.shown; }), h = list.filter(function (x) { return !x.shown; });
    return s.concat(h).map(function (x) { return x.text; });
  }

  /* ---- A page's tables and grids */
  function headerRowOf(table) {
    var t, i, tables, host, k, found = null;
    if (table.tHead && table.tHead.rows.length) return table.tHead.rows[table.tHead.rows.length - 1];
    if (table.rows.length && table.rows[0].querySelector('th')) return table.rows[0];
    /* A grid with fixed headers: its header table sits just before the rows' own block, inside
       the same grid (two levels up at most), with as many columns. */
    for (host = table.parentElement, k = 0; host && k < 2 && !found; host = host.parentElement, k++) {
      tables = host.querySelectorAll('table');
      for (i = 0; i < tables.length && tables[i] !== table; i++) {
        t = tables[i];
        if (t.rows.length && t.rows[t.rows.length - 1].querySelector('th') && !t.contains(table) &&
            rowWidth(t.rows[t.rows.length - 1]) === rowWidth(table.rows[0])) found = t;
      }
    }
    if (found) return found.rows[found.rows.length - 1];
    /* Report tables (Report Viewer / SSRS) draw their header as ordinary cells: the first row
       with two or more filled cells, all of them words rather than numbers, amounts or dates. */
    for (i = 0; i < table.rows.length; i++) {
      var r = table.rows[i], filled = 0, wordy = true;
      Array.prototype.forEach.call(r.cells, function (c) {
        var k = kindOf(c.textContent);
        if (k !== 'empty') { filled++; if (k !== 'text') wordy = false; }
      });
      if (filled >= 2) return wordy ? r : null;
    }
    return null;
  }
  function rowWidth(r) {
    var w = 0;
    if (r) Array.prototype.forEach.call(r.cells, function (c) { w += c.colSpan || 1; });
    return w;
  }
  function headingBefore(el) {
    var all = el.ownerDocument.querySelectorAll('h1,h2,h3,h4,h5,legend,caption,.box-title,.panel-title,.card-title,.modal-title'), best = '';
    Array.prototype.forEach.call(all, function (h) {
      if ((h.compareDocumentPosition(el) & 4) && !h.contains(el) && shown(h)) best = h.textContent;
    });
    return short(best, 60);
  }
  function columns(names, rows, cellsOf) {
    var kinds = [], n = names.length, c;
    rows.slice(0, 300).forEach(function (r) {
      var cells = cellsOf(r);
      n = Math.max(n, cells.length);
      cells.forEach(function (v, i) {
        var k = kindOf(v);
        if (k === 'empty') return;
        kinds[i] = kinds[i] || {};
        kinds[i][k] = (kinds[i][k] || 0) + 1;
      });
    });
    var res = [];
    for (c = 0; c < n; c++) {
      var ks = kinds[c] ? Object.keys(kinds[c]).map(function (k) { return k + ' ' + kinds[c][k]; }).join(', ') : 'all empty';
      res.push('    ' + (c + 1) + '. "' + (names[c] || '(no header)') + '": ' + ks);
    }
    return res;
  }
  function tables(doc) {
    var list = [];
    Array.prototype.forEach.call(doc.querySelectorAll('table'), function (table) {
      if (table.querySelector('table')) return;                          /* a layout table around others */
      var head = headerRowOf(table), names = [], h, c, headAt = head && head.parentElement && table.contains(head) ? head.rowIndex : -1;
      var body = Array.prototype.filter.call(table.rows, function (r) {
        return r !== head && r.rowIndex > headAt && !r.querySelector('th') && r.cells.length > 1;
      });
      if (!body.length || (!head && body.length < 2)) return;
      if (head) for (h = head.firstElementChild; h; h = h.nextElementSibling) {
        for (c = 0; c < (h.colSpan || 1); c++) names.push(short(h.textContent, 30));
      }
      /* A date picker's calendar (S M T W T F S), not data. */
      if (names.length >= 7 && names.every(function (n) { return n.length <= 2; })) return;
      var vis = shown(table);
      list.push({ shown: vis, rows: ['  Table' + (table.id ? ' id="' + mask(table.id) + '"' : '') +
        (headingBefore(table) ? ' under "' + headingBefore(table) + '"' : '') + ': ' + body.length + ' row(s)' + (vis ? '' : '   (hidden)')]
        .concat(columns(names, body, function (r) {
          var cells = [];
          Array.prototype.forEach.call(r.cells, function (cell) { cells.push(cell.textContent); for (var k = 1; k < (cell.colSpan || 1); k++) cells.push(''); });
          return cells;
        })) });
    });
    /* Grids built from <div>s with grid roles. */
    Array.prototype.forEach.call(doc.querySelectorAll('[role=grid],[role=treegrid],[role=table]'), function (g) {
      if (g.tagName === 'TABLE') return;
      var names = Array.prototype.map.call(g.querySelectorAll('[role=columnheader]'), function (x) { return short(x.textContent, 30); });
      var body = Array.prototype.filter.call(g.querySelectorAll('[role=row]'), function (r) { return r.querySelector('[role=gridcell],[role=cell]'); });
      if (!body.length) return;
      var vis = shown(g);
      list.push({ shown: vis, rows: ['  Grid (' + g.getAttribute('role') + ')' + (g.id ? ' id="' + mask(g.id) + '"' : '') +
        (headingBefore(g) ? ' under "' + headingBefore(g) + '"' : '') + ': ' + body.length + ' row(s)' + (vis ? '' : '   (hidden)')]
        .concat(columns(names, body, function (r) {
          return Array.prototype.map.call(r.querySelectorAll('[role=gridcell],[role=cell]'), function (x) { return x.textContent; });
        })) });
    });
    var s = [], hd = [];
    list.forEach(function (x) { (x.shown ? s : hd).push.apply(x.shown ? s : hd, x.rows); });
    return s.concat(hd);
  }
  function actions(doc) {
    return Array.prototype.filter.call(doc.querySelectorAll('a, button, input[type=button], input[type=submit]'), function (el) {
      return /export|download|print|pdf|excel|generate/i.test((el.innerText || el.value || '') + ' ' + (el.id || ''));
    }).slice(0, 25).map(function (el) { return '  "' + short(el.innerText || el.value || '', 40) + '" ' + desc(el) + (shown(el) ? '' : '   (hidden)'); });
  }
  function tabs(doc) {
    return Array.prototype.map.call(doc.querySelectorAll('[role=tab], .nav-tabs a, .rtsLink, .tab a, .tabs a'), function (t) {
      return '"' + short(t.innerText || t.textContent, 40) + '"';
    });
  }

  /* Everything on one document, and on the same-site frames inside it. */
  function mapDoc(doc, depth) {
    var t = tabs(doc), f = fields(doc), tb = tables(doc), a = actions(doc), ind = depth ? '  ' : '';
    if (t.length) line(ind + '  Tabs: ' + t.join(', '));
    line(ind + '  Fields (' + f.length + '):');
    f.forEach(function (x) { line(ind + x); });
    line(ind + '  Tables and grids:');
    (tb.length ? tb : ['  (none)']).forEach(function (x) { line(ind + x); });
    if (a.length) { line(ind + '  Export / download buttons:'); a.forEach(function (x) { line(ind + x); }); }
    if (depth < 1) {
      Array.prototype.forEach.call(doc.querySelectorAll('iframe, frame'), function (fr) {
        var d = null;
        try { d = fr.contentDocument; } catch (e) { /* another site */ }
        if (!d || !d.body || fr.style.left === '-10000px') return;
        line('  -- inside the frame ' + short((fr.getAttribute('src') || '').replace(/\?.*$/, ''), 60) + (shown(fr) ? '' : '   (hidden)') + ':');
        mapDoc(d, depth + 1);
      });
    }
  }

  /* ---- Loading a page in a hidden frame; a page still loading at the time limit is mapped as it is. */
  async function inFrame(url, label) {
    var f = document.createElement('iframe'), d, waited = 0, late = false;
    f.style.cssText = FRAME_CSS;
    f.src = url;
    document.body.appendChild(f);
    try {
      while (true) {
        await sleep(500);
        waited += 500;
        note.textContent = label + ' - loading (' + Math.round(waited / 1000) + ' s)';
        try { d = f.contentDocument; } catch (e) { return { error: 'the page would not open in a frame' }; }
        if (!d) return { error: 'the page would not open in a frame' };
        if (isLogin(d.location.href)) return { error: 'LOGIN' };
        if (d.readyState === 'complete' && d.location.href !== 'about:blank') break;
        if (waited >= PAGE_TIMEOUT_MS) { late = true; break; }
      }
      note.textContent = label + ' - reading';
      await sleep(SETTLE_MS);
      d = f.contentDocument;
      return { doc: d, title: d.title, path: d.location.pathname, late: late, frame: f };
    } catch (e) {
      return { error: e.message };
    }
  }

  /* Requirements as the server sends it: the fields of the tab it opens on. */
  async function requirementsAsSent(id) {
    var res = await fetch(location.origin + '/ECM/Case/Requirements.aspx?caseid=' + id, { credentials: 'same-origin' });
    if (isLogin(res.url) || !res.ok) return [];
    var d = new DOMParser().parseFromString(await res.text(), 'text/html'), rows = [];
    Array.prototype.forEach.call(d.querySelectorAll('[id*="ReqLabel_"]'), function (lab) {
      rows.push('    "' + short(lab.textContent.replace(/[:*\s]+$/, '').replace(/^\*+/, ''), 60) + '"');
    });
    return rows;
  }

  /* ---- Run */
  async function start(mode) {
    if (running) return;
    running = true;
    out = [];
    try {
      if (mode === 'this') {
        line('ECM Page Map v' + VERSION + ' - this page: ' + mask(location.pathname));
        line('  Title: "' + short(document.title, 70) + '"');
        mapDoc(document, 0);
        show();
      } else {
        await allPages();
      }
      note.textContent = 'Done.';
    } catch (e) {
      line('Stopped: ' + e.message);
      note.textContent = 'Stopped.';
    }
    show();
    running = false;
  }

  async function allPages() {
    var id = (/[?&]caseid=(\d+)/i.exec(location.search) || /caseid=(\d+)/i.exec(location.href) || [])[1] || '';
    if (!id) id = ((window.prompt('ECM ID of the case to map:') || '').match(/\d{3,}/) || [''])[0];
    if (!id) { line('No ECM ID - open a case page, or type its ECM ID.'); return; }
    var pages = DEFAULT_PAGES.slice();
    Array.prototype.forEach.call(document.querySelectorAll('a[href*="caseid="], a[href*="CaseId="]'), function (a) {
      try {
        var u = new URL(a.getAttribute('href'), location.href), p = u.pathname.replace(/\.aspx$/i, '');
        if (u.origin === location.origin && /^\/ECM\/Case\//i.test(u.pathname) &&
            !pages.some(function (x) { return x.replace(/\.aspx$/i, '').toLowerCase() === p.toLowerCase(); })) pages.push(u.pathname);
      } catch (e) { /* not a link */ }
    });
    line('ECM Page Map v' + VERSION + ' - all case pages, ' + pages.length + ' of them');
    line('');
    for (var i = 0; i < pages.length; i++) {
      var label = 'Page ' + (i + 1) + ' of ' + pages.length;
      line('==== ' + mask(pages[i]) + ' ====');
      show();
      var p = await inFrame(location.origin + pages[i] + '?caseid=' + id, label);
      if (p.error) {
        line('  ' + (p.error === 'LOGIN' ? 'sent to the login page - log in again and run this again' : p.error));
        line('');
        show();
        if (p.error === 'LOGIN') return;
        continue;
      }
      line('  Title: "' + short(p.title, 70) + '"' + (p.late ? '   (still loading after ' + PAGE_TIMEOUT_MS / 1000 + ' s - mapped as far as it had got)' : ''));
      if (/resource cannot be found|not found|404/i.test(p.title)) {
        line('  (not a page on this ECM)');
      } else {
        mapDoc(p.doc, 0);
        if (/requirements/i.test(pages[i])) {
          line('  Fields in the page as the server sends it (the tab it opens on):');
          out = out.concat(await requirementsAsSent(id));
        }
      }
      try { p.frame.remove(); } catch (e) { /* gone */ }
      line('');
      show();
    }
  }
})();
