/*
  ECM Page Map
  Run on an ECM case page while logged in. It opens each of the case's pages in a hidden frame -
  Requirements, Customer / Focal Entity info, Statistics, Research, Entity Relations and any other
  case page linked from where you are - and lists where things are on each:
    - every labelled field: its label, the element id, the kind of box and how long its text is;
    - every table: the heading above it, its column headers, how many rows, and for each column
      what kind of values it holds (text, amount, date, number, email, phone) and how many are
      filled;
    - the tabs and the buttons that export or download.
  For the Requirements page it also lists the fields of every tab, from the page as the server
  sends it. It never shows what a field or cell says - only labels, headers, lengths and counts -
  and any run of 5 or more digits is shown as #. Copy the report and send it back, to decide what
  the ECM to Tool panel should pick up.
*/
(function () {
  if (document.getElementById('__ecmPageMap')) return;

  var VERSION = '2026-11-26';
  var PAGE_TIMEOUT_MS = 60000;
  var SETTLE_MS = 1500;          /* after a page has loaded, time for its own scripts to fill it */
  var FRAME_CSS = 'position:fixed;left:-10000px;top:0;width:1400px;height:900px;border:0;opacity:0;pointer-events:none';
  var DEFAULT_PAGES = ['/ECM/Case/Requirements.aspx', '/ECM/Case/CustomerInfo.aspx', '/ECM/Case/FocalEntity.aspx',
    '/ECM/Case/Statistics.aspx', '/ECM/Case/Research.aspx', '/ECM/Case/EntityRelations.aspx'];
  var out = [];

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function mask(s) { return String(s == null ? '' : s).replace(/\d{5,}/g, '#').replace(/\s+/g, ' ').trim(); }
  function short(s, n) { s = mask(s); return s.length > n ? s.slice(0, n) + '...' : s; }
  function line(s) { out.push(s); }
  function isLogin(url) { return /\/Login/i.test(url); }

  /* ---- The panel */
  var panel = document.createElement('div');
  panel.id = '__ecmPageMap';
  panel.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483647;width:560px;box-sizing:border-box;' +
    'background:#1f2937;color:#f9fafb;padding:12px;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.4);' +
    'font:13px/1.4 Segoe UI,Arial,sans-serif;text-align:left';
  panel.innerHTML =
    '<div style="display:flex;justify-content:space-between;align-items:center;margin:0 0 8px">' +
    '<b style="font-size:14px">ECM Page Map <span style="font-weight:400;font-size:11px;color:#9ca3af">v' + VERSION + '</span></b>' +
    '<span class="__mapNote" style="font-size:12px;color:#9ca3af"></span></div>' +
    '<textarea readonly rows="20" style="display:block;width:100%;box-sizing:border-box;margin:0;padding:6px 8px;' +
    'border:1px solid #4b5563;border-radius:6px;background:#111827;color:#e5e7eb;font:12px/1.45 Consolas,monospace;' +
    'white-space:pre;resize:vertical"></textarea>' +
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin:8px 0 0">' +
    '<button class="__mapCopy" style="all:unset;text-align:center;height:30px;line-height:30px;border-radius:6px;' +
    'cursor:pointer;background:#2563eb;color:#fff;font-weight:600">Copy report</button>' +
    '<button class="__mapClose" style="all:unset;text-align:center;height:30px;line-height:30px;border-radius:6px;' +
    'cursor:pointer;background:#e5e7eb;color:#111827">Close</button></div>' +
    '<div style="margin:8px 0 0;font-size:12px;color:#9ca3af">Labels, headers, lengths and counts only - never what a ' +
    'field or cell says. Read it through before sending it.</div>';
  var ta = panel.querySelector('textarea'), note = panel.querySelector('.__mapNote');
  function show() { ta.value = out.join('\n'); }
  panel.querySelector('.__mapClose').onclick = function (e) { e.preventDefault(); panel.remove(); };
  panel.querySelector('.__mapCopy').onclick = function (e) {
    e.preventDefault();
    var done = function () { note.textContent = 'Copied.'; };
    var fallback = function () { ta.select(); document.execCommand('copy'); done(); };
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(ta.value).then(done, fallback); else fallback();
  };
  document.body.appendChild(panel);

  /* ---- What kind of value a cell or box holds (the value itself is never kept) */
  function kindOf(v) {
    v = (v || '').replace(/\s+/g, ' ').trim();
    if (!v) return '';
    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)) return 'email';
    if (/^[-(]?\s*[$€£₹]?\s*-?\d{1,3}(,\d{3})*\.\d{2}\)?$/.test(v) || /^[$€£₹]/.test(v)) return 'amount';
    if (/^\d{1,4}[\/\-.]\d{1,2}[\/\-.]\d{1,4}\b/.test(v) || /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d/i.test(v)) return 'date';
    if (/^-?\d+(\.\d+)?%?$/.test(v)) return 'number';
    if (/^[+\d\s().\-x]+$/i.test(v) && (v.match(/\d/g) || []).length >= 7) return 'phone';
    return 'text';
  }
  function boxText(el) {
    if (!el) return '';
    if (el.tagName === 'SELECT') return el.selectedIndex >= 0 ? el.options[el.selectedIndex].text : '';
    if ('value' in el && el.tagName !== 'BUTTON' && el.tagName !== 'LI') return el.value || '';
    return el.textContent || '';
  }
  function desc(el) {
    var s = el.tagName.toLowerCase();
    if (el.tagName === 'INPUT' && el.type) s += '[' + el.type + ']';
    if (el.id) s += ' id="' + mask(el.id) + '"';
    return s;
  }
  var BOX = 'textarea, select, input:not([type=hidden]):not([type=button]):not([type=submit]):not([type=checkbox]):not([type=radio])';

  /* ---- A page's labelled fields */
  function fields(doc) {
    var rows = [], seen = [];
    function add(label, box, valueText) {
      label = short(label, 60);
      if (!label || seen.indexOf(label + '|' + (box ? box.id : '')) >= 0) return;
      seen.push(label + '|' + (box ? box.id : ''));
      var v = box ? boxText(box) : valueText;
      rows.push('  "' + label + '" -> ' + (box ? desc(box) : 'text') + ', ' + kindOrEmpty(v) + ', ' + (v || '').trim().length + ' characters');
    }
    /* Requirements fields: "..._ReqLabel_N" and the box whose id ends in the same _N. */
    Array.prototype.forEach.call(doc.querySelectorAll('[id*="ReqLabel_"]'), function (lab) {
      var m = /^(.*)ReqLabel_(\d+)$/.exec(lab.id), box = null;
      if (!m) return;
      Array.prototype.some.call(doc.querySelectorAll(BOX), function (el) {
        var i = el.id || '';
        if (i.indexOf(m[1]) === 0 && i.slice(-(m[2].length + 1)) === '_' + m[2]) { box = el; return true; }
        return false;
      });
      add(lab.textContent, box, box ? '' : (doc.getElementById(m[1] + 'divSoureField_' + m[2]) || {}).textContent);
    });
    /* Focal Entity rows: "..._lblText_N" and the panel "..._pnlControl..._N". */
    Array.prototype.forEach.call(doc.querySelectorAll('[id*="lblText_"]'), function (lab) {
      var n = /_(\d+)$/.exec(lab.id), panelEl = null;
      if (!n) return;
      Array.prototype.some.call(doc.querySelectorAll('[id*="pnlControl"]'), function (p) {
        if (new RegExp('_' + n[1] + '$').test(p.id)) { panelEl = p; return true; }
        return false;
      });
      if (panelEl) add(lab.textContent, panelEl.querySelector(BOX), panelEl.textContent);
    });
    /* <label for=...> */
    Array.prototype.forEach.call(doc.querySelectorAll('label[for]'), function (lab) {
      var box = doc.getElementById(lab.getAttribute('for'));
      if (box) add(lab.textContent, box.matches && box.matches(BOX) ? box : null, box.textContent);
    });
    /* Two-cell rows "Label | value", and "Label: value" lines. */
    Array.prototype.forEach.call(doc.querySelectorAll('tr'), function (tr) {
      if (tr.cells.length === 2 && tr.cells[0].textContent.trim().length < 50 && !tr.querySelector('table')) {
        add(tr.cells[0].textContent, tr.cells[1].querySelector(BOX), tr.cells[1].textContent);
      }
    });
    Array.prototype.forEach.call(doc.querySelectorAll('span,label,b,strong,dt,div,p,li'), function (el) {
      if (el.children.length) return;
      var t = (el.textContent || '').trim(), m = /^([^:]{2,40}):\s*(.*)$/.exec(t);
      if (!m) return;
      if (m[2]) add(m[1], null, m[2]);
      else if (el.nextElementSibling && !el.nextElementSibling.children.length) add(m[1], null, el.nextElementSibling.textContent);
    });
    return rows;
  }
  function kindOrEmpty(v) { var k = kindOf(v); return k ? k : 'empty'; }

  /* ---- A page's tables */
  function headerRowOf(table) {
    var t, i, tables, host, k, found = null;
    if (table.tHead && table.tHead.rows.length) return table.tHead.rows[table.tHead.rows.length - 1];
    if (table.rows.length && table.rows[0].querySelector('th')) return table.rows[0];
    for (host = table.parentElement, k = 0; host && k < 4 && !found; host = host.parentElement, k++) {
      tables = host.querySelectorAll('table');
      for (i = 0; i < tables.length && tables[i] !== table; i++) {
        t = tables[i];
        if (t.rows.length && t.rows[t.rows.length - 1].querySelector('th') && !t.contains(table)) found = t;
      }
    }
    return found ? found.rows[found.rows.length - 1] : null;
  }
  function headingBefore(el) {
    var doc = el.ownerDocument, all = doc.querySelectorAll('h1,h2,h3,h4,h5,legend,caption,.box-title,.panel-title,.card-title'), best = '';
    Array.prototype.forEach.call(all, function (h) {
      if (h.compareDocumentPosition(el) & 4 && !h.contains(el)) best = h.textContent;   /* h comes before el */
    });
    return short(best, 50);
  }
  function tables(doc) {
    var rows = [];
    Array.prototype.forEach.call(doc.querySelectorAll('table'), function (table) {
      if (table.querySelector('table')) return;                        /* a layout table around others */
      var head = headerRowOf(table), body = Array.prototype.filter.call(table.rows, function (r) {
        return r !== head && !r.querySelector('th') && r.cells.length > 1;
      });
      if (!head && body.length < 2) return;                           /* not a data table */
      if (!body.length) return;                   /* a grid's header on its own: listed with its rows */
      var names = [], kinds = [], c, h, pos = 0;
      if (head) for (h = head.firstElementChild; h; h = h.nextElementSibling) {
        for (c = 0; c < (h.colSpan || 1); c++) names[pos++] = short(h.textContent, 30) || '(no header)';
      }
      var nCols = Math.max(names.length, body.reduce(function (m, r) { return Math.max(m, r.cells.length); }, 0));
      for (c = 0; c < nCols; c++) kinds[c] = {};
      body.slice(0, 200).forEach(function (r) {
        var col = 0;
        Array.prototype.forEach.call(r.cells, function (cell) {
          var k = kindOf(cell.textContent);
          if (k && kinds[col]) kinds[col][k] = (kinds[col][k] || 0) + 1;
          col += cell.colSpan || 1;
        });
      });
      rows.push('  Table' + (table.id ? ' id="' + mask(table.id) + '"' : '') + (headingBefore(table) ? ' under "' + headingBefore(table) + '"' : '') +
        ': ' + body.length + ' row(s)' + (table.getClientRects().length ? '' : ' (not shown)'));
      for (c = 0; c < nCols; c++) {
        var ks = Object.keys(kinds[c]).map(function (k) { return k + ' ' + kinds[c][k]; }).join(', ');
        rows.push('    ' + (c + 1) + '. "' + (names[c] || '(no header)') + '": ' + (ks || 'all empty'));
      }
    });
    return rows;
  }

  function actions(doc) {
    return Array.prototype.filter.call(doc.querySelectorAll('a, button, input[type=button], input[type=submit]'), function (el) {
      return /export|download|print|pdf|excel|generate/i.test((el.innerText || el.value || '') + ' ' + (el.id || ''));
    }).slice(0, 25).map(function (el) { return '  "' + short(el.innerText || el.value || '', 40) + '" ' + desc(el); });
  }
  function tabs(doc) {
    return Array.prototype.map.call(doc.querySelectorAll('[role=tab], .nav-tabs a, .rtsLink, .tab a, .tabs a'), function (t) {
      return '"' + short(t.innerText || t.textContent, 40) + '"';
    });
  }

  /* ---- Loading a page in a hidden frame */
  async function inFrame(url) {
    var f = document.createElement('iframe'), d, waited = 0;
    f.style.cssText = FRAME_CSS;
    f.src = url;
    document.body.appendChild(f);
    try {
      while (waited < PAGE_TIMEOUT_MS) {
        await sleep(250);
        waited += 250;
        try { d = f.contentDocument; } catch (e) { return { error: 'the page would not open in a frame' }; }
        if (!d) return { error: 'the page would not open in a frame' };
        if (isLogin(d.location.href)) return { error: 'LOGIN' };
        if (d.readyState === 'complete' && d.location.href !== 'about:blank') break;
      }
      if (waited >= PAGE_TIMEOUT_MS) return { error: 'did not finish loading' };
      await sleep(SETTLE_MS);
      d = f.contentDocument;
      return { doc: d, title: d.title, path: d.location.pathname };
    } finally {
      setTimeout(function () { f.remove(); }, 0);
    }
  }

  /* Requirements as the server sends it holds every tab's fields: listed by tab. */
  async function requirementsAllTabs(id) {
    var res = await fetch(location.origin + '/ECM/Case/Requirements.aspx?caseid=' + id, { credentials: 'same-origin' });
    if (isLogin(res.url) || !res.ok) return [];
    var d = new DOMParser().parseFromString(await res.text(), 'text/html'), byTab = {}, order = [];
    Array.prototype.forEach.call(d.querySelectorAll('[id*="ReqLabel_"]'), function (lab) {
      var m = /lvwRequirementDetails_(\d+)_/.exec(lab.id), tab = m ? m[1] : '?';
      if (!byTab[tab]) { byTab[tab] = []; order.push(tab); }
      var box = null, mm = /^(.*)ReqLabel_(\d+)$/.exec(lab.id);
      if (mm) Array.prototype.some.call(d.querySelectorAll(BOX), function (el) {
        var i = el.id || '';
        if (i.indexOf(mm[1]) === 0 && i.slice(-(mm[2].length + 1)) === '_' + mm[2]) { box = el; return true; }
        return false;
      });
      var v = box ? (box.tagName === 'TEXTAREA' ? box.textContent : box.tagName === 'SELECT' ?
        ((box.querySelector('option[selected]') || {}).textContent || '') : box.getAttribute('value') || '') : '';
      byTab[tab].push('    "' + short(lab.textContent, 60) + '" -> ' + (box ? desc(box) : 'no box') + ', ' + kindOrEmpty(v) + ', ' + v.trim().length + ' characters');
    });
    var rows = [];
    order.forEach(function (t) { rows.push('  Tab ' + t + ' (' + byTab[t].length + ' fields):'); rows = rows.concat(byTab[t]); });
    return rows;
  }

  /* ---- Run */
  async function run() {
    var id = (/[?&]caseid=(\d+)/i.exec(location.search) || /caseid=(\d+)/i.exec(location.href) || [])[1] || '';
    if (!id) id = ((window.prompt('ECM ID of the case to map:') || '').match(/\d{3,}/) || [''])[0];
    if (!id) { line('No ECM ID - open a case page, or type its ECM ID.'); show(); return; }
    var pages = DEFAULT_PAGES.slice();
    Array.prototype.forEach.call(document.querySelectorAll('a[href*="caseid="], a[href*="CaseId="]'), function (a) {
      try {
        var u = new URL(a.getAttribute('href'), location.href);
        if (u.origin === location.origin && /\/ECM\/Case\//i.test(u.pathname) && pages.indexOf(u.pathname) < 0) pages.push(u.pathname);
      } catch (e) { /* not a link */ }
    });
    line('ECM Page Map v' + VERSION + ' - case #, ' + pages.length + ' page(s)');
    line('');
    for (var i = 0; i < pages.length; i++) {
      note.textContent = 'Page ' + (i + 1) + ' of ' + pages.length + ' ...';
      var url = location.origin + pages[i] + '?caseid=' + id;
      line('==== ' + mask(pages[i]) + ' ====');
      var p = await inFrame(url);
      if (p.error) {
        line('  ' + (p.error === 'LOGIN' ? 'sent to the login page - log in again and run this again' : p.error));
        line('');
        show();
        if (p.error === 'LOGIN') break;
        continue;
      }
      line('  Title: "' + short(p.title, 60) + '"' + (p.path !== pages[i] ? '   (opened as ' + mask(p.path) + ')' : ''));
      if ((p.doc.body ? p.doc.body.innerText.length : 0) < 300 && /not found|error|404|denied/i.test(p.doc.body ? p.doc.body.innerText : '')) {
        line('  (looks like an error page - this case may not have it)');
      }
      var t = tabs(p.doc);
      if (t.length) line('  Tabs: ' + t.join(', '));
      var f = fields(p.doc);
      line('  Fields (' + f.length + '):');
      out = out.concat(f);
      var tb = tables(p.doc);
      line('  Tables:');
      out = out.concat(tb.length ? tb : ['  (none)']);
      var a = actions(p.doc);
      if (a.length) { line('  Export / download buttons:'); out = out.concat(a); }
      if (/requirements/i.test(pages[i])) {
        line('  Every tab, from the page as the server sends it:');
        out = out.concat(await requirementsAllTabs(id));
      }
      line('');
      show();
    }
    note.textContent = 'Done.';
    show();
  }
  run().catch(function (e) { line('Stopped: ' + e.message); note.textContent = 'Stopped.'; show(); });
})();
