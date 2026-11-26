/*
  ECM to Tool
  A floating panel on an ECM case page that gathers what the AML tool's Sheet1 needs and copies
  it for the tool in one go.
    - It reads the case from ECM: ECM Case, Velocity Alert ID, Customer Name, Customer Address,
      Country and Program.
    - While it is open, anything you copy (Ctrl+C) on the ECM page is taken in: it works out
      what it is from the column or label it was copied from - a counterparty from a
      Beneficiary / Originator column, a phone, an email, an address - and puts it in its place,
      cleaned up (stray spaces, odd characters). Each one can be moved to another field or
      undone. "Statistics" opens the case's Statistics page over this one, to copy counterparties
      from without leaving the page.
    - "Copy to tool": in Excel click any cell in the tool (don't double-click into one) and press
      Ctrl+V - the tool's Ctrl+V (Module2 OsddPaste) fills Sheet1. "Copy" beside a field copies
      just that field, which needs nothing in the tool.
  The case is kept for this tab (sessionStorage) until the tab closes, so a reload loses nothing.
  Run on any ECM page while logged in: add ecm-to-tool-bookmarklet.txt as a favorite, or paste
  this into the Console (Ctrl+Shift+J). Uses your existing session; nothing is sent anywhere else.
*/
(function () {
  if (document.getElementById('__ecmToTool')) return;

  var VERSION = '2026-11-26c';
  var REQ_BASE = location.origin + '/ECM/Case/Requirements.aspx?caseid=';
  var STAT_BASE = location.origin + '/ECM/Case/Statistics.aspx?caseid=';
  /* Focal Entity info tab; the second address is tried if the first does not answer. */
  var FOCAL_BASES = [location.origin + '/ECM/Case/CustomerInfo?caseid=', location.origin + '/ECM/Case/FocalEntity.aspx?caseid='];
  /* Off-screen but rendered: page text is only readable from a frame that is not hidden. */
  var FRAME_CSS = 'position:fixed;left:-10000px;top:0;width:1200px;height:800px;border:0;opacity:0;pointer-events:none';
  var POLL_MS = 200;
  var PAGE_TIMEOUT_MS = 60000;
  /* What the tool's Ctrl+V looks for: this mark first, then key=value pairs split by SEP. */
  var MARK = 'AMLTOOL1';
  var SEP = '¦';
  var STORE = '__ecmToTool';
  var CASE_FIELDS = [['ecm', 'ECM Case'], ['alert', 'Alert ID'], ['progdesc', 'Program (description)'], ['progname', 'Program (name)']];
  var CUST_FIELDS = [['name', 'Customer Name'], ['address', 'Customer Address'], ['country', 'Country'],
    ['phone', 'Phone'], ['email', 'Email'], ['oaddr1', 'Other address 1'], ['oaddr2', 'Other address 2'], ['oaddr3', 'Other address 3']];
  var CP_COUNT = 5;
  /* The fields ECM gives (Read refreshes these); the rest come from what is copied or typed. */
  var READ_KEYS = ['alert', 'name', 'address', 'country', 'progdesc', 'progname'];

  /* ---- Reading ECM: the same readers as ecm-export.js, which work on ECM as it is. */
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function isLogin(url) { return /\/Login/i.test(url); }

  function clean(s) { return (s || '').replace(/\s+/g, ' ').trim(); }

  function safeName(s) { return (s || '').replace(/[\\\/:*?"<>|\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60); }

  /* Value shown next to a label such as "Customer Name:" - on the same line, or in a text box /
     text in the label's own row. preferBox checks the row first (requirement fields, whose label
     sits beside help text). Hidden elements are ignored, and the search never climbs into an
     area holding a second label, so it cannot pick up the next field's value. */
  function readField(doc, label, preferBox) {
    /* Label must be followed by ":" or end of line, so "State" never matches "Statement". */
    var match = new RegExp('^\\s*' + label + '\\s*(:|\\n|$)', 'i');
    var rx = new RegExp('^\\s*' + label + '\\s*:?\\s*', 'i');
    var shown = function (el) { return el.getClientRects().length > 0; };
    var els = Array.prototype.filter.call(doc.querySelectorAll('body *'), function (el) {
      if (/^(SCRIPT|STYLE|OPTION|SELECT|TEXTAREA)$/.test(el.tagName) || !shown(el)) return false;
      var t = (el.innerText || '').trim();
      return t.length < 400 && match.test(t);
    });
    els = els.filter(function (el) { return !els.some(function (o) { return o !== el && el.contains(o); }); });

    /* Labels for other fields inside an area (e.g. "City:" when looking for "Street Address"). */
    function otherLabels(area) {
      return Array.prototype.filter.call(area.querySelectorAll('*'), function (e) {
        var t = (e.innerText || '').trim();
        return !e.children.length && shown(e) && /^[^:\n]{2,60}:\s*$/.test(t) && !match.test(t);
      }).length;
    }
    function boxText(inp) {
      if (inp.tagName !== 'SELECT') return inp.value;
      var o = inp.options[inp.selectedIndex];
      return o && o.value !== '' && !/^\s*(--|select\b)/i.test(o.text) ? o.text : '';
    }
    function inlineValue() {
      for (var j = 0; j < els.length; j++) {
        var rest = els[j].innerText.trim().replace(rx, '').split('\n')[0].trim();
        if (rest) return rest;
      }
      return '';
    }
    var blank = false; /* the row has an empty box: the field is blank */
    function rowValue() {
      for (var j = 0; j < els.length; j++) {
        for (var a = els[j].parentElement, k = 0; a && k < 4; a = a.parentElement, k++) {
          if (otherLabels(a) > 0) break;
          var inp = a.querySelector('input:not([type=hidden]):not([type=button]):not([type=submit]):not([type=checkbox]):not([type=radio]), select, textarea');
          var val = inp ? boxText(inp) : '';
          if (val && val.trim()) return val.trim();
          if (inp) { blank = true; break; } /* do not read help text instead */
          var lines = (a.innerText || '').split('\n').map(function (x) { return x.trim(); }).filter(function (x) {
            return x && x !== '?' && !match.test(x) && !/:\s*$/.test(x);
          });
          if (lines.length) return lines[0];
        }
      }
      return '';
    }
    if (!preferBox) return inlineValue() || rowValue();
    var v = rowValue();
    return v || (blank ? '' : inlineValue());
  }

  function firstField(doc, labels) {
    for (var i = 0; i < labels.length; i++) {
      var v = readField(doc, labels[i], true);
      if (v) return v;
    }
    return '';
  }

  /* "US - United States" -> "US" for the combined address. */
  function shortCode(v) { var m = /^([A-Z]{2,3}) - /.exec(v); return m ? m[1] : v; }

  /* Address from the requirement fields: Street Address, City, State, Zip Code, Country
     (or the same fields prefixed "Permanent"). */
  function readAddress(doc, permanent) {
    var p = permanent ? 'Permanent ' : '';
    var a = {
      street: firstField(doc, permanent ? ['Permanent Address', 'Permanent Street Address'] : ['Street Address']),
      city: firstField(doc, [p + 'City']),
      state: firstField(doc, [p + 'State']),
      zip: firstField(doc, [p + 'Zip Code', p + 'Zip', p + 'Postal Code']),
      country: firstField(doc, [p + 'Country'])
    };
    a.full = [a.street, a.city, [shortCode(a.state), a.zip].filter(Boolean).join(' '), shortCode(a.country)]
      .filter(Boolean).join(', ');
    return a;
  }

  /* Load a page in an off-screen frame (not a pop-up, so never blocked), wait until ready(doc)
     returns something, then call use(doc, thatValue). On failure use(null, reason).
     ready() is tried as soon as the page's own content is parsed - it does not wait for
     embedded frames and images unless it chooses to. */
  async function withFrame(url, ready, use) {
    var f = document.createElement('iframe');
    f.style.cssText = FRAME_CSS;
    f.src = url;
    document.body.appendChild(f);
    try {
      var d, r = null, waited = 0;
      while (!r && waited < PAGE_TIMEOUT_MS) {
        await sleep(POLL_MS);
        waited += POLL_MS;
        try { d = f.contentDocument; } catch (e) { d = null; }
        if (!d) return await use(null, 'page could not load (error page or frames not allowed)');
        if (isLogin(d.location.href)) throw new Error('LOGIN');
        if (d.readyState !== 'loading' && d.location.href !== 'about:blank') r = ready(d);
      }
      return await use(r ? d : null, r || 'page did not finish loading');
    } finally {
      f.remove();
    }
  }

  /* Every stylesheet has arrived, so hidden help text is really hidden. */
  function stylesLoaded(d) {
    return Array.prototype.every.call(d.querySelectorAll('link[rel~="stylesheet"]'), function (l) { return !!l.sheet; });
  }

  async function waitComplete(d) {
    for (var waited = 0; d.readyState !== 'complete' && waited < PAGE_TIMEOUT_MS; waited += POLL_MS) await sleep(POLL_MS);
  }

  /* The Requirements page as the server sends it, fetched once per alert: the details and the
     narrative are both read from it. workAlert drops it when the alert is done. */
  var reqPages = {};
  function reqPage(id) {
    if (!reqPages[id]) {
      reqPages[id] = fetch(REQ_BASE + id, { credentials: 'same-origin' }).then(function (res) {
        if (isLogin(res.url)) throw new Error('LOGIN');
        return res.ok ? res.text() : null;
      }).then(function (html) {
        return html == null ? null : new DOMParser().parseFromString(html, 'text/html');
      });
    }
    return reqPages[id];
  }

  /* Fast path: fetch the Requirements page as plain HTML (no scripts, styles or frames)
     and read the fields by ECM's own element ids. Returns null when something needed is
     not in the raw HTML - the caller then falls back to the full-page readInfoFrame. */
  async function readInfoFast(id) {
    var d = await reqPage(id);
    if (!d) return null;

    /* Header lines written as "Label: value" (Customer Name, Customer Internal ID). */
    function header(label) {
      var rx = new RegExp('^\\s*' + label + '\\s*:\\s*([^\\n]*)', 'i'), best = null;
      Array.prototype.forEach.call(d.querySelectorAll('div,span,td,th,label,b,strong,p,li'), function (el) {
        var t = el.textContent.replace(/\s+/g, ' ').trim();
        if (t.length < 200 && rx.test(t)) best = el;   /* last match = innermost element */
      });
      if (!best) return '';
      return clean(best.textContent.replace(/\s+/g, ' ').trim().replace(new RegExp('^\\s*' + label + '\\s*:\\s*', 'i'), ''));
    }
    /* Requirement rows: <... id="..._ReqLabel_N">Label:</...> and the value in "..._divSoureField_N". */
    function req(label) {
      var rx = new RegExp('^\\s*' + label + '\\s*:?\\s*\\*?\\s*$', 'i');
      var labels = d.querySelectorAll('[id*="ReqLabel_"]');
      for (var i = 0; i < labels.length; i++) {
        if (!rx.test(labels[i].textContent)) continue;
        var m = /^(.*)ReqLabel_(\d+)$/.exec(labels[i].id);
        if (!m) continue;
        var field = d.getElementById(m[1] + 'divSoureField_' + m[2]);
        if (!field) return '';
        var inp = field.querySelector('input:not([type=hidden]):not([type=button]):not([type=submit]):not([type=checkbox]):not([type=radio]), select, textarea');
        if (inp && inp.tagName === 'SELECT') {
          var o = inp.querySelector('option[selected]');
          return o && o.value !== '' && !/^\s*(--|select\b)/i.test(o.textContent) ? clean(o.textContent) : '';
        }
        if (inp && inp.tagName === 'TEXTAREA') return clean(inp.textContent);
        if (inp) return clean(inp.getAttribute('value') || '');
        return clean(field.textContent);
      }
      return '';
    }
    function addr(permanent) {
      var p = permanent ? 'Permanent ' : '';
      var a = {
        street: req(permanent ? 'Permanent Address' : 'Street Address') || (permanent ? req('Permanent Street Address') : ''),
        city: req(p + 'City'), state: req(p + 'State'),
        zip: req(p + 'Zip Code') || req(p + 'Zip') || req(p + 'Postal Code'),
        country: req(p + 'Country')
      };
      a.full = [a.street, a.city, [shortCode(a.state), a.zip].filter(Boolean).join(' '), shortCode(a.country)].filter(Boolean).join(', ');
      return a;
    }

    var info = {
      customer: header('Customer Name'),
      internalId: header('Customer Internal ID'),
      velocity: req('Velocity Alert ID'),
      address: addr(false),
      permanent: addr(true)
    };
    return info.customer && info.velocity ? info : null;
  }

  /* Focal Entity info page: "Customer Details" rows, each a label
     (..._rptCustomerDetails_lblText_N, e.g. "ProgramDescription") and its value panel
     (..._rptCustomerDetails_pnlControl<anything>_N). Fields are found by label text, not
     by row number, since rows can differ between cases. Read from the raw HTML. */
  async function readFocal(id) {
    for (var b = 0; b < FOCAL_BASES.length; b++) {
      var res = await fetch(FOCAL_BASES[b] + id, { credentials: 'same-origin' });
      if (isLogin(res.url)) throw new Error('LOGIN');
      if (!res.ok) continue;
      var d = new DOMParser().parseFromString(await res.text(), 'text/html');
      if (!d.querySelector('[id*="rptCustomerDetails_lblText_"]')) continue;
      return {
        programId: focalField(d, 'ProgramId'),
        programName: focalField(d, 'ProgramName'),
        programDescription: focalField(d, 'ProgramDescription')
      };
    }
    return { error: 'Focal Entity info page not found' };
  }

  function focalField(d, label) {
    var norm = function (t) { return (t || '').replace(/[\s:_]+/g, '').toLowerCase(); };
    var labels = d.querySelectorAll('[id*="rptCustomerDetails_lblText_"]');
    for (var i = 0; i < labels.length; i++) {
      if (norm(labels[i].textContent) !== norm(label)) continue;
      var n = /_(\d+)$/.exec(labels[i].id);
      if (!n) continue;
      var panel = null;
      Array.prototype.some.call(d.querySelectorAll('[id*="rptCustomerDetails_pnlControl"]'), function (p) {
        if (new RegExp('_' + n[1] + '$').test(p.id)) { panel = p; return true; }
        return false;
      });
      if (!panel) return '';
      var inp = panel.querySelector('input:not([type=hidden]):not([type=button]):not([type=submit]), select, textarea');
      if (inp && inp.tagName === 'SELECT') {
        var o = inp.querySelector('option[selected]');
        return o ? clean(o.textContent) : '';
      }
      if (inp && inp.tagName === 'TEXTAREA') return clean(inp.textContent);
      if (inp) return clean(inp.getAttribute('value') || '');
      /* Text panel: "ProgramDescription: value" - drop the label part. */
      var t = clean(panel.textContent);
      var m = new RegExp('^\\s*' + label.split('').join('\\s*') + '\\s*:?\\s*', 'i').exec(t);
      return clean(m ? t.slice(m[0].length) : t);
    }
    return '';
  }

  async function readInfo(id) {
    var fast = await readInfoFast(id);
    if (fast) { fast.how = 'fast'; return fast; }
    var full = await readInfoFrame(id);
    if (full) full.how = 'full page';
    return full;
  }

  function readInfoFrame(id) {
    return withFrame(REQ_BASE + id, function (d) {
      return d.body && stylesLoaded(d) && /Customer Name/i.test(d.body.innerText) ? true : null;
    }, function (d, why) {
      if (!d) return { error: why };
      return {
        customer: readField(d, 'Customer Name'),
        internalId: readField(d, 'Customer Internal ID'),
        address: readAddress(d, false),
        permanent: readAddress(d, true),
        velocity: readField(d, 'Velocity Alert ID', true)
      };
    });
  }


  /* ---- Cleaning: conservative - spacing and stray characters only; Sheet1 capitalises. */
  function tidy(s, kind) {
    s = String(s == null ? '' : s)
      .replace(/[​-‍⁠﻿]/g, '')
      .replace(/[   ]/g, ' ')
      .replace(/[‘’‚′]/g, "'")
      .replace(/[“”„″]/g, '"')
      .replace(/[¦\t\r\n]+/g, ' ')
      .replace(/\s+/g, ' ').trim()
      .replace(/\s+([,;])/g, '$1')
      .replace(/([,;])(\s*[,;])+/g, '$1')
      .replace(/^(?:[-•·*]\s+|[,;:|\s])+/, '')
      .replace(/[,;:|\s]+$/, '');
    if (kind === 'email') s = s.replace(/^mailto:/i, '').replace(/\s+/g, '').toLowerCase();
    if (kind === 'phone') s = s.replace(/[^\d+\-().x;\s]/gi, '').replace(/\s+/g, ' ').replace(/\s+;/g, ';').replace(/;(?=\S)/g, '; ').trim();
    return s;
  }
  function kindOfKey(key) { return /email$/.test(key) ? 'email' : /phone$/.test(key) ? 'phone' : ''; }

  /* ---- What a copied value is */
  var EMAIL_RX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  function digits(v) { return (v.match(/\d/g) || []).length; }
  function looksAmount(v) { return /^[-(]?\s*[$€£₹]?\s*-?\d{1,3}(,\d{3})*(\.\d+)?\s*\)?$/.test(v) || /^[-(]?[$€£₹]?\s*\d+\.\d{2}\)?$/.test(v) || /^[$€£₹]/.test(v); }
  function looksDate(v) { return /^\d{1,4}[\/\-.]\d{1,2}[\/\-.]\d{1,4}\b/.test(v) || /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d/i.test(v); }
  function looksCount(v) { return /^\d{1,6}(\.\d+)?%?$/.test(v); }
  function looksId(v) { return /^[A-Za-z]{0,6}[-_]?\d{5,}$/.test(v) || /^[0-9a-f]{8}-[0-9a-f]{4}-/i.test(v); }
  function looksPhone(v) {
    return /^[+\d\s().\-x]+$/i.test(v) && digits(v) >= 7 && digits(v) <= 15 && !/\.\d{2}$/.test(v) && !looksDate(v);
  }
  function looksAddress(v) {
    return (/\d/.test(v) && /\b(st|street|ave|avenue|rd|road|blvd|lane|ln|drive|dr|way|suite|ste|apt|unit|floor|fl|po box|calle|strasse|straße|marg|nagar)\b/i.test(v)) ||
      (v.split(',').length >= 3 && /\d/.test(v));
  }
  /* kind: cpname, cpaddr, name, address, phone, email, country, skip (an amount, date, id...)
     or unknown (no telling - the user says). */
  function kindOf(v, header, onStats) {
    var h = (header || '').toLowerCase();
    var cp = /counterpart|beneficiar|originator|payee|payer|remitter|sender|receiver|recipient|merchant|creditor|debtor/.test(h);
    if (/e-?mail/.test(h) || EMAIL_RX.test(v)) return 'email';
    if (/phone|mobile|\btel\b|telephone|contact (no|number)/.test(h)) return 'phone';
    if (/address|street|city|zip|postal/.test(h)) return cp ? 'cpaddr' : 'address';
    /* Whole words: "count" must not catch "Counterparty". */
    if (/\b(amount|amt|total|sum|count|date|time|id|number|no|ref|reference|status|type|currency|balance|rule|score)\b|%/.test(h)) return 'skip';
    if (cp) return 'cpname';
    if (/customer|account name|client|focal/.test(h) && /name/.test(h)) return 'name';
    if (/country/.test(h)) return 'country';
    if (looksAmount(v) || looksDate(v) || looksCount(v) || looksId(v)) return 'skip';
    if (looksPhone(v)) return 'phone';
    if (looksAddress(v)) return onStats ? 'cpaddr' : 'address';
    return onStats ? 'cpname' : 'unknown';
  }

  /* ---- Where a copied value came from: its column's header or its field's label */
  function columnHeader(cell) {
    var row = cell.parentElement, table = cell.closest('table'), col = 0, c, headRow = null, pos = 0, h;
    if (!row || !table) return '';
    for (c = row.firstElementChild; c && c !== cell; c = c.nextElementSibling) col += c.colSpan || 1;
    return headerAt(table, row, col);
  }
  function headerAt(table, row, col) {
    var headRow = null, pos = 0, h, t, i, tables, host, k, found = null;
    if (table.tHead && table.tHead.rows.length) headRow = table.tHead.rows[table.tHead.rows.length - 1];
    if (!headRow && table.rows.length && table.rows[0] !== row && table.rows[0].querySelector('th')) headRow = table.rows[0];
    if (!headRow) {
      /* A grid with fixed headers: its header table sits just before the rows' own block,
         inside the same grid (two levels up at most), with as many columns. */
      for (host = table.parentElement, k = 0; host && k < 2 && !found; host = host.parentElement, k++) {
        tables = host.querySelectorAll('table');
        for (i = 0; i < tables.length && tables[i] !== table; i++) {
          t = tables[i];
          if (t.rows.length && t.rows[t.rows.length - 1].querySelector('th') && !t.contains(table) &&
              rowWidth(t.rows[t.rows.length - 1]) === rowWidth(table.rows[0])) found = t;
        }
      }
      if (found) headRow = found.rows[found.rows.length - 1];
    }
    if (!headRow) {
      /* A report table (Report Viewer / SSRS): its header is the first row with two or more
         filled cells, all words - not numbers, amounts or dates. */
      for (i = 0; i < table.rows.length && !headRow; i++) {
        var filled = 0, wordy = true;
        Array.prototype.forEach.call(table.rows[i].cells, function (cl) {
          var v = clean(cl.textContent);
          if (!v) return;
          filled++;
          if (looksAmount(v) || looksDate(v) || looksCount(v) || looksId(v)) wordy = false;
        });
        if (filled >= 2) { if (wordy && table.rows[i] !== row) headRow = table.rows[i]; break; }
      }
    }
    if (!headRow) return '';
    for (h = headRow.firstElementChild; h; h = h.nextElementSibling) {
      if (col >= pos && col < pos + (h.colSpan || 1)) return clean(h.textContent);
      pos += h.colSpan || 1;
    }
    return '';
  }
  function rowWidth(r) {
    var w = 0;
    if (r) Array.prototype.forEach.call(r.cells, function (c) { w += c.colSpan || 1; });
    return w;
  }
  function fieldLabel(el) {
    var doc = el.ownerDocument, id = el.id || '', m = /^(.*?lvwRequirementDetails_\d+_)\D.*?_(\d+)$/.exec(id), lab, a, k, l;
    if (m) {
      lab = doc.getElementById(m[1] + 'ReqLabel_' + m[2]);
      if (lab) return clean(lab.textContent);
    }
    if (id) {
      lab = doc.querySelector('label[for="' + id.replace(/"/g, '') + '"]');
      if (lab) return clean(lab.textContent);
    }
    for (a = el.parentElement, k = 0; a && k < 3; a = a.parentElement, k++) {
      l = a.querySelectorAll('label, th, [id*="ReqLabel_"], [id*="lblText_"]');
      if (l.length === 1 && !l[0].contains(el) && clean(l[0].textContent).length < 60) return clean(l[0].textContent);
    }
    return '';
  }

  /* ---- State: the case's fields, kept for this tab */
  var inputs = {}, state = { ecm: '', v: {} }, lastCapture = null;
  function cpKey(n, part) { return 'c' + n + part; }
  function allKeys() {
    var keys = CASE_FIELDS.concat(CUST_FIELDS).map(function (f) { return f[0]; });
    for (var n = 1; n <= CP_COUNT; n++) keys.push(cpKey(n, 'name'), cpKey(n, 'addr'));
    return keys;
  }
  function save() {
    allKeys().forEach(function (k) { state.v[k] = inputs[k].value; });
    try { sessionStorage.setItem(STORE, JSON.stringify(state)); } catch (e) { /* storage blocked */ }
  }
  function load() {
    try { var s = JSON.parse(sessionStorage.getItem(STORE) || 'null'); return s && s.v ? s : null; } catch (e) { return null; }
  }
  function show() { allKeys().forEach(function (k) { inputs[k].value = state.v[k] || ''; }); }
  function setVal(key, v) { inputs[key].value = tidy(v, kindOfKey(key)); }
  function getVal(key) { return inputs[key].value; }

  /* ---- The panel */
  var FONT = 'font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:1.4;letter-spacing:normal;text-transform:none;';
  var panel = document.createElement('div');
  panel.id = '__ecmToTool';
  panel.style.cssText = 'position:fixed;right:16px;top:16px;z-index:2147483647;width:420px;max-height:calc(100vh - 32px);' +
    'overflow:auto;box-sizing:border-box;background:#1f2937;color:#f9fafb;padding:10px 12px 12px;border-radius:10px;' +
    'box-shadow:0 6px 24px rgba(0,0,0,.4);text-align:left;' + FONT;
  var head = document.createElement('div');
  head.style.cssText = 'display:flex;align-items:center;justify-content:space-between;margin:0 0 8px;cursor:move;' + FONT;
  head.innerHTML = '<span style="font-weight:600;font-size:14px">ECM to Tool ' +
    '<span style="font-weight:400;font-size:11px;color:#9ca3af">v' + VERSION + '</span></span>';
  var closeBtn = document.createElement('button');
  closeBtn.textContent = '✕';
  closeBtn.title = 'Close (the case stays kept for this tab)';
  closeBtn.style.cssText = 'all:unset;cursor:pointer;width:22px;height:22px;line-height:22px;text-align:center;' +
    'border-radius:4px;color:#d1d5db;font:16px Arial,sans-serif';
  closeBtn.onclick = function (e) { e.preventDefault(); stopListening(); closeStats(); panel.remove(); };
  head.appendChild(closeBtn);
  panel.appendChild(head);

  function boxStyle() {
    return 'all:unset;box-sizing:border-box;display:block;width:100%;height:24px;padding:0 6px;border:1px solid #4b5563;' +
      'border-radius:5px;background:#f9fafb;color:#111827;font:12px Segoe UI,Arial,sans-serif;line-height:22px;cursor:text';
  }
  function smallBtn(label, fn, primary) {
    var b = document.createElement('button');
    b.textContent = label;
    b.style.cssText = 'all:unset;box-sizing:border-box;display:inline-block;height:24px;line-height:24px;padding:0 8px;' +
      'text-align:center;border-radius:5px;cursor:pointer;font:12px Segoe UI,Arial,sans-serif;white-space:nowrap;' +
      (primary ? 'background:#2563eb;color:#fff;font-weight:600;' : 'background:#e5e7eb;color:#111827;');
    b.onclick = function (e) { e.preventDefault(); fn(); };
    return b;
  }
  function heading(text) {
    var h = document.createElement('div');
    h.textContent = text;
    h.style.cssText = 'margin:8px 0 4px;font-size:11px;font-weight:600;color:#9ca3af;text-transform:uppercase;letter-spacing:.04em';
    panel.appendChild(h);
  }
  function fieldRow(key, label) {
    var row = document.createElement('div');
    row.style.cssText = 'display:grid;grid-template-columns:112px 1fr auto;gap:6px;align-items:center;margin:0 0 4px;' + FONT;
    var lab = document.createElement('span');
    lab.textContent = label;
    lab.style.cssText = 'font-size:12px;color:#d1d5db;white-space:nowrap;overflow:hidden;text-overflow:ellipsis';
    var box = document.createElement('input');
    box.style.cssText = boxStyle();
    box.onchange = function () { box.value = tidy(box.value, kindOfKey(key)); save(); };
    inputs[key] = box;
    row.appendChild(lab);
    row.appendChild(box);
    row.appendChild(smallBtn('Copy', function () {
      copyText(tidy(box.value, kindOfKey(key)), function () { setStatus(label + ' copied.'); });
    }));
    panel.appendChild(row);
  }

  /* ECM ID to read, from the page's address when it has one. */
  var idRow = document.createElement('div');
  idRow.style.cssText = 'display:grid;grid-template-columns:1fr auto auto auto;gap:6px;margin:0 0 4px;' + FONT;
  var idBox = document.createElement('input');
  idBox.placeholder = 'ECM ID';
  idBox.style.cssText = boxStyle();
  idRow.appendChild(idBox);
  idRow.appendChild(smallBtn('Read', function () { readCase(); }));
  idRow.appendChild(smallBtn('Statistics', function () { openStats(); }));
  idRow.appendChild(smallBtn('Clear', function () { clearCase(); }));
  panel.appendChild(idRow);

  heading('Case');
  CASE_FIELDS.forEach(function (f) { fieldRow(f[0], f[1]); });
  heading('Customer');
  CUST_FIELDS.forEach(function (f) { fieldRow(f[0], f[1]); });
  heading('Counterparties (name, address)');
  for (var n = 1; n <= CP_COUNT; n++) {
    (function (n) {
      var row = document.createElement('div');
      row.style.cssText = 'display:grid;grid-template-columns:34px 1fr 1fr;gap:6px;align-items:center;margin:0 0 4px;' + FONT;
      var lab = document.createElement('span');
      lab.textContent = 'CP ' + n;
      lab.style.cssText = 'font-size:12px;color:#d1d5db';
      row.appendChild(lab);
      ['name', 'addr'].forEach(function (part) {
        var box = document.createElement('input');
        box.placeholder = part === 'name' ? 'Name' : 'Address';
        box.style.cssText = boxStyle();
        box.onchange = function () { box.value = tidy(box.value); save(); };
        inputs[cpKey(n, part)] = box;
        row.appendChild(box);
      });
      panel.appendChild(row);
    })(n);
  }

  /* The last thing copied: where it went, and buttons to move it or undo it. */
  var capBox = document.createElement('div');
  capBox.style.cssText = 'display:none;margin:8px 0 0;padding:6px 8px;border-radius:6px;background:#374151;' + FONT + 'font-size:12px';
  var capText = document.createElement('div');
  capText.style.cssText = 'margin:0 0 6px;white-space:pre-wrap;word-break:break-word';
  var capBtns = document.createElement('div');
  capBtns.style.cssText = 'display:flex;flex-wrap:wrap;gap:4px';
  capBox.appendChild(capText);
  capBox.appendChild(capBtns);
  panel.appendChild(capBox);
  [['Counterparty', 'cpname'], ['CP address', 'cpaddr'], ['Customer name', 'name'], ['Address', 'address'],
    ['Other address', 'oaddr'], ['Phone', 'phone'], ['Email', 'email'], ['Country', 'country']].forEach(function (b) {
    capBtns.appendChild(smallBtn(b[0], function () { reassign(b[1]); }));
  });
  capBtns.appendChild(smallBtn('Undo', function () { undoCapture(); }));

  var mainBtn = smallBtn('Copy to tool', copyToTool, true);
  mainBtn.style.cssText += ';display:block;height:30px;line-height:30px;margin:10px 0 6px';
  panel.appendChild(mainBtn);

  var statusEl = document.createElement('div');
  statusEl.style.cssText = 'min-height:18px;padding:6px 8px;border-radius:6px;background:#111827;color:#e5e7eb;' +
    'font:12px/1.45 Consolas,monospace;white-space:pre-wrap';
  panel.appendChild(statusEl);
  function setStatus(msg) { statusEl.textContent = msg; }

  /* Drag the panel by its title. */
  head.addEventListener('mousedown', function (e) {
    if (e.target === closeBtn) return;
    var r = panel.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top;
    function move(ev) {
      panel.style.left = Math.max(0, Math.min(window.innerWidth - 60, ev.clientX - dx)) + 'px';
      panel.style.top = Math.max(0, Math.min(window.innerHeight - 30, ev.clientY - dy)) + 'px';
      panel.style.right = 'auto';
    }
    function up() { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); }
    document.addEventListener('mousemove', move);
    document.addEventListener('mouseup', up);
    e.preventDefault();
  });

  function copyText(text, done) {
    var fallback = function () {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.style.cssText = 'position:fixed;left:-9999px;top:0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      done();
    };
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text).then(done, fallback); else fallback();
  }

  /* ---- Reading the case from ECM */
  function currentId() { return (idBox.value.match(/\d{3,}/) || [''])[0]; }
  async function readCase() {
    var id = currentId();
    if (!id) { setStatus('Type the ECM ID, then press Read.'); return; }
    idBox.value = id;
    if (state.ecm !== id) {           /* another case: start it fresh */
      state = { ecm: id, v: {} };
      show();
    }
    READ_KEYS.forEach(function (k) { inputs[k].value = ''; });
    setVal('ecm', id);
    setStatus('Reading ECM case ' + id + ' ...');
    try {
      var both = await Promise.all([
        readInfo(id),
        readFocal(id).catch(function (e) { if (e.message === 'LOGIN') throw e; return { error: e.message }; })
      ]);
      var info = both[0] || {}, focal = both[1] || {};
      delete reqPages[id];
      if (info.error) { save(); setStatus('Could not read the case details: ' + info.error); return; }
      var a = info.address || {};
      setVal('alert', info.velocity);
      setVal('name', info.customer);
      setVal('address', a.full);
      setVal('country', a.country);
      setVal('progdesc', focal.programDescription);
      setVal('progname', focal.programName);
      save();
      var missing = CASE_FIELDS.concat(CUST_FIELDS.slice(0, 3)).filter(function (f) { return !inputs[f[0]].value; })
        .map(function (f) { return f[1]; });
      setStatus('Read case ' + id + (info.how ? ' (' + info.how + ')' : '') + '.' +
        (missing.length ? '\nNot found: ' + missing.join(', ') + ' - type them in if needed.' : '') +
        (focal.error ? '\nProgram: ' + focal.error + '.' : '') +
        '\nCopy counterparties, phones or emails from ECM (Ctrl+C) and they come in here. Then Copy to tool.');
    } catch (e) {
      delete reqPages[id];
      save();
      setStatus(e.message === 'LOGIN' ? 'ECM sent you to the login page - log in again, then press Read.' :
        'Could not read the case: ' + e.message);
    }
  }
  function clearCase() {
    var id = currentId();
    state = { ecm: id, v: {} };
    show();
    if (id) setVal('ecm', id);
    save();
    lastCapture = null;
    capBox.style.display = 'none';
    setStatus('Cleared. Press Read to read the case again.');
  }

  /* ---- Taking in what is copied on ECM (this page, and the Statistics page over it) */
  var listened = [];
  function listen(doc) {
    if (!doc || listened.indexOf(doc) >= 0) return;
    doc.addEventListener('copy', onCopy, true);
    listened.push(doc);
  }
  function stopListening() {
    listened.forEach(function (d) { try { d.removeEventListener('copy', onCopy, true); } catch (e) { /* gone */ } });
    listened = [];
  }

  function onCopy(e) {
    try {
      var t = e.target, doc = (t && t.ownerDocument) || document, text = '', node = null, onStats;
      if (t && t.nodeType === 1 && panel.contains(t)) return;              /* copied inside this panel */
      if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA') && typeof t.selectionStart === 'number') {
        text = t.value.substring(t.selectionStart, t.selectionEnd);
        node = t;
      } else {
        var sel = doc.getSelection(), r, sc;
        text = sel ? sel.toString() : '';
        if (sel && sel.rangeCount) {
          /* Where the selection starts: a selection made from cell to cell starts in the row,
             before the first cell. */
          r = sel.getRangeAt(0);
          sc = r.startContainer;
          node = sc.nodeType === 1 && sc.childNodes[r.startOffset] ? sc.childNodes[r.startOffset] : sc;
          if (node && node.nodeType !== 1) node = node.parentElement;
        }
      }
      if (!text || !text.trim()) return;
      var lines = text.split(/\r?\n/).filter(function (l) { return l.trim(); });
      if (lines.length > 20) { setStatus('Copied ' + lines.length + ' lines - too many to take in. Copy fewer rows.'); return; }
      onStats = /statistics/i.test(doc.location ? doc.location.pathname : '');
      takeIn(lines, node, onStats);
    } catch (err) { /* never stand in the way of the copy */ }
  }

  /* Each copied line: its cells (tab-separated, as rows of a table copy), each with the header
     of its column - counted from the cell the selection started in. */
  function takeIn(lines, node, onStats) {
    var cell = node && node.closest ? node.closest('td,th') : null, table = cell ? cell.closest('table') : null;
    var startCol = 0, row = cell ? cell.parentElement : null, c, items = [], label = '';
    if (cell) for (c = row.firstElementChild; c && c !== cell; c = c.nextElementSibling) startCol += c.colSpan || 1;
    if (!cell && node) label = fieldLabel(node);
    lines.forEach(function (line) {
      var cells = line.split('\t');
      cells.forEach(function (raw, i) {
        var v = tidy(raw), header = table ? headerAt(table, row, startCol + i) : label, kind;
        if (!v) return;
        kind = kindOf(v, header, onStats);
        if (kind !== 'skip') items.push({ v: v, kind: kind, header: header });
      });
    });
    if (!items.length) { setStatus('That copy had nothing the tool needs (amounts, dates and IDs are left out).'); return; }
    lastCapture = { items: items, placed: [] };
    place(lastCapture);
  }

  /* Puts each item of a capture in its field, remembering what was there (for Undo). */
  function place(cap) {
    var lastCp = 0, notes = [];
    cap.placed = [];
    cap.items.forEach(function (it) {
      var key = target(it.kind, lastCp), prev;
      if (!key) { notes.push('"' + it.v + '" - ' + (it.kind === 'unknown' ? 'what is it? Pick below.' : 'no free ' + kindName(it.kind) + ' left')); return; }
      prev = getVal(key);
      if ((key === 'phone' || key === 'email') && prev && prev.toLowerCase().indexOf(it.v.toLowerCase()) < 0) {
        setVal(key, prev + '; ' + it.v);          /* several are kept, split by ; as the tool takes them */
      } else {
        setVal(key, it.kind === 'email' ? tidy(it.v, 'email') : it.kind === 'phone' ? tidy(it.v, 'phone') : it.v);
      }
      if (/^c\dname$/.test(key)) lastCp = +key.charAt(1);
      cap.placed.push({ key: key, prev: prev });
      notes.push('"' + it.v + '" -> ' + keyName(key) + (it.header ? '  (from "' + it.header + '")' : ''));
    });
    save();
    capText.textContent = 'Copied:\n' + notes.join('\n');
    capBox.style.display = 'block';
    setStatus(cap.placed.length ? 'Taken in. Wrong field? Pick the right one below, or Undo.' : 'Pick what it is below.');
  }
  /* The field a kind of value goes to: the first free one of its kind. */
  function target(kind, lastCp) {
    var n;
    switch (kind) {
      case 'cpname':
        for (n = 1; n <= CP_COUNT; n++) if (!getVal(cpKey(n, 'name'))) return cpKey(n, 'name');
        return '';
      case 'cpaddr':
        if (lastCp && !getVal(cpKey(lastCp, 'addr'))) return cpKey(lastCp, 'addr');
        for (n = 1; n <= CP_COUNT; n++) if (getVal(cpKey(n, 'name')) && !getVal(cpKey(n, 'addr'))) return cpKey(n, 'addr');
        for (n = 1; n <= CP_COUNT; n++) if (!getVal(cpKey(n, 'addr'))) return cpKey(n, 'addr');
        return '';
      case 'address':
        if (!getVal('address')) return 'address';
        return target('oaddr');
      case 'oaddr':
        for (n = 1; n <= 3; n++) if (!getVal('oaddr' + n)) return 'oaddr' + n;
        return '';
      case 'name': return 'name';
      case 'phone': return 'phone';
      case 'email': return 'email';
      case 'country': return 'country';
    }
    return '';
  }
  function kindName(kind) {
    return { cpname: 'counterparty', cpaddr: 'counterparty address', address: 'address', oaddr: 'other address' }[kind] || kind;
  }
  function keyName(key) {
    var m = /^c(\d)(name|addr)$/.exec(key), f;
    if (m) return 'Counterparty ' + m[1] + (m[2] === 'addr' ? ' address' : '');
    f = CASE_FIELDS.concat(CUST_FIELDS).filter(function (x) { return x[0] === key; })[0];
    return f ? f[1] : key;
  }
  function undoCapture(silent) {
    if (!lastCapture) return;
    lastCapture.placed.slice().reverse().forEach(function (p) { inputs[p.key].value = p.prev; });
    lastCapture.placed = [];
    save();
    if (!silent) {
      capText.textContent = 'Undone.';
      setStatus('The last copy was taken back out.');
    }
  }
  function reassign(kind) {
    if (!lastCapture) return;
    undoCapture(true);
    lastCapture.items.forEach(function (it) { it.kind = kind; it.header = it.header ? it.header : ''; });
    place(lastCapture);
  }

  /* ---- The case's Statistics page over this one, to copy counterparties from */
  var statsWrap = null, statsFrame = null;
  function openStats() {
    var id = currentId();
    if (!id) { setStatus('Type the ECM ID first.'); return; }
    if (!statsWrap) {
      statsWrap = document.createElement('div');
      statsWrap.style.cssText = 'position:fixed;left:16px;top:16px;bottom:16px;right:452px;z-index:2147483646;background:#fff;' +
        'border-radius:8px;box-shadow:0 6px 24px rgba(0,0,0,.35);display:flex;flex-direction:column;overflow:hidden;' + FONT;
      var bar = document.createElement('div');
      bar.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:6px 10px;background:#1f2937;color:#f9fafb;' + FONT;
      bar.innerHTML = '<span style="font-size:12px">Statistics - select counterparties and press Ctrl+C; they go into the panel</span>';
      var x = smallBtn('Close', function () { closeStats(); });
      bar.appendChild(x);
      statsFrame = document.createElement('iframe');
      statsFrame.style.cssText = 'flex:1;width:100%;border:0;background:#fff';
      statsFrame.addEventListener('load', function () {
        try { listen(statsFrame.contentDocument); } catch (e) { setStatus('The Statistics page could not be watched for copies here.'); }
      });
      statsWrap.appendChild(bar);
      statsWrap.appendChild(statsFrame);
      document.body.appendChild(statsWrap);
    }
    statsWrap.style.display = 'flex';
    statsFrame.src = STAT_BASE + id;
    setStatus('Statistics for case ' + id + ' is open on the left. Select counterparty names (one, or a column of them) and press Ctrl+C.');
  }
  function closeStats() { if (statsWrap) statsWrap.style.display = 'none'; }

  /* ---- Copy to tool: every field, on one line */
  function copyToTool() {
    if (!tidy(getVal('ecm'))) { setStatus('There is no ECM Case to copy - press Read first.'); return; }
    var text = MARK + SEP + allKeys().map(function (k) { return k + '=' + tidy(getVal(k), kindOfKey(k)); }).join(SEP);
    copyText(text, function () {
      setStatus('Copied case ' + tidy(getVal('ecm')) + ' for the tool.\nIn Excel: click any cell in the tool ' +
        '(don\'t double-click into one) and press Ctrl+V. Sheet1 fills in.');
    });
  }

  /* ---- Start */
  document.body.appendChild(panel);
  listen(document);
  var urlId = (/[?&]caseid=(\d+)/i.exec(location.search) || /caseid=(\d+)/i.exec(location.href) || [])[1] || '';
  var kept = load();
  if (kept && (!urlId || kept.ecm === urlId)) {
    state = kept;
    show();
    idBox.value = state.ecm;
    setStatus('Case ' + state.ecm + ' as you left it. Copy more from ECM, or Copy to tool.');
  } else if (urlId) {
    idBox.value = urlId;
    readCase();
  } else {
    setStatus('Type the ECM ID, then press Read.');
    idBox.focus();
  }
})();
