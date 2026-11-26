/*
  ECM to Tool
  A floating panel on an ECM case page that gathers what the AML tool's Sheet1 needs and copies
  it for the tool in one go.
    - It reads the case from ECM: ECM Case, Velocity Alert ID, Customer Name, Customer Address,
      Country and Program.
    - While it is open, anything you copy (Ctrl+C) on the ECM page is taken in: it works out
      what it is from the column or label it was copied from - a phone, an email, an address -
      and puts it in its place, cleaned up (stray spaces, odd characters). Each one can be moved
      to another field or undone. Counterparties are not taken here: the tool picks them from the
      transaction file after the export. "Statistics" opens the case's Statistics page over this
      one.
    - "Copy to tool": in Excel click any cell in the tool (don't double-click into one) and press
      Ctrl+V - the tool's Ctrl+V (Module2 OsddPaste) fills Sheet1. "Copy" beside a field copies
      just that field, which needs nothing in the tool.
    - "Read case" (or the ID and Enter) reads the case, to check and change. "Import to tool" then
      saves the case's transaction file (Export Transactions) to Downloads as
      <ECM ID>_<Velocity Alert ID>_<file name>, and the case as <ECM ID>_AMLTOOL.txt (and on the
      clipboard): the open tool takes it in by itself (Module2's watcher) - fills Sheet1, makes the
      case folder, puts the file in it (unzipped), exports it as EN Network and picks the
      counterparties and their addresses from it - with no Ctrl+V.
    - The customer name loses the reference code ECM puts at its end ("... ZQ4B71K9X").
  The case is kept for this tab (sessionStorage) until the tab closes, so a reload loses nothing.
  Run on any ECM page while logged in: add ecm-to-tool-bookmarklet.txt as a favorite, or paste
  this into the Console (Ctrl+Shift+J). Uses your existing session; nothing is sent anywhere else.
*/
(function () {
  if (document.getElementById('__ecmToTool')) return;

  var VERSION = '2026-11-30b';
  var REQ_BASE = location.origin + '/ECM/Case/Requirements.aspx?caseid=';
  var STAT_BASE = location.origin + '/ECM/Case/Statistics.aspx?caseid=';
  /* Focal Entity info tab; the second address is tried if the first does not answer. */
  var FOCAL_BASES = [location.origin + '/ECM/Case/CustomerInfo?caseid=', location.origin + '/ECM/Case/FocalEntity.aspx?caseid='];
  /* Off-screen but rendered: page text is only readable from a frame that is not hidden. */
  var FRAME_CSS = 'position:fixed;left:-10000px;top:0;width:1200px;height:800px;border:0;opacity:0;pointer-events:none';
  var POLL_MS = 200;
  var PAGE_TIMEOUT_MS = 90000;   /* a Statistics report can take a while */
  /* What the tool's Ctrl+V looks for: this mark first, then key=value pairs split by SEP. */
  var MARK = 'AMLTOOL1';
  var SEP = '¦';
  var STORE = '__ecmToTool';
  var CASE_FIELDS = [['ecm', 'ECM Case'], ['alert', 'Alert ID'], ['progdesc', 'Program (description)'], ['progname', 'Program (name)']];
  var CUST_FIELDS = [['name', 'Customer Name'], ['address', 'Customer Address'], ['country', 'Country']];
  /* The fields ECM gives (Read refreshes these); the rest come from what is copied or typed. */
  var READ_KEYS = ['alert', 'name', 'address', 'country', 'progdesc', 'progname'];
  /* The Statistics page's Export Transactions button, and how long a click on it is given for
     the download to start when the export cannot be requested directly. */
  var BUTTON_ID = 'btnExportStatsTransactions';
  var CLICK_WAIT_MS = 10000;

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
      if (f.__keepMs) setTimeout(function () { f.remove(); }, f.__keepMs); else f.remove();
    }
  }

  /* Every stylesheet has arrived, so hidden help text is really hidden. */
  function stylesLoaded(d) {
    return Array.prototype.every.call(d.querySelectorAll('link[rel~="stylesheet"]'), function (l) { return !!l.sheet; });
  }

  async function waitComplete(d) {
    for (var waited = 0; d.readyState !== 'complete' && waited < PAGE_TIMEOUT_MS; waited += POLL_MS) await sleep(POLL_MS);
  }

  /* ---- The transaction file, exported the way ecm-export.js does it: the form post the
     Export Transactions button sends, made from the page in a hidden frame, so the file can be
     saved under the case's name. */
  function formBody(form, btn) {
    var p = new URLSearchParams();
    Array.prototype.forEach.call(form.elements, function (el) {
      if (!el.name || el.disabled) return;
      var ty = (el.type || '').toLowerCase();
      if (/^(submit|button|image|reset|file)$/.test(ty)) return;
      if ((ty === 'checkbox' || ty === 'radio') && !el.checked) return;
      if (el.tagName === 'SELECT') {
        Array.prototype.forEach.call(el.options, function (o) { if (o.selected) p.append(el.name, o.value); });
        return;
      }
      p.append(el.name, el.value);
    });
    if (btn.name) {
      p.append(btn.name, btn.value || '');
    } else {
      var m = /__doPostBack\('([^']*)'/.exec(btn.getAttribute('onclick') || '');
      if (m) p.set('__EVENTTARGET', m[1]);
    }
    if (/multipart/i.test(form.getAttribute('enctype') || '')) {
      var fd = new FormData();
      p.forEach(function (v, k) { fd.append(k, v); });
      return fd;
    }
    return p;
  }
  function fileName(disposition, type, id) {
    var name = '';
    var m = /filename\*=UTF-8''([^;]+)/i.exec(disposition);
    if (m) name = decodeURIComponent(m[1]);
    else if ((m = /filename="?([^";]+)"?/i.exec(disposition))) name = m[1];
    if (!name) {
      var ext = /zip/i.test(type) ? 'zip' : /sheet|excel/i.test(type) ? 'xlsx' : /csv/i.test(type) ? 'csv' : 'dat';
      name = 'Transactions.' + ext;
    }
    name = name.replace(/[\\\/:*?"<>|\r\n\t]+/g, ' ').trim();
    return name.indexOf(id) >= 0 ? name : id + '_' + name;
  }
  function saveBlob(blob, name) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 60000);
  }
  /* Returns { blob, disp, type }, or { why } when the server sent no file. */
  async function postExport(d, btn) {
    var form = btn.form || btn.closest('form');
    if (!form) return { why: 'the Export button is not in a form' };
    var action = new URL(form.getAttribute('action') || d.location.href, d.location.href).href;
    var post = await fetch(action, { method: 'POST', credentials: 'same-origin', body: formBody(form, btn) });
    return fileFrom(post);
  }
  /* What a form post answered: { blob, disp, type } for a file, else { why }. */
  async function fileFrom(post) {
    if (isLogin(post.url)) throw new Error('LOGIN');
    var type = post.headers.get('content-type') || '';
    var disp = post.headers.get('content-disposition') || '';
    if (!post.ok) return { why: 'ECM answered ' + post.status };
    if (!/attachment/i.test(disp) && /text\/html/i.test(type)) return { why: 'ECM answered with its page, not a file' };
    var blob = await post.blob();
    if (!/attachment/i.test(disp) && /^\s*<(!doctype|html)/i.test(await blob.slice(0, 200).text())) return { why: 'ECM answered with a page, not a file' };
    return { blob: blob, disp: disp, type: type };
  }
  /* The real button clicked on the page out of sight, so its own script runs first (some pages
     fill in what the form sends on the click); the form it then sends - a submit, or
     form.submit() - is caught and sent from here instead, so the file can be named and its end
     known. Returns { blob, disp, type }, or { why } - with clicked when no form was sent, the
     click then going on by itself. */
  async function clickAndCatch(d, btnEl) {
    var w = d.defaultView, proto = w.HTMLFormElement.prototype, origSubmit = proto.submit, caught = null, waited;
    function grab(form, submitter) {
      if (caught) return;
      var pairs = [], add = function (v, k) { if (typeof v === 'string') pairs.push([k, v]); };
      try { new w.FormData(form, submitter || undefined).forEach(add); } catch (x) {
        new w.FormData(form).forEach(add);
        if (submitter && submitter.name) pairs.push([submitter.name, submitter.value || '']);
      }
      caught = { form: form, pairs: pairs };
    }
    function onSubmit(e) { if (e.defaultPrevented) return; e.preventDefault(); grab(e.target, e.submitter); }
    d.addEventListener('submit', onSubmit);
    proto.submit = function () { grab(this, null); };
    try {
      btnEl.click();
      for (waited = 0; waited < 3000 && !caught; waited += 100) await sleep(100);
    } finally {
      d.removeEventListener('submit', onSubmit);
      proto.submit = origSubmit;
    }
    if (!caught) return { why: 'the Export button sent no form', clicked: true };
    var form = caught.form, body;
    var action = new URL(form.getAttribute('action') || d.location.href, d.location.href).href;
    if (/multipart/i.test(form.getAttribute('enctype') || '')) {
      body = new FormData();
      caught.pairs.forEach(function (kv) { body.append(kv[0], kv[1]); });
    } else {
      body = new URLSearchParams(caught.pairs);
    }
    return fileFrom(await fetch(action, { method: 'POST', credentials: 'same-origin', body: body }));
  }
  /* Tried as soon as the button exists; again once the whole page has loaded; last of all the
     real button is clicked (that file keeps ECM's own name). Returns { blob, disp, type } or
     { result: text }. */
  function getExport(id) {
    return withFrame(STAT_BASE + id, function (d) { return d.getElementById(BUTTON_ID); }, async function (d, btnEl) {
      if (!d) return { result: btnEl === 'page did not finish loading' ? 'no Export button on the Statistics page' : btnEl };
      var file = await postExport(d, btnEl);
      if (file.blob) return file;
      await waitComplete(d);
      var again = await postExport(d, btnEl);
      if (again.blob) return again;
      var caught = await clickAndCatch(d, btnEl);
      if (caught.blob) return caught;
      /* Last of all the plain click, the page left to download the file itself (it keeps ECM's
         own name). The page stays 3 minutes, so a slow export is not cut off when this returns. */
      if (d.defaultView && d.defaultView.frameElement) d.defaultView.frameElement.__keepMs = 180000;
      if (!caught.clicked) btnEl.click();
      await sleep(CLICK_WAIT_MS);
      return { result: 'OK (clicked Export, file keeps its original name)', why: caught.why || again.why || file.why };
    });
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
    var h = (header || '').toLowerCase().replace(/\d+/g, ' ');   /* "Party Name1" -> "party name" */
    var cp = /counterpart|beneficiar|originator|payee|payer|remitter|sender|receiver|recipient|merchant|creditor|debtor/.test(h);
    if (/e-?mail/.test(h) || EMAIL_RX.test(v)) return 'email';
    if (/phone|mobile|\btel\b|telephone|contact (no|number)/.test(h)) return 'phone';
    /* Parts of a name, corporation-or-individual and the extra parties of a transaction (Party
       Type / Name / Address 1-3): copied with a row, none of them is a name or address to add. */
    if (/\b(first|last|middle|given|sur)\s*name\b|corporation|individual|\bparty\b/.test(h)) return 'skip';
    /* Whole words: "Velocity" holds "city". */
    if (/address|street|\bcity\b|\bzip\b|postal/.test(h)) return cp ? 'cpaddr' : 'address';
    /* A counterparty's country joins its address (takeIn); the customer's is the Country field. */
    if (/country/.test(h)) return cp ? 'cpcountry' : 'country';
    /* Whole words: "count" must not catch "Counterparty". */
    if (/\b(amount|amt|total|sum|count|date|time|id|number|no|ref|reference|status|type|currency|balance|rule|score|alert|alerted|information|description|code|dr|cr|debit|credit)\b|%/.test(h)) return 'skip';
    if (cp) return 'cpname';
    if (/customer|account name|client|focal/.test(h) && /name/.test(h)) return 'name';
    if (looksAmount(v) || looksDate(v) || looksCount(v) || looksId(v)) return 'skip';
    if (looksPhone(v)) return 'phone';
    if (looksAddress(v)) return onStats ? 'cpaddr' : 'address';
    return onStats ? 'cpname' : 'unknown';
  }

  /* ---- Where a copied value came from: its column's header or its field's label */
  /* A table's cells on a grid, so a cell under a merged one (rowspan, as report tables group
     rows) keeps its true column: grid[r][c] is the cell covering row r, column c. */
  function tableGrid(table) {
    var grid = [], r, c, i, j, col, cell, rs, cs, tr;
    for (r = 0; r < table.rows.length; r++) {
      tr = table.rows[r];
      grid[r] = grid[r] || [];
      col = 0;
      for (c = 0; c < tr.cells.length; c++) {
        cell = tr.cells[c];
        while (grid[r][col]) col++;
        rs = Math.max(1, cell.rowSpan || 1);
        cs = Math.max(1, cell.colSpan || 1);
        for (i = 0; i < rs && r + i < table.rows.length; i++) {
          grid[r + i] = grid[r + i] || [];
          for (j = 0; j < cs; j++) grid[r + i][col + j] = cell;
        }
        col += cs;
      }
    }
    return grid;
  }
  function colOf(grid, r, cell) {
    var row = grid[r] || [], c;
    for (c = 0; c < row.length; c++) if (row[c] === cell) return c;
    return -1;
  }
  /* The header text over grid column col, from the header row headerRowFor found. */
  function headerText(table, grid, headRow, col) {
    var pos = 0, h, hr;
    if (!headRow) return '';
    if (headRow.closest('table') === table) {
      hr = grid[headRow.rowIndex] || [];
      return hr[col] ? clean(hr[col].textContent) : '';
    }
    for (h = headRow.firstElementChild; h; h = h.nextElementSibling) {
      if (col >= pos && col < pos + (h.colSpan || 1)) return clean(h.textContent);
      pos += h.colSpan || 1;
    }
    return '';
  }
  function headerAt(table, row, col) { return headerText(table, tableGrid(table), headerRowFor(table, row), col); }
  /* A table's header row: its <thead>, a first row of <th>, a fixed-header grid's header table,
     or a report's first row of words. */
  function headerRowFor(table, row) {
    var headRow = null, t, i, tables, host, k, found = null;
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
    return headRow;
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
  function allKeys() { return CASE_FIELDS.concat(CUST_FIELDS).map(function (f) { return f[0]; }); }
  function save() {
    allKeys().forEach(function (k) { state.v[k] = inputs[k].value; });
    try { sessionStorage.setItem(STORE, JSON.stringify(state)); } catch (e) { /* storage blocked */ }
    refreshRows();
  }
  function load() {
    try { var s = JSON.parse(sessionStorage.getItem(STORE) || 'null'); return s && s.v ? s : null; } catch (e) { return null; }
  }
  function show() { allKeys().forEach(function (k) { inputs[k].value = state.v[k] || ''; }); refreshRows(); }
  /* The transaction file's line shows only after Import to tool. */
  var trxLine = null, trxText = null, lastFile = null, exportNote = '';
  function refreshRows() {
    if (trxLine) {
      trxLine.style.display = state.trx != null ? 'flex' : 'none';
      trxText.textContent = state.trx != null ? 'Transaction file: ' + (state.trx || '(ECM\'s own name - the newest download)') : '';
      trxLine.children[1].style.display = lastFile && state.trx === lastFile.name ? '' : 'none';
    }
  }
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
      copyText(tidy(box.value, kindOfKey(key)), function (ok) { setStatus(ok ? label + ' copied.' : 'The browser did not copy - press Copy again.'); });
    }));
    panel.appendChild(row);
  }

  /* ECM ID to read, from the page's address when it has one. */
  var idRow = document.createElement('div');
  idRow.style.cssText = 'display:grid;grid-template-columns:1fr auto auto auto auto;gap:6px;margin:0 0 4px;' + FONT;
  var idBox = document.createElement('input');
  idBox.placeholder = 'ECM ID';
  idBox.style.cssText = boxStyle();
  idRow.appendChild(idBox);
  /* Typing the ID and pressing Enter does the full case. */
  idBox.addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); readCase(); } });
  idRow.appendChild(smallBtn('Read case', function () { readCase(); }));
  var importBtn = smallBtn('Import to tool', function () { importToTool(); }, true);
  importBtn.title = 'Save the transaction file and the case to Downloads - the open tool takes them in by itself';
  idRow.appendChild(importBtn);
  idRow.appendChild(smallBtn('Statistics', function () { openStats(); }));
  idRow.appendChild(smallBtn('Clear', function () { clearCase(); }));
  panel.appendChild(idRow);
  trxLine = document.createElement('div');
  trxLine.style.cssText = 'display:none;align-items:center;justify-content:space-between;gap:6px;margin:0 0 4px;padding:3px 6px;' +
    'border-radius:5px;background:#374151;' + FONT + 'font-size:12px';
  trxText = document.createElement('span');
  trxText.style.cssText = 'word-break:break-all';
  trxLine.appendChild(trxText);
  var againBtn = smallBtn('Save again', function () {
    if (lastFile) { saveBlob(lastFile.blob, lastFile.name); setStatus('Saved ' + lastFile.name + ' to Downloads again.'); }
  });
  againBtn.title = 'If the browser blocked the automatic download, this saves the file again';
  trxLine.appendChild(againBtn);
  trxLine.appendChild(smallBtn('Leave out', function () {
    state.trx = null; state.trxAt = null; save();
    setStatus('Copy to tool now fills Sheet1 only - no case folder, file or export.');
  }));
  panel.appendChild(trxLine);

  heading('Case');
  CASE_FIELDS.forEach(function (f) { fieldRow(f[0], f[1]); });
  heading('Customer');
  CUST_FIELDS.forEach(function (f) { fieldRow(f[0], f[1]); });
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

  [['Customer name', 'name'], ['Address', 'address'],
    ['Country', 'country']].forEach(function (b) {
    capBtns.appendChild(smallBtn(b[0], function () { reassign(b[1]); }));
  });
  capBtns.appendChild(smallBtn('Undo', function () { undoCapture(); }));

  var mainBtn = smallBtn('Copy to tool (Ctrl+V)', function () { copyToTool(); });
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

  /* done(true) once the text is on the clipboard, done(false) when the browser refused - it copies
     only straight after a click, so a copy at the end of a long run can be refused. */
  function copyText(text, done) {
    var fallback = function () {
      var ok = false, ta = document.createElement('textarea');
      ta.value = text;
      ta.style.cssText = 'position:fixed;left:-9999px;top:0';
      panel.appendChild(ta);                    /* inside the panel, so onCopy leaves it alone */
      ta.select();
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      ta.remove();
      done(!!ok);
    };
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(text).then(function () { done(true); }, fallback);
    } else {
      fallback();
    }
  }

  /* ---- Reading the case from ECM */
  function currentId() { return (idBox.value.match(/\d{3,}/) || [''])[0]; }
  async function readCase() {
    var id = currentId();
    if (!id) { setStatus('Type the ECM ID, then press Read case.'); return false; }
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
      if (info.error) { save(); setStatus('Could not read the case details: ' + info.error); return false; }
      var a = info.address || {};
      setVal('alert', info.velocity);
      var custRaw = tidy(info.customer);
      setVal('name', customerClean(custRaw));
      setVal('address', a.full);
      setVal('country', a.country);
      setVal('progdesc', focal.programDescription);
      setVal('progname', focal.programName);
      save();
      var missing = CASE_FIELDS.concat(CUST_FIELDS.slice(0, 3)).filter(function (f) { return !inputs[f[0]].value; })
        .map(function (f) { return f[1]; });
      var msg = 'Read case ' + id + (info.how ? ' (' + info.how + ')' : '') + '.' +
        (custRaw && customerClean(custRaw) !== custRaw ? '\nCustomer name: code taken off ("' + custRaw + '").' : '') +
        (missing.length ? '\nNot found: ' + missing.join(', ') + ' - type them in if needed.' : '') +
        (focal.error ? '\nProgram: ' + focal.error + '.' : '');
      state.read = id;
      save();
      setStatus(msg + '\nCheck the fields and change anything (copies from ECM come in too), then press Import to tool. ' +
        'The tool picks the counterparties from the transaction file after the export.');
      return true;
    } catch (e) {
      delete reqPages[id];
      save();
      setStatus(e.message === 'LOGIN' ? 'ECM sent you to the login page - log in again, then press Read case.' :
        'Could not read the case: ' + e.message);
      return false;
    }
  }

  /* ---- Import to tool: the panel's case as it is now (read first when it hasn't been), the
     transaction file into Downloads, then the case itself as <ECM>_AMLTOOL.txt - the open tool's
     watcher takes it in by itself (case folder, file, EN export, counterparties, addresses). */
  var busy = false;
  function stampOf(d) {
    var two = function (x) { return ('0' + x).slice(-2); };
    return '' + d.getFullYear() + two(d.getMonth() + 1) + two(d.getDate()) + two(d.getHours()) + two(d.getMinutes()) + two(d.getSeconds());
  }
  async function importToTool() {
    var id = currentId();
    if (!id) { setStatus('Type the ECM ID, then press Read case.'); return; }
    if (busy) return;
    busy = true;
    try {
      if (state.ecm !== id || state.read !== id) { if (!(await readCase())) return; }
      var at = stampOf(new Date()), name = '';
      exportNote = '';
      /* The case on the clipboard straight away, while the click still lets the page copy - the
         tool's watcher takes it in within seconds and waits there for the transaction file (it
         looks for the newest download, its name not known yet). */
      state.trx = '';
      state.trxAt = at;
      save();
      copyText(buildPayload(true).text, function () {});
      setStatus('Case ' + id + ': getting its transaction file from the Statistics page (Export Transactions) ... ' +
        '(a minute or two at most)');
      var ex = await getExport(id), vel = tidy(getVal('alert'));
      if (ex.blob) {
        name = fileName(ex.disp, ex.type, vel ? id + '_' + safeName(vel) : id);
        lastFile = { blob: ex.blob, name: name };
        saveBlob(ex.blob, name);
        exportNote = '(' + Math.max(1, Math.round(ex.blob.size / 1024)) + ' KB - no file in Downloads? press Save again.)\n';
      } else if (/^OK/.test(ex.result || '')) {
        exportNote = 'ECM did not hand the file over directly (' + (ex.why || 'no file') + '), so Export Transactions was ' +
          'clicked on its page, out of sight.\n';
      } else {
        setStatus('Case ' + id + ': its transaction file did not download: ' + ex.result + '.\n' +
          'Copy to tool still fills Sheet1; put the file in the case folder yourself, then press Export Trx File.');
        return;
      }
      state.trx = name;
      state.trxAt = at;
      save();
      var p = buildPayload(true);
      await sleep(800);                 /* the transaction file first */
      saveBlob(new Blob([p.text], { type: 'text/plain;charset=utf-8' }), id + '_AMLTOOL.txt');
      /* The same case on the clipboard as well: the tool's watcher takes it from there when the
         browser held back the second download. */
      copyText(p.text, function (copied) {
        setStatus('Case ' + id + ' sent to the tool' + (copied ? ' (as a file in Downloads and on the clipboard)' : '') + '.\n' +
          (name ? 'Transaction file: ' + name + '\n' : 'Transaction file: downloading under ECM\'s own name.\n') + exportNote +
          'The open tool takes it in within a few seconds and comes to the front: fills Sheet1, makes the case folder, ' +
          'puts the file in, exports it (EN Network) and fills the counterparties and addresses - change anything after. ' +
          'Its summary shows when done.\nNothing after 15 seconds? In the tool press Alt+F8 > EcmWatchStatus (it starts ' +
          'the watcher and says what it sees), or click Copy to tool (Ctrl+V) and press Ctrl+V in the tool.' + p.codeNote);
      });
    } catch (e) {
      setStatus(e.message === 'LOGIN' ? 'ECM sent you to the login page - log in again, then press Import to tool.' :
        'Import stopped: ' + e.message);
    } finally {
      busy = false;
    }
  }
  function clearCase() {
    var id = currentId();
    state = { ecm: id, v: {} };   /* drops the transaction file and the read mark too */
    show();
    if (id) setVal('ecm', id);
    save();
    lastCapture = null;
    capBox.style.display = 'none';
    setStatus('Cleared. Press Read case to read the case again.');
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
      if (!text || !text.trim() || text.indexOf(MARK + SEP) === 0) return;
      var lines = text.split(/\r?\n/).filter(function (l) { return l.trim(); });
      /* Rows of a table (a grid of transactions) can be many; free text is kept short. */
      var most = node && node.closest && node.closest('table') ? 500 : 20;
      if (lines.length > most) { setStatus('Copied ' + lines.length + ' lines - too many to take in. Copy fewer rows.'); return; }
      onStats = /statistics/i.test(doc.location ? doc.location.pathname : '');
      takeIn(lines, node, onStats);
    } catch (err) { /* never stand in the way of the copy */ }
  }

  /* Each copied line: its cells (tab-separated, as rows of a table copy), each with the header
     of its column - counted from the cell the selection started in. */
  function takeIn(lines, node, onStats) {
    var cell = node && node.closest ? node.closest('td,th') : null, table = cell ? cell.closest('table') : null;
    var row = cell ? cell.parentElement : null, items = [], label = '', grid = null, headRow = null, r0 = -1, c0 = 0;
    if (table) {
      grid = tableGrid(table);
      r0 = row.rowIndex;
      c0 = Math.max(0, colOf(grid, r0, cell));
      headRow = headerRowFor(table, row);
    } else if (node) {
      label = fieldLabel(node);
    }
    lines.forEach(function (line, k) {
      var cells = line.split('\t'), tr = table ? table.rows[r0 + k] : null, own = [], rowItems = [], drcr = '';
      /* Each copied row's own cells from the selection's first column on - a cell merged down
         from a row above belongs to that row and is not copied again. */
      if (tr) Array.prototype.forEach.call(tr.cells, function (td) {
        var cc = colOf(grid, r0 + k, td);
        if (cc >= c0) own.push(cc);
      });
      cells.forEach(function (raw, i) {
        var v = tidy(raw), header = table ? (own[i] != null ? headerText(table, grid, headRow, own[i]) : '') : label, kind, side;
        if (!v) return;
        if (DRCR_RX.test(clean(header))) {               /* the row's direction, for whose side is whose */
          if (/^(dr|debit|d)$/i.test(v)) drcr = 'DR'; else if (/^(cr|credit|c)$/i.test(v)) drcr = 'CR';
          return;
        }
        kind = kindOf(v, header, onStats);
        side = sideOf(header);
        if (kind !== 'skip') rowItems.push({ v: v, kind: kind, header: header, side: side, rk: k + ':' + side });
      });
      sideRow(rowItems, drcr);
      /* The panel holds the customer's name, address and country; counterparties, phones, emails
         and other addresses come from the transaction file in the tool. */
      items = items.concat(rowItems.filter(function (it) { return /^(name|address|country|unknown)$/.test(it.kind); }));
    });
    if (!items.length) {
      setStatus('That copy had nothing the panel takes (it holds the case, the customer name, address and country; ' +
        'counterparties, phones, emails and other addresses come from the transaction file in the tool).');
      return;
    }
    lastCapture = { items: items, placed: [], rows: lines.length };
    place(lastCapture);
  }

  /* ---- A transaction row has two sides: Beneficiary (receives) and Originator (sends). One is
     the customer: the side whose name is the customer's, else by the row's Dr Cr - DR (money
     out): the customer is the Originator, CR: the Beneficiary (the rule the tool's Counterparty
     column uses). The customer's side gives no counterparty; its address is one of the
     customer's other addresses. A country joins the address of its side. */
  var DRCR_RX = /^(dr\s*\/?\s*cr|cr\s*\/?\s*dr|debit\s*\/?\s*credit|credit\s*\/?\s*debit|d\s*\/\s*c)$/i;
  function sideOf(header) {
    var h = (header || '').toLowerCase();
    if (/beneficiar|payee|receiver|recipient|creditor/.test(h)) return 'ben';
    if (/originator|payer|remitter|sender|debtor/.test(h)) return 'org';
    return '';
  }
  function sameName(a, b) { var x = merchantOf(a).key; return !!x && x === merchantOf(b).key; }
  /* A letters-only reference code: 6 or more capitals with 5 consonants in a row, or hardly any
     vowels ("QXZKWPRTB", "HMKNMMCRE") - not a word or name like "JOHNSMITH" or "COFFEE". */
  function looksCode(w) {
    if (w.length < 6 || !/^[A-Z]+$/.test(w)) return false;
    var vowels = 0, streak = 0, most = 0;
    for (var i = 0; i < w.length; i++) {
      if ('AEIOUY'.indexOf(w.charAt(i)) >= 0) { vowels++; streak = 0; } else if (++streak > most) most = streak;
    }
    return most >= 5 || vowels <= 0.15 * w.length;
  }
  /* A number code rather than a name: 6 or more characters with 3 or more digits (ABA123456789,
     a bank's routing number) - not 7-ELEVEN or 1ST. */
  function digitCode(w) { return w.length >= 6 && (w.match(/\d/g) || []).length >= 3; }
  /* A counterparty name without the codes around it: after the first word, a word with a digit
     goes, and so does a letters-only code after * or #; a code after a dot goes too, and codes
     joined to the name with hyphens; a first word that is a number code goes as well.
     "AMAZON MKTPL*2K4L39RT2" -> "AMAZON MKTPL", "Amazon.QXZKWPRTB" -> "Amazon",
     "ABA123456789-9F3E7A1B...5D2C-AMAZON" -> "AMAZON", "THE HOME DEPOT #0816" -> "THE HOME DEPOT",
     "7-ELEVEN 39484" -> "7-ELEVEN"; "Amazon.com", "WAL-MART" and "PAYPAL *JOHNSMITH" stay. The
     name as it is when it has no such code. */
  function codeClean(name) {
    var v = tidy(name), rx = /([*#]?)\s*([^\s*#]+)/g, m, out = [], cut = false, w, p, tail, parts, kept, first;
    while ((m = rx.exec(v))) {
      w = m[2];
      first = !out.length;                       /* nothing kept yet */
      p = w.lastIndexOf('.');
      if (p > 0 && p < w.length - 1) {
        tail = w.slice(p + 1);
        if ((/\d/.test(tail) && tail.length >= 3) || looksCode(tail)) { w = w.slice(0, p); cut = true; }
      }
      if (w.indexOf('-') >= 0) {
        parts = w.split('-').filter(Boolean);
        kept = [];
        parts.forEach(function (pt) {
          if (first && !kept.length) { if (!digitCode(pt)) kept.push(pt); }
          else if (!((/\d/.test(pt) && pt.length >= 3) || looksCode(pt))) kept.push(pt);
        });
        if (kept.length !== parts.length) cut = true;
        w = kept.join('-');
        if (!w) continue;
      }
      if (first ? digitCode(w) : (/\d/.test(w) || (m[1] && looksCode(w)))) cut = true;
      else out.push(w);
    }
    if (!cut) return v;
    return out.join(' ').replace(/[\s\-.,:;\/]+$/, '') || v;
  }
  /* A customer name without the reference code ECM puts at its end: last words of 5 or more
     characters mixing letters and digits go ("Example Trading Co Ltd ZQ4B71K9X" -> "Example Trading
     Co Ltd"); the first word always stays, and so does a word of digits only. */
  function customerClean(name) {
    var words = tidy(name).split(' ');
    while (words.length > 1 && /^(?=.*\d)(?=.*[A-Za-z])[A-Za-z0-9]{5,}$/.test(words[words.length - 1])) words.pop();
    return words.join(' ');
  }
  /* For comparing merchants only: "AMAZON.COM" -> "AMAZON". */
  function noDomain(w) { return w.replace(/\.(CO\.UK|COM|NET|ORG|CO|IO|US)$/i, ''); }
  /* A name's merchant: the name without its codes, and a key for comparing (AMAZON.COM = AMAZON). */
  function merchantOf(name) {
    var words = codeClean(name).split(/[\s*#]+/)
      .map(function (w) { return w.replace(/^[^A-Za-z0-9&]+|[^A-Za-z0-9&.]+$/g, '').replace(/\.+$/, ''); }).filter(Boolean);
    var shown = words.join(' ') || tidy(name);
    return { key: words.map(noDomain).join('').toUpperCase().replace(/[^A-Z0-9&]/g, ''), name: shown };
  }  function sideRow(row, drcr) {
    var has = {}, cust = '', custName = tidy(getVal('name'));
    row.forEach(function (it) { if (it.side) has[it.side] = true; });
    if (has.ben && has.org) {
      row.forEach(function (it) { if (!cust && it.kind === 'cpname' && custName && sameName(it.v, custName)) cust = it.side; });
      if (!cust && drcr) cust = drcr === 'DR' ? 'org' : 'ben';
    }
    row.forEach(function (it) {
      if (it.kind !== 'cpcountry') return;
      var a = row.filter(function (x) { return x.kind === 'cpaddr' && x.side === it.side; })[0];
      if (a && !endsWithWord(a.v, it.v)) a.v = a.v + ', ' + it.v;
      it.kind = 'skip';
    });
    row.forEach(function (it) {
      if (it.kind === 'cpaddr' && countryOnly(it.v)) it.kind = 'skip';
      if (!cust || it.side !== cust) return;
      if (it.kind === 'cpname') it.kind = 'skip';
      else if (it.kind === 'cpaddr') it.kind = 'custaddr';
    });
  }
  function endsWithWord(a, w) {
    return new RegExp('(^|[\\s,])' + w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\.?$', 'i').test(a.trim());
  }
  /* An address that is only a country ("US", "United States"). */
  function countryOnly(v) {
    var k = String(v || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    return k.length <= 3 || /^(UNITEDSTATES|UNITEDSTATESOFAMERICA|UNITEDKINGDOM)$/.test(k);
  }
  /* For comparing addresses: letters and digits, without a country (or state) code at the end. */
  function addrKey(a) {
    var w = String(a || '').toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim()
      .replace(/ (UNITED STATES OF AMERICA|UNITED STATES|USA|US)$/, ''), parts = w.split(' ');
    if (parts.length >= 3 && /^[A-Z]{2,3}$/.test(parts[parts.length - 1])) parts.pop();
    return parts.join('');
  }
  /* The same address: equal, or one holds all of the other (no zip, no unit...). */
  function sameAddr(a, b) {
    var x = addrKey(a), y = addrKey(b), s, l;
    if (!x || !y) return false;
    if (x === y) return true;
    s = x.length < y.length ? x : y;
    l = s === x ? y : x;
    return s.length >= 8 && l.indexOf(s) >= 0;
  }

  /* Puts each item of a capture in its field, remembering what was there (for Undo). An address
     the customer already has is not added again. */
  function place(cap) {
    var notes = [];
    cap.placed = [];
    cap.items.forEach(function (it) {
      var key = '', prev;
      if (it.kind === 'address' && getVal('address') && !sameAddr(getVal('address'), it.v)) {
        notes.push('"' + it.v + '" - Customer Address is filled already (the tool adds other addresses from the transactions)');
        return;
      }
      key = target(it.kind);
      if (!key) { notes.push('"' + it.v + '" - ' + (it.kind === 'unknown' ? 'what is it? Pick below.' : 'no free ' + kindName(it.kind) + ' left')); return; }
      prev = getVal(key);
      setVal(key, key === 'name' ? customerClean(it.v) : it.v);
      cap.placed.push({ key: key, prev: prev });
      notes.push('"' + it.v + '" -> ' + keyName(key) + (it.header ? '  (from "' + it.header + '")' : ''));
    });
    save();
    /* The same line for many rows is shown once, with how many times. */
    var seen = {}, lines = [];
    notes.forEach(function (s) { if (seen[s]) seen[s].n++; else { seen[s] = { s: s, n: 1 }; lines.push(seen[s]); } });
    capText.textContent = 'Copied' + (cap.rows > 1 ? ' (' + cap.rows + ' rows)' : '') + ':\n' +
      lines.map(function (x) { return x.s + (x.n > 1 ? '  (x' + x.n + ')' : ''); }).join('\n');
    capBox.style.display = 'block';
    setStatus(cap.placed.length ? 'Taken in. Wrong field? Pick the right one below, or Undo.' : 'Pick what it is below.');
  }
  /* The field a kind of value goes to: the first free one of its kind. */
  function target(kind) {
    return { name: 'name', address: 'address', country: 'country' }[kind] || '';
  }
  function kindName(kind) { return kind; }
  function keyName(key) {
    var f = CASE_FIELDS.concat(CUST_FIELDS).filter(function (x) { return x[0] === key; })[0];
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
      bar.innerHTML = '<span style="font-size:12px">Statistics - copies (Ctrl+C) of the customer\'s name, address or country go into the panel</span>';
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
    setStatus('Statistics for case ' + id + ' is open on the left. Counterparties, phones, emails and other addresses come ' +
      'from the transaction file in the tool; a copy of the customer\'s name, address or country goes into the panel.');
  }
  function closeStats() { if (statsWrap) statsWrap.style.display = 'none'; }

  /* ---- The case on one line, as the tool takes it: every field, the transaction file's name when
     there is one; a code still on a counterparty name is taken off first. */
  function buildPayload(auto) {
    var cleaned = [], v, c;
    v = tidy(getVal('name'));
    c = customerClean(v);
    if (v && c !== v) { setVal('name', c); cleaned.push('"' + v + '" -> "' + c + '"'); }
    if (cleaned.length) save();
    var pairs = allKeys().map(function (k) { return k + '=' + tidy(getVal(k), kindOfKey(k)); });
    if (state.trx != null) pairs.push('trx=' + state.trx, 'trxat=' + (state.trxAt || ''));
    if (auto) pairs.push('auto=1');                /* for the tool's watcher: Import to tool sent it */
    return { text: MARK + SEP + pairs.join(SEP), codeNote: cleaned.length ? '\nCode taken off: ' + cleaned.join('; ') + '.' : '' };
  }
  /* ---- Copy to tool: the same case on the clipboard, for the tool's Ctrl+V. */
  function copyToTool() {
    if (!tidy(getVal('ecm'))) { setStatus('There is no ECM Case to copy - press Read case first.'); return; }
    var p = buildPayload(), id = tidy(getVal('ecm'));
    mainBtn.style.outline = '';
    copyText(p.text, function (ok) {
      var what = state.trx == null ? 'Sheet1 fills in.' :
        'Sheet1 fills in, then the case folder, the transaction file, the EN export and the counterparties and addresses.';
      if (!ok) {
        mainBtn.style.outline = '3px solid #facc15';
        setStatus('The browser did not copy (it copies only straight after a click) - click Copy to tool again.' + p.codeNote);
        return;
      }
      setStatus('Copied case ' + id + ' for the tool.\nIn Excel: click any cell in the tool (don\'t double-click into one) ' +
        'and press Ctrl+V. ' + what + p.codeNote);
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
    setStatus('Case ' + state.ecm + ' as you left it. Check the fields, then press Import to tool.');
  } else if (urlId) {
    idBox.value = urlId;
    readCase();
  } else {
    setStatus('Type the ECM ID, then press Read case (or Enter).');
    idBox.focus();
  }
})();
