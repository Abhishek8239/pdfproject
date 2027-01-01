/* Paperdesk shell: opening, saving, recent files, and the contract each editor follows.
   An editor is App.editors[kind] = async (ctx) => ({undo, redo, bytes, state?, find?, replace?, close?})
   ctx = {bytes, name, ext, state, stage, tools, changed()} */
const App = (() => {
  const $ = id => document.getElementById(id);
  const esc = s => String(s).replace(/[&<>"']/g, c => `&#${c.charCodeAt()};`);
  const own = !!document.querySelector('link[rel=manifest]');       // self-hosted copy loads libraries from lib/
  const LIB = {
    zip: ['jszip@3.10.1/dist/jszip.min.js'], ssf: ['ssf@0.11.2/ssf.js'],
    formula: ['fast-formula-parser@1.0.19/build/parser.min.js'],
    pdf: ['pdfjs-dist@3.11.174/build/pdf.min.js', 'pdf-lib@1.17.1/dist/pdf-lib.min.js'],
    cm: ['codemirror@5.65.16/lib/codemirror.js'],
    cmx: ['mode/meta', 'mode/xml/xml', 'mode/javascript/javascript', 'mode/css/css', 'mode/htmlmixed/htmlmixed', 'mode/markdown/markdown', 'mode/yaml/yaml', 'mode/python/python', 'mode/sql/sql', 'mode/shell/shell', 'mode/powershell/powershell', 'mode/properties/properties', 'mode/clike/clike', 'addon/search/searchcursor'].map(f => `codemirror@5.65.16/${f}.js`),
    md: ['marked@12.0.2/marked.min.js', 'dompurify@3.5.0/dist/purify.min.js'],
  };
  const url = p => own ? 'lib/' + p.replace(/@[\d.]+/, '') : 'https://cdn.jsdelivr.net/npm/' + p;
  const seen = {};
  const script = src => seen[src] ??= new Promise((ok, no) => {
    const s = document.createElement('script'); s.src = src; s.onload = ok;
    s.onerror = () => { delete seen[src]; no(new Error('A part of the editor could not be loaded. Check your connection and try again.')); };
    document.head.append(s);
  });
  const lib = async (...names) => { for (const n of names) for (const p of LIB[n]) await script(url(p)); };

  /* ---------- small UI helpers ---------- */
  let tt;
  const toast = (m, ms = 4500) => { $('toast').textContent = m; $('toast').hidden = false; clearTimeout(tt); tt = setTimeout(() => $('toast').hidden = true, ms); };
  const ask = (title, html, ok = 'Done') => new Promise(done => {
    const d = $('dlg');
    d.innerHTML = `<form method="dialog"><h3>${esc(title)}</h3>${html}<div class="row"><button type="button" value="no">Cancel</button><button class="p" value="yes">${esc(ok)}</button></div></form>`;
    const f = d.firstChild; let r = null;
    f.onsubmit = e => { e.preventDefault(); r = f; d.close(); };
    f.querySelector('[value=no]').onclick = () => d.close();
    d.onclose = () => done(r);
    d.showModal(); f.querySelector('textarea,input,select')?.focus();
  });

  /* ---------- on-device store (drafts and recent files) ---------- */
  const db = new Promise((ok, no) => { try { const r = indexedDB.open('paperdesk', 1); r.onupgradeneeded = () => r.result.createObjectStore('f', { keyPath: 'id' }); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); } catch (e) { no(e); } });
  db.catch(() => {});
  const tx = async (mode, fn) => { const s = (await db).transaction('f', mode).objectStore('f'), r = fn(s); return new Promise((ok, no) => { r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); }); };
  const session = { get() { try { return sessionStorage.getItem('pd-open'); } catch { return null; } }, set(v) { try { v ? sessionStorage.setItem('pd-open', v) : sessionStorage.removeItem('pd-open'); } catch {} } };

  async function recent() {
    let all = []; try { all = await tx('readonly', s => s.getAll()); } catch {}
    all.sort((a, b) => b.at - a.at); $('rh').hidden = !all.length; $('recent').replaceChildren();
    for (const f of all) {
      const li = document.createElement('li'), o = document.createElement('button'), x = document.createElement('button');
      const a = document.createElement('span'), b = document.createElement('span');
      a.textContent = f.name; b.textContent = new Date(f.at).toLocaleDateString(undefined, { day: 'numeric', month: 'short' });
      o.className = 'o'; o.append(a, b); o.onclick = () => openRec(f);
      x.className = 'x'; x.textContent = 'Remove'; x.setAttribute('aria-label', 'Remove ' + f.name + ' from this device');
      x.onclick = async () => { if (await ask('Remove this copy?', `<p>${esc(f.name)} and its unsaved edits will be removed from this browser. Files you already saved are not affected.</p>`, 'Remove')) { await tx('readwrite', s => s.delete(f.id)); recent(); } };
      li.append(o, x); $('recent').append(li);
    }
  }

  /* ---------- open ---------- */
  let cur = null;
  const ext = n => (/\.([^.]+)$/.exec(n)?.[1] || '').toLowerCase();
  const OLD = { doc: 'Word 97 (.doc)', xls: 'Excel 97 (.xls)', ppt: 'PowerPoint 97 (.ppt)', odt: 'OpenDocument', ods: 'OpenDocument', xlsb: 'binary Excel (.xlsb)', rtf: 'RTF' };
  const HELP = { doc: ' Save it as .docx first.', ppt: ' Save it as .pptx first.', xls: ' Save it as .xlsx first.', xlsb: ' Save it as .xlsx first.', rtf: ' Save it as .docx first.' };
  function kindOf(name, b) {
    const e = ext(name);
    if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return 'pdf';
    if (OLD[e]) throw new Error(`${OLD[e]} files can't be edited here yet.${HELP[e] || ''}`);
    if (['docx', 'docm', 'dotx'].includes(e)) return 'docx';
    if (['xlsx', 'xlsm', 'xltx'].includes(e)) return 'xlsx';
    if (['pptx', 'pptm', 'ppsx', 'potx'].includes(e)) return 'pptx';
    if (e === 'csv' || e === 'tsv') return 'csv';
    if (e === 'pdf') throw new Error('This file is named .pdf but is not a PDF.');
    const utf16 = (b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff);
    if (!utf16 && b.subarray(0, 8000).includes(0)) throw new Error(`.${e || 'this'} files can't be edited here yet. Word, Excel, PowerPoint, CSV, PDF and text files work.`);
    return 'text';
  }
  const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  async function openFile(file) {
    if (!file) return;
    try { const bytes = new Uint8Array(await file.arrayBuffer()); await openRec({ id: newId(), name: file.name, bytes, kind: kindOf(file.name, bytes) }); }
    catch (e) { toast(e.message, 8000); }
  }
  async function openRec(rec) {
    const t = ++turn; await leave(); if (t !== turn) return;
    $('home').hidden = true; $('ed').hidden = false; $('find').hidden = true; $('tools').replaceChildren();
    $('stage').innerHTML = '<p class="busy">Opening…</p>'; $('name').value = rec.name;
    const me = cur = { rec: { ...rec }, ed: null, dirty: false, busy: null };
    try {
      const box = document.createElement('div'); box.style.height = '100%';
      const show = () => { if (cur === me) $('stage').replaceChildren(box); };
      const ed = await App.editors[rec.kind]({ bytes: rec.bytes, state: rec.state, name: rec.name, ext: ext(rec.name), stage: box, show, tools: $('tools'), changed: () => changed(me) });
      if (cur !== me) { ed.close?.(); return; }
      me.ed = ed; show(); ed.shown?.(); session.set(rec.id); sync(); await stash(me, true);
    } catch (e) {
      console.error(e); if (cur === me) { cur = null; home(); }
      toast(/password|encrypt/i.test(e.message + e.name) ? 'This file is password-protected. Remove the password in the app that made it, then open it again.' : 'Could not open this file. ' + (e.message || ''), 8000);
    }
  }
  const sync = () => { const e = cur?.ed; $('undo').disabled = !e?.canUndo?.(); $('redo').disabled = !e?.canRedo?.(); };
  let dt;
  const changed = me => { if (cur !== me) return; me.dirty = true; sync(); clearTimeout(dt); dt = setTimeout(() => stash(me), 1500); };
  async function stash(me, first) {                     // keep a draft on the device
    if (!me?.ed || (!me.dirty && !first)) return;
    me.dirty = false;
    me.busy = (async () => {
      try {
        const r = me.rec; r.at = Date.now();
        if (!first) { if (me.ed.state) r.state = me.ed.state(); else r.bytes = await me.ed.bytes(); }
        await tx('readwrite', s => s.put({ ...r }));
      } catch (e) { console.warn('draft not kept', e); }
    })();
    return me.busy;
  }
  async function leave() { const me = cur; if (!me) return; clearTimeout(dt); await stash(me); await me.busy; if (cur !== me) return; cur = null; me.ed?.close?.(); }
  let turn = 0;
  async function home() { const t = ++turn; await leave(); if (t !== turn) return; session.set(null); $('ed').hidden = true; $('home').hidden = false; $('stage').replaceChildren(); recent(); }

  /* ---------- save ---------- */
  const OKEXT = 'txt json md docx pptx csv html svg pdf xlsx'.split(' ');
  async function download(name, bytes) {
    const d = window.claude?.use ? await window.claude.use('downloads') : null;
    if (d) {
      if (!OKEXT.includes(ext(name))) { name += '.txt'; toast('Claude can\'t save this file type directly, so it is saved as ' + name + '. Rename it afterwards.', 8000); }
      try { await d.save({ filename: name, data: new Blob([bytes]) }); toast('Saved ' + name); return true; }
      catch (e) {
        toast(e.code === 'declined' ? 'Not saved.' : e.code === 'host_unavailable' ? 'The Claude app on this phone can\'t save files. Open this page in Chrome to save.' : 'Could not save: ' + (e.message || e.code), 8000); return false;
      }
    }
    if (window.claude?.use) { toast('Saving isn\'t available in this view. Open the page while signed in to Claude.', 8000); return false; }
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes])); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 30000); toast('Saved ' + name); return true;
  }
  async function save() {
    const me = cur; if (!me?.ed) return; $('save').disabled = true;
    try { await download(me.rec.name, await me.ed.bytes()); } catch (e) { console.error(e); toast('Could not save. ' + e.message, 8000); }
    $('save').disabled = false;
  }

  /* ---------- toolbar builder: [label, fn] | {sel,opts,fn} | {color,val,fn} | '|' ---------- */
  function tools(list) {
    const out = {};
    $('tools').append(...list.map(t => {
      if (t === '|') { const i = document.createElement('i'); i.className = 'sep'; return i; }
      if (t.opts) { const s = document.createElement('select'); s.setAttribute('aria-label', t.sel); s.id = 't-' + t.sel.replace(/\W+/g, '-').toLowerCase(); s.append(...t.opts.map(([v, n]) => new Option(n, v))); s.onchange = () => t.fn(s.value, s); return out[t.sel] = s; }
      if (t.color) { const l = document.createElement('label'), c = document.createElement('input'); c.type = 'color'; c.value = t.val; c.id = 't-' + t.color.replace(/\W+/g, '-').toLowerCase(); c.onchange = () => t.fn(c.value); l.append(t.color, c); out[t.color] = c; return l; }
      const b = document.createElement('button'); b.textContent = t[0]; if (t[2]) b.style.cssText = t[2];
      b.onpointerdown = b.onmousedown = e => e.type === 'mousedown' && e.preventDefault(); b.onclick = () => t[1](b); return out[t[0]] = b;
    }));
    return out;
  }
  const pick = multi => new Promise(ok => { const i = document.createElement('input'); i.type = 'file'; i.onchange = () => ok(i.files[0]); i.oncancel = () => ok(null); i.click(); });
  const openFind = () => { $('find').hidden = false; $('fq').focus(); };

  const NEW = { docx: 'Untitled.docx', xlsx: 'Untitled.xlsx', pptx: 'Untitled.pptx', pdf: 'Untitled.pdf', md: 'Untitled.md' };
  function start() {
    $('open').onclick = $('openin').onclick = () => $('file').click();
    $('file').onchange = e => { openFile(e.target.files[0]); e.target.value = ''; };
    document.querySelectorAll('[data-new]').forEach(b => b.onclick = async () => {
      const k = b.dataset.new;
      try { await openRec({ id: newId(), name: NEW[k], kind: k === 'md' ? 'text' : k, bytes: k === 'md' ? new Uint8Array() : await App.blank[k]() }); } catch (e) { toast(e.message); }
    });
    $('back').onclick = home; $('save').onclick = save;
    $('undo').onclick = () => { cur?.ed?.undo(); sync(); }; $('redo').onclick = () => { cur?.ed?.redo(); sync(); };
    $('name').onchange = e => { const r = cur?.rec; if (!r) return; let n = e.target.value.trim().replace(/[\\/:*?"<>|]/g, '-'); const x = ext(r.name); if (!n) n = r.name; else if (r.kind !== 'text' && ext(n) !== x) n += '.' + x; r.name = e.target.value = n; changed(cur); };
    $('find').onsubmit = e => { e.preventDefault(); if ($('fq').value && !cur?.ed?.find?.($('fq').value)) toast('No match found'); };
    $('fone').onclick = () => { const n = cur?.ed?.replace?.($('fq').value, $('fr').value, false); if (!n) toast('No match found'); };
    $('fall').onclick = () => { if ($('fq').value) toast((cur?.ed?.replace?.($('fq').value, $('fr').value, true) || 0) + ' replaced'); };
    $('fx').onclick = () => { $('find').hidden = true; cur?.ed?.find?.(''); };
    addEventListener('keydown', e => {
      if (!(e.ctrlKey || e.metaKey) || $('dlg').open) return; const k = e.key.toLowerCase();
      if (k === 'o') { e.preventDefault(); $('file').click(); return; } if (!cur?.ed) return;
      if (k === 's') { e.preventDefault(); save(); }
      else if (k === 'f' && cur.ed.find) { e.preventDefault(); openFind(); }
      else if ((k === 'z' || k === 'y') && !/^(name|f[qr])$/.test(e.target.id) && !e.target.closest?.('.CodeMirror')) { e.preventDefault(); k === 'y' || e.shiftKey ? cur.ed.redo() : cur.ed.undo(); sync(); }
    });
    addEventListener('dragover', e => { if ([...e.dataTransfer.types].includes('Files')) { e.preventDefault(); document.body.classList.add('drop'); } });
    addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('drop'); });
    addEventListener('drop', e => { document.body.classList.remove('drop'); if (e.dataTransfer.files[0]) { e.preventDefault(); openFile(e.dataTransfer.files[0]); } });
    document.addEventListener('visibilitychange', () => { if (document.hidden && cur) { clearTimeout(dt); stash(cur); } });
    recent();
    const last = session.get(); if (last) tx('readonly', s => s.get(last)).then(r => r && !cur && openRec(r)).catch(() => {});
    if (own) {                                                       // installed on Android or desktop
      navigator.serviceWorker?.register('sw.js');
      window.launchQueue?.setConsumer(async p => p.files[0] && openFile(await p.files[0].getFile()));
      if (new URLSearchParams(location.search).has('shared')) caches.open('shared').then(async c => { const r = await c.match('file'); if (!r) return; await c.delete('file'); history.replaceState(null, '', './'); openFile(new File([await r.blob()], decodeURIComponent(r.headers.get('x-name')))); });
    }
  }
  /* ---------- shared helpers for zipped Office files ---------- */
  const xml = (s, what) => { const d = new DOMParser().parseFromString(s, 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('The file is damaged' + (what ? ` (${what})` : '') + '.'); return d; };
  const str = d => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(d.documentElement);
  return { $, esc, lib, url, script, toast, ask, tools, pick, openFind, download, start, xml, str, ext, editors: {}, blank: {}, get cur() { return cur; } };
})();
