/* Text, Markdown and code: CodeMirror, keeping the file's line endings and BOM. */
App.editors.text = async ({ bytes, name, stage, changed }) => {
  await App.lib('cm', 'cmx');
  const css = document.getElementById('cmcss') || Object.assign(document.createElement('link'), { id: 'cmcss', rel: 'stylesheet', href: App.url('codemirror@5.65.16/lib/codemirror.css') });
  if (!css.isConnected) await new Promise(r => { css.onload = css.onerror = r; document.head.append(css); });
  const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf; let s;
  if (bytes[0] === 0xff && bytes[1] === 0xfe) s = new TextDecoder('utf-16le').decode(bytes);
  else if (bytes[0] === 0xfe && bytes[1] === 0xff) s = new TextDecoder('utf-16be').decode(bytes);
  else try { s = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { s = new TextDecoder('windows-1252').decode(bytes); App.toast('This file uses an older text encoding. It will be saved as UTF-8.'); }
  const eol = /\r\n/.test(s) ? '\r\n' : '\n', box = document.createElement('div'); box.className = 'txt'; stage.append(box);
  const info = CodeMirror.findModeByFileName(name) || (/\.(ya?ml)$/i.test(name) ? { mime: 'text/x-yaml' } : null), md = /\.(md|markdown)$/i.test(name);
  const code = info && !md && !/\.(txt|log)$/i.test(name);
  const cm = CodeMirror(box, { value: s, mode: info?.mime || null, lineNumbers: !!code, lineWrapping: !code, inputStyle: 'contenteditable', spellcheck: !code, indentUnit: 2, extraKeys: { Tab: c => c.somethingSelected() ? c.indentSelection('add') : c.replaceSelection('  ') } });
  cm.clearHistory();
  const pre = document.createElement('div'); pre.className = 'pre'; pre.hidden = true; box.append(pre);
  const draw = () => { if (!pre.hidden) pre.innerHTML = DOMPurify.sanitize(marked.parse(cm.getValue()), { FORBID_TAGS: ['style', 'form'], FORBID_ATTR: ['style'] }); };
  cm.on('change', () => { changed(); draw(); });
  const wrap = m => { const t = cm.getSelection(); cm.replaceSelection(m + t + m); if (!t) { const c = cm.getCursor(); cm.setCursor({ line: c.line, ch: c.ch - m.length }); } cm.focus(); };
  const line = p => { cm.listSelections().forEach(r => { for (let i = r.from().line; i <= r.to().line; i++) cm.replaceRange(p, { line: i, ch: 0 }); }); cm.focus(); };
  App.tools([
    ...(md ? [['Preview', async b => { await App.lib('md'); pre.hidden = !pre.hidden; box.classList.toggle('show', !pre.hidden); b.setAttribute('aria-pressed', !pre.hidden); draw(); cm.refresh(); }], '|', ['Heading', () => line('## ')], ['Bold', () => wrap('**'), 'font-weight:600'], ['Italic', () => wrap('_'), 'font-style:italic'], ['Bullets', () => line('- ')], ['Code', () => wrap('`')], '|'] : []),
    ['Find', App.openFind], ['Wrap lines', b => { const v = !cm.getOption('lineWrapping'); cm.setOption('lineWrapping', v); b.setAttribute('aria-pressed', v); }],
    ['Copy all', () => navigator.clipboard.writeText(cm.getValue(eol)).then(() => App.toast('Copied'), () => App.toast('Copying was blocked'))]]);
  let at = null;
  const next = q => { const c = cm.getSearchCursor(q, at || cm.getCursor('to'), { caseFold: true }); if (c.findNext()) { at = null; cm.setSelection(c.from(), c.to()); cm.scrollIntoView(c.from(), 120); return true; } const d = cm.getSearchCursor(q, CodeMirror.Pos(0, 0), { caseFold: true }); if (!d.findNext()) return false; cm.setSelection(d.from(), d.to()); cm.scrollIntoView(d.from(), 120); return true; };
  return {
    shown: () => cm.refresh(), canUndo: () => cm.historySize().undo > 0, canRedo: () => cm.historySize().redo > 0, undo: () => cm.undo(), redo: () => cm.redo(),
    find: q => q ? next(q) : true,
    replace(q, r, all) {
      if (!q) return 0;
      if (all) { let n = 0; cm.operation(() => { for (const c = cm.getSearchCursor(q, CodeMirror.Pos(0, 0), { caseFold: true }); c.findNext(); n++) c.replace(r); }); return n; }
      if (cm.getSelection().toLowerCase() !== q.toLowerCase() && !next(q)) return 0; cm.replaceSelection(r); next(q); return 1;
    },
    bytes: async () => new TextEncoder().encode((bom ? '\ufeff' : '') + cm.getValue(eol)),
  };
};
