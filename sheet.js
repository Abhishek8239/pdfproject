/* Excel and CSV: cells are edited directly in the workbook's XML, so charts, other formatting and
   anything not shown stay in the file. A CSV is loaded into a blank workbook and written back as CSV. */
(() => {
  const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships', CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const kid = (e, n) => { if (e) for (const c of e.children) if (c.localName === n) return c; return null; };
  const kids = (e, n) => e ? [...e.children].filter(c => c.localName === n) : [];
  const A = n => { let s = ''; for (; n; n = (n - 1) / 26 | 0) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const colN = s => [...s].reduce((a, c) => a * 26 + c.charCodeAt() - 64, 0);
  const key = (r, c) => A(c) + r, rc = k => { const m = /^([A-Z]+)(\d+)$/.exec(k); return [+m[2], colN(m[1])]; };
  const empty = name => ({
    '[Content_Types].xml': `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/styles.xml': `<styleSheet xmlns="${M}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${M}"><sheetData/></worksheet>`,
  });
  App.blank.xlsx = async () => { await App.lib('zip'); const z = new JSZip(), f = empty('Sheet1'); for (const k in f) z.file(k, f[k]); return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }); };

  const parseCSV = (s, d) => { const rows = []; let row = [], v = '', q = false; for (let i = 0; i < s.length; i++) { const c = s[i]; if (q) { if (c === '"') { if (s[i + 1] === '"') { v += '"'; i++; } else q = false; } else v += c; } else if (c === '"' && v === '') q = true; else if (c === d) { row.push(v); v = ''; } else if (c === '\n' || c === '\r') { if (c === '\r' && s[i + 1] === '\n') i++; row.push(v); rows.push(row); row = []; v = ''; } else v += c; } if (v || row.length) { row.push(v); rows.push(row); } return rows; };
  const sniff = s => { const l = s.slice(0, 4000).split(/\r?\n/)[0].replace(/"[^"]*"/g, ''); return [',', ';', '\t', '|'].map(d => [d, l.split(d).length]).sort((a, b) => b[1] - a[1])[0][0]; };

  /* ---- colours ---- */
  const INDEXED = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');
  const tint = (h, t) => '#' + h.match(/../g).map(x => { let v = parseInt(x, 16); v = t < 0 ? v * (1 + t) : v + (255 - v) * t; return Math.round(v).toString(16).padStart(2, '0'); }).join('');

  const open = async ({ bytes, stage, changed, ext }, csv) => {
    await App.lib('zip', 'ssf', 'formula');
    let zip, rows, delim, bom, eol;
    if (csv) {
      zip = new JSZip(); const f = empty('Data'); for (const k in f) zip.file(k, f[k]);
      let s; bom = bytes[0] === 0xef && bytes[1] === 0xbb; if (bytes[0] === 0xff && bytes[1] === 0xfe) s = new TextDecoder('utf-16le').decode(bytes); else try { s = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { s = new TextDecoder('windows-1252').decode(bytes); }
      delim = ext === 'tsv' ? '\t' : sniff(s); eol = /\r\n/.test(s) ? '\r\n' : '\n'; rows = parseCSV(s, delim);
    } else try { zip = await JSZip.loadAsync(bytes); } catch { throw new Error(bytes[0] === 0xd0 ? 'It is password-protected.' : 'It is not a valid Excel file.'); }
    const read = async (p, need) => { const f = zip.file(p); if (!f) { if (need) throw new Error('It is not a valid Excel file.'); return null; } return App.xml(await f.async('string'), p); };
    const root = await read('_rels/.rels', true), wbPath = [...root.getElementsByTagName('Relationship')].find(r => /\/officeDocument$/.test(r.getAttribute('Type'))).getAttribute('Target').replace(/^\//, '');
    const dir = wbPath.replace(/[^/]+$/, ''), relPath = dir + '_rels/' + wbPath.slice(dir.length) + '.rels';
    const wb = await read(wbPath, true), rels = await read(relPath, true), types = await read('[Content_Types].xml', true);
    const rel = {}; for (const r of rels.getElementsByTagName('Relationship')) rel[r.getAttribute('Id')] = r;
    const full = t => t.startsWith('/') ? t.slice(1) : dir + t, part = t => { const r = Object.values(rel).find(r => r.getAttribute('Type').endsWith('/' + t)); return r ? full(r.getAttribute('Target')) : null; };
    const text = e => { let s = ''; for (const c of e.children) if (c.localName === 't') s += c.textContent; else if (c.localName === 'r') s += kid(c, 't')?.textContent || ''; return s; };
    const sstDoc = part('sharedStrings') && await read(part('sharedStrings')), sst = sstDoc ? kids(sstDoc.documentElement, 'si').map(text) : [];
    const d1904 = ['1', 'true'].includes(kid(wb.documentElement, 'workbookPr')?.getAttribute('date1904'));

    /* ---- styles ---- */
    const stPath = part('styles'), st = (stPath && await read(stPath)) || App.xml(empty('x')['xl/styles.xml']), sr = st.documentElement;
    const themeDoc = part('theme') && await read(part('theme')); const theme = []; if (themeDoc) { const cs = [...themeDoc.getElementsByTagName('*')].find(e => e.localName === 'clrScheme'); if (cs) for (const c of cs.children) theme.push(c.firstElementChild.getAttribute('lastClr') || c.firstElementChild.getAttribute('val')); [theme[0], theme[1], theme[2], theme[3]] = [theme[1], theme[0], theme[3], theme[2]]; }
    const color = e => { if (!e) return null; const t = +(e.getAttribute('tint') || 0); let h = e.getAttribute('rgb')?.slice(-6); if (e.getAttribute('theme') != null) h = theme[e.getAttribute('theme')]; if (e.getAttribute('indexed') != null) h = INDEXED[e.getAttribute('indexed')]; return /^[0-9a-f]{6}$/i.test(h) ? tint(h, t) : null; };
    const numFmts = {}; for (const n of kids(kid(sr, 'numFmts'), 'numFmt')) numFmts[n.getAttribute('numFmtId')] = n.getAttribute('formatCode');
    const xfs = () => kid(sr, 'cellXfs'); let looks = [];
    const lookOf = s => looks[s] ??= (() => {
      const x = xfs()?.children[s]; if (!x) return { css: {}, fmt: 0 }; const o = {}, f = kid(sr, 'fonts')?.children[x.getAttribute('fontId') || 0], fl = kid(kid(sr, 'fills')?.children[x.getAttribute('fillId') || 0], 'patternFill'), al = kid(x, 'alignment');
      const flag = n => { const e = kid(f, n); return e && !['0', 'false'].includes(e.getAttribute('val')); };
      if (flag('b')) o.fontWeight = 'bold'; if (flag('i')) o.fontStyle = 'italic'; if (flag('u')) o.textDecoration = 'underline'; if (flag('strike')) o.textDecoration = 'line-through'; const c = color(kid(f, 'color')), sz = kid(f, 'sz')?.getAttribute('val'); if (c) o.color = c; if (sz && sz !== '11') o.fontSize = sz * 1.27 + 'px';
      if (fl?.getAttribute('patternType') === 'solid') { const g = color(kid(fl, 'fgColor')); if (g) o.backgroundColor = g; }
      const h = al?.getAttribute('horizontal'); if (/^(left|center|right)$/.test(h)) o.textAlign = h; if (al?.getAttribute('wrapText') === '1') { o.whiteSpace = 'pre-wrap'; o.overflowWrap = 'break-word'; }
      const id = x.getAttribute('numFmtId') || 0, nf = numFmts[id] ?? +id, fmt = /^general$/i.test(nf) ? 0 : nf; let date = false; try { date = typeof fmt === 'number' ? SSF.is_date(SSF._table[fmt] || 'General') : SSF.is_date(fmt); } catch {}
      return { css: o, fmt, date, pct: /%/.test(typeof fmt === 'number' ? SSF._table[fmt] || '' : fmt), text: fmt === 49 || fmt === '@' };
    })();
    const fixCount = e => e.setAttribute('count', e.children.length);
    const restyle = (s, want) => {             // want: {b,i,color,fill,fmt,align}; returns the index of a style with those changes
      const x = (xfs().children[s] || xfs().children[0]).cloneNode(true), fonts = kid(sr, 'fonts'), fills = kid(sr, 'fills'), mk = (n, a) => { const e = st.createElementNS(M, n); for (const k in a) e.setAttribute(k, a[k]); return e; };
      const same = (box, n) => { const q = new XMLSerializer().serializeToString(n); let i = [...box.children].findIndex(c => new XMLSerializer().serializeToString(c) === q); if (i < 0) { box.append(n); fixCount(box); i = box.children.length - 1; } return i; };
      if ('b' in want || 'i' in want || want.color) { const f = fonts.children[x.getAttribute('fontId') || 0].cloneNode(true); for (const t of ['i', 'b']) if (t in want) { kid(f, t)?.remove(); if (want[t]) f.prepend(mk(t, {})); } if (want.color) { const nc = mk('color', { rgb: 'FF' + want.color.slice(1).toUpperCase() }), old = kid(f, 'color'); if (old) old.replaceWith(nc); else { const b = [...f.children].find(c => ['name', 'family', 'charset', 'scheme'].includes(c.localName)); f.insertBefore(nc, b || null); } } x.setAttribute('fontId', same(fonts, f)); x.setAttribute('applyFont', 1); }
      if (want.fill) { const f = mk('fill', {}), p = mk('patternFill', { patternType: 'solid' }); p.append(mk('fgColor', { rgb: 'FF' + want.fill.slice(1).toUpperCase() }), mk('bgColor', { indexed: 64 })); f.append(p); x.setAttribute('fillId', same(fills, f)); x.setAttribute('applyFill', 1); }
      if (want.fmt != null) { let id = want.fmt; if (typeof id === 'string') { id = Object.keys(numFmts).find(k => numFmts[k] === want.fmt); if (!id) { id = Math.max(163, ...Object.keys(numFmts).map(Number)) + 1; let b = kid(sr, 'numFmts'); if (!b) { b = mk('numFmts', {}); sr.prepend(b); } b.append(mk('numFmt', { numFmtId: id, formatCode: want.fmt })); fixCount(b); numFmts[id] = want.fmt; } } x.setAttribute('numFmtId', id); x.setAttribute('applyNumberFormat', 1); }
      if (want.align) { let a = kid(x, 'alignment'); if (!a) { a = mk('alignment', {}); x.prepend(a); } a.setAttribute('horizontal', want.align); x.setAttribute('applyAlignment', 1); }
      return same(xfs(), x);
    };

    /* ---- sheets ---- */
    const shiftF = (f, dr, dc) => f.replace(/"[^"]*"|'[^']*'|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, a, c, b, r, off) => !c || /[A-Za-z0-9_.]/.test(f[off - 1] || '') ? m : a + (a ? c : A(Math.max(1, colN(c) + dc))) + b + (b ? r : Math.max(1, +r + dr)));
    const sheets = [];
    const index = sh => {
      sh.cells = new Map(); sh.rows = new Map(); sh.maxR = 0; sh.maxC = 0; let r0 = 0; const shared = {};
      for (const r of kids(sh.data, 'row')) {
        const n = +(r.getAttribute('r') || r0 + 1); r0 = n; r.setAttribute('r', n); sh.rows.set(n, r); let c0 = 0;
        for (const c of kids(r, 'c')) { const k = c.getAttribute('r') || key(n, c0 + 1); c.setAttribute('r', k); c0 = rc(k)[1]; sh.cells.set(k, c); if (c.firstElementChild) { sh.maxR = Math.max(sh.maxR, n); sh.maxC = Math.max(sh.maxC, c0); } const f = kid(c, 'f'); if (f?.getAttribute('t') === 'shared') { const si = f.getAttribute('si'); if (f.textContent) shared[si] = [f.textContent, n, c0]; else if (shared[si]) { const [t, a, b] = shared[si]; f.textContent = shiftF(t, n - a, c0 - b); } for (const a of ['t', 'si', 'ref']) f.removeAttribute(a); } }
      }
      const cols = kid(sh.doc.documentElement, 'cols'); sh.w = {}; for (const c of kids(cols, 'col')) for (let i = +c.getAttribute('min'); i <= Math.min(+c.getAttribute('max'), 400); i++) sh.w[i] = ['1', 'true'].includes(c.getAttribute('hidden')) ? 0 : Math.round(c.getAttribute('width') * 7 + 5);
      sh.merge = {}; sh.cover = new Set(); for (const m of kids(kid(sh.doc.documentElement, 'mergeCells'), 'mergeCell')) { const [a, b] = m.getAttribute('ref').split(':'); if (!b) continue; const [r1, c1] = rc(a), [r2, c2] = rc(b); if ((r2 - r1 + 1) * (c2 - c1 + 1) > 20000) continue; sh.merge[a] = [r2 - r1 + 1, c2 - c1 + 1]; for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) sh.cover.add(key(r, c)); }
    };
    const load = async s => { const r = rel[s.getAttributeNS(R, 'id')]; if (!r || !r.getAttribute('Type').endsWith('/worksheet')) return; const path = full(r.getAttribute('Target')), doc = await read(path, true), sh = { name: s.getAttribute('name'), path, doc, data: kid(doc.documentElement, 'sheetData'), hidden: !!s.getAttribute('state') && s.getAttribute('state') !== 'visible' }; index(sh); sheets.push(sh); };
    for (const s of kid(wb.documentElement, 'sheets').children) await load(s);
    if (!sheets.length) throw new Error('It has no worksheets.');
    const cellAt = (sh, k, make) => {
      let c = sh.cells.get(k); if (c || !make) return c; const [r, n] = rc(k); let row = sh.rows.get(r);
      if (!row) { row = sh.doc.createElementNS(M, 'row'); row.setAttribute('r', r); let b = null; if (r <= Math.max(0, +(sh.data.lastElementChild?.getAttribute('r') || 0))) b = [...sh.data.children].find(x => +x.getAttribute('r') > r); sh.data.insertBefore(row, b || null); sh.rows.set(r, row); }
      c = sh.doc.createElementNS(M, 'c'); c.setAttribute('r', k); row.insertBefore(c, [...row.children].find(x => x.localName === 'c' && rc(x.getAttribute('r'))[1] > n) || null); row.removeAttribute('spans'); sh.cells.set(k, c); return c;
    };
    const val = c => { if (!c) return null; const t = c.getAttribute('t'), v = kid(c, 'v')?.textContent; if (t === 'inlineStr') return text(kid(c, 'is')); if (v == null || (v === '' && t !== 'str')) return null; if (t === 's') return sst[v] ?? ''; if (t === 'b') return v === '1' || v === 'true'; if (t === 'str' || t === 'e' || t === 'd') return v; return +v; };
    const disp = c => { const v = val(c); if (v == null) return ''; if (v === true) return 'TRUE'; if (v === false) return 'FALSE'; if (c.getAttribute('t') === 'e') return v; const l = lookOf(+(c.getAttribute('s') || 0)); try { return typeof v === 'number' || l.fmt !== 0 ? SSF.format(l.fmt, v, { date1904: d1904 }) : v; } catch { return String(v); } };
    const iso = n => { const d = SSF.parse_date_code(n, { date1904: d1904 }); if (!d) return String(n); const p = x => String(x).padStart(2, '0'); return (n >= 1 ? `${d.y}-${p(d.m)}-${p(d.d)}` : '') + (n % 1 ? `${n >= 1 ? ' ' : ''}${p(d.H)}:${p(d.M)}${d.S ? ':' + p(Math.round(d.S)) : ''}` : ''); };
    const raw = c => { if (!c) return ''; const f = kid(c, 'f'); if (f?.textContent) return '=' + f.textContent; const v = val(c); if (v == null) return ''; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; const l = lookOf(+(c.getAttribute('s') || 0)); if (typeof v === 'number') return l.date ? iso(v) : l.pct ? +(v * 100).toPrecision(12) + '%' : String(v); return !l.text && /^[=']/.test(v) || (!l.text && typeof parse(v)[1] !== 'string') ? "'" + v : v; };
    const parse = s => { if (s === '') return ['', null]; if (s[0] === "'") return ['s', s.slice(1)]; if (s[0] === '=' && s.length > 1) return ['f', s.slice(1)]; if (/^(true|false)$/i.test(s)) return ['b', /^t/i.test(s)]; const t = s.trim(); if (/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t) && t.replace(/\D/g, '').length <= 15) return ['n', +t]; if (/^[-+]?\d{1,3}(,\d{2,3})*,\d{3}(\.\d+)?$/.test(t)) return ['n', +t.replace(/,/g, '')]; if (/^[-+]?\d+(\.\d+)?%$/.test(t)) return ['n', +(parseFloat(t) / 100).toPrecision(14), 'pct']; const d = /^(\d{4})-(\d\d?)-(\d\d?)(?: (\d\d?):(\d\d)(?::(\d\d))?)?$/.exec(t); if (d && d[2] <= 12 && d[3] <= 31 && d[2] > 0 && d[3] > 0) return ['n', Date.UTC(d[1], d[2] - 1, d[3], d[4] || 0, d[5] || 0, d[6] || 0) / 864e5 + 25569 - (d1904 ? 1462 : 0), 'date']; const h = /^(\d\d?):(\d\d)(?::(\d\d))?$/.exec(t); if (h && h[1] < 24 && h[2] < 60) return ['n', (h[1] * 3600 + h[2] * 60 + +(h[3] || 0)) / 86400, 'time']; return ['s', s]; };
    const put = (sh, c, v) => {                // write a plain value into the cell's XML, leaving any formula
      kid(c, 'v')?.remove(); kid(c, 'is')?.remove(); c.removeAttribute('t'); if (v == null || v === '') return; const mk = n => sh.doc.createElementNS(M, n);
      if (typeof v === 'string' && !kid(c, 'f')) { c.setAttribute('t', 'inlineStr'); const i = mk('is'), t = mk('t'); t.setAttribute('xml:space', 'preserve'); t.textContent = v.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ''); i.append(t); c.append(i); return; }
      const e = mk('v'); if (typeof v === 'boolean') { c.setAttribute('t', 'b'); e.textContent = v ? 1 : 0; } else if (typeof v === 'string') { c.setAttribute('t', /^#(N\/A|REF!|VALUE!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v) ? 'e' : 'str'); e.textContent = v; } else e.textContent = v; c.append(e);
    };
    const grow = (sh, k) => { const [r, c] = rc(k); sh.maxR = Math.max(sh.maxR, r); sh.maxC = Math.max(sh.maxC, c); };
    const setRaw = (sh, k, s) => {
      const l = lookOf(+(sh.cells.get(k)?.getAttribute('s') || 0)); let [t, v, h] = l.text && s !== '' && s[0] !== '=' ? ['s', s.replace(/^'/, '')] : parse(s); if (t === '' && !sh.cells.get(k)) return; const c = cellAt(sh, k, true); kid(c, 'f')?.remove();
      if (t === 'f') { put(sh, c, null); const f = sh.doc.createElementNS(M, 'f'); f.textContent = v; c.prepend(f); } else put(sh, c, v);
      if (h && l.fmt === 0) c.setAttribute('s', restyle(+(c.getAttribute('s') || 0), { fmt: h === 'pct' ? (v * 100 % 1 ? 10 : 9) : h === 'time' ? 20 : 'yyyy-mm-dd' })); if (t) grow(sh, k);
    };
    if (csv) {
      const sh = sheets[0], D = sh.doc, mk = n => D.createElementNS(M, n);
      rows.forEach((r, i) => { const e = mk('row'); e.setAttribute('r', i + 1); r.forEach((v, j) => { if (v === '') return; const c = mk('c'); c.setAttribute('r', key(i + 1, j + 1)); put(sh, c, String(+v) === v && v.length < 16 ? +v : v); e.append(c); }); sh.data.append(e); }); index(sh);
      for (let j = 1; j <= sh.maxC; j++) sh.w[j] = Math.min(280, Math.max(64, ...rows.slice(0, 60).map(r => (r[j - 1] || '').length * 7.5 + 14)));
    }

    /* ---- formulas: work out which cells depend on an edit, then recalculate those in order ---- */
    const find = n => sheets.find(s => s.name.toLowerCase() === String(n).toLowerCase());
    const names = {}; for (const n of kids(kid(wb.documentElement, 'definedNames'), 'definedName')) { const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(n.textContent); if (m && !n.getAttribute('localSheetId')) { const a = { row: +m[4], col: colN(m[3]), sheet: (m[1] || m[2]).replace(/''/g, "'") }; names[n.getAttribute('name').toLowerCase()] = m[5] ? { sheet: a.sheet, from: { row: a.row, col: a.col }, to: { row: +m[6], col: colN(m[5]) } } : a; } }
    const get = (sh, r, c) => val(sh?.cells.get(key(r, c)));
    const opt = { onCell: r => { const s = find(r.sheet); if (!s) return FormulaParser.FormulaError.REF; return get(s, r.row, r.col); }, onRange: r => { const s = find(r.sheet), out = []; if (!s) return [[FormulaParser.FormulaError.REF]]; for (let i = r.from.row; i <= Math.max(r.from.row, Math.min(r.to.row, s.maxR)); i++) { const q = []; for (let j = r.from.col; j <= Math.max(r.from.col, Math.min(r.to.col, s.maxC)); j++) q.push(get(s, i, j)); out.push(q); } return out; }, onVariable: n => names[n.toLowerCase()] || null };
    let parser, deps, graph = null, stale = new Set(), told = false; const vol = /\b(TODAY|NOW|RAND|RANDBETWEEN|INDIRECT|OFFSET)\(/i;
    const plan = () => {
      parser ??= new FormulaParser(opt); deps ??= new FormulaParser.DepParser({ onVariable: opt.onVariable }); const old = graph?.node, node = new Map();
      for (const sh of sheets) for (const [k, c] of sh.cells) { const f = kid(c, 'f'); if (!f?.textContent || f.getAttribute('t')) continue; const id = sh.name + '!' + k, o = old?.get(id), [row, col] = rc(k); if (o?.f === f.textContent) { o.c = c; node.set(id, o); continue; } let d = []; try { d = deps.parse(f.textContent, { sheet: sh.name, row, col }); } catch {} node.set(id, { id, sh, k, c, f: f.textContent, row, col, d: d.map(x => x.from ? { s: String(x.sheet).toLowerCase(), r1: x.from.row, c1: x.from.col, r2: x.to.row, c2: x.to.col } : { s: String(x.sheet).toLowerCase(), r1: x.row, c1: x.col, r2: x.row, c2: x.col }) }); }
      const by = {}; for (const n of node.values()) ((by[n.sh.name.toLowerCase()] ??= new Map()).get(n.col) || by[n.sh.name.toLowerCase()].set(n.col, []).get(n.col)).push(n);
      for (const n of node.values()) { n.kids = []; for (const d of n.d) { const m = by[d.s]; if (!m) continue; for (const [c, l] of m) if (c >= d.c1 && c <= d.c2) for (const x of l) if (x.row >= d.r1 && x.row <= d.r2) n.kids.push(x); } n.mark = 0; n.loop = false; }
      const order = []; for (const n of node.values()) { if (n.mark) continue; const stack = [[n, 0]]; n.mark = 1; while (stack.length) { const t = stack.at(-1), k = t[0].kids[t[1]++]; if (!k) { t[0].mark = 2; order.push(t[0]); stack.pop(); } else if (!k.mark) { k.mark = 1; stack.push([k, 0]); } else if (k.mark === 1) t[0].loop = true; } }
      graph = { node, order };
    };
    const recalc = (edits, log) => {
      if (!graph) plan(); const hit = edits.map(e => { const [r, c] = rc(e.k); return { s: e.sh.name.toLowerCase(), r, c, id: e.sh.name + '!' + e.k }; }), ids = new Set(hit.map(h => h.id)), dirty = new Set();
      for (const n of graph.order) {
        if (!(ids.has(n.id) || n.kids.some(k => dirty.has(k)) || vol.test(n.f) || n.d.some(d => hit.some(h => h.s === d.s && h.r >= d.r1 && h.r <= d.r2 && h.c >= d.c1 && h.c <= d.c2)))) continue; dirty.add(n);
        let v; if (n.loop) v = '#CYCLE'; else try { v = parser.parse(n.f, { sheet: n.sh.name, row: n.row, col: n.col }); if (Array.isArray(v)) v = Array.isArray(v[0]) ? v[0][0] : v[0]; if (v && typeof v === 'object') v = v._error || v.name || '#VALUE!'; if (v == null) v = 0; } catch (e) { const miss = /not implemented/i.test(e.message); if (miss && kid(n.c, 'v') && !ids.has(n.id)) { stale.add(n.id); if (!told) { told = true; App.toast('Some formulas use functions this app can\'t calculate. Excel will update them when you open the file.', 7000); } continue; } v = miss ? '#NAME?' : '#VALUE!'; }
        if (typeof v === 'number' && !isFinite(v)) v = '#NUM!'; stale.delete(n.id); if (log && !ids.has(n.id)) log.push({ sh: n.sh, k: n.k, b: n.c.cloneNode(true) }); put(n.sh, n.c, v); if (v === '') { n.c.setAttribute('t', 'str'); n.c.append(n.sh.doc.createElementNS(M, 'v')); }
      }
    };

    /* ---- edits with undo ---- */
    const undo = [], redo = [];
    const edit = (sh, list, fn) => { const log = list.map(k => ({ sh, k, b: sh.cells.get(k)?.cloneNode(true) || null })); list.forEach(fn); if (!graph || log.some(l => kid(l.b, 'f') || kid(sh.cells.get(l.k), 'f'))) plan(); recalc(log.map(l => ({ sh, k: l.k })), log); undo.push(log); if (undo.length > 200) undo.shift(); redo.length = 0; paint(); changed(); };
    const swap = (from, to) => { const log = from.pop(); if (!log) return; const now = log.map(l => ({ sh: l.sh, k: l.k, b: l.sh.cells.get(l.k)?.cloneNode(true) || null })); for (const l of log) { const c = l.sh.cells.get(l.k); if (l.b) { const t = cellAt(l.sh, l.k, true), n = l.b.cloneNode(true); t.replaceWith(n); l.sh.cells.set(l.k, n); } else if (c) { c.remove(); l.sh.cells.delete(l.k); } } to.push(now); plan(); if (log[0].sh !== cur) go(log[0].sh); const [r, c] = rc(log[0].k); move(r, c); paint(); changed(); };

    /* ---- screen ---- */
    stage.innerHTML = '<div class="sheet"><div class="fx"><output></output><input id="cellin" aria-label="Cell contents" autocomplete="off" autocapitalize="off" spellcheck="false" enterkeyhint="done"></div><div class="grid" tabindex="0" role="application" aria-label="Cells"></div><div class="sbar"></div></div>';
    const [fx, grid, bar] = stage.firstChild.children, [addr, inp] = fx.children; let cur, tb, shown = 0, nC = 0, s = { r1: 1, c1: 1, r2: 1, c2: 1 }, ext2 = false, td = new Map();
    const fill = (e, c) => { e.removeAttribute('style'); if (!c) { e.textContent = ''; return; } const l = lookOf(+(c.getAttribute('s') || 0)), v = val(c); e.textContent = disp(c); if (typeof v === 'number') e.style.textAlign = 'right'; Object.assign(e.style, l.css); };
    const addRows = n => { const f = document.createDocumentFragment(), to = shown + n; for (let r = shown + 1; r <= to; r++) { const tr = document.createElement('tr'), h = document.createElement('th'), row = cur.rows.get(r); if (['1', 'true'].includes(row?.getAttribute('hidden'))) tr.hidden = true; const ht = row?.getAttribute('ht'); if (ht > 21) tr.style.height = ht * 1.33 + 'px'; h.textContent = r; h.dataset.r = r; tr.append(h); for (let c = 1; c <= nC; c++) { const k = key(r, c); if (cur.cover.has(k)) continue; const e = document.createElement('td'), m = cur.merge[k]; if (m) { e.rowSpan = m[0]; e.colSpan = m[1]; } e.dataset.k = k; td.set(k, e); const x = cur.cells.get(k); if (x) fill(e, x); tr.append(e); } f.append(tr); } tb.append(f); shown = to; grid.classList.toggle('long', shown > 300); };
    const go = sh => {
      cur = sh; td.clear(); shown = 0; nC = Math.min(Math.max(sh.maxC + 3, 12), 400); if (sh.maxC > 400) App.toast('Only the first 400 columns are shown. The rest stay in the file.'); const t = document.createElement('table'); let w = 46; t.innerHTML = '<colgroup><col style="width:46px"></colgroup><thead><tr><th></th></tr></thead><tbody></tbody>';
      for (let c = 1; c <= nC; c++) { const q = document.createElement('col'), h = document.createElement('th'), x = sh.w[c] ?? 84; q.style.width = x + 'px'; w += x; t.children[0].append(q); h.textContent = A(c); h.dataset.c = c; t.children[1].firstChild.append(h); } t.style.width = w + 'px'; tb = t.children[2];
      const more = document.createElement('button'); more.className = 'more'; more.textContent = 'Add 50 rows'; more.onclick = () => { addRows(50); marks(); }; grid.replaceChildren(t, more); addRows(Math.min(200, Math.max(sh.maxR + 10, 40))); grid.scrollTo(0, 0); tabs(); move(1, 1, false);
    };
    const paint = () => { const need = Math.min(cur.maxC + 1, 400); if (need > nC) { const p = { ...s }, y = grid.scrollTop, x = grid.scrollLeft, n = shown; go(cur); if (n > shown) addRows(n - shown); s = p; grid.scrollTo(x, y); } for (const [k, e] of td) fill(e, cur.cells.get(k)); marks(); };
    const box = () => ({ r1: Math.min(s.r1, s.r2), r2: Math.max(s.r1, s.r2), c1: Math.min(s.c1, s.c2), c2: Math.max(s.c1, s.c2) });
    let lit = []; const sum = document.createElement('output');
    const marks = () => { lit.forEach(e => e.classList.remove('in', 'cur')); lit = []; const b = box(), one = b.r1 === b.r2 && b.c1 === b.c2; let n = 0, t = 0, cnt = 0; for (let r = b.r1; r <= Math.min(b.r2, Math.max(shown, cur.maxR)); r++) for (let c = b.c1; c <= Math.min(b.c2, nC); c++) { const k = key(r, c), e = td.get(k); if (e && !one) { e.classList.add('in'); lit.push(e); } if (!one) { const v = val(cur.cells.get(k)); if (v != null && v !== '') cnt++; if (typeof v === 'number') { n++; t += v; } } } const e = td.get(key(s.r1, s.c1)); if (e) { e.classList.add('cur'); lit.push(e); } addr.textContent = key(s.r1, s.c1); if (document.activeElement !== inp) inp.value = raw(cur.cells.get(key(s.r1, s.c1))); const f = x => +x.toFixed(4) + ''; sum.textContent = n ? `Sum ${Number(f(t)).toLocaleString()}   Average ${Number(f(t / n)).toLocaleString()}   Count ${cnt}` : cnt ? `Count ${cnt}` : ''; };
    const move = (r, c, see = true) => { r = Math.max(1, Math.min(r, 1048576)); c = Math.max(1, Math.min(c, nC)); while (r > shown && shown < 20000) addRows(100); s = { r1: r, c1: c, r2: r, c2: c }; marks(); if (see) td.get(key(r, c))?.scrollIntoView({ block: 'nearest', inline: 'nearest' }); };
    const tabs = () => { bar.replaceChildren(...sheets.filter(x => !x.hidden).map(x => { const b = document.createElement('button'); b.textContent = x.name; b.setAttribute('aria-pressed', x === cur); b.onclick = () => { commit(); go(x); }; return b; }), ...(csv ? [] : [Object.assign(document.createElement('button'), { textContent: 'Add sheet', onclick: addSheet })]), sum); };
    const cells = () => { const b = box(), out = []; for (let r = b.r1; r <= Math.min(b.r2, Math.max(cur.maxR, b.r1)); r++) for (let c = b.c1; c <= Math.min(b.c2, Math.max(cur.maxC, b.c1)); c++) { const k = key(r, c); if (!cur.cover.has(k)) out.push(k); } return out; };
    let was = null; const commit = () => { if (was == null) return false; const v = inp.value, k = was.k; const diff = v !== was.v; was = null; if (diff) edit(cur, [k], q => setRaw(cur, q, v)); return diff; };
    inp.onfocus = () => { const k = key(s.r1, s.c1); was ??= { k, v: raw(cur.cells.get(k)) }; }; inp.onblur = () => { commit(); marks(); };
    inp.oninput = () => { const e = td.get(was?.k); if (e) e.textContent = inp.value; };
    inp.onkeydown = e => { if (e.key === 'Enter' || e.key === 'Tab') { e.preventDefault(); commit(); const t = e.key === 'Tab'; grid.focus({ preventScroll: true }); move(s.r1 + (t ? 0 : e.shiftKey ? -1 : 1), s.c1 + (t ? e.shiftKey ? -1 : 1 : 0)); } else if (e.key === 'Escape') { inp.value = was.v; was = null; grid.focus(); paint(); } };
    const at = e => { const t = e.target.closest?.('td,th'); return t && grid.contains(t) ? t : null; }; let drag = false;
    grid.addEventListener('pointerdown', e => {
      const t = at(e); if (!t) return; if (e.pointerType === 'mouse') e.preventDefault();
      const act = () => { commit(); if (t.dataset.k) { const [r, c] = rc(t.dataset.k), again = e.pointerType !== 'mouse' && s.r1 === r && s.c1 === c && s.r2 === r && s.c2 === c; if (e.shiftKey || ext2) { s.r2 = r; s.c2 = c; marks(); if (ext2) { ext2 = false; T['Select range'].setAttribute('aria-pressed', false); } } else if (again) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); return; } else move(r, c, false); } else if (t.dataset.c) s = { r1: 1, c1: +t.dataset.c, r2: Math.max(cur.maxR, 1), c2: +t.dataset.c }, marks(); else if (t.dataset.r) s = { r1: +t.dataset.r, c1: 1, r2: +t.dataset.r, c2: Math.max(cur.maxC, 1) }, marks(); else s = { r1: 1, c1: 1, r2: Math.max(cur.maxR, 1), c2: Math.max(cur.maxC, 1) }, marks(); grid.focus({ preventScroll: true }); };
      if (e.pointerType === 'mouse') { act(); drag = !!t.dataset.k; } else grid.addEventListener('click', act, { once: true }), grid.addEventListener('pointercancel', () => grid.removeEventListener('click', act), { once: true });
    });
    grid.addEventListener('pointerover', e => { if (!drag) return; if (!e.buttons) { drag = false; return; } const t = at(e); if (t?.dataset.k) { [s.r2, s.c2] = rc(t.dataset.k); marks(); } });
    grid.addEventListener('dblclick', e => { if (at(e)?.dataset.k) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); } });
    grid.addEventListener('scroll', () => { if (grid.scrollTop + grid.clientHeight > grid.scrollHeight - 900 && shown < cur.maxR + 10) { addRows(Math.min(200, cur.maxR + 10 - shown)); marks(); } }, { passive: true });
    grid.onkeydown = e => { const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1], PageDown: [20, 0], PageUp: [-20, 0] }[e.key]; if (d) { e.preventDefault(); if (e.shiftKey && e.key.startsWith('Arrow')) { s.r2 = Math.max(1, s.r2 + d[0]); s.c2 = Math.min(nC, Math.max(1, s.c2 + d[1])); marks(); } else move(s.r1 + d[0], s.c1 + d[1]); } else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clear(); } else if (e.key === 'F2') inp.focus(); else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); const k = key(s.r1, s.c1); was = { k, v: raw(cur.cells.get(k)) }; inp.value = e.key; inp.focus(); inp.oninput(); } };
    const clear = () => edit(cur, cells(), k => setRaw(cur, k, ''));
    grid.addEventListener('copy', e => { e.preventDefault(); const b = box(), out = []; for (let r = b.r1; r <= b.r2; r++) { const l = []; for (let c = b.c1; c <= b.c2; c++) l.push(disp(cur.cells.get(key(r, c)))); out.push(l.map(v => /[\t\n"]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v).join('\t')); } e.clipboardData.setData('text/plain', out.join('\n')); });
    grid.addEventListener('paste', e => { e.preventDefault(); const p = parseCSV(e.clipboardData.getData('text/plain'), '\t'), m = {}; p.slice(0, 20000).forEach((l, i) => l.forEach((v, j) => { if (s.c1 + j <= 400) m[key(s.r1 + i, s.c1 + j)] = v; })); if (Object.keys(m).length) edit(cur, Object.keys(m), k => setRaw(cur, k, m[k])); });
    const fmtSel = fn => { const l = cells(); if (!l.length) return; edit(cur, l, k => { const c = cellAt(cur, k, true), i = +(c.getAttribute('s') || 0); c.setAttribute('s', restyle(i, fn)); }); };
    const has = p => !!lookOf(+(cur.cells.get(key(s.r1, s.c1))?.getAttribute('s') || 0)).css[p];
    const addSheet = () => { commit(); let n = 1; while (find('Sheet' + n)) n++; let i = 1; while (zip.file(`${dir}worksheets/sheet${i}.xml`)) i++; const box = kid(wb.documentElement, 'sheets'), path = `${dir}worksheets/sheet${i}.xml`; zip.file(path, empty('x')['xl/worksheets/sheet1.xml']); let id = 1; while (rel['rId' + id]) id++; const r = rels.createElementNS(PR, 'Relationship'); r.setAttribute('Id', 'rId' + id); r.setAttribute('Type', R + '/worksheet'); r.setAttribute('Target', `worksheets/sheet${i}.xml`); rels.documentElement.append(r); rel['rId' + id] = r; const o = types.createElementNS(CT, 'Override'); o.setAttribute('PartName', '/' + path); o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'); types.documentElement.append(o); const q = wb.createElementNS(M, 'sheet'); q.setAttribute('name', 'Sheet' + n); q.setAttribute('sheetId', Math.max(...[...box.children].map(x => +x.getAttribute('sheetId'))) + 1); q.setAttributeNS(R, 'r:id', 'rId' + id); box.append(q); load(q).then(() => { go(sheets.at(-1)); changed(); }); };
    const toCSV = () => { const out = []; for (let r = 1; r <= cur.maxR; r++) { const l = []; for (let c = 1; c <= cur.maxC; c++) { const x = cur.cells.get(key(r, c)); let v = x ? (csv && lookOf(+(x.getAttribute('s') || 0)).fmt === 0 ? String(val(x) ?? '') : disp(x)) : ''; if (v === 'true' || v === 'false') v = v.toUpperCase(); l.push(new RegExp(`[${delim === '|' ? '\\|' : delim || ','}"\\r\\n]`).test(v) ? `"${v.replace(/"/g, '""')}"` : v); } out.push(l.join(delim || ',')); } return new TextEncoder().encode((bom || !csv ? '\ufeff' : '') + out.join(eol || '\r\n') + (out.length ? eol || '\r\n' : '')); };
    const toXLSX = async () => {
      { const cc = part('calcChain'); if (cc) { zip.remove(cc); Object.entries(rel).forEach(([k, r]) => { if (r.getAttribute('Type').endsWith('/calcChain')) { r.remove(); delete rel[k]; } }); [...types.getElementsByTagName('Override')].forEach(o => o.getAttribute('PartName') === '/' + cc && o.remove()); } let p = kid(wb.documentElement, 'calcPr'); if (!p) { p = wb.createElementNS(M, 'calcPr'); const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst']; wb.documentElement.insertBefore(p, [...wb.documentElement.children].find(c => after.includes(c.localName)) || null); } p.setAttribute('fullCalcOnLoad', 1); }
      for (const sh of sheets) { const d = kid(sh.doc.documentElement, 'dimension'); if (d && sh.maxR) d.setAttribute('ref', 'A1:' + key(sh.maxR, sh.maxC)); zip.file(sh.path, App.str(sh.doc)); } zip.file(wbPath, App.str(wb)); zip.file(relPath, App.str(rels)); zip.file('[Content_Types].xml', App.str(types)); zip.file(stPath || dir + 'styles.xml', App.str(st)); return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    };
    const T = App.tools([
      ['B', () => fmtSel({ b: !has('fontWeight') }), 'font-weight:600'], ['I', () => fmtSel({ i: !has('fontStyle') }), 'font-style:italic'], { color: 'Text', val: '#d01f4f', fn: c => fmtSel({ color: c }) }, { color: 'Fill', val: '#ffd6e0', fn: c => fmtSel({ fill: c }) },
      { sel: 'Number format', opts: [['', 'Format'], ['0', 'General'], ['2', '0.00'], ['3', '1,234'], ['4', '1,234.00'], ['"₹"#,##0.00', '₹ Rupees'], ['10', 'Percent'], ['dd-mmm-yyyy', 'Date'], ['49', 'Text']], fn: (v, e) => { if (v) fmtSel({ fmt: /^\d+$/.test(v) ? +v : v }); e.value = ''; } },
      ['Left', () => fmtSel({ align: 'left' })], ['Centre', () => fmtSel({ align: 'center' })], ['Right', () => fmtSel({ align: 'right' })], '|',
      ['Select range', b => { ext2 = !ext2; b.setAttribute('aria-pressed', ext2); if (ext2) App.toast('Tap the last cell of the range'); }], ['Sum', () => { const b = box(); if (b.r1 === b.r2 && b.c1 === b.c2) return App.toast('Select the numbers first'); const k = key(b.r2 + 1, b.c1), t = `=SUM(${key(b.r1, b.c1)}:${key(b.r2, b.c2)})`; if (kid(cur.cells.get(k), 'v') || cur.cells.get(k)?.firstElementChild) return App.toast(`${k} already has something in it`); edit(cur, [k], q => setRaw(cur, q, t)); move(b.r2 + 1, b.c1); }], ['Clear', clear], ['Find', App.openFind], '|',
      csv ? ['Save as Excel', async () => App.download(App.cur.rec.name.replace(/\.\w+$/, '') + '.xlsx', await toXLSX())] : ['Save sheet as CSV', () => App.download(App.cur.rec.name.replace(/\.\w+$/, '') + ' - ' + cur.name + '.csv', toCSV())],
    ]);
    { const bare = sheets.flatMap(sh => [...sh.cells].filter(([, c]) => kid(c, 'f')?.textContent && !kid(c, 'v')?.textContent && c.getAttribute('t') !== 'str').map(([k]) => ({ sh, k }))); if (bare.length) recalc(bare); }   // files from scripts often have no stored results
    go(sheets.find(x => !x.hidden) || sheets[0]);
    const look = q => { q = q.toLowerCase(); const l = [...cur.cells].filter(([, c]) => (disp(c) + '\n' + raw(c)).toLowerCase().includes(q)).map(([k]) => rc(k)); return l.sort((a, b) => a[0] - b[0] || a[1] - b[1]); };
    const next = q => { const l = look(q); if (!l.length) return false; const n = l.find(([r, c]) => r > s.r1 || (r === s.r1 && c > s.c1)) || l[0]; move(...n); return true; };
    return {
      undo: () => { if (!commit()) swap(undo, redo); else swap(undo, redo); }, redo: () => swap(redo, undo), canUndo: () => undo.length > 0, canRedo: () => redo.length > 0, bytes: async () => { commit(); return csv ? toCSV() : toXLSX(); }, find: q => q ? next(q) : true,
      replace(q, v, all) { if (!q) return 0; const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), ok = k => { const c = cur.cells.get(k); return c && re.test((re.lastIndex = 0, raw(c))); }; let l = look(q).map(([r, c]) => key(r, c)).filter(ok); if (!all) { const h = key(s.r1, s.c1); if (!l.includes(h)) { next(q); l = l.filter(k => k === key(s.r1, s.c1)); } else l = [h]; } if (!l.length) return 0; edit(cur, l, k => setRaw(cur, k, raw(cur.cells.get(k)).replace(re, () => v))); if (!all) next(q); return l.length; },
    };
  };
  App.editors.xlsx = c => open(c, false); App.editors.csv = c => open(c, true);
})();
