/* Word: edits the .docx in place. Every paragraph on screen remembers the XML it came from, and
   paragraphs you don't touch are written back exactly as they were. Headers, footers, styles,
   comments and anything else not shown stay in the file. */
(() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships', CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const P_ORD = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ');
  const R_ORD = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(' ');
  const HL = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', lightGray: '#d3d3d3', darkGray: '#a9a9a9', darkYellow: '#808000', darkGreen: '#008000', darkCyan: '#008080', darkRed: '#800000', darkBlue: '#000080', darkMagenta: '#800080', black: '#000' };
  const NS = `xmlns:w="${W}" xmlns:r="${R}"`;
  const kid = (e, n) => { if (e) for (const c of e.children) if (c.localName === n && c.namespaceURI === W) return c; return null; };
  const kids = (e, n) => e ? [...e.children].filter(c => c.localName === n && c.namespaceURI === W) : [];
  const at = (e, n = 'val') => e?.getAttributeNS(W, n) ?? null;
  const on = e => e && !['0', 'false', 'off', 'none'].includes(at(e));

  App.blank.docx = async () => {
    await App.lib('zip'); const z = new JSZip();
    const head = (n, id, sz) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/>${n === 'Title' ? '' : `<w:outlineLvl w:val="${n.at(-1) - 1}"/>`}</w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:style>`;
    z.file('[Content_Types].xml', `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
    z.file('_rels/.rels', `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
    z.file('word/_rels/document.xml.rels', `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
    z.file('word/styles.xml', `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${head('Title', 'Title', 52)}${head('heading 1', 'Heading1', 36)}${head('heading 2', 'Heading2', 28)}${head('heading 3', 'Heading3', 24)}</w:styles>`);
    z.file('word/document.xml', `<w:document ${NS}><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
    return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };

  App.editors.docx = async ({ bytes, stage, changed }) => {
    await App.lib('zip');
    let zip; try { zip = await JSZip.loadAsync(bytes); } catch { throw new Error(bytes[0] === 0xd0 ? 'It is password-protected.' : 'It is not a valid Word file.'); }
    const read = async (p, need) => { const f = zip.file(p); if (!f) { if (need) throw new Error('It is not a valid Word file.'); return null; } return App.xml(await f.async('string'), p); };
    const root = await read('_rels/.rels', true);
    const main = [...root.getElementsByTagName('Relationship')].find(r => /\/officeDocument$/.test(r.getAttribute('Type')))?.getAttribute('Target').replace(/^\//, '') || 'word/document.xml';
    const dir = main.replace(/[^/]+$/, ''), relPath = dir + '_rels/' + main.slice(dir.length) + '.rels';
    const doc = await read(main, true), body = kid(doc.documentElement, 'body');
    if (!body) throw new Error('This Word file uses a format variant that is not supported. Save it as a normal .docx first.');
    const rels = await read(relPath) || App.xml(`<Relationships xmlns="${PR}"/>`), types = await read('[Content_Types].xml', true);
    const rel = {}; for (const r of rels.getElementsByTagName('Relationship')) rel[r.getAttribute('Id')] = r;
    const byType = t => Object.values(rel).find(r => r.getAttribute('Type').endsWith('/' + t));
    const full = t => t.startsWith('/') ? t.slice(1) : (dir + t).replace(/[^/]+\/\.\.\//g, '');
    const stylePath = byType('styles') ? full(byType('styles').getAttribute('Target')) : null;
    const sty = stylePath ? await read(stylePath) : null;
    let numPath = byType('numbering') ? full(byType('numbering').getAttribute('Target')) : null, num = numPath ? await read(numPath) : null;
    const el = (n, a = {}) => { const e = doc.createElementNS(W, 'w:' + n); for (const k in a) e.setAttributeNS(W, 'w:' + k, a[k]); return e; };

    /* ---- styles ---- */
    const S = {}; let defP = ''; const byName = {};
    for (const s of kids(sty?.documentElement, 'style')) { const id = at(s, 'styleId'); S[id] = s; if (at(s, 'type') === 'paragraph') { byName[at(kid(s, 'name'))?.toLowerCase()] = id; if (on(s.getAttributeNodeNS(W, 'default') && s) && at(s, 'default') !== '0' && at(s, 'default')) defP = id; } }
    const dd = kid(sty?.documentElement, 'docDefaults');
    const chain = id => { const out = [], seen = new Set(); while (id && S[id] && !seen.has(id)) { seen.add(id); out.unshift(S[id]); id = at(kid(S[id], 'basedOn')); } return out; };
    const rcss = (r, o = {}) => {
      if (!r) return o; let x;
      if (x = kid(r, 'b')) o.fontWeight = on(x) ? 'bold' : 'normal';
      if (x = kid(r, 'i')) o.fontStyle = on(x) ? 'italic' : 'normal';
      if (x = kid(r, 'color')) { const c = at(x); if (/^[0-9a-f]{6}$/i.test(c)) o.color = '#' + c; }
      if (x = kid(r, 'sz')) o.fontSize = at(x) / 2 + 'pt';
      if (x = at(kid(r, 'rFonts'), 'ascii')) o.fontFamily = JSON.stringify(x) + ',Carlito,"Hanken Grotesk",sans-serif';
      if (x = HL[at(kid(r, 'highlight'))]) o.backgroundColor = x;
      if (x = at(kid(r, 'vertAlign'))) { if (x !== 'baseline') { o.verticalAlign = x === 'superscript' ? 'super' : 'sub'; o.fontSize ??= '.7em'; } }
      if (on(kid(r, 'caps'))) o.textTransform = 'uppercase'; if (on(kid(r, 'vanish'))) o.display = 'none';
      return o;
    };
    const JC = { center: 'center', right: 'right', end: 'right', both: 'justify', left: 'left', start: 'left' };
    const pcss = (p, o = {}) => {
      if (!p) return o; const sp = kid(p, 'spacing'), ind = kid(p, 'ind'); let x;
      if (x = JC[at(kid(p, 'jc'))]) o.textAlign = x;
      if (sp) { if (x = at(sp, 'before')) o.marginTop = x / 20 + 'pt'; if (x = at(sp, 'after')) o.marginBottom = x / 20 + 'pt'; if ((x = at(sp, 'line')) && (at(sp, 'lineRule') || 'auto') === 'auto') o.lineHeight = Math.max(1, x / 240 * 1.2).toFixed(2); }
      if (ind) { if ((x = at(ind, 'left') ?? at(ind, 'start')) != null) o.marginLeft = x / 20 + 'pt'; if (x = at(ind, 'hanging')) o.textIndent = -x / 20 + 'pt'; else if (x = at(ind, 'firstLine')) o.textIndent = x / 20 + 'pt'; }
      return o;
    };
    const look = (p, id, pPr, n) => {
      const o = pcss(kid(kid(dd, 'pPrDefault'), 'pPr'), rcss(kid(kid(dd, 'rPrDefault'), 'rPr')));
      for (const s of chain(id || defP)) { rcss(kid(s, 'rPr'), o); pcss(kid(s, 'pPr'), o); }
      if (n) { const l = level(n); if (l?.pPr) pcss(l.pPr, o); else { o.marginLeft = '36pt'; o.textIndent = '-18pt'; } }
      pcss(pPr, o); if (p.dataset.al) o.textAlign = p.dataset.al; p.removeAttribute('style'); Object.assign(p.style, o);
    };

    /* ---- lists ---- */
    const abs = {}, nums = {};
    const loadNums = () => { for (const a of kids(num?.documentElement, 'abstractNum')) abs[at(a, 'abstractNumId')] = a; for (const n of kids(num?.documentElement, 'num')) nums[at(n, 'numId')] = n; }; loadNums();
    const level = key => {
      const [id, l] = key.split(':'); if (id === 'B') return { fmt: 'bullet' }; if (id === 'N') return { fmt: 'decimal', text: `%${+l + 1}.`, start: 1, a: 'N' };
      const n = nums[id]; if (!n) return null; const aid = at(kid(n, 'abstractNumId')), lv = kids(abs[aid], 'lvl').find(x => at(x, 'ilvl') === l);
      const ov = kids(n, 'lvlOverride').find(x => at(x, 'ilvl') === l), st = at(kid(ov, 'startOverride'));
      return { fmt: at(kid(lv, 'numFmt')) || 'decimal', text: at(kid(lv, 'lvlText')) ?? '', start: +(st ?? at(kid(lv, 'start')) ?? 1), a: st != null ? id : 'a' + aid, pPr: kid(lv, 'pPr') };
    };
    const rom = n => { let s = ''; for (const [v, r] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]) while (n >= v) { s += r; n -= v; } return s; };
    const fmtN = (n, f) => f === 'lowerLetter' ? String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26)) : f === 'upperLetter' ? fmtN(n, 'lowerLetter').toUpperCase() : f === 'lowerRoman' ? rom(n) : f === 'upperRoman' ? rom(n).toUpperCase() : f === 'none' ? '' : String(n).padStart(f === 'decimalZero' ? 2 : 1, '0');
    const renumber = () => {
      const c = {};
      let prevN = false;
      for (const p of page.querySelectorAll('p')) {
        const key = p.dataset.num; if (!key) { if (p.dataset.m != null) p.removeAttribute('data-m'); if (p.textContent) prevN = false; continue; }
        const l = level(key); if (!l) continue; let m = '•';
        if (l.fmt !== 'bullet') {
          const i = +key.split(':')[1]; if (l.a === 'N' && !prevN) c.N = [];
          const k = c[l.a] ??= []; k[i] = k[i] == null ? l.start : k[i] + 1; k.length = i + 1;
          m = l.text.replace(/%(\d)/g, (_, d) => { const q = d - 1, lv = q === i ? l : level(key.split(':')[0] + ':' + q); return fmtN(k[q] ?? lv?.start ?? 1, lv?.fmt); });
        }
        prevN = l.a === 'N'; if (p.dataset.m !== m) p.dataset.m = m;
      }
    };

    /* ---- XML to page ---- */
    const X = [], sig = {}, orig = {}, media = {}, put = n => X.push(n) - 1;
    for (const id in rel) if (rel[id].getAttribute('Type').endsWith('/image') && rel[id].getAttribute('TargetMode') !== 'External') {
      const p = full(rel[id].getAttribute('Target')), t = { png: 'png', jpg: 'jpeg', jpeg: 'jpeg', gif: 'gif', bmp: 'bmp', webp: 'webp', svg: 'svg+xml' }[App.ext(p)], f = zip.file(p);
      if (t && f) media[id] = URL.createObjectURL(new Blob([await f.async('uint8array')], { type: 'image/' + t }));
    }
    const opaque = (node, label) => { const s = document.createElement('span'); s.contentEditable = 'false'; s.dataset.x = put(node); s.className = label ? 'op' : 'hid'; if (label) s.textContent = label; return s; };
    const txt = n => [...n.getElementsByTagNameNS(W, 't')].map(t => t.textContent).join('');
    const picture = (node, holder) => {
      const b = [...node.getElementsByTagName('*')].find(e => (e.localName === 'blip' && e.getAttributeNS(R, 'embed')) || (e.localName === 'imagedata' && e.getAttributeNS(R, 'id')));
      const src = b && media[b.getAttributeNS(R, 'embed') || b.getAttributeNS(R, 'id')]; if (!src) return opaque(holder, txt(node) || 'Drawing');
      const i = document.createElement('img'), ex = [...node.getElementsByTagName('*')].find(e => e.localName === 'extent'); i.src = src; i.alt = 'Picture'; i.dataset.x = put(holder); if (ex) i.style.width = ex.getAttribute('cx') / 12700 + 'pt'; return i;
    };
    const run = (r, out) => {
      const pr = kid(r, 'rPr'), s = document.createElement('span'); s.dataset.r = put(pr || el('rPr')); const o = rcss(pr), rs = at(kid(pr, 'rStyle')), base = {};
      if (rs) for (const q of chain(rs)) rcss(kid(q, 'rPr'), base); Object.assign(s.style, base, o); s.style.fontWeight = o.fontWeight === 'normal' ? 'normal' : base.fontWeight || ''; s.style.fontStyle = o.fontStyle === 'normal' ? 'normal' : base.fontStyle || '';
      let t = s; const nest = (c, tag) => { if (c) { const e = document.createElement(tag); t.append(e); t = e; } };
      nest(o.fontWeight === 'bold', 'b'); nest(o.fontStyle === 'italic', 'i'); nest(on(kid(pr, 'u')), 'u'); nest(on(kid(pr, 'strike')), 's');
      for (const c of r.children) {
        const shell = () => { const q = r.cloneNode(false); if (pr) q.append(pr.cloneNode(true)); q.append(c.cloneNode(true)); return q; };
        switch (c.localName) {
          case 'rPr': case 'lastRenderedPageBreak': break;
          case 't': t.append(c.textContent); break;
          case 'tab': t.append('\t'); break;
          case 'noBreakHyphen': t.append('\u2011'); break;
          case 'cr': t.append(Object.assign(document.createElement('br'), {})); t.lastChild.dataset.b = 1; break;
          case 'br': if (at(c, 'type') && at(c, 'type') !== 'textWrapping') t.append(opaque(shell(), 'Page break')); else { const b = document.createElement('br'); b.dataset.b = 1; t.append(b); } break;
          case 'drawing': case 'pict': case 'object': case 'AlternateContent': t.append(picture(c, shell())); break;
          case 'footnoteReference': case 'endnoteReference': t.append(opaque(shell(), 'note')); break;
          default: t.append(opaque(shell()));
        }
      }
      if (s.textContent || s.querySelector('[data-x],br')) out.append(s);
    };
    const inline = (src, out) => {
      for (const c of src.children) switch (c.localName) {
        case 'pPr': case 'proofErr': break;
        case 'r': run(c, out); break;
        case 'hyperlink': { const a = document.createElement('a'); a.dataset.h = put(c.cloneNode(false)); inline(c, a); out.append(a); break; }
        case 'ins': case 'smartTag': inline(c, out); break;
        case 'sdt': case 'fldSimple': case 'oMath': case 'oMathPara': out.append(opaque(c, c.localName.startsWith('oMath') ? [...c.getElementsByTagName('*')].filter(e => e.localName === 't').map(e => e.textContent).join('') : txt(c) || 'Field')); break;
        default: out.append(opaque(c));
      }
    };
    const paraKey = p => { const pr = kid(p, 'pPr'), s = at(kid(pr, 'pStyle')) || ''; let np = kid(pr, 'numPr'); if (!np) for (const q of chain(s).reverse()) if (np = kid(kid(q, 'pPr'), 'numPr')) break; const id = at(kid(np, 'numId')); return { s, num: id && id !== '0' && nums[id] ? id + ':' + (at(kid(np, 'ilvl')) || 0) : '', al: '' }; };
    const clean = e => e.innerHTML.replace(/ data-m="[^"]*"/g, '');
    const blocks = (src, out) => {
      for (const c of src.children) switch (c.localName) {
        case 'p': {
          const p = document.createElement('p'), k = put(c), o = orig[k] = paraKey(c); p.dataset.k = k; p.dataset.s = o.s; if (o.num) p.dataset.num = o.num; look(p, o.s, kid(c, 'pPr'), o.num);
          inline(c, p); if (!p.textContent && !p.querySelector('img,br')) p.append(document.createElement('br')); out.append(p); break;
        }
        case 'tbl': {
          const t = document.createElement('table'), k = put(c); t.dataset.k = k;
          if (kids(c, 'sdt').length || [...c.children].some(r => r.localName === 'tr' && kids(r, 'sdt').length)) { t.contentEditable = 'false'; t.dataset.o = 1; }
          for (const r of c.children) {
            const rr = r.localName === 'sdt' ? kid(kid(r, 'sdtContent'), 'tr') : r.localName === 'tr' ? r : null; if (!rr) continue;
            const tr = t.insertRow(); tr.dataset.k = put(rr);
            for (const q of rr.children) { const cc = q.localName === 'sdt' ? kid(kid(q, 'sdtContent'), 'tc') : q.localName === 'tc' ? q : null; if (!cc) continue; const td = tr.insertCell(), pr = kid(cc, 'tcPr'), f = at(kid(pr, 'shd'), 'fill'), g = at(kid(pr, 'gridSpan')), vm = kid(pr, 'vMerge'); td.dataset.k = put(cc); if (g) td.colSpan = g; if (vm && at(vm) !== 'restart') td.style.borderTop = '0'; else if (vm) td.style.borderBottom = '0'; if (/^[0-9a-f]{6}$/i.test(f)) td.style.backgroundColor = '#' + f; const w = kid(pr, 'tcW'); if (at(w, 'type') === 'dxa' && !g) td.style.width = at(w, 'w') / 20 + 'pt'; blocks(cc, td); }
          }
          out.append(t); break;
        }
        case 'sectPr': case 'tcPr': break;
        case 'sdt': case 'customXml': case 'AlternateContent': { const d = document.createElement('div'); d.contentEditable = 'false'; d.dataset.x = put(c); const inner = kid(c, 'sdtContent'); if (inner) blocks(inner, d); else d.className = 'hid'; out.append(d); break; }
        default: { const d = document.createElement('div'); d.contentEditable = 'false'; d.className = 'hid'; d.dataset.x = put(c); out.append(d); }
      }
    };
    const page = document.createElement('div'); page.className = 'page'; page.contentEditable = 'true'; page.setAttribute('role', 'textbox'); page.setAttribute('aria-multiline', 'true'); page.setAttribute('aria-label', 'Document text');
    blocks(body, page); stage.append(page);
    if (!page.querySelector('p')) { const p = document.createElement('p'); p.append(document.createElement('br')); page.append(p); }
    page.querySelectorAll('[data-k]').forEach(e => sig[e.dataset.k] = clean(e)); renumber();
    const keepSig = e => e.dataset.k != null && clean(e) === sig[e.dataset.k];

    /* ---- page to XML ---- */
    const setKid = (pr, order, name, node) => { kid(pr, name)?.remove(); if (!node) return; const i = order.indexOf(name), ref = [...pr.children].find(c => { const j = order.indexOf(c.localName); return j < 0 || j > i; }); pr.insertBefore(node, ref || null); };
    const hex = c => { const m = /^#([0-9a-f]{6})$/i.exec(c); if (m) return m[1].toUpperCase(); const q = /(\d+)\D+(\d+)\D+(\d+)/.exec(c); return q ? q.slice(1, 4).map(v => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : null; };
    const fmtOf = (n, stop) => {
      const f = {}, set = (k, v) => { if (!(k in f)) f[k] = v; };
      for (let e = n.parentElement; e && e !== stop; e = e.parentElement) {
        const t = e.tagName, st = e.style, base = e.dataset.r != null;
        if (t === 'B' || t === 'STRONG') set('b', true); else if (st.fontWeight && !base) set('b', st.fontWeight === 'bold' || +st.fontWeight >= 600);
        if (t === 'I' || t === 'EM') set('i', true); else if (st.fontStyle && !base) set('i', st.fontStyle === 'italic');
        if (t === 'U' || (!base && /underline/.test(st.textDecoration))) f.u = true; if (t === 'S' || t === 'STRIKE' || t === 'DEL' || (!base && /line-through/.test(st.textDecoration))) f.s = true;
        if (e.getAttribute('color')) set('color', hex(e.getAttribute('color'))); else if (st.color) set('color', base ? null : hex(st.color));
        if (st.fontSize) set('sz', base ? null : /pt$/.test(st.fontSize) ? Math.round(parseFloat(st.fontSize) * 2) : /px$/.test(st.fontSize) ? Math.round(parseFloat(st.fontSize) * 1.5) : null);
        if (base) { set('pr', X[e.dataset.r]); if (st.fontWeight === 'normal') set('b', false); if (st.fontStyle === 'normal') set('i', false); }
      }
      return f;
    };
    const rPr = f => {
      const pr = f.pr ? f.pr.cloneNode(true) : el('rPr'), tog = (n, v, was) => { if (v === undefined) { if (on(was)) { setKid(pr, R_ORD, n, null); setKid(pr, R_ORD, n + 'Cs', null); } return; } if (was && on(was) === v) return; setKid(pr, R_ORD, n, el(n, v ? {} : { val: 0 })); setKid(pr, R_ORD, n + 'Cs', el(n + 'Cs', v ? {} : { val: 0 })); };
      tog('b', f.b, kid(pr, 'b')); tog('i', f.i, kid(pr, 'i'));
      if (!!f.u !== !!on(kid(pr, 'u'))) setKid(pr, R_ORD, 'u', f.u ? el('u', { val: 'single' }) : null);
      if (!!f.s !== !!on(kid(pr, 'strike'))) setKid(pr, R_ORD, 'strike', f.s ? el('strike') : null);
      if (f.color) setKid(pr, R_ORD, 'color', el('color', { val: f.color })); if (f.sz) { setKid(pr, R_ORD, 'sz', el('sz', { val: f.sz })); setKid(pr, R_ORD, 'szCs', el('szCs', { val: f.sz })); }
      return pr.children.length ? pr : null;
    };
    const runs = (src, out, block) => {
      for (const n of src.childNodes) {
        if (n.nodeType === 3) {
          const s = n.data.replace(/[\u200b\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/\u00a0/g, ' '); if (!s) continue; const pr = rPr(fmtOf(n, block)), r = el('r'); if (pr) r.append(pr);
          s.split(/(\t|\n)/).forEach(t => { if (!t) return; if (t === '\t') r.append(el('tab')); else if (t === '\n') r.append(el('br')); else { const e = el('t'); e.setAttribute('xml:space', 'preserve'); e.textContent = t; r.append(e); } }); out.append(r);
        } else if (n.nodeType !== 1) continue;
        else if (n.dataset.x != null) out.append(doc.importNode(X[n.dataset.x], true));
        else if (n.tagName === 'BR') { let l = block; while (l.lastChild && l !== n) l = l.lastChild; if (l === n && !n.dataset.b) continue; const r = el('r'); r.append(el('br')); out.append(r); }
        else if (n.tagName === 'A' && n.dataset.h != null) { const h = X[n.dataset.h].cloneNode(false); runs(n, h, block); if (h.firstChild) out.append(h); }
        else runs(n, out, block);
      }
    };
    let used, needList;
    const para = e => {
      const k = e.dataset.k, src = k != null ? X[k] : null, o = orig[k] || { s: '', num: '', al: '' }, d = e.dataset, same = (d.s || '') === o.s && (d.num || '') === o.num && !d.al, first = k != null && !used.has(k); if (k != null) used.add(k);
      if (src && same && first && keepSig(e)) return src.cloneNode(true);
      const p = src ? src.cloneNode(false) : el('p'), pr = src && kid(src, 'pPr') ? kid(src, 'pPr').cloneNode(true) : el('pPr');
      if (!first) { kid(pr, 'sectPr')?.remove(); for (const a of [...p.attributes]) if (/paraId|textId/.test(a.localName)) p.removeAttributeNode(a); }
      if ((d.s || '') !== o.s) setKid(pr, P_ORD, 'pStyle', d.s ? el('pStyle', { val: d.s }) : null);
      if ((d.num || '') !== o.num) { let [id, l] = (d.num || '0:0').split(':'); if (id === 'B' || id === 'N') { needList = true; id = LIST[id]; } const n = el('numPr'); n.append(el('ilvl', { val: l }), el('numId', { val: id })); setKid(pr, P_ORD, 'numPr', n); }
      if (d.al) setKid(pr, P_ORD, 'jc', el('jc', { val: d.al === 'justify' ? 'both' : d.al }));
      if (pr.children.length) p.append(pr); runs(e, p, e); return p;
    };
    const INL = e => e.nodeType === 3 || !/^(P|DIV|TABLE|H[1-6]|UL|OL|LI|BLOCKQUOTE)$/.test(e.tagName);
    const build = box => {
      const out = []; let loose = null;
      for (const e of box.childNodes) {
        if (INL(e)) { if (e.nodeType === 3 && !e.data.trim()) continue; if (e.nodeType === 8) continue; if (!loose) out.push(loose = el('p')); const w = document.createElement('div'); w.append(e.cloneNode(true)); runs(w, loose, w); continue; }
        loose = null;
        if (e.dataset.x != null) out.push(X[e.dataset.x].cloneNode(true));
        else if (e.tagName === 'TABLE') out.push(table(e));
        else if ([...e.children].some(c => !INL(c))) out.push(...build(e));
        else out.push(para(e));
      }
      return out;
    };
    const table = t => {
      const k = t.dataset.k, src = k != null ? X[k] : null, ps = [...t.querySelectorAll('p')];
      const pure = src && !used.has('t' + k) && keepSig(t) && ps.every(p => !p.dataset.al && (p.dataset.s || '') === orig[p.dataset.k]?.s && (p.dataset.num || '') === orig[p.dataset.k]?.num);
      if (src && (t.dataset.o || pure)) { used.add('t' + k); ps.forEach(p => used.add(p.dataset.k)); return src.cloneNode(true); }
      let out; const cols = Math.max(...[...t.rows].map(r => r.cells.length), 1);
      if (src) { out = src.cloneNode(false); for (const c of src.children) if (c.localName === 'tblPr' || c.localName === 'tblGrid') out.append(c.cloneNode(true)); }
      else { out = el('tbl'); const pr = el('tblPr'), b = el('tblBorders'); for (const s of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) b.append(el(s, { val: 'single', sz: 4, space: 0, color: '8094A6' })); pr.append(el('tblW', { w: 5000, type: 'pct' }), b); const g = el('tblGrid'); for (let i = 0; i < cols; i++) g.append(el('gridCol', { w: Math.floor(9026 / cols) })); out.append(pr, g); }
      for (const tr of t.rows) {
        const rs = tr.dataset.k != null ? X[tr.dataset.k] : null, r = rs ? rs.cloneNode(false) : el('tr'); if (rs) for (const c of rs.children) if (['tblPrEx', 'trPr'].includes(c.localName)) r.append(c.cloneNode(true));
        for (const td of tr.cells) { const cs = td.dataset.k != null ? X[td.dataset.k] : null, c = cs ? cs.cloneNode(false) : el('tc'), pr = kid(cs, 'tcPr'); if (pr) c.append(pr.cloneNode(true)); else { const q = el('tcPr'); q.append(el('tcW', { w: 0, type: 'auto' })); c.append(q); } const b = build(td); c.append(...b); if (c.lastChild.localName !== 'p') c.append(el('p')); r.append(c); }
        out.append(r);
      }
      return out;
    };
    let LIST = { B: '9001', N: '9002' };
    const ctOverride = (part, type) => { if (![...types.getElementsByTagName('Override')].some(o => o.getAttribute('PartName') === '/' + part)) { const o = types.createElementNS(CT, 'Override'); o.setAttribute('PartName', '/' + part); o.setAttribute('ContentType', type); types.documentElement.append(o); } };
    const addRel = (type, target) => { let i = 1; while (rel['rId' + i]) i++; const r = rels.createElementNS(PR, 'Relationship'); r.setAttribute('Id', 'rId' + i); r.setAttribute('Type', R + '/' + type); r.setAttribute('Target', target); rels.documentElement.append(r); rel['rId' + i] = r; return 'rId' + i; };
    const ensureLists = () => {
      if (!num) { num = App.xml(`<w:numbering ${NS}/>`); numPath = dir + 'numbering.xml'; addRel('numbering', 'numbering.xml'); ctOverride(numPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); }
      const r = num.documentElement; if (kids(r, 'num').some(n => at(n, 'numId') === LIST.B)) return;
      const lv = (b, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${b ? 'bullet' : 'decimal'}"/><w:lvlText w:val="${b ? '•' : `%${i + 1}.`}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
      const mk = s => num.importNode(App.xml(`<x ${NS}>${s}</x>`).documentElement.firstElementChild, true), firstNum = kid(r, 'num') || [...r.children].find(c => c.localName === 'numIdMacAtCleanup') || null;
      for (const b of [1, 0]) r.insertBefore(mk(`<w:abstractNum w:abstractNumId="${b ? 9001 : 9002}"><w:multiLevelType w:val="hybridMultilevel"/>${[0, 1, 2].map(i => lv(b, i)).join('')}</w:abstractNum>`), firstNum);
      const end = [...r.children].find(c => c.localName === 'numIdMacAtCleanup') || null;
      for (const i of [9001, 9002]) r.insertBefore(mk(`<w:num w:numId="${i}"><w:abstractNumId w:val="${i}"/></w:num>`), end); loadNums();
    };
    const write = async () => {
      used = new Set(); needList = false; const sect = [...body.children].filter(c => c.localName === 'sectPr').at(-1), nodes = build(page);
      const out = doc.cloneNode(true), b = kid(out.documentElement, 'body'); b.replaceChildren(...nodes.map(n => out.importNode(n, true))); if (sect) b.append(out.importNode(sect, true));
      if (needList) ensureLists();
      zip.file(main, App.str(out)); zip.file(relPath, App.str(rels)); zip.file('[Content_Types].xml', App.str(types)); if (num && needList) zip.file(numPath, App.str(num)); if (styDirty) zip.file(stylePath, App.str(sty));
      return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    };

    /* ---- history ---- */
    const offs = () => { const s = getSelection(); if (!s.rangeCount || !page.contains(s.focusNode)) return null; const r = document.createRange(); r.setStart(page, 0); r.setEnd(s.focusNode, s.focusOffset); return r.toString().length; };
    const goto = n => { if (n == null) return; const w = document.createTreeWalker(page, 4); let t; while (t = w.nextNode()) { if (n <= t.length) { getSelection().collapse(t, n); return; } n -= t.length; } };
    let hist = [{ h: page.innerHTML, c: 0 }], hi = 0, ht;
    const snap = () => { clearTimeout(ht); ht = null; const h = page.innerHTML; if (h === hist[hi].h) return; hist.length = ++hi; hist.push({ h, c: offs() }); if (hist.length > 80) { hist.shift(); hi--; } changed(); };
    const touch = () => { renumber(); clearTimeout(ht); ht = setTimeout(snap, 500); changed(); };
    const step = d => { snap(); if (!hist[hi + d]) return; hi += d; page.innerHTML = hist[hi].h; page.focus(); goto(hist[hi].c); changed(); };

    /* ---- commands ---- */
    document.execCommand('defaultParagraphSeparator', false, 'p'); document.execCommand('styleWithCSS', false, false);
    let last = null; const onSel = () => { const s = getSelection(); if (s.rangeCount && page.contains(s.anchorNode)) { last = s.getRangeAt(0).cloneRange(); status(); } }; document.addEventListener('selectionchange', onSel);
    const back = () => { const s = getSelection(); if (!(s.rangeCount && page.contains(s.anchorNode)) && last && page.contains(last.startContainer)) { s.removeAllRanges(); s.addRange(last); } page.focus({ preventScroll: true }); };
    const cmd = (c, v) => { back(); document.execCommand(c, false, v); touch(); };
    const sel = () => { const s = getSelection(); if (!s.rangeCount) return []; const r = s.getRangeAt(0), all = [...page.querySelectorAll('p')].filter(p => r.intersectsNode(p) && p.isContentEditable); return all.length ? all : [s.anchorNode?.parentElement?.closest?.('.page p')].filter(Boolean); };
    const here = () => { const n = getSelection().anchorNode; return (n?.nodeType === 1 ? n : n?.parentElement) || page; };
    const relook = p => look(p, p.dataset.s, p.dataset.k != null ? kid(X[p.dataset.k], 'pPr') : null, p.dataset.num);
    let styDirty = false;
    const styleId = n => {
      if (!n) return ''; if (byName[n] || !sty) return byName[n] || ''; const id = n.replace(/\W/g, '').replace(/^./, c => c.toUpperCase()), sz = { title: 52, 'heading 1': 36, 'heading 2': 28, 'heading 3': 24 }[n];
      const s = sty.importNode(App.xml(`<x ${NS}><w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${n === 'title' ? 'Title' : n}"/>${defP ? `<w:basedOn w:val="${App.esc(defP)}"/><w:next w:val="${App.esc(defP)}"/>` : ''}<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:style></x>`).documentElement.firstElementChild, true);
      sty.documentElement.append(s); S[id] = s; byName[n] = id; styDirty = true; return id;
    };
    const list = t => { back(); const ps = sel(), off = ps.every(p => p.dataset.num && (level(p.dataset.num)?.fmt === 'bullet') === (t === 'B')); ps.forEach(p => { if (off) delete p.dataset.num; else p.dataset.num = t + ':0'; relook(p); }); touch(); };
    const align = a => { back(); sel().forEach(p => { p.dataset.al = a; p.style.textAlign = a; }); touch(); status(); };
    const fresh = () => { const p = document.createElement('p'); p.append(document.createElement('br')); return p; };
    const insertBlock = b => { back(); let p = here(); while (p.parentElement && p.parentElement !== page && p !== page) p = p.parentElement; if (p === page) page.append(b); else p.after(b); if (!b.nextElementSibling) b.after(fresh()); touch(); };
    const T = App.tools([
      { sel: 'Paragraph style', opts: [['', 'Normal'], ['title', 'Title'], ['heading 1', 'Heading 1'], ['heading 2', 'Heading 2'], ['heading 3', 'Heading 3']], fn: v => { back(); const id = styleId(v); sel().forEach(p => { p.dataset.s = id; relook(p); }); touch(); } },
      { sel: 'Text size', opts: [['', 'Size'], ...[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48].map(n => [n, n])], fn: (v, s) => { if (!v) return; back(); document.execCommand('fontSize', false, 7); page.querySelectorAll('font[size="7"]').forEach(f => { const q = document.createElement('span'); q.style.fontSize = v + 'pt'; q.append(...f.childNodes); q.querySelectorAll('[style]').forEach(c => c.style.fontSize = ''); f.replaceWith(q); }); touch(); s.value = ''; } },
      '|', ['B', () => cmd('bold'), 'font-weight:600'], ['I', () => cmd('italic'), 'font-style:italic'], ['U', () => cmd('underline'), 'text-decoration:underline'], ['S', () => cmd('strikeThrough'), 'text-decoration:line-through'],
      { color: 'Colour', val: '#d01f4f', fn: c => cmd('foreColor', c) }, '|',
      ['Bullets', () => list('B')], ['Numbers', () => list('N')], ['Left', () => align('left')], ['Centre', () => align('center')], ['Right', () => align('right')], '|', ['Find', App.openFind],
      ['Picture', async () => {
        const f = await App.pick(); if (!f) return; const t = { 'image/png': 'png', 'image/jpeg': 'jpeg' }[f.type]; if (!t) return App.toast('Use a PNG or JPEG picture.');
        const data = new Uint8Array(await f.arrayBuffer()), u = URL.createObjectURL(f), im = new Image(); im.src = u; try { await im.decode(); } catch { return App.toast('That picture could not be read.'); }
        let i = 1; while (zip.file(`${dir}media/added${i}.${t}`)) i++; zip.file(`${dir}media/added${i}.${t}`, data); const id = addRel('image', `media/added${i}.${t}`); media[id] = u;
        if (![...types.getElementsByTagName('Default')].some(d => d.getAttribute('Extension').toLowerCase() === t)) { const d = types.createElementNS(CT, 'Default'); d.setAttribute('Extension', t); d.setAttribute('ContentType', 'image/' + t); types.documentElement.prepend(d); }
        const k = Math.min(1, 576 / im.naturalWidth), cx = Math.round(im.naturalWidth * k * 9525), cy = Math.round(im.naturalHeight * k * 9525), A = 'http://schemas.openxmlformats.org/drawingml/2006/', n = 9000 + i;
        const r = App.xml(`<w:r ${NS}><w:drawing><wp:inline xmlns:wp="${A}wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Picture ${n}"/><a:graphic xmlns:a="${A}main"><a:graphicData uri="${A}picture"><pic:pic xmlns:pic="${A}picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="Picture ${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`).documentElement;
        const g = document.createElement('img'); g.src = u; g.alt = 'Picture'; g.dataset.x = put(r); g.style.width = cx / 12700 + 'pt'; const p = document.createElement('p'); p.append(g); insertBlock(p);
      }],
      ['Table', async () => { const f = await App.ask('Insert a table', '<label>Rows<input id="tr" type="number" min="1" max="50" value="3"></label><label>Columns<input id="tc" type="number" min="1" max="12" value="3"></label>', 'Insert'); if (!f) return; const t = document.createElement('table'); t.style.width = '100%'; const R = Math.min(50, +f.tr.value || 1), C = Math.min(12, +f.tc.value || 1); for (let i = 0; i < R; i++) { const r = t.insertRow(); for (let j = 0; j < C; j++) r.insertCell().append(fresh()); } insertBlock(t); }],
      ['Add row', () => { back(); const r = here().closest('.page tr'); if (!r || !r.isContentEditable) return App.toast('Tap inside a table first'); const c = r.cloneNode(true); c.querySelectorAll('td').forEach(t => { const p = t.querySelector('p')?.cloneNode(false) || document.createElement('p'); p.append(document.createElement('br')); t.replaceChildren(p); }); r.after(c); touch(); }],
      ['Delete row', () => { back(); const r = here().closest('.page tr'); if (!r || !r.isContentEditable) return App.toast('Tap inside a table first'); const t = r.closest('table'); r.remove(); if (!t.rows.length) { t.after(fresh()); t.remove(); } touch(); }],
    ]);
    const status = () => { for (const [b, c] of [['B', 'bold'], ['I', 'italic'], ['U', 'underline'], ['S', 'strikeThrough']]) T[b].setAttribute('aria-pressed', document.queryCommandState(c)); const s = here().closest('.page p')?.dataset.s; T['Paragraph style'].value = Object.keys(byName).find(k => byName[k] === s && /^(title|heading [123])$/.test(k)) || ''; };
    page.addEventListener('beforeinput', e => { if (e.inputType === 'historyUndo') { e.preventDefault(); step(-1); } if (e.inputType === 'historyRedo') { e.preventDefault(); step(1); } });
    page.addEventListener('input', e => {
      if (e.inputType === 'insertParagraph') { const p = here().closest('.page p'); if (p && !p.textContent) { const nm = Object.keys(byName).find(k => byName[k] === p.dataset.s); const pv = p.previousElementSibling; if (/^(title|heading)/.test(nm)) { p.dataset.s = ''; relook(p); p.replaceChildren(document.createElement('br')); getSelection().collapse(p, 0); } else if (p.dataset.num && pv?.tagName === 'P' && !pv.textContent && !pv.querySelector('img')) { delete pv.dataset.num; relook(pv); p.remove(); getSelection().collapse(pv, 0); } } }
      if (!page.querySelector('p')) { const p = document.createElement('p'); p.append(...page.childNodes); if (!p.firstChild) p.append(document.createElement('br')); page.append(p); getSelection().selectAllChildren(p); getSelection().collapseToEnd(); }
      touch();
    });
    page.addEventListener('paste', e => { e.preventDefault(); document.execCommand('insertText', false, e.clipboardData.getData('text/plain').replace(/\r\n?/g, '\n')); });
    page.addEventListener('dragover', e => e.preventDefault()); page.addEventListener('drop', e => { if (!e.dataTransfer.files.length) e.preventDefault(); });
    page.addEventListener('keydown', e => { if (e.key === 'Tab') { e.preventDefault(); document.execCommand('insertText', false, '\t'); } });

    /* ---- find and replace ---- */
    const hits = q => { const out = []; if (!q) return out; q = q.toLowerCase(); for (const p of page.querySelectorAll('p')) { const w = document.createTreeWalker(p, 4), ns = []; let t, s = ''; while (t = w.nextNode()) { ns.push([t, s.length]); s += t.data; } const low = s.toLowerCase(); if (low.length !== s.length) continue; for (let i = low.indexOf(q); i >= 0; i = low.indexOf(q, i + q.length)) { const pos = (o, end) => { const n = ns.findLast(([, b]) => end ? b < o : b <= o); return [n[0], o - n[1]]; }, r = document.createRange(); r.setStart(...pos(i)); r.setEnd(...pos(i + q.length, true)); if (p.isContentEditable) out.push(r); } } return out; };
    const mark = h => { if (window.CSS?.highlights) h ? CSS.highlights.set('hit', new Highlight(h)) : CSS.highlights.delete('hit'); };
    const pickR = r => { const s = getSelection(); s.removeAllRanges(); s.addRange(r); };
    const sub = (r, v) => { const a = r.startContainer; if (r.endContainer === a) a.replaceData(r.startOffset, r.endOffset - r.startOffset, v); else { const o = r.startOffset; r.deleteContents(); a.insertData(o, v); } };
    return {
      undo: () => step(-1), redo: () => step(1), canUndo: () => hi > 0 || !!ht, canRedo: () => hi < hist.length - 1, bytes: write,
      find(q) { if (!q) { mark(null); return true; } const h = hits(q); if (!h.length) return false; const n = h.find(r => !last || r.compareBoundaryPoints(Range.START_TO_START, last) > 0) || h[0]; pickR(n); last = n.cloneRange(); mark(n); n.startContainer.parentElement.scrollIntoView({ block: 'center' }); return true; },
      replace(q, v, all) { const h = hits(q); if (!h.length) return 0; if (all) { h.reverse().forEach(r => sub(r, v)); mark(null); touch(); return h.length; } const c = h.find(r => last && r.compareBoundaryPoints(Range.START_TO_START, last) >= 0) || h[0]; sub(c, v); last = null; touch(); this.find(q); return 1; },
      close() { document.removeEventListener('selectionchange', onSel); clearTimeout(ht); mark(null); Object.values(media).forEach(URL.revokeObjectURL); },
    };
  };
})();
