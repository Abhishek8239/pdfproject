/* PDF: pdf.js draws the pages, your marks sit on top as SVG, and pdf-lib writes them into the file on save.
   All marks are stored in the page's own coordinates, so rotating a page keeps them in place. */
(() => {
  App.blank.pdf = async () => { await App.lib('pdf'); const d = await PDFLib.PDFDocument.create(); d.addPage([595.28, 841.89]); return d.save(); };
  let worker; const NS = 'http://www.w3.org/2000/svg';
  const setup = async () => { await App.lib('pdf'); if (!worker) { const u = new URL(App.url('pdfjs-dist@3.11.174/build/pdf.worker.min.js'), location.href).href; pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([`importScripts(${JSON.stringify(u)})`], { type: 'text/javascript' })); worker = u; } };
  const draw = async b => { try { return await pdfjsLib.getDocument({ data: b.slice(), isEvalSupported: false }).promise; } catch (e) { if (/worker/i.test(e.message)) { pdfjsLib.GlobalWorkerOptions.workerSrc = worker; return pdfjsLib.getDocument({ data: b.slice(), isEvalSupported: false }).promise; } throw e; } };
  const LH = 1.25, FONT = 'Helvetica,Arial,sans-serif', mc = document.createElement('canvas').getContext('2d');
  const widthOf = (s, z) => { mc.font = z + 'px ' + FONT; return Math.max(...s.split('\n').map(l => mc.measureText(l).width), 4); };

  App.editors.pdf = async ({ bytes, state, stage, changed }) => {
    await setup(); const { PDFDocument, StandardFonts, rgb, degrees, BlendMode, LineCapStyle } = PDFLib;
    let S = state ? structuredClone(state) : { more: [], pages: null, form: {} };      // more: PDFs added from other files
    const load = b => PDFDocument.load(b, { updateMetadata: false }); const lib0 = await load(bytes);
    const fillForm = async b => { if (!Object.keys(S.form).length) return b; const d = await load(b); apply(d); return d.save(); };
    const apply = d => { const f = d.getForm(); for (const [n, v] of Object.entries(S.form)) { const x = f.getFieldMaybe(n); if (!x) continue; if (x instanceof PDFLib.PDFTextField) x.setText(v || undefined); else if (x instanceof PDFLib.PDFCheckBox) v ? x.check() : x.uncheck(); else if (v && (x instanceof PDFLib.PDFDropdown || x instanceof PDFLib.PDFRadioGroup || x instanceof PDFLib.PDFOptionList)) x.select(v); } };
    const views = [await draw(await fillForm(bytes))]; for (const m of S.more) views.push(await draw(m));
    S.pages ??= Array.from({ length: views[0].numPages }, (_, i) => ({ d: 0, i, rot: 0, a: [] }));
    const hist = []; let fut = []; const shot = () => JSON.stringify({ pages: S.pages, form: S.form });
    const act = fn => { hist.push(shot()); fut = []; fn(); changed(); };
    const back = async (a, b) => { if (!a.length) return; b.push(shot()); const o = JSON.parse(a.pop()), f = JSON.stringify(o.form) !== JSON.stringify(S.form); Object.assign(S, o); sel = null; if (f) views[0] = await draw(await fillForm(bytes)); list(); changed(); };
    let tool = 'select', col = '#d01f4f', size = 14, sel = null, io;
    const root = document.createElement('div'); root.className = 'pdf'; stage.append(root);

    const marks = (p, V, svg) => {
      const pt = (x, y) => V.convertToViewportPoint(x, y), mk = (n, a, t) => { const e = document.createElementNS(NS, n); for (const k in a) e.setAttribute(k, a[k]); if (t != null) e.textContent = t; return e; }; svg.replaceChildren();
      p.a.forEach((a, i) => {
        const g = mk('g', { class: 'an', 'data-i': i });
        if (a.t === 'pen') { const d = 'M' + a.p.map(q => pt(...q).map(n => n.toFixed(1)).join(' ')).join('L'); g.append(mk('path', { d, fill: 'none', stroke: 'transparent', 'stroke-width': 18 }), mk('path', { d, fill: 'none', stroke: a.c, 'stroke-width': a.w, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' })); }
        else if (a.t === 'text') { const [x, y] = pt(a.x, a.y), w = widthOf(a.s, a.z), L = a.s.split('\n'); g.setAttribute('transform', `translate(${x} ${y}) rotate(${V.rotation - a.r})`); g.append(mk('rect', { x: -4, y: -4, width: w + 8, height: L.length * a.z * LH + 8, fill: 'transparent' })); L.forEach((l, j) => g.append(mk('text', { x: 0, y: a.z * (.95 + j * LH), fill: a.c, 'font-size': a.z, 'font-family': FONT, 'xml:space': 'preserve' }, l))); }
        else { const [x1, y1] = pt(a.x1, a.y1), [x2, y2] = pt(a.x2, a.y2); g.append(mk('rect', { x: Math.min(x1, x2), y: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1), fill: a.t === 'hl' ? '#ffe14d' : '#fff', style: a.t === 'hl' ? 'mix-blend-mode:multiply' : '' })); }
        svg.append(g); if (sel && sel.p === p && sel.i === i) { const b = g.getBBox(), q = mk('rect', { class: 'sel', x: b.x - 2, y: b.y - 2, width: b.width + 4, height: b.height + 4 }); if (a.t === 'text') g.append(q); else svg.append(q); }
      });
    };
    const textBox = async (s = '', z = size) => { const f = await App.ask('Text on the page', `<label>Text<textarea id="ps" rows="3">${App.esc(s)}</textarea></label><label>Size<input id="pz" type="number" min="6" max="96" value="${z}"></label>`, 'Place'); if (!f || !f.ps.value.trim()) return null; size = Math.min(96, Math.max(6, +f.pz.value || 14)); return f.ps.value.replace(/\r/g, '').trimEnd(); };
    const pick = o => { sel = o; T['Delete mark'].hidden = T['Edit text'].hidden = true; if (o) { T['Delete mark'].hidden = false; T['Edit text'].hidden = o.p.a[o.i]?.t !== 'text'; } cards.forEach(c => c.marks?.()); };
    let cards = [];
    const list = () => {
      io?.disconnect(); cards = []; root.replaceChildren(); io = new IntersectionObserver(es => es.forEach(e => { if (e.isIntersecting) e.target.card.render(); }), { root: stage.parentElement, rootMargin: '600px' });
      S.pages.forEach((p, n) => {
        const box = document.createElement('div'), pv = document.createElement('div'), pb = document.createElement('div'), cv = document.createElement('canvas'), svg = document.createElementNS(NS, 'svg'); box.className = 'pp'; pv.className = 'pv'; pv.style.aspectRatio = '595/842'; pb.className = 'pb'; pv.append(cv, svg); const lab = document.createElement('span'); lab.textContent = `Page ${n + 1} of ${S.pages.length}`; pb.append(lab);
        const b = (t, f, off) => { const x = document.createElement('button'); x.textContent = t; x.disabled = !!off; if (off) x.style.opacity = .4; x.setAttribute('aria-label', `${t}, page ${n + 1}`); x.onclick = () => { sel = null; act(f); list(); }; pb.append(x); };
        b('Rotate', () => p.rot = (p.rot + 90) % 360); b('Up', () => S.pages.splice(n - 1, 0, S.pages.splice(n, 1)[0]), !n); b('Down', () => S.pages.splice(n + 1, 0, S.pages.splice(n, 1)[0]), n === S.pages.length - 1); b('Delete', () => S.pages.splice(n, 1), S.pages.length < 2);
        box.append(pv, pb); root.append(box); let busy; const card = box.card = { p, V: null, async render() { if (busy) return; busy = true; try { const pg = await views[p.d].getPage(p.i + 1); this.V = pg.getViewport({ scale: 1, rotation: (pg.rotate + p.rot) % 360 }); pv.style.aspectRatio = this.V.width + '/' + this.V.height; pv.style.maxHeight = ''; svg.setAttribute('viewBox', `0 0 ${this.V.width} ${this.V.height}`); this.marks(); const k = Math.min(3, pv.clientWidth * Math.min(devicePixelRatio || 1, 2) / this.V.width), v = pg.getViewport({ scale: k, rotation: this.V.rotation }); cv.width = v.width; cv.height = v.height; await pg.render({ canvasContext: cv.getContext('2d'), viewport: v }).promise; } catch (e) { console.warn(e); } }, marks() { if (this.V) marks(p, this.V, svg); } }; cards.push(card); io.observe(box); wire(card, pv, svg);
      }); mode(tool);
    };
    const wire = (c, pv, svg) => {
      const pos = e => { const r = svg.getBoundingClientRect(); return c.V.convertToPdfPoint((e.clientX - r.left) / r.width * c.V.width, (e.clientY - r.top) / r.height * c.V.height).map(n => +n.toFixed(2)); }; let live = null;
      svg.addEventListener('pointerdown', e => {
        if (!c.V || e.button) return; const g = e.target.closest('.an'), q = pos(e);
        if (tool === 'select') { if (!g) return pick(null); const i = +g.dataset.i; pick({ p: c.p, i }); live = { move: true, from: q, before: shot(), o: structuredClone(c.p.a[i]), i }; }
        else if (tool === 'text') return; else { live = { before: shot(), i: c.p.a.length }; c.p.a.push(tool === 'pen' ? { t: 'pen', p: [q, q], c: col, w: 2 } : { t: tool, x1: q[0], y1: q[1], x2: q[0], y2: q[1] }); }
        svg.setPointerCapture(e.pointerId); e.preventDefault();
      });
      svg.addEventListener('pointermove', e => { if (!live) return; const a = c.p.a[live.i], q = pos(e); if (live.move) { const dx = q[0] - live.from[0], dy = q[1] - live.from[1], o = live.o; live.did ||= Math.hypot(dx, dy) > 2; if (!live.did) return; if (a.t === 'pen') a.p = o.p.map(([x, y]) => [x + dx, y + dy]); else if (a.t === 'text') { a.x = o.x + dx; a.y = o.y + dy; } else { a.x1 = o.x1 + dx; a.x2 = o.x2 + dx; a.y1 = o.y1 + dy; a.y2 = o.y2 + dy; } } else if (a.t === 'pen') a.p.push(q); else { a.x2 = q[0]; a.y2 = q[1]; } c.marks(); });
      const end = () => { if (!live) return; const a = c.p.a[live.i], tiny = !live.move && a.t !== 'pen' && (Math.abs(a.x2 - a.x1) < 3 || Math.abs(a.y2 - a.y1) < 3); if (tiny) c.p.a.pop(); else if (!live.move || live.did) { hist.push(live.before); fut = []; changed(); } live = null; c.marks(); }; svg.addEventListener('pointerup', end); svg.addEventListener('pointercancel', end);
      svg.addEventListener('click', async e => { if (tool !== 'text' || !c.V) return; const q = pos(e), s = await textBox(); if (!s) return; act(() => c.p.a.push({ t: 'text', x: q[0], y: q[1], s, z: size, c: col, r: c.V.rotation })); mode('select'); pick({ p: c.p, i: c.p.a.length - 1 }); });
    };
    const NAME = { select: 'Move', text: 'Text', pen: 'Draw', hl: 'Highlight', cover: 'White out' };
    const mode = t => { tool = t; for (const k in NAME) T[NAME[k]].setAttribute('aria-pressed', k === t); root.querySelectorAll('.pv').forEach(p => p.classList.toggle('draw', t !== 'select' && t !== 'text')); if (t !== 'select') pick(null); };
    const T = App.tools([...Object.entries(NAME).map(([k, n]) => [n, () => { mode(k); if (k === 'cover') App.toast('White out hides content but the text underneath stays in the file. Don\'t use it to remove private details.', 7000); if (k === 'text') App.toast('Tap the page where the text should go'); if (k === 'pen') App.toast('Draw or sign with your finger'); }]), { color: 'Colour', val: col, fn: c => { col = c; if (sel && sel.p.a[sel.i].c) { act(() => sel.p.a[sel.i].c = c); pick(sel); } } },
      ['Edit text', async () => { const a = sel.p.a[sel.i], o = sel, s = await textBox(a.s, a.z); if (s) { act(() => { a.s = s; a.z = size; }); pick(o); } }], ['Delete mark', () => { act(() => sel.p.a.splice(sel.i, 1)); pick(null); }], '|',
      ['Fill form', async () => {
        const fs = lib0.getForm().getFields().filter(f => [PDFLib.PDFTextField, PDFLib.PDFCheckBox, PDFLib.PDFDropdown, PDFLib.PDFRadioGroup, PDFLib.PDFOptionList].some(c => f instanceof c) && !f.isReadOnly()); if (!fs.length) return App.toast('This PDF has no fillable fields. Use Text to write on the page.');
        const now = f => { const n = f.getName(); if (n in S.form) return S.form[n]; try { return f.getText ? f.getText() || '' : f.isChecked ? f.isChecked() : [f.getSelected()].flat()[0] || ''; } catch { return ''; } }, h = fs.map((f, i) => { const n = App.esc(f.getName().split('.').at(-1)), v = now(f); return f.isChecked ? `<label class="c"><input type="checkbox" id="ff${i}" ${v ? 'checked' : ''}>${n}</label>` : f.getOptions ? `<label>${n}<select id="ff${i}"><option></option>${f.getOptions().map(o => `<option ${o === v ? 'selected' : ''}>${App.esc(o)}</option>`).join('')}</select></label>` : f.isMultiline() ? `<label>${n}<textarea id="ff${i}">${App.esc(v)}</textarea></label>` : `<label>${n}<input id="ff${i}" value="${App.esc(v)}"></label>`; }).join('');
        const r = await App.ask('Fill form', h, 'Fill'); if (!r) return; const old = { ...S.form }, nf = { ...S.form }; fs.forEach((f, i) => { const e = r['ff' + i], v = f.isChecked ? e.checked : e.value; if (v !== now(f)) nf[f.getName()] = v; }); S.form = nf; try { const v = await draw(await fillForm(bytes)); S.form = old; act(() => { S.form = nf; views[0] = v; }); list(); } catch (e) { S.form = old; App.toast(/encode/i.test(e.message) ? 'Form fields accept Latin letters only. For Hindi and other scripts, use Text and place it on the page.' : 'The form could not be filled. ' + e.message, 8000); }
      }],
      ['Add pages from PDF', async () => { const f = await App.pick(); if (!f) return; try { const b = new Uint8Array(await f.arrayBuffer()); await load(b); const v = await draw(b); S.more.push(b); views.push(v); act(() => { for (let i = 0; i < v.numPages; i++) S.pages.push({ d: views.length - 1, i, rot: 0, a: [] }); }); list(); App.toast(`${v.numPages} pages added at the end`); } catch (e) { App.toast(/encrypt|password/i.test(e.message) ? 'That PDF is password-protected.' : 'That file could not be read as a PDF.'); } }],
      ['Blank page', () => { act(() => S.pages.push({ d: -1, i: 0, rot: 0, a: [] })); blank().then(list); }],
    ]);
    const blank = async () => { if (!views[-1]) views[-1] = await draw(await App.blank.pdf()); }; if (S.pages.some(p => p.d < 0)) await blank();

    const save = async () => {
      const d = await load(bytes); if (Object.keys(S.form).length) { apply(d); d.getForm().updateFieldAppearances(); } const own = d.getPages(), ext = []; for (const m of S.more) ext.push(await load(m));
      const out = []; for (const p of S.pages) out.push(p.d < 0 ? null : p.d === 0 ? own[p.i] : (await d.copyPages(ext[p.d - 1], [p.i]))[0]);
      if (out.length !== own.length || out.some((p, i) => p !== own[i])) { const first = own[0].getSize(); for (let i = own.length - 1; i >= 0; i--) d.removePage(i); out.forEach((p, i) => { if (p) d.insertPage(i, p); else d.insertPage(i, S.more.length || first ? [595.28, 841.89] : undefined); }); }
      const pages = d.getPages(); let font; const C = h => rgb(...h.slice(1).match(/../g).map(x => parseInt(x, 16) / 255));
      for (let n = 0; n < pages.length; n++) {
        const pg = pages[n], p = S.pages[n]; if (p.rot) pg.setRotation(degrees((pg.getRotation().angle + p.rot) % 360));
        for (const a of p.a) {
          if (a.t === 'pen') pg.drawSvgPath('M' + a.p.map(([x, y]) => `${x} ${-y}`).join('L'), { x: 0, y: 0, borderColor: C(a.c), borderWidth: a.w, borderLineCap: LineCapStyle.Round });
          else if (a.t === 'text') {
            font ??= await d.embedFont(StandardFonts.Helvetica); const t = a.r * Math.PI / 180, off = (dx, dy) => ({ x: a.x + dx * Math.cos(t) + dy * Math.sin(t), y: a.y + dx * Math.sin(t) - dy * Math.cos(t) }); let ok = true; try { a.s.split('\n').forEach(l => font.encodeText(l)); } catch { ok = false; }
            if (ok) a.s.split('\n').forEach((l, j) => pg.drawText(l, { ...off(0, a.z * (.95 + j * LH)), size: a.z, font, color: C(a.c), rotate: degrees(a.r) }));
            else { const k = 4, L = a.s.split('\n'), w = widthOf(a.s, a.z) + 4, h = L.length * a.z * LH + a.z * .3, cv = document.createElement('canvas'); cv.width = w * k; cv.height = h * k; const x = cv.getContext('2d'); x.scale(k, k); x.fillStyle = a.c; x.font = a.z + 'px ' + FONT; L.forEach((l, j) => x.fillText(l, 0, a.z * (.95 + j * LH))); pg.drawImage(await d.embedPng(cv.toDataURL('image/png')), { ...off(0, h), width: w, height: h, rotate: degrees(a.r) }); }
          } else pg.drawRectangle({ x: Math.min(a.x1, a.x2), y: Math.min(a.y1, a.y2), width: Math.abs(a.x2 - a.x1), height: Math.abs(a.y2 - a.y1), color: a.t === 'hl' ? rgb(1, .88, .3) : rgb(1, 1, 1), ...(a.t === 'hl' ? { blendMode: BlendMode.Multiply } : {}) });
        }
      }
      return d.save();
    };
    return { shown: list, undo: () => back(hist, fut), redo: () => back(fut, hist), canUndo: () => hist.length > 0, canRedo: () => fut.length > 0, bytes: save, state: () => structuredClone(S), close: () => { io?.disconnect(); views.forEach(v => v.destroy()); views[-1]?.destroy(); } };
  };
})();
