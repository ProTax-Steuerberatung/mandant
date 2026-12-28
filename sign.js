/* ProTax Mandant – PDF am iPad (oder PC) unterschreiben
 * PDF anzeigen (pdf.js), Stelle antippen, mit Finger/Stift unterschreiben,
 * Unterschrift samt Vermerk ins PDF einsetzen (pdf-lib), Kopie in SharePoint ablegen.
 * Bibliotheken werden erst beim ersten Unterschreiben geladen (lib/, keine externen Dienste). */
'use strict';
window.SIGN = (function () {
  const loaded = {};
  function loadScript(src) {
    if (!loaded[src]) loaded[src] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('Bibliothek nicht ladbar: ' + src)); document.head.appendChild(s); });
    return loaded[src];
  }
  async function libs() {
    await Promise.all([loadScript('lib/pdf.min.js'), loadScript('lib/pdf-lib.min.js')]);
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
  }
  const isPdf = f => /\.pdf$/i.test(f.name || '');
  const now = () => new Date();
  const fmt = d => d.toLocaleString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
  // Standardschrift im PDF kennt nur WinAnsi – unbekannte Zeichen ersetzen
  const winAnsi = s => String(s || '').replace(/[–—]/g, '-').replace(/[„“”]/g, '"').replace(/[‚‘’]/g, "'").replace(/[^\x20-\x7E\xA0-\xFF€]/g, '?');

  let st = null; // Zustand der offenen Ansicht

  /* ---------- Ansicht ---------- */
  async function open(rec, docKey, idx) {
    const f = ((rec.docs[docKey] || {}).files || [])[idx];
    if (!f || !isPdf(f)) return toast('Unterschreiben geht nur bei PDF-Dateien.', 'err');
    const ov = document.createElement('div'); ov.className = 'sg'; ov.setAttribute('role', 'dialog'); ov.setAttribute('aria-modal', 'true'); ov.setAttribute('aria-label', 'Dokument unterschreiben');
    ov.innerHTML = `<div class="sg-top"><div class="sg-t"><b>${esc(f.name)}</b><span id="sg-pg"></span></div>
      <div class="sg-nav"><button type="button" class="btn sm" id="sg-prev" aria-label="Vorherige Seite">‹</button><button type="button" class="btn sm" id="sg-next" aria-label="Nächste Seite">›</button></div>
      <div class="sg-act"><button type="button" class="btn sm" id="sg-cancel">Abbrechen</button><button type="button" class="btn sm primary" id="sg-done" disabled>Fertig</button></div></div>
      <div class="sg-hint" id="sg-hint">Lade Dokument …</div>
      <div class="sg-scroll"><div class="sg-page" id="sg-page"><canvas id="sg-cv"></canvas><div class="sg-layer" id="sg-layer"></div></div></div>`;
    document.body.appendChild(ov); document.body.classList.add('sg-open');
    st = { rec, docKey, f, ov, page: 1, sigs: [], pdf: null, bytes: null, scale: 1, vp: null };
    ov.querySelector('#sg-cancel').onclick = async () => { if (!st.sigs.length || await confirmDlg('Ohne Speichern schließen?', 'Die gesetzten Unterschriften gehen verloren.', 'Schließen')) close(); };
    ov.querySelector('#sg-prev').onclick = () => show(st.page - 1);
    ov.querySelector('#sg-next').onclick = () => show(st.page + 1);
    ov.querySelector('#sg-done').onclick = finish;
    ov.querySelector('#sg-layer').addEventListener('click', e => { if (e.target.closest('.sg-sig')) return; const r = e.currentTarget.getBoundingClientRect(); pad(e.clientX - r.left, e.clientY - r.top); });
    window.addEventListener('resize', onResize);
    try {
      await libs();
      st.bytes = new Uint8Array(await S.store.download(f));
      st.pdf = await window.pdfjsLib.getDocument({ data: st.bytes.slice(), isEvalSupported: false, disableFontFace: false }).promise;
      await show(1);
    } catch (e) { console.error(e); $('#sg-hint').textContent = 'Dokument konnte nicht geöffnet werden: ' + e.message; }
  }
  function close() { if (!st) return; window.removeEventListener('resize', onResize); st.ov.remove(); document.body.classList.remove('sg-open'); st = null; }
  let rt; function onResize() { clearTimeout(rt); rt = setTimeout(() => st && show(st.page), 200); }

  async function show(n) {
    if (!st || !st.pdf || n < 1 || n > st.pdf.numPages) return;
    st.page = n;
    const page = await st.pdf.getPage(n), wrap = st.ov.querySelector('.sg-scroll');
    const base = page.getViewport({ scale: 1 }), maxW = Math.min(wrap.clientWidth - 24, 1100);
    st.scale = maxW / base.width; st.vp = page.getViewport({ scale: st.scale });
    const dpr = Math.min(window.devicePixelRatio || 1, 2), cv = $('#sg-cv');
    cv.width = Math.floor(st.vp.width * dpr); cv.height = Math.floor(st.vp.height * dpr);
    cv.style.width = st.vp.width + 'px'; cv.style.height = st.vp.height + 'px';
    $('#sg-page').style.width = st.vp.width + 'px'; $('#sg-page').style.height = st.vp.height + 'px';
    await page.render({ canvasContext: cv.getContext('2d'), viewport: page.getViewport({ scale: st.scale * dpr }) }).promise;
    $('#sg-pg').textContent = `Seite ${n} von ${st.pdf.numPages}`;
    $('#sg-prev').disabled = n === 1; $('#sg-next').disabled = n === st.pdf.numPages;
    drawSigs(); hint();
  }
  function hint() {
    const c = st.sigs.length;
    $('#sg-hint').textContent = c ? `${c} Unterschrift(en) gesetzt. Zum Verschieben ziehen, für eine weitere Unterschrift erneut auf die Stelle tippen.` : 'Bitte auf die Stelle tippen, an der unterschrieben werden soll.';
    $('#sg-done').disabled = !c; $('#sg-done').textContent = c ? `Fertig (${c})` : 'Fertig';
  }

  /* Platzierte Unterschriften: in PDF-Punkten gespeichert, damit sie beim Zoomen stimmen */
  function drawSigs() {
    const layer = $('#sg-layer'); layer.innerHTML = '';
    st.sigs.filter(s => s.page === st.page).forEach(s => {
      const el = document.createElement('div'); el.className = 'sg-sig';
      el.style.left = s.x * st.scale + 'px'; el.style.top = s.y * st.scale + 'px'; el.style.width = s.w * st.scale + 'px';
      el.innerHTML = `<img src="${s.png}" alt="Unterschrift ${esc(s.name)}" draggable="false"><span>${esc(s.name)}</span><button type="button" aria-label="Unterschrift entfernen">×</button>`;
      el.querySelector('button').onclick = ev => { ev.stopPropagation(); st.sigs.splice(st.sigs.indexOf(s), 1); drawSigs(); hint(); };
      let start = null;
      el.addEventListener('pointerdown', ev => { if (ev.target.tagName === 'BUTTON') return; ev.preventDefault(); el.setPointerCapture(ev.pointerId); start = { px: ev.clientX, py: ev.clientY, x: s.x, y: s.y }; });
      el.addEventListener('pointermove', ev => { if (!start) return; s.x = Math.max(0, start.x + (ev.clientX - start.px) / st.scale); s.y = Math.max(0, start.y + (ev.clientY - start.py) / st.scale); el.style.left = s.x * st.scale + 'px'; el.style.top = s.y * st.scale + 'px'; });
      el.addEventListener('pointerup', () => { start = null; });
      el.addEventListener('click', ev => ev.stopPropagation());
      layer.appendChild(el);
    });
  }

  /* ---------- Unterschriftsfeld ---------- */
  function defaultName() {
    const d = st.rec.data || {};
    if (st.rec.kind === 'sign') return d.signer || '';
    if (st.rec.typ === 'gmbh' && Array.isArray(d.gf) && d.gf[0]) return [d.gf[0].vorname, d.gf[0].nachname].filter(Boolean).join(' ');
    return [d.titel, d.vorname, d.nachname].filter(Boolean).join(' ');
  }
  function pad(px, py) {
    const used = st.sigs.map(s => s.name);
    const d = st.rec.data || {}, partner = st.rec.kind === 'sign' ? (d.signer2 || '') : [d.p_vorname, d.p_nachname].filter(Boolean).join(' ');
    const sugg = [defaultName(), partner].filter(n => n && !used.includes(n))[0] || '';
    const box = document.createElement('div'); box.className = 'sg-pad'; box.setAttribute('role', 'dialog'); box.setAttribute('aria-label', 'Unterschrift');
    box.innerHTML = `<div class="sg-pad-in"><div class="sg-pad-h">Bitte hier unterschreiben</div>
      <div class="sg-cvw"><canvas id="sg-pc"></canvas><div class="sg-line"></div><span class="sg-x">×</span></div>
      <div class="f"><label for="sg-name">Name der unterschreibenden Person</label><input id="sg-name" value="${esc(sugg)}" autocomplete="off"></div>
      <div class="sg-pad-f"><button type="button" class="btn sm" id="sg-clear">Neu</button><span style="flex:1"></span><button type="button" class="btn sm" id="sg-pcancel">Abbrechen</button><button type="button" class="btn sm primary" id="sg-ok" disabled>Übernehmen</button></div></div>`;
    st.ov.appendChild(box);
    const cv = box.querySelector('#sg-pc'), ctx = cv.getContext('2d'), dpr = Math.min(window.devicePixelRatio || 1, 3);
    const W = cv.parentElement.clientWidth, H = cv.parentElement.clientHeight;
    cv.width = W * dpr; cv.height = H * dpr; ctx.scale(dpr, dpr);
    ctx.lineCap = 'round'; ctx.lineJoin = 'round'; ctx.strokeStyle = '#0b1f4a';
    let drawing = false, last = null, inked = false, minX = 1e9, minY = 1e9, maxX = -1, maxY = -1;
    const pos = e => { const r = cv.getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top, p: e.pressure && e.pointerType === 'pen' ? e.pressure : 0.5 }; };
    const mark = q => { minX = Math.min(minX, q.x); minY = Math.min(minY, q.y); maxX = Math.max(maxX, q.x); maxY = Math.max(maxY, q.y); };
    cv.addEventListener('pointerdown', e => { e.preventDefault(); cv.setPointerCapture(e.pointerId); drawing = true; last = pos(e); mark(last); ctx.beginPath(); ctx.arc(last.x, last.y, 1.2, 0, Math.PI * 2); ctx.fillStyle = ctx.strokeStyle; ctx.fill(); });
    cv.addEventListener('pointermove', e => {
      if (!drawing) return; e.preventDefault();
      const evs = e.getCoalescedEvents ? e.getCoalescedEvents() : [e];
      for (const ev of evs) {
        const q = pos(ev); ctx.lineWidth = 1.6 + q.p * 2.4;
        ctx.beginPath(); ctx.moveTo(last.x, last.y); ctx.quadraticCurveTo(last.x, last.y, (last.x + q.x) / 2, (last.y + q.y) / 2); ctx.lineTo(q.x, q.y); ctx.stroke();
        last = q; mark(q);
      }
      if (!inked) { inked = true; check(); }
    });
    const end = () => { drawing = false; };
    cv.addEventListener('pointerup', end); cv.addEventListener('pointercancel', end); cv.addEventListener('pointerleave', end);
    const name = box.querySelector('#sg-name'), ok = box.querySelector('#sg-ok');
    const check = () => { ok.disabled = !(inked && name.value.trim()); };
    name.addEventListener('input', check);
    box.querySelector('#sg-clear').onclick = () => { ctx.clearRect(0, 0, W, H); inked = false; minX = minY = 1e9; maxX = maxY = -1; check(); };
    box.querySelector('#sg-pcancel').onclick = () => box.remove();
    ok.onclick = () => {
      const pad = 6, x0 = Math.max(0, minX - pad), y0 = Math.max(0, minY - pad), w = Math.min(W, maxX + pad) - x0, h = Math.min(H, maxY + pad) - y0;
      const out = document.createElement('canvas'); out.width = Math.ceil(w * dpr); out.height = Math.ceil(h * dpr);
      out.getContext('2d').drawImage(cv, x0 * dpr, y0 * dpr, w * dpr, h * dpr, 0, 0, out.width, out.height);
      const ratio = h / w; let sw = 150, sh = sw * ratio; if (sh > 55) { sh = 55; sw = sh / ratio; }
      // Tippstelle = linke Unterkante der Unterschrift
      st.sigs.push({ page: st.page, x: px / st.scale, y: Math.max(0, py / st.scale - sh), w: sw, h: sh, png: out.toDataURL('image/png'), name: name.value.trim(), at: now() });
      box.remove(); drawSigs(); hint();
    };
    check();
  }

  /* ---------- Einsetzen und speichern ---------- */
  async function finish() {
    const btn = $('#sg-done'); btn.disabled = true; btn.textContent = 'Speichere …';
    try {
      const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
      let doc;
      try { doc = await PDFDocument.load(st.bytes); }
      catch (e) { throw new Error('Das PDF ist geschützt oder beschädigt und kann nicht unterschrieben werden.'); }
      const font = await doc.embedFont(StandardFonts.Helvetica), pages = doc.getPages(), K = C.kanzlei || {};
      for (const s of st.sigs) {
        const pg = await st.pdf.getPage(s.page), vp1 = pg.getViewport({ scale: 1 });
        // Ansichtskoordinaten (oben links) → PDF-Koordinaten (unten links, inkl. Seitenversatz)
        const [x, yb] = vp1.convertToPdfPoint(s.x, s.y + s.h);
        const img = await doc.embedPng(s.png), page = pages[s.page - 1];
        page.drawImage(img, { x, y: yb, width: s.w, height: s.h });
        const note = winAnsi(`${s.name} · unterschrieben am ${fmt(s.at)} · in Gegenwart von ${S.user.name}, ${K.kurz || K.name || ''}`);
        const size = 6.5, tw = font.widthOfTextAtSize(note, size), pw = page.getWidth();
        const nx = Math.max(4, Math.min(x, pw - tw - 4));
        page.drawText(note, { x: nx, y: Math.max(3, yb - size - 2), size, font, color: rgb(0.25, 0.3, 0.3) });
      }
      doc.setModificationDate(now());
      doc.setProducer('ProTax Mandant');
      const out = await doc.save();
      const k = st.docKey, base = st.f.name.replace(/\.pdf$/i, '').replace(new RegExp('^' + k + '_'), '').replace(/_unterschrieben$/i, '');
      const file = new File([out], `${base}_unterschrieben.pdf`, { type: 'application/pdf' });
      const meta = await S.store.upload(st.rec, k, file);
      const names = [...new Set(st.sigs.map(s => s.name))].join(', ');
      const rec = st.rec, ds = rec.docs[k] = { ...(rec.docs[k] || {}) };
      ds.files = [...(ds.files || []), { ...meta, at: nowIso(), by: S.user.name, signed: { names, at: nowIso(), witness: S.user.name, from: st.f.name } }];
      ds.state = 'datei'; delete rec.open['doc:' + k];
      // Original nach erfolgreicher Ablage der unterschriebenen Kopie entfernen
      let orig = 'entfernt';
      try { orig = await S.store.removeFile(st.f); ds.files = ds.files.filter(x => x !== st.f && !(st.f.id && x.id === st.f.id)); }
      catch (e) { console.warn(e); orig = 'fehler'; }
      touch(rec, `Unterschrieben: ${base} (${names}) in Gegenwart von ${S.user.name}` + (orig === 'fehler' ? '' : ' (Original entfernt)'));
      close();
      toast(orig === 'fehler' ? 'Unterschriebene Kopie gespeichert. Das Original konnte nicht entfernt werden, bitte von Hand löschen.'
        : orig === 'markiert' ? 'Unterschriebene Kopie gespeichert. Original in SharePoint als „ENTFERNT_…“ markiert.'
        : 'Unterschriebene Kopie gespeichert, Original gelöscht', orig === 'fehler' ? 'err' : 'ok');
      if (rec.kind === 'sign') { S.sfilter = rec.status; render(); } else rerenderKeepFocus();
    } catch (e) {
      console.error(e); toast('Speichern fehlgeschlagen: ' + e.message, 'err');
      btn.disabled = false; hint();
    }
  }

  return { open, isPdf };
})();
