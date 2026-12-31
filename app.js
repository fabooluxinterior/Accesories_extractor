(function () {
  const $ = id => document.getElementById(id);
  const drop = $('drop'), fileInput = $('file'), statusEl = $('status'), resultEl = $('result'), dbInfo = $('dbinfo');
  const printBtn = $('printBtn'), againBtn = $('againBtn'), imgPick = $('imgPick'), shell = $('shell');

  let lastMatrix = null;   // the uploaded estimate stays in memory only
  let lastName = '';
  let lastResult = null;
  let pending = null;      // which manual image box is waiting for a file
  const manual = Object.create(null);   // room name -> manually added rows (survive sheet re-syncs)
  const editing = new Set();            // room names currently in "add item" mode
  const edits = Object.create(null);    // room name -> { label, rows: { row index: changed fields } } (survive sheet re-syncs)
  const origTitle = document.title;

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  function setStatus(msg, err) { statusEl.textContent = msg || ''; statusEl.className = err ? 'err' : ''; }

  // ---------- sheet sync status ----------
  function paintSync() {
    const s = FB_sheet.status();
    if (!s.configured) { dbInfo.textContent = 'Setup needed: add API key in settings.js'; dbInfo.style.color = '#f87171'; return; }
    if (!s.ok) { dbInfo.textContent = s.error || 'Loading sheet…'; dbInfo.style.color = s.error ? '#f87171' : ''; return; }
    const ago = s.lastCheck ? Math.max(0, Math.round((Date.now() - s.lastCheck) / 1000)) + 's ago' : 'saved copy';
    dbInfo.textContent = `Sheet synced ${ago} · ${s.items} accessories` + (s.error ? ' · ' + s.error : '');
    dbInfo.style.color = s.error ? '#f87171' : '';
  }

  // ---------- extraction (instant, all local) ----------
  function extract(reason) {
    if (!lastMatrix) return;
    const s = FB_sheet.status();
    if (!s.ok) { setStatus(s.error || 'Loading sheet data…', !!s.error); return; }
    const t0 = performance.now();
    try {
      lastResult = FB_extractor.processEstimate(lastMatrix, FB_sheet.getDatabase().catalog, lastName);
      render();
      const ms = Math.round(performance.now() - t0);
      const um = missingItems().length;
      setStatus((reason === 'sheet' ? `Sheet changed: results updated automatically (${ms} ms)` : `Done in ${ms} ms`)
        + (um ? ` · ⚠ ${um} item${um === 1 ? '' : 's'} not found in the database` : ''), !!um);
    } catch (e) {
      lastResult = null;
      render();
      setStatus(e.message, true);
    }
  }

  async function handleFile(file) {
    setStatus('Reading…');
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellFormula: false, cellHTML: false, cellStyles: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      lastMatrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
      lastName = file.name.replace(/\.[^.]+$/, '');
      for (const k in manual) delete manual[k];   // a new estimate starts clean
      for (const k in edits) delete edits[k];
      cell = null;
      editing.clear();
      extract('upload');
      FB_sheet.refresh();
    } catch (e) {
      setStatus('Could not read that file: ' + e.message, true);
    }
  }

  // ---------- rendering ----------
  function picture(img) {
    if (!img) return '';
    return `<img class="sw" loading="lazy" referrerpolicy="no-referrer" src="${esc(img)}" alt="" onerror="this.replaceWith(Object.assign(document.createElement('div'),{className:'sw'}))">`;
  }

  // ---------- edits on extracted rows (the estimate and the sheet are never changed) ----------
  const editOf = room => edits[room.name] || (edits[room.name] = { rows: {} });
  const labelOf = room => { const e = edits[room.name]; return (e && e.label && e.label.trim()) || room.name; };
  const original = r => ({ item: r.item, spec: r.spec, qty: String(r.qty), img: r.image });

  // Extracted rows with the user's edits applied. A renamed item is no longer flagged as missing.
  function rowsOf(room) {
    const er = (edits[room.name] || { rows: {} }).rows;
    return room.rows.map((r, i) => {
      const e = er[i] || {};
      return { ...original(r), ...e, key: 'x' + i, missing: !r.matched && !('item' in e) };
    });
  }

  function missingItems() {
    const seen = new Map();
    lastResult.rooms.forEach(room => rowsOf(room).forEach(r => {
      if (!r.missing) return;
      const k = r.item.toLowerCase();
      if (!seen.has(k)) seen.set(k, { name: r.item, rooms: [] });
      const e = seen.get(k), label = labelOf(room);
      if (!e.rooms.includes(label)) e.rooms.push(label);
    }));
    return [...seen.values()];
  }

  // key: "x3" = 4th extracted row, "m0" = 1st manual row
  function setField(room, key, f, value) {
    const i = +key.slice(1);
    if (key[0] === 'm') { const m = manual[room.name] && manual[room.name][i]; if (m) m[f] = value; return; }
    if (!room.rows[i]) return;
    const rows = editOf(room).rows, e = rows[i] || (rows[i] = {});
    if (value === original(room.rows[i])[f]) delete e[f]; else e[f] = value;   // typed back to the original: no edit
    if (!Object.keys(e).length) delete rows[i];
  }

  // ---------- one-detail editing: a pencil beside every detail ----------
  let cell = null;          // the detail being edited: { name: room, key: row ('' = room name), f: field, prev: value before }
  let cellClosed = false;   // closed by a click elsewhere, page not redrawn yet
  const NAMES = { label: 'room name', item: 'item name', spec: 'specification', qty: 'quantity', img: 'image' };
  const isCell = (name, key, f) => !!cell && cell.name === name && cell.key === key && cell.f === f;
  const pencil = f => `<button class="pen no-print" data-act="cell" data-edit="${f}" title="Edit ${NAMES[f]}" aria-label="Edit ${NAMES[f]}"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 3a2.83 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg></button>`;
  const cellInput = (f, v) => `<div class="cell-on">${f === 'spec'
    ? `<textarea class="inp" data-f="spec" aria-label="Specification" rows="${Math.min(8, Math.max(2, String(v).split('\n').length))}">${esc(v)}</textarea>`
    : `<input class="inp${f === 'qty' ? '' : ' b'}" data-f="${f}" aria-label="${NAMES[f]}" value="${esc(v)}">`}<button class="cell-ok" data-act="cellok" title="Save" aria-label="Save">✓</button></div>`;

  const viewRow = (r, name) => {
    const td = (f, cls, html) => `<td class="${cls}">${isCell(name, r.key, f) ? cellInput(f, r[f]) : `<div class="cell"><div class="cell-v">${html}</div>${pencil(f)}</div>`}</td>`;
    return `<tr data-k="${r.key}">${
      td('item', 'prod', r.missing ? `<div class="fin-name miss">${esc(r.item)}</div><div class="miss-note">⚠ Not found in database</div>` : esc(r.item))}${
      td('spec', '', `<div class="spec">${esc(r.spec)}</div>`)}${
      td('qty', 'qty', esc(r.qty))}${
      td('img', 'pic', picture(r.img))}</tr>`;
  };

  function openCell(room, key, f) {
    const row = key ? allRows(room).find(r => r.key === key) : null;
    cell = { name: room.name, key, f, prev: key ? row[f] : labelOf(room) };
    render();
    const n = resultEl.querySelector('.cell-on [data-f]');
    if (n) { n.focus(); n.setSelectionRange(n.value.length, n.value.length); }
  }
  // Values are stored while typing, so closing keeps them; cancel puts the previous value back.
  function closeCell(cancel) {
    if (!cell) return;
    const c = cell, ri = lastResult.rooms.findIndex(r => r.name === c.name);
    cell = null;
    if (cancel) { if (c.key) setField(lastResult.rooms[ri], c.key, c.f, c.prev); else setLabel(lastResult.rooms[ri], c.prev); }
    render();
    const b = resultEl.querySelector(`.room[data-room="${ri}"] ${c.key ? `tr[data-k="${c.key}"]` : '.room-head'} [data-edit="${c.f}"]`);
    if (b) b.focus({ preventScroll: true });
  }
  function setLabel(room, v) { const ed = editOf(room); if (v === room.name) delete ed.label; else ed.label = v; }
  const allRows = room => rowsOf(room).concat((manual[room.name] || []).map((r, i) => ({ ...r, key: 'm' + i })));

  function imgBox(img) {
    return `<div class="imgbox" data-act="pick" title="Change image">${img ? `<img referrerpolicy="no-referrer" src="${esc(img)}" alt=""><span class="rm" data-act="imgrm" title="Remove image">✕</span>` : '+ Image'}</div>`;
  }
  const editRow = r => `<tr data-k="${r.key}">
    <td><input class="inp b" data-f="item" aria-label="Item name" value="${esc(r.item)}" placeholder="New Item"><button class="btn-del" data-act="del">Delete Row</button></td>
    <td><textarea class="inp" data-f="spec" aria-label="Specification" rows="${Math.min(8, Math.max(2, String(r.spec).split('\n').length))}" placeholder="Specification">${esc(r.spec)}</textarea></td>
    <td><input class="inp" data-f="qty" aria-label="Quantity" value="${esc(r.qty)}" placeholder="1"></td>
    <td>${imgBox(r.img)}</td></tr>`;

  // A sheet re-sync redraws the page: put the cursor back where the user was typing.
  function keepFocus(draw) {
    const a = document.activeElement;
    let sel = '', s0, s1;
    if (a && a.dataset && a.dataset.f && resultEl.contains(a)) {
      const tr = a.closest('tr');
      sel = `.room[data-room="${a.closest('.room').dataset.room}"] ${tr ? `tr[data-k="${tr.dataset.k}"] ` : ''}[data-f="${a.dataset.f}"]`;
      s0 = a.selectionStart; s1 = a.selectionEnd;
    }
    draw();
    const n = sel && resultEl.querySelector(sel);
    if (n) { n.focus({ preventScroll: true }); n.setSelectionRange(s0, s1); }
  }

  function render() { cellClosed = false; keepFocus(draw); }

  function draw() {
    const has = !!(lastResult && lastResult.rooms.length);
    shell.classList.toggle('has-results', !!lastMatrix && !!lastResult);
    printBtn.hidden = !has;
    againBtn.hidden = !lastMatrix;
    if (!lastResult) { resultEl.innerHTML = ''; return; }
    if (!has) { resultEl.innerHTML = '<p style="color:var(--muted);margin-top:24px">No accessories found in this estimate.</p>'; return; }

    const um = missingItems();
    const banner = um.length ? `<div class="warn no-print"><b>⚠ ${um.length} item${um.length === 1 ? '' : 's'} in this estimate ${um.length === 1 ? 'is' : 'are'} not in the database</b>
      <span>They are highlighted in red below. Add ${um.length === 1 ? 'it' : 'them'} to the masterdata sheet and this page updates by itself within a minute.</span>
      <ul>${um.map(u => `<li><b>${esc(u.name)}</b> <small>${esc(u.rooms.join(', '))}</small></li>`).join('')}</ul></div>` : '';
    resultEl.innerHTML = banner + lastResult.rooms.map((room, ri) => {
      const isEd = editing.has(room.name);
      const all = allRows(room);
      const e = edits[room.name];
      return `<section class="room" data-room="${ri}">
        <div class="room-head">${isCell(room.name, '', 'label') ? cellInput('label', e && 'label' in e ? e.label : room.name) : `<div class="cell"><div class="cell-v">${esc(labelOf(room))}</div>${pencil('label')}</div>`}</div>
        <table>
          <colgroup><col class="c-item"><col class="c-spec"><col class="c-qty"><col class="c-img"></colgroup>
          <thead><tr><th>Item Name</th><th>Specification</th><th>Qty</th><th>Image</th></tr></thead>
          <tbody>${all.map(r => isEd && r.key[0] === 'm' ? editRow(r) : viewRow(r, room.name)).join('')}</tbody>
        </table>
        <div class="actions no-print"><button class="btn-pill" data-act="add">+ Add Manual Item</button>${isEd ? '<button class="btn-done" data-act="done">Done</button>' : ''}</div>
      </section>`;
    }).join('');
  }

  // ---------- manual items ----------
  const blank = () => ({ item: '', spec: '', qty: '', img: '' });
  const isEmptyRow = r => !(r.item || r.spec || r.qty || r.img);

  function finishEditing(name) {
    manual[name] = (manual[name] || []).filter(r => !isEmptyRow(r));
    editing.delete(name);
  }
  function finishAll() { cell = null; [...editing].forEach(finishEditing); }

  function roomOf(el) {
    const sec = el.closest('.room');
    return sec && lastResult ? lastResult.rooms[+sec.dataset.room] : null;
  }

  function readImage(file) {
    return new Promise(resolve => {
      const fr = new FileReader();
      fr.onload = () => {
        const im = new Image();
        im.onload = () => {
          const max = 260, k = Math.min(1, max / Math.max(im.width, im.height));
          const c = document.createElement('canvas');
          c.width = Math.round(im.width * k); c.height = Math.round(im.height * k);
          c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
          resolve(c.toDataURL('image/jpeg', 0.88));
        };
        im.onerror = () => resolve('');
        im.src = fr.result;
      };
      fr.onerror = () => resolve('');
      fr.readAsDataURL(file);
    });
  }

  resultEl.addEventListener('click', e => {
    const el = e.target.closest('[data-act]');
    const room = el && roomOf(el);
    if (!room) return;
    const list = manual[room.name] || (manual[room.name] = []);
    const tr = el.closest('tr');
    const key = tr ? tr.dataset.k : '';

    switch (el.dataset.act) {
      case 'add': {
        const sec = el.closest('.room');
        list.push(blank());
        editing.add(room.name);
        render();
        const rows = resultEl.querySelectorAll(`.room[data-room="${sec.dataset.room}"] tr[data-k^="m"] [data-f="item"]`);
        if (rows.length) rows[rows.length - 1].focus();
        break;
      }
      case 'done': finishEditing(room.name); render(); break;
      case 'cell':
        if (el.dataset.edit === 'img') { pending = { room, key }; imgPick.click(); if (cellClosed) render(); }
        else openCell(room, key, el.dataset.edit);
        break;
      case 'cellok': closeCell(); break;
      case 'del':
        list.splice(+key.slice(1), 1);
        render(); break;
      case 'pick': pending = { room, key }; imgPick.click(); break;
      case 'imgrm': e.stopPropagation(); setField(room, key, 'img', ''); render(); break;
    }
  });

  resultEl.addEventListener('input', e => {
    const f = e.target.dataset && e.target.dataset.f;
    if (!f || e.target.type === 'file') return;
    const room = roomOf(e.target);
    const tr = e.target.closest('tr');
    if (!room) return;
    if (f === 'label') {
      setLabel(room, e.target.value);
    } else if (tr) setField(room, tr.dataset.k, f, e.target.value);
  });

  resultEl.addEventListener('keydown', e => {
    if (!cell || !e.target.closest('.cell-on') || e.isComposing) return;
    if (e.key === 'Escape') { e.preventDefault(); closeCell(true); }
    else if (e.key === 'Enter' && e.target.dataset.f && (cell.f !== 'spec' || e.ctrlKey || e.metaKey)) { e.preventDefault(); closeCell(); }
    else if (e.key === 'Tab') closeCell();   // focus is on the pencil again, Tab moves on from there
  });
  // Clicking anywhere else saves. Close first, redraw last, so the clicked button still gets its click.
  document.addEventListener('click', e => { if (cell && !e.target.closest('.cell-on')) { cell = null; cellClosed = true; } }, true);
  document.addEventListener('click', () => { if (cellClosed) render(); });

  imgPick.addEventListener('change', async () => {
    const file = imgPick.files[0];
    imgPick.value = '';
    if (!file || !pending) return;
    const target = pending;
    pending = null;
    const data = await readImage(file);
    if (!data || !lastResult || !lastResult.rooms.some(r => r.name === target.room.name)) return;
    setField(target.room, target.key, 'img', data);
    render();
  });

  // ---------- PDF: built in the page, always A4 landscape, downloaded directly ----------
  function pdfRooms() {
    return lastResult.rooms.map(room => {
      const rows = rowsOf(room);
      (manual[room.name] || []).forEach(m => {
        if (isEmptyRow(m)) return;
        rows.push({ item: m.item, spec: m.spec, qty: m.qty, img: m.img, missing: false });
      });
      return { name: labelOf(room), rows };
    });
  }

  printBtn.addEventListener('click', async () => {
    if (!lastResult) return;
    finishAll();
    render();
    const title = (lastResult.name || 'Accessories').replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'Accessories';
    printBtn.disabled = true;
    setStatus('Preparing PDF…');
    try {
      const out = await FB_pdf.create(pdfRooms(), { title });
      FB_pdf.download(out.blob, title + '.pdf');
      setStatus(out.missing
        ? `PDF downloaded (A4 landscape), but ${out.missing} image(s) could not be added because the image host blocked them. They show as empty dotted boxes.`
        : `PDF downloaded: ${title}.pdf (A4 landscape, ${out.pages} page${out.pages === 1 ? '' : 's'})`, !!out.missing);
    } catch (e) {
      console.error(e);
      setStatus('Could not build the PDF directly (' + e.message + '). Opening the browser print dialog instead: choose A4, Landscape, and turn off Headers and footers.', true);
      document.title = title;
      setTimeout(() => window.print(), 50);
    } finally {
      printBtn.disabled = false;
    }
  });
  window.addEventListener('afterprint', () => { document.title = origTitle; });

  // ---------- wiring ----------
  drop.addEventListener('click', () => fileInput.click());
  againBtn.addEventListener('click', () => fileInput.click());
  ['dragenter', 'dragover'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  document.addEventListener('drop', e => { const f = e.dataTransfer && e.dataTransfer.files[0]; if (f && /\.(xlsx|xls|xlsm)$/i.test(f.name)) handleFile(f); });
  fileInput.addEventListener('change', () => { if (fileInput.files[0]) handleFile(fileInput.files[0]); fileInput.value = ''; });
  $('syncBtn').addEventListener('click', () => { dbInfo.textContent = 'Syncing…'; FB_sheet.refresh({ force: true }); });

  FB_sheet.onChange((s, changed) => {
    paintSync();
    if (changed && lastMatrix) extract('sheet');
  });
  setInterval(paintSync, 1000);
  paintSync();
  render();
  FB_sheet.start();
})();
