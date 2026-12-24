// Het scherm Lijstjes. Elk lijstje is een markdown-bestand in een map van je OneDrive.
//
// Wijzigingen staan meteen op het scherm en gaan daarna op de achtergrond naar OneDrive. Ze wachten in
// een rij (ops) die op het toestel bewaard blijft, dus zonder verbinding raakt er niets kwijt. Vlak voor
// het schrijven haalt de app de nieuwste versie op, zodat wijzigingen uit Obsidian niet verdwijnen.
(function () {
  'use strict';

  const Md = window.LijstMd;
  const $ = (id) => document.getElementById(id);
  const ARCHIVE = 'Archief';
  const POLL = 30000;

  let ctx = null;          // hulpfuncties uit app.js
  let files = new Map();   // id -> { id, name, etag, text }
  let archive = null;      // zelfde vorm, of null als het archief nog niet bestaat
  let ops = [];            // wijzigingen die nog naar OneDrive moeten
  let cur = '';            // id van het open lijstje
  let mode = 'list';       // 'list' of 'archive'
  let loaded = false;      // is de map minstens één keer gelezen?
  let started = false;
  let failure = '';
  let holdUntil = 0;
  let holdTimer = null;
  let dragging = false;
  let rowsMoved = false;   // slepen verandert de volgorde op het scherm al voordat wij tekenen
  let lastPicture = null;
  let menuMoved = false;
  let lastMenu = null;
  let shown = 100;

  // ---------- hulpjes ----------
  const pad = (n) => String(n).padStart(2, '0');
  const dayOf = (d) => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const today = () => dayOf(new Date());
  // De dag die een aantal dagen, weken of maanden later valt. Bestaat de 31e niet, dan de laatste van de maand.
  function later(iso, unit, n) {
    const [y, m, d] = iso.split('-').map(Number);
    if (unit !== 'month') return dayOf(new Date(y, m - 1, d + n * (unit === 'week' ? 7 : 1)));
    return dayOf(new Date(y, m - 1 + n, Math.min(d, new Date(y, m + n, 0).getDate())));
  }
  const newId = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
  const byName = (a, b) => a.name.localeCompare(b.name, 'nl', { sensitivity: 'base', numeric: true });
  // Eigen volgorde eerst; lijsten die daar nog niet in staan, komen op alfabet achteraan.
  function allLists() {
    const order = ctx.settings.listOrder.split(',');
    const place = (f) => { const i = order.indexOf(f.id); return i < 0 ? order.length : i; };
    return [...files.values()].sort((a, b) => place(a) - place(b) || byName(a, b));
  }
  const lists = () => allLists().filter((f) => !docOf(f.id).archived);
  const archivedLists = () => allLists().filter((f) => docOf(f.id).archived);
  const countText = (n) => (n === 1 ? '1 open taak' : n + ' open taken');
  const folder = () => ctx.settings.listsId;
  const itemPath = (id) => '/me/drive/items/' + encodeURIComponent(id);

  function make(tag, className, text) {
    const el = document.createElement(tag);
    if (className) el.className = className;
    if (text != null) el.textContent = text;
    return el;
  }
  function icon(path) {
    const holder = document.createElement('template');
    holder.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true">' + path + '</svg>';
    return holder.content.firstChild;
  }
  const CHECK = '<path d="m5 12 5 5 9-10"/>';
  const BOX = '<path d="M3 4h18v5H3zM5 9v11h14V9M10 13h4"/>';
  const BIN = '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5"/>';
  const CALENDAR = '<path d="M4 5h16v15H4zM4 10h16M8 3v4M16 3v4"/>';
  const REPEAT = '<path d="m17 2 4 4-4 4M3 11V9a3 3 0 0 1 3-3h15M7 22l-4-4 4-4M21 13v2a3 3 0 0 1-3 3H3"/>';
  const GRIP = '<g fill="currentColor" stroke="none"><circle cx="9" cy="6" r="1.7"/><circle cx="15" cy="6" r="1.7"/><circle cx="9" cy="12" r="1.7"/><circle cx="15" cy="12" r="1.7"/><circle cx="9" cy="18" r="1.7"/><circle cx="15" cy="18" r="1.7"/></g>';

  // ---------- melding onderin ----------
  let toastTimer = null;
  function toast(text, undo) {
    $('toastText').textContent = text;
    $('toastUndo').hidden = !undo;
    $('toastUndo').onclick = () => { $('toast').hidden = true; undo(); };
    $('toast').hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { $('toast').hidden = true; }, undo ? 7000 : 4500);
  }

  // ---------- ping ----------
  let audio = null;
  function ping() {
    if (!ctx.settings.sound) return;
    try {
      audio = audio || new (window.AudioContext || window.webkitAudioContext)();
      audio.resume();
      const start = audio.currentTime + 0.01;
      for (const [freq, at, volume, length] of [[1318.5, 0, 0.22, 0.5], [1975.5, 0.075, 0.26, 0.9], [3951, 0.075, 0.05, 0.5]]) {
        const osc = audio.createOscillator();
        const gain = audio.createGain();
        osc.frequency.value = freq;
        gain.gain.setValueAtTime(0, start + at);
        gain.gain.linearRampToValueAtTime(volume, start + at + 0.006);
        gain.gain.exponentialRampToValueAtTime(0.0001, start + at + length);
        osc.connect(gain).connect(audio.destination);
        osc.start(start + at);
        osc.stop(start + at + length + 0.05);
      }
    } catch { /* geen geluid */ }
  }

  // ---------- bewaren op het toestel ----------
  const cacheKey = () => ctx.userKey('lists');
  function saveCache() {
    ctx.store.set(cacheKey(), JSON.stringify({ folder: folder(), files: [...files.values()], archive, ops }));
  }
  function loadCache() {
    files = new Map(); archive = null; ops = []; loaded = false; failure = ''; mode = 'list';
    cur = ctx.store.get(ctx.userKey('lastList'), '');
    try {
      const saved = JSON.parse(ctx.store.get(cacheKey(), 'null'));
      if (saved && folder() && saved.folder === folder()) {
        files = new Map(saved.files.map((f) => [f.id, f]));
        archive = saved.archive;
        ops = saved.ops;
        loaded = files.size > 0;
      }
    } catch { /* onleesbaar: opnieuw ophalen */ }
  }

  // ---------- weergave = bestand + wijzigingen die nog onderweg zijn ----------
  function docOf(id) {
    const isArchive = id === 'archive';
    const file = isArchive ? archive : files.get(id);
    const doc = Md.parse(file ? file.text : '', isArchive);
    for (const op of ops) if (op.file === id) Md.apply(doc, op);
    return doc;
  }
  // Een herhalende taak die al is afgevinkt, staat klaar voor de volgende keer en is tot die dag om 00:00 verborgen.
  const isWaiting = (t) => !t.done && !!t.start && t.start > today();
  const openTasks = (doc) => Md.tasks(doc).filter((t) => !t.done && !isWaiting(t));
  // Wat er verandert aan een herhalende taak die op deze dag is afgevinkt. Een week of maand met een datum
  // houdt het ritme van die datum aan; gemiste keren slaat hij over.
  function nextTime(t, day) {
    let start = later(day, t.repeat, 1);
    if (t.planned && t.repeat !== 'day') {
      let n = 1;
      do start = later(t.planned, t.repeat, n++); while (start <= day);
    }
    return { start, planned: t.planned ? start : null, time: t.time || null };
  }
  const EVERY = { day: 'Elke dag', week: 'Elke week', month: 'Elke maand' };
  const longDate = (iso, options) => new Date(iso + 'T12:00').toLocaleDateString('nl-NL', options || { day: 'numeric', month: 'long' });
  const whenBack = (iso) => (iso === later(today(), 'day', 1) ? 'morgen' : 'op ' + longDate(iso));
  const twinOf = (doc, t) => Md.tasks(doc).find((o) => !o.done && o.repeat && o.title === t.title);
  const plain = (t) => ({
    title: t.title, note: t.note || '', created: t.created || null, planned: t.planned || null,
    time: t.time || null, done: !!t.done, completed: t.completed || null, list: t.list || null,
    repeat: t.repeat || null, start: t.start || null, agenda: t.agenda || null
  });

  // Eén handeling kan uit meer stappen bestaan (eerst in het archief, dan uit de lijst). Elke stap wacht
  // op de vorige, zodat een taak bij een storing hooguit dubbel staat en nooit verdwijnt.
  function change(...steps) {
    let previous = null;
    for (const step of steps) {
      const op = Object.assign({ id: newId(), needs: previous }, step);
      ops.push(op);
      previous = op.id;
    }
    saveCache();
    render();
    flush();
  }

  // ---------- OneDrive ----------
  let chain = Promise.resolve();
  function locked(work) {
    const run = chain.then(work);
    chain = run.catch(() => { /* de aanroeper handelt de fout af */ });
    return run;
  }

  async function download(item) {
    const url = item['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('OneDrive gaf geen toegang tot ' + item.name);
    const response = await fetch(url, { cache: 'no-store' });
    if (!response.ok) { const e = new Error('HTTP ' + response.status); e.status = response.status; throw e; }
    return response.text();
  }

  async function children(token) {
    const items = [];
    let url = itemPath(folder()) + '/children?$top=200';
    while (url) {
      const page = await ctx.graph('GET', url, token);
      items.push(...page.value);
      url = page['@odata.nextLink'] || null;
    }
    return items.filter((i) => i.file && /\.md$/i.test(i.name) && !(i.size > 1e6));
  }
  const baseName = (item) => item.name.replace(/\.md$/i, '');
  const isArchiveItem = (item) => baseName(item).toLowerCase() === ARCHIVE.toLowerCase();

  async function sync() {
    const token = await ctx.silentToken();
    const items = await children(token);
    const next = new Map();
    const todo = [];
    let nextArchive = null;
    for (const item of items) {
      const isArchive = isArchiveItem(item);
      const known = isArchive ? archive : files.get(item.id);
      const file = { id: item.id, name: baseName(item), etag: item.eTag, changed: item.lastModifiedDateTime, text: known ? known.text : '' };
      if (isArchive) nextArchive = file; else next.set(item.id, file);
      if (!known || known.id !== item.id || known.etag !== item.eTag) todo.push([file, item]);
    }
    todo.sort((a, b) => (b[0].id === cur) - (a[0].id === cur));
    const workers = Array.from({ length: 4 }, async () => {
      while (todo.length) { const [file, item] = todo.shift(); file.text = await download(item); }
    });
    await Promise.all(workers);
    files = next;
    archive = nextArchive;
    ops = ops.filter((op) => op.file === 'archive' || files.has(op.file));
    loaded = true;
    failure = '';
    saveCache();
  }

  let syncing = false;
  async function refresh() {
    if (!started || !folder() || syncing || !ctx.account()) return;
    syncing = true;
    try {
      await locked(sync);
      sweep();
    } catch (e) {
      if (ctx.isNetworkError(e)) failure = 'Geen verbinding';
      else if (e.status === 404) failure = 'De map met lijstjes bestaat niet meer. Kies hem opnieuw bij Instellingen.';
      else if (e.interaction) failure = 'Je sessie is verlopen. Open de app opnieuw.';
      else failure = 'Laden is niet gelukt: ' + (e.errorMessage || e.message);
    } finally {
      syncing = false;
      render();
    }
    flush();
  }

  // Taken die je in Obsidian hebt afgevinkt, verhuizen naar het archief. Alleen in een bestand dat echt
  // een lijstje is; een gewone notitie met vinkjes blijft zoals hij is.
  function sweep() {
    if (ops.length || !files.has(cur)) return;
    const doc = docOf(cur);
    const done = Md.tasks(doc).filter((t) => t.done);
    if (!done.length || !Md.isPureList(doc)) return;
    const { name, changed } = files.get(cur);
    // Zonder ✅ is de laatste wijziging van het bestand de beste schatting van de dag.
    const dayDone = (t) => t.completed || (changed ? dayOf(new Date(changed)) : today());
    const moved = done.map((t) => Object.assign(plain(t), { completed: dayDone(t), list: name, start: null }));
    // Herhalende taken komen terug. De plugin Tasks zet zelf al een nieuwe neer; dan komt er geen tweede bij.
    const again = new Map();
    for (const t of done.filter((d) => d.repeat)) {
      if (!again.has(t.title) || dayDone(t) > dayDone(again.get(t.title))) again.set(t.title, t);
    }
    let added = 0;
    const next = [...again.values()].map((t) => {
      const twin = twinOf(doc, t);
      const set = nextTime(t, dayDone(t));
      if (!twin) {
        const all = Md.tasks(doc);
        const position = all.slice(0, all.indexOf(t)).filter((o) => !o.done).length + added++; // op zijn oude plek
        return { file: cur, type: 'add', tasks: [Object.assign(plain(t), set, { done: false, completed: null })], position };
      }
      return twin.start && twin.start >= set.start ? null : { file: cur, type: 'edit', ref: Md.ref(doc, twin), set };
    }).filter(Boolean);
    change({ file: 'archive', type: 'add', tasks: moved, position: 0 },
      ...done.map((t) => ({ file: cur, type: 'remove', ref: Md.ref(doc, t) })).reverse(), ...next);
  }

  async function commit(id, batch) {
    for (let attempt = 0; attempt < 5; attempt++) {
      const token = await ctx.getToken(false);
      let file = id === 'archive' ? archive : files.get(id);
      if (!file && id === 'archive') {
        const item = (await children(token)).find(isArchiveItem);
        if (item) file = archive = { id: item.id, name: ARCHIVE, etag: item.eTag, text: await download(item) };
      } else if (!file) {
        const gone = new Error('Lijst bestaat niet meer'); gone.status = 404; throw gone;
      } else {
        let item;
        try { item = await ctx.graph('GET', itemPath(file.id), token); }
        catch (e) {
          if (e.status !== 404 || id !== 'archive') throw e;
          archive = null; // het archief is weggegooid: maak een nieuw bestand
          continue;
        }
        if (item.eTag !== file.etag) { file.text = await download(item); file.etag = item.eTag; }
      }
      const doc = Md.parse(file ? file.text : '# ' + ARCHIVE + '\n', id === 'archive');
      let missed = 0;
      for (const op of batch) if (!Md.apply(doc, op)) missed++;
      const text = Md.serialize(doc);
      try {
        if (!file) {
          const item = await ctx.graph('PUT', itemPath(folder()) + ':/' + ARCHIVE + '.md:/content?@microsoft.graph.conflictBehavior=fail',
            token, text, 'text/plain');
          archive = { id: item.id, name: ARCHIVE, etag: item.eTag, text };
        } else if (text !== file.text) {
          const item = await ctx.graph('PUT', itemPath(file.id) + '/content', token, text, 'text/plain', { 'If-Match': file.etag });
          file.text = text;
          file.etag = item.eTag;
        }
      } catch (e) {
        // Intussen door iets anders gewijzigd: opnieuw ophalen en de wijziging daarop toepassen.
        if (e.status === 412 || e.status === 409) continue;
        throw e;
      }
      if (missed) toast('Een taak was intussen ergens anders gewijzigd. Kijk even of alles klopt.');
      return;
    }
    const busy = new Error('OneDrive is bezet'); busy.status = 503; throw busy;
  }

  function nextBatch() {
    const id = ops[0].file;
    const waiting = new Set(ops.map((o) => o.id));
    const batch = [];
    for (const op of ops) {
      if (op.file !== id) continue;
      if (op.needs && waiting.has(op.needs) && !batch.some((b) => b.id === op.needs)) break;
      batch.push(op);
    }
    return [id, batch];
  }

  // Haalt wijzigingen uit de rij, samen met alles wat erop wachtte.
  function drop(batch) {
    const gone = new Set(batch.map((o) => o.id));
    ops = ops.filter((o) => { if (gone.has(o.id) || gone.has(o.needs)) { gone.add(o.id); return false; } return true; });
  }

  let flushing = false;
  let retryTimer = null;
  async function flush() {
    if (flushing || !ops.length || !ctx.account()) return;
    flushing = true;
    clearTimeout(retryTimer);
    renderState();
    try {
      while (ops.length) {
        await locked(async () => {
          if (!ops.length) return;
          const [id, batch] = nextBatch();
          try {
            await commit(id, batch);
          } catch (e) {
            const temporary = ctx.isNetworkError(e) || !e.status || [401, 408, 423, 429].includes(e.status) || e.status >= 500;
            if (temporary) throw e;
            drop(batch);
            saveCache();
            toast(e.status === 404 ? 'Dit lijstje bestaat niet meer in OneDrive.' : 'Opslaan is niet gelukt: ' + e.message);
            return;
          }
          ops = ops.filter((o) => !batch.includes(o));
          saveCache();
        });
      }
      failure = '';
    } catch (e) {
      failure = ctx.isNetworkError(e) ? 'Geen verbinding' : 'OneDrive reageert niet';
      retryTimer = setTimeout(flush, 10000);
    } finally {
      flushing = false;
      render();
    }
  }

  // ---------- tekenen ----------
  function planText(t) {
    if (!t.planned) return null;
    const [y, m, d] = t.planned.split('-').map(Number);
    const day = new Date(y, m - 1, d);
    if (isNaN(day)) return null;
    const now = new Date();
    const diff = Math.round((day - new Date(now.getFullYear(), now.getMonth(), now.getDate())) / 864e5);
    const [h, min] = (t.time || '23:59').split(':').map(Number);
    const label = diff === 0 ? 'Vandaag' : diff === 1 ? 'Morgen' : diff === -1 ? 'Gisteren'
      : day.toLocaleDateString('nl-NL', Object.assign({ weekday: 'short', day: 'numeric', month: 'short' }, y !== now.getFullYear() && { year: 'numeric' }));
    return { text: label + (t.time ? ' ' + t.time : ''), late: new Date(y, m - 1, d, h, min) < now };
  }

  // Een icoontje achter de taaknaam. De uitleg is er voor schermlezers en als je de muis erboven houdt.
  function sign(path, label, className) {
    const el = make('span', className);
    el.title = label;
    el.setAttribute('role', 'img');
    el.setAttribute('aria-label', label);
    el.append(icon(path));
    return el;
  }

  function row(doc, t, number) {
    const li = make('li');
    const r = Md.ref(doc, t);
    const title = t.title || '(zonder naam)';
    const check = make('button', 'tickbox');
    check.setAttribute('aria-label', 'Afvinken: ' + title);
    const ring = make('i', '', doc.ordered ? String(number) : '');
    ring.append(icon(CHECK));
    check.append(ring);
    check.onclick = () => finish(li, r);
    const body = make('button', 'taskbody');
    const line = make('span', 'line');
    line.append(make('span', 't', title));
    const plan = planText(t);
    if (plan) line.append(sign(CALENDAR, (plan.late ? 'Verlopen: ' : 'Gepland: ') + plan.text, plan.late ? 'sign late' : 'sign'));
    if (t.repeat) line.append(sign(REPEAT, EVERY[t.repeat], 'sign'));
    body.append(line);
    if (t.note) body.append(make('span', 'd', t.note));
    body.onclick = () => openTask(r);
    const grip = make('button', 'grip');
    grip.append(icon(GRIP));
    grip.setAttribute('aria-label', 'Verplaats ' + title + ', met slepen of pijltjestoetsen');
    grip.onkeydown = (e) => {
      const step = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
      if (step) { e.preventDefault(); shift(number - 1, number - 1 + step); }
    };
    li.append(check, body, grip);
    return li;
  }

  function renderState() {
    if (!ctx) return;
    const waiting = ops.length > 0;
    $('syncState').textContent = failure
      ? failure + (waiting ? '. Je wijzigingen blijven bewaard en worden later opgeslagen.' : '')
      : '';
    $('syncState').classList.toggle('err', !!failure);
  }

  function render() {
    if (!started || dragging) return;
    const wait = holdUntil - Date.now();
    if (wait > 0) { clearTimeout(holdTimer); holdTimer = setTimeout(render, wait); renderState(); return; }

    const all = lists();
    if (all.length && !all.some((f) => f.id === cur)) cur = all[0].id;
    const file = all.find((f) => f.id === cur);
    const isArchive = mode === 'archive';
    const doc = file ? docOf(cur) : null;
    const open = doc ? openTasks(doc) : [];

    $('listTitle').textContent = isArchive ? ARCHIVE : file ? file.name : 'Lijstjes';
    $('listEdit').hidden = isArchive || !file;
    $('listPick').disabled = !folder() || isArchive; // uit het archief ga je terug met het archief-icoon
    $('listArchive').hidden = !folder();
    $('listArchive').setAttribute('aria-pressed', String(isArchive));
    $('listArchive').title = isArchive ? 'Terug naar je lijstjes' : ARCHIVE;
    $('listAdd').hidden = isArchive || !file;
    $('rows').hidden = isArchive;
    $('archiveView').hidden = !isArchive;
    $('listLoading').hidden = loaded || !!failure || (!folder() && ctx.settingsReady());

    // Alleen opnieuw tekenen als er iets veranderd is, zodat een tik of focus niet verloren gaat.
    const picture = isArchive || !doc ? '' : JSON.stringify([cur, doc.ordered, open.map((t) => [t.key, t.note, planText(t)])]);
    if (picture !== lastPicture || $('rows').querySelector('.go, .ghost') || rowsMoved) {
      $('rows').replaceChildren(...(picture ? open.map((t, i) => row(doc, t, i + 1)) : []));
      lastPicture = picture;
      rowsMoved = false;
    }
    if (isArchive) renderArchive();

    const menuPicture = JSON.stringify([cur, all.map((f) => [f.id, f.name, openTasks(docOf(f.id)).length])]);
    if (menuPicture !== lastMenu || menuMoved) {
      $('listMenu').replaceChildren(...all.map(menuRow));
      lastMenu = menuPicture;
      menuMoved = false;
    }

    const empty = !folder() ? ctx.settingsReady() && ['Waar staan je lijstjes?', 'Kies een aparte map in je Obsidian-vault, bijvoorbeeld Lijstjes. Elk lijstje wordt daar een eigen bestand.', 'Map kiezen']
      : !loaded || isArchive ? null
      : !file && files.size ? ['Geen actieve lijstjes', 'Je lijstjes staan in het archief. Maak er daar een actief, of begin een nieuwe.', 'Lijst maken']
      : !file ? ['Maak je eerste lijstje', 'Boodschappen, werk, klussen: wat je maar wilt.', 'Lijst maken']
      : !open.length && Md.tasks(doc).some(isWaiting) ? ['Klaar voor vandaag', 'Je herhalende taken komen vanzelf terug.', '']
      : !open.length ? ['Helemaal leeg', 'Voeg hieronder een taak toe.', ''] : null;
    $('listEmpty').hidden = !empty;
    if (empty) {
      $('emptyTitle').textContent = empty[0];
      $('emptyText').textContent = empty[1];
      $('emptyAction').textContent = empty[2];
      $('emptyAction').hidden = !empty[2];
    }
    renderState();
  }

  function actionButton(label, path, action) {
    const button = make('button', 'act');
    button.append(icon(path));
    button.title = label.split(':')[0];
    button.setAttribute('aria-label', label);
    button.onclick = action;
    return button;
  }

  // Eén lijst in het keuzemenu: openen, archiveren, verwijderen en verslepen.
  function menuRow(f, i) {
    const line = make('div', f.id === cur ? 'pickrow current' : 'pickrow');
    const open = make('button', 'pick');
    if (f.id === cur) open.setAttribute('aria-current', 'true');
    open.append(make('span', '', f.name), make('b', '', String(openTasks(docOf(f.id)).length)));
    open.onclick = () => openList(f.id);
    const grip = make('button', 'grip');
    grip.append(icon(GRIP));
    grip.setAttribute('aria-label', 'Verplaats lijst ' + f.name + ', met slepen of pijltjestoetsen');
    grip.onkeydown = (e) => {
      const step = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
      if (step) { e.preventDefault(); shiftList(i, i + step); }
    };
    line.append(open,
      actionButton('Archiveren: ' + f.name, BOX, () => archiveList(f.id)),
      actionButton('Verwijderen: ' + f.name, BIN, () => askDelete(f.id)), grip);
    return line;
  }

  // Verplaatst een lijst in het keuzemenu. Gearchiveerde lijsten houden hun plek in de volgorde, zodat
  // ze daar ook weer terugkomen.
  function shiftList(from, to) {
    const active = lists().map((f) => f.id);
    if (from === to || to < 0 || to >= active.length) return render();
    active.splice(to, 0, ...active.splice(from, 1));
    const moving = new Set(active);
    ctx.settings.listOrder = allLists().map((f) => (moving.has(f.id) ? active.shift() : f.id)).join(',');
    ctx.saveSetting('listOrder', ctx.settings.listOrder);
    render();
    const grip = $('listMenu').children[to] && $('listMenu').children[to].querySelector('.grip');
    if (grip) grip.focus({ preventScroll: true });
  }

  function archiveList(id) {
    const name = files.get(id).name;
    change({ file: id, type: 'list', archived: true });
    toast('Gearchiveerd: ' + name, () => change({ file: id, type: 'list', archived: false }));
  }
  function activateList(id) {
    const name = files.get(id).name;
    change({ file: id, type: 'list', archived: false });
    openList(id);
    toast('Weer actief: ' + name);
  }

  const shortDate = (iso) => {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? m[3] + '-' + m[2] + (Number(m[1]) === new Date().getFullYear() ? '' : '-' + m[1].slice(2)) : '?';
  };
  function renderArchive() {
    const doc = docOf('archive');
    const q = $('archiveSearch').value.trim().toLowerCase();
    const stored = archivedLists().filter((f) => !q || f.name.toLowerCase().includes(q));
    $('archivedPart').hidden = !stored.length;
    $('archivedLists').replaceChildren(...stored.map((f) => {
      const line = make('div', 'pickrow');
      const label = make('div', 'pick');
      const text = make('span', '', f.name);
      text.append(make('small', '', countText(openTasks(docOf(f.id)).length)));
      label.append(text);
      const back = make('button', 'back', 'Actief maken');
      back.setAttribute('aria-label', 'Actief maken: ' + f.name);
      back.onclick = () => activateList(f.id);
      line.append(label, back, actionButton('Verwijderen: ' + f.name, BIN, () => askDelete(f.id)));
      return line;
    }));
    const all = Md.tasks(doc).filter((t) => t.done);
    const hits = all.filter((t) => !q || [t.title, t.note, t.list].some((v) => (v || '').toLowerCase().includes(q)))
      .sort((a, b) => (b.completed || '').localeCompare(a.completed || ''));
    $('archiveRows').replaceChildren(...hits.slice(0, shown).map((t) => {
      const tr = make('tr');
      const cell = make('td');
      cell.append(make('button', '', t.title || '(zonder naam)'));
      tr.append(cell, make('td', '', t.list || '?'), make('td', '', shortDate(t.created)), make('td', '', shortDate(t.completed)));
      tr.onclick = () => openArchived(Md.ref(doc, t));
      return tr;
    }));
    $('archiveTable').hidden = !hits.length;
    $('archiveMore').hidden = hits.length <= shown;
    $('archiveInfo').textContent = !loaded ? 'Laden…' : hits.length ? 'Tik op een taak om hem te bekijken of terug te zetten.'
      : q ? 'Niets gevonden.' : 'Taken die je afvinkt, vind je hier terug.';
  }

  // ---------- navigatie ----------
  function menu(open) {
    $('listDrop').hidden = !open;
    $('listPick').setAttribute('aria-expanded', String(open));
  }
  function openList(id) {
    cur = id;
    mode = 'list';
    ctx.store.set(ctx.userKey('lastList'), id);
    menu(false);
    render();
    $('listScroll').scrollTop = 0;
    sweep();
  }

  // ---------- taken ----------
  function addTask(title) {
    if (!files.has(cur)) return;
    change({ file: cur, type: 'add', tasks: [plain({ title, created: today() })] });
    $('listScroll').scrollTop = $('listScroll').scrollHeight;
  }

  function finish(li, r) {
    if (li.classList.contains('go')) return;
    const id = cur;
    const doc = docOf(id);
    const t = Md.find(doc, r);
    if (!t) return render();
    ping();
    li.classList.add('go');
    holdUntil = Date.now() + 480; // laat het vinkje even zien voordat de regel verdwijnt
    const position = Md.tasks(doc).indexOf(t);
    const archived = Object.assign(plain(t), { done: true, completed: today(), list: files.get(id).name, start: null });
    const inArchive = { file: 'archive', type: 'remove', ref: { key: Md.content(archived), nth: 0 } };
    if (t.repeat) {
      // De taak blijft op zijn plek in het bestand staan en is de volgende keer om 00:00 weer zichtbaar.
      const set = nextTime(t, today());
      change({ file: 'archive', type: 'add', tasks: [archived], position: 0 }, { file: id, type: 'edit', ref: r, set });
      toast('Afgerond, komt ' + whenBack(set.start) + ' terug: ' + t.title, () => {
        holdUntil = 0;
        change({ file: id, type: 'edit', ref: { key: Md.content(Object.assign(plain(t), set)), nth: 0 }, set: plain(t) }, inArchive);
      });
      return;
    }
    change({ file: 'archive', type: 'add', tasks: [archived], position: 0 }, { file: id, type: 'remove', ref: r });
    toast('Afgerond: ' + t.title, () => {
      holdUntil = 0;
      change({ file: id, type: 'add', tasks: [plain(t)], position },
        inArchive);
    });
  }

  function removeTask(id, r) {
    const doc = docOf(id);
    const t = Md.find(doc, r);
    if (!t) return;
    const position = Md.tasks(doc).indexOf(t);
    change({ file: id, type: 'remove', ref: r });
    toast('Verwijderd: ' + t.title, () => change({ file: id, type: 'add', tasks: [plain(t)], position }));
  }

  // Verplaatst de open taak op plek "from" naar plek "to".
  function shift(from, to) {
    const doc = docOf(cur);
    const open = openTasks(doc);
    if (from === to || to < 0 || to >= open.length) return render();
    const before = open[to > from ? to + 1 : to];
    change({ file: cur, type: 'move', ref: Md.ref(doc, open[from]), before: before ? Md.ref(doc, before) : null });
    const grip = $('rows').children[to] && $('rows').children[to].querySelector('.grip');
    if (grip) grip.focus({ preventScroll: true });
  }

  // ---------- taak bewerken ----------
  let editing = null; // { file, ref }
  function openTask(r) {
    const t = Md.find(docOf(cur), r);
    if (!t) return render();
    editing = { file: cur, ref: r };
    $('taskTitle').value = t.title;
    $('taskNote').value = t.note;
    $('taskDate').value = t.planned || '';
    $('taskTime').value = t.time || '';
    $('taskDuration').value = '30';
    $('taskRepeat').value = t.repeat || '';
    $('taskList').replaceChildren(...lists().map((f) => new Option(f.name, f.id, false, f.id === cur)));
    renderPlan();
    $('taskDialog').showModal();
    $('taskTitle').blur();
  }
  function renderPlan() {
    const planned = !!$('taskDate').value;
    const plan = planText({ planned: $('taskDate').value, time: $('taskTime').value });
    $('dateLabel').classList.toggle('late', !!plan && plan.late);
    const repeat = $('taskRepeat').value;
    $('repeatHint').hidden = !repeat;
    $('repeatHint').textContent = !repeat ? ''
      : repeat === 'day' ? 'Na afvinken staat hij de volgende dag om 00:00 weer in je lijst.'
      : !planned ? 'Na afvinken staat hij een ' + (repeat === 'week' ? 'week' : 'maand') + ' later weer in je lijst.'
      : 'Na afvinken komt hij terug op de volgende ' + (repeat === 'week' ? longDate($('taskDate').value, { weekday: 'long' }) : Number($('taskDate').value.slice(8)) + 'e van de maand') + '.';
    $('planBox').hidden = !planned;
    $('taskTime').disabled = !planned;
    $('durationRow').hidden = !$('taskTime').value;
    const time = $('taskTime').value;
    $('planLabel').textContent = 'Zet in agenda' + (planned && repeat ? ': ' + seriesText({ planned: $('taskDate').value, time, repeat }).toLowerCase() : '');
    $('planHint').textContent = (repeat ? 'Privé zet de hele reeks in één keer in je agenda. Werk mailt één agendabestand voor de hele reeks.'
      : 'Privé zet de afspraak direct in je agenda. Werk mailt een agendabestand naar je werkadres.') + (time ? '' : ' Zonder tijd wordt het een hele dag.');
  }

  // Bewaart de velden en geeft de taak terug, of null als dat niet kan.
  function saveTask() {
    const title = $('taskTitle').value.replace(/\s+/g, ' ').trim();
    if (!title) { $('taskTitle').reportValidity(); return null; }
    const planned = $('taskDate').value || null;
    const repeat = $('taskRepeat').value || null;
    const set = { repeat, title, note: $('taskNote').value.trim(), planned, time: planned ? $('taskTime').value || null : null };
    const t = Md.find(docOf(editing.file), editing.ref);
    if (!t) { toast('Deze taak is intussen ergens anders gewijzigd.'); $('taskDialog').close(); render(); return null; }
    const to = $('taskList').value;
    set.start = repeat ? t.start : null;
    const result = Object.assign(plain(t), set);
    if (to && to !== editing.file) {
      change({ file: to, type: 'add', tasks: [result] }, { file: editing.file, type: 'remove', ref: editing.ref });
    } else if (['title', 'note', 'planned', 'time', 'repeat'].some((k) => (t[k] || null) !== (set[k] || null))) {
      change({ file: editing.file, type: 'edit', ref: editing.ref, set });
    }
    $('taskDialog').close();
    return result;
  }

  // ---------- agenda ----------
  // Bij de taak staat wat er al in welke agenda staat: het moment van een losse afspraak, of "reeks".
  const SERIES = 'reeks';
  const agendaOf = (t) => Object.fromEntries((t.agenda || '').split(' ').filter(Boolean).map((part) => part.split('=')));
  const momentOf = (t) => t.planned + (t.time ? 'T' + t.time : '');

  function seriesText(t) {
    const when = t.repeat === 'day' ? 'Elke dag' : t.repeat === 'week' ? 'Elke ' + longDate(t.planned, { weekday: 'long' })
      : 'Elke maand op de ' + (t.day || Number(t.planned.slice(8))) + 'e';
    return when + (t.time ? ' om ' + t.time : '');
  }

  function eventFrom(t, calendar) {
    const ev = { id: newId(), title: t.title, note: t.note, planned: t.planned, time: t.time, duration: Number($('taskDuration').value) || 30,
      calendar, repeat: t.repeat, file: $('taskList').value || editing.file, key: Md.content(t) };
    if (t.repeat) {
      // De reeks begint vandaag of later, en slaat een losse afspraak over die er al staat.
      const single = agendaOf(t)[calendar];
      let n = 0;
      while (ev.planned < today() || momentOf(ev) === single) ev.planned = later(t.planned, t.repeat, ++n);
      ev.day = Number(t.planned.slice(8));
    }
    return ev;
  }

  // Schrijft bij de taak dat hij nu in de agenda staat, zodat de app dat op al je apparaten weet.
  function remember(ev) {
    if (!files.has(ev.file)) return;
    const doc = docOf(ev.file);
    const open = Md.tasks(doc).filter((o) => !o.done);
    const t = open.find((o) => Md.content(o) === ev.key) || open.find((o) => o.title === ev.title);
    if (!t) return;
    const known = agendaOf(t);
    if (known[ev.calendar] === SERIES) return;
    known[ev.calendar] = ev.repeat ? SERIES : momentOf(ev);
    const agenda = Object.entries(known).map((pair) => pair.join('=')).join(' ');
    // Heb je de taak intussen weer geopend, dan moet Opslaan hem nog kunnen terugvinden.
    const isEditing = $('taskDialog').open && editing.file === ev.file && Md.find(doc, editing.ref) === t;
    change({ file: ev.file, type: 'edit', ref: Md.ref(doc, t), set: { agenda } });
    if (isEditing) editing.ref = { key: Md.content(Object.assign(plain(t), { agenda })), nth: 0 };
  }

  function eventSpan(ev) {
    const [y, m, d] = ev.planned.split('-').map(Number);
    if (!ev.time) return { allDay: true, start: new Date(y, m - 1, d), end: new Date(y, m - 1, d + 1) };
    const [h, min] = ev.time.split(':').map(Number);
    const start = new Date(y, m - 1, d, h, min);
    return { allDay: false, start, end: new Date(start.getTime() + ev.duration * 60000) };
  }

  const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  function graphSeries(ev, start) {
    const pattern = ev.repeat === 'day' ? { type: 'daily', interval: 1 }
      : ev.repeat === 'week' ? { type: 'weekly', interval: 1, daysOfWeek: [WEEKDAYS[start.getDay()]], firstDayOfWeek: 'monday' }
      : { type: 'absoluteMonthly', interval: 1, dayOfMonth: ev.day };
    return { pattern, range: { type: 'noEnd', startDate: ev.planned } };
  }

  async function toPrivateCalendar(ev) {
    toast('In je privé-agenda zetten…');
    try {
      const token = await ctx.calendarToken(ev);
      const span = eventSpan(ev);
      const zone = Intl.DateTimeFormat().resolvedOptions().timeZone;
      const timeZone = zone === 'Europe/Amsterdam' ? 'W. Europe Standard Time' : zone;
      const local = (d) => ({ dateTime: dayOf(d) + 'T' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':00', timeZone });
      await ctx.graph('POST', '/me/events', token, JSON.stringify({
        subject: ev.title,
        body: { contentType: 'text', content: ev.note || '' },
        start: local(span.start), end: local(span.end), isAllDay: span.allDay,
        recurrence: ev.repeat ? graphSeries(ev, span.start) : undefined,
        transactionId: ev.id // dezelfde afspraak komt er nooit dubbel in
      }), 'application/json');
      toast(ev.repeat ? 'Reeks in je privé-agenda gezet ✓' : 'In je privé-agenda gezet ✓');
      remember(ev);
    } catch (e) {
      toast(ctx.isNetworkError(e) ? 'Geen verbinding. De afspraak staat nog niet in je agenda.' : 'Afspraak maken is niet gelukt: ' + (e.errorMessage || e.message));
    }
  }

  function icsFile(ev) {
    const span = eventSpan(ev);
    const utc = (d) => d.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
    const date = (d) => dayOf(d).replace(/-/g, '');
    const text = (s) => s.replace(/\\/g, '\\\\').replace(/\r?\n/g, '\\n').replace(/([,;])/g, '\\$1');
    const bytes = new TextEncoder();
    // Regels in een agendabestand mogen hooguit 75 bytes lang zijn.
    const fold = (line) => {
      let out = ''; let length = 0;
      for (const ch of line) {
        const size = bytes.encode(ch).length;
        if (length + size > 74) { out += '\r\n '; length = 1; }
        out += ch; length += size;
      }
      return out;
    };
    // Een reeks staat in plaatselijke tijd, anders verschuift hij een uur als de zomertijd ingaat. De regels
    // hieronder gelden voor Nederland en de landen met dezelfde klok; elders blijft het UTC.
    const offset = (month) => new Date(2026, month, 1).getTimezoneOffset();
    const zone = ev.repeat && ev.time && offset(0) === -60 && offset(6) === -120 ? Intl.DateTimeFormat().resolvedOptions().timeZone : '';
    const local = (d) => ';TZID=' + zone + ':' + date(d) + 'T' + pad(d.getHours()) + pad(d.getMinutes()) + '00';
    const stamp = (d) => (span.allDay ? ';VALUE=DATE:' + date(d) : zone ? local(d) : ':' + utc(d));
    const rule = !ev.repeat ? '' : 'RRULE:FREQ=' + (ev.repeat === 'day' ? 'DAILY' : ev.repeat === 'week'
      ? 'WEEKLY;BYDAY=' + WEEKDAYS[span.start.getDay()].slice(0, 2).toUpperCase() : 'MONTHLY;BYMONTHDAY=' + ev.day);
    const clock = (type, from, to, name, month) => ['BEGIN:' + type, 'DTSTART:1970' + month + '29T0' + (type === 'DAYLIGHT' ? 2 : 3) + '0000',
      'RRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=' + Number(month), 'TZOFFSETFROM:' + from, 'TZOFFSETTO:' + to, 'TZNAME:' + name, 'END:' + type];
    const zoneRules = !zone ? [] : ['BEGIN:VTIMEZONE', 'TZID:' + zone, ...clock('DAYLIGHT', '+0100', '+0200', 'CEST', '03'),
      ...clock('STANDARD', '+0200', '+0100', 'CET', '10').map((l) => l.replace('19701029', '19701025')), 'END:VTIMEZONE'];
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Snelle notitie//NL', 'METHOD:PUBLISH', ...zoneRules, 'BEGIN:VEVENT',
      'UID:' + ev.id, 'DTSTAMP:' + utc(new Date()),
      'DTSTART' + stamp(span.start), 'DTEND' + stamp(span.end), rule,
      'SUMMARY:' + text(ev.title), ev.note ? 'DESCRIPTION:' + text(ev.note) : '',
      'END:VEVENT', 'END:VCALENDAR'
    ].filter(Boolean).map(fold).join('\r\n') + '\r\n';
  }

  async function toWorkCalendar(ev) {
    toast('Agendabestand mailen…');
    try {
      const token = await ctx.getToken(false);
      let binary = '';
      for (const b of new TextEncoder().encode(icsFile(ev))) binary += String.fromCharCode(b);
      const when = ev.repeat ? seriesText(ev) + ', vanaf ' + longDate(ev.planned) : planText(ev).text;
      await ctx.graph('POST', '/me/sendMail', token, JSON.stringify({
        message: {
          // Bewust zonder [label]: een Outlook-regel voor notities pakt deze mail dan niet op.
          subject: 'Agenda: ' + ev.title,
          body: { contentType: 'Text', content: ev.title + '\n' + when + (ev.note ? '\n\n' + ev.note : '') + '\n\nOpen de bijlage om de ' + (ev.repeat ? 'hele reeks' : 'afspraak') + ' in je agenda te zetten.' },
          toRecipients: [{ emailAddress: { address: ctx.settings.workEmail } }],
          attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: 'afspraak.ics', contentType: 'text/calendar', contentBytes: btoa(binary) }]
        },
        saveToSentItems: false
      }), 'application/json');
      toast('Agendabestand ' + (ev.repeat ? 'voor de reeks ' : '') + 'gemaild naar ' + ctx.settings.workEmail + ' ✓');
      remember(ev);
    } catch (e) {
      toast(ctx.isNetworkError(e) ? 'Geen verbinding. De mail is niet verstuurd.' : 'Mailen is niet gelukt: ' + (e.errorMessage || e.message));
    }
  }

  // ---------- lijst maken en aanpassen ----------
  let editList = null;
  function openListDialog(id) {
    editList = id || null;
    const file = id ? files.get(id) : null;
    $('listDialogTitle').textContent = file ? 'Lijst aanpassen' : 'Nieuwe lijst';
    $('listName').value = file ? file.name : '';
    const ordered = file ? docOf(id).ordered : false;
    $('kindOrdered').checked = ordered;
    $('kindPlain').checked = !ordered;
    $('listDelete').hidden = !file;
    $('listError').textContent = '';
    menu(false);
    $('listDialog').showModal();
    if (!file) $('listName').focus(); else $('listName').blur();
  }

  async function saveList(e) {
    e.preventDefault();
    const name = ctx.cleanTitle($('listName').value, 80);
    const ordered = $('kindOrdered').checked;
    const problem = !name ? 'Geef de lijst een naam.'
      : name.toLowerCase() === ARCHIVE.toLowerCase() ? 'Deze naam gebruikt de app zelf voor afgevinkte taken.'
      : allLists().some((f) => f.id !== editList && f.name.toLowerCase() === name.toLowerCase()) ? 'Er is al een lijst met deze naam. Kijk ook in het archief.' : '';
    $('listError').textContent = problem;
    if (problem) return;
    $('listSave').disabled = true;
    try {
      if (!editList) {
        const text = Md.newList(name, ordered);
        const id = await locked(async () => {
          const token = await ctx.getToken(false);
          const item = await ctx.graph('PUT', itemPath(folder()) + ':/' + encodeURIComponent(name + '.md') +
            ':/content?@microsoft.graph.conflictBehavior=fail', token, text, 'text/plain');
          files.set(item.id, { id: item.id, name, etag: item.eTag, text });
          loaded = true;
          saveCache();
          return item.id;
        });
        $('listDialog').close();
        openList(id);
        $('newTask').focus();
      } else {
        const id = editList;
        const from = files.get(id).name;
        if (name !== from) {
          await locked(async () => {
            const token = await ctx.getToken(false);
            const item = await ctx.graph('PATCH', itemPath(id), token, JSON.stringify({ name: name + '.md' }), 'application/json');
            // De etag laten we staan als hij veranderd is: dan leest de app de inhoud opnieuw in.
            files.get(id).name = baseName(item);
            saveCache();
          });
        }
        $('listDialog').close();
        if (name !== from || ordered !== docOf(id).ordered) {
          change({ file: id, type: 'list', ordered, rename: name !== from ? { from, to: name } : null });
        }
      }
    } catch (err) {
      $('listError').textContent = err.status === 409 ? 'Er is al een bestand met deze naam in de map.'
        : ctx.isNetworkError(err) ? 'Hiervoor heb je verbinding nodig.' : 'Niet gelukt: ' + (err.errorMessage || err.message);
    } finally {
      $('listSave').disabled = false;
    }
  }

  let onConfirm = null;
  function askSure(title, text, button, danger, action) {
    $('confirmTitle').textContent = title;
    $('confirmText').textContent = text;
    $('confirmYes').textContent = button;
    $('confirmYes').className = danger ? 'danger' : 'primary';
    $('confirmError').textContent = '';
    onConfirm = action;
    $('confirmDialog').showModal();
    $('confirmNo').focus();
  }

  let deleting = null;
  function askDelete(id) {
    const n = Md.tasks(docOf(id)).filter((t) => !t.done).length; // ook herhalende taken die nog terugkomen
    deleting = id;
    askSure('“' + files.get(id).name + '” verwijderen?',
      (n ? 'Weet je het zeker? ' + (n === 1 ? 'De open taak' : 'De ' + n + ' open taken') + ' in deze lijst ' + (n === 1 ? 'verdwijnt' : 'verdwijnen') + ' ook.' : 'Weet je het zeker? De lijst is leeg.') +
      ' Afgevinkte taken blijven in het archief. Het bestand gaat naar de prullenbak van OneDrive.', 'Verwijderen', true, deleteList);
  }

  async function deleteList() {
    const id = deleting;
    if (!files.has(id)) { $('confirmDialog').close(); return render(); }
    const name = files.get(id).name;
    $('confirmYes').disabled = true;
    try {
      await locked(async () => {
        const token = await ctx.getToken(false);
        await ctx.graph('DELETE', itemPath(id), token).catch((e) => { if (e.status !== 404) throw e; }); // was al weg
        files.delete(id);
        drop(ops.filter((o) => o.file === id));
        saveCache();
      });
      $('confirmDialog').close();
      toast('Lijst verwijderd: ' + name);
      render();
    } catch (err) {
      $('confirmError').textContent = ctx.isNetworkError(err) ? 'Hiervoor heb je verbinding nodig.' : 'Niet gelukt: ' + (err.errorMessage || err.message);
    } finally {
      $('confirmYes').disabled = false;
    }
  }

  // ---------- archief ----------
  function openArchived(r) {
    const t = Md.find(docOf('archive'), r);
    if (!t) return render();
    const long = (iso) => (iso ? new Date(iso + 'T12:00').toLocaleDateString('nl-NL', { day: 'numeric', month: 'long', year: 'numeric' }) : 'onbekend');
    $('archTitle').textContent = t.title;
    $('archNote').textContent = t.note;
    $('archNote').hidden = !t.note;
    $('archList').textContent = t.list || 'onbekend';
    $('archMade').textContent = long(t.created);
    $('archDone').textContent = long(t.completed);
    // Hier zie je wanneer een herhalende taak terugkomt; in de lijst zelf is hij tot die tijd verborgen.
    const source = t.repeat ? allLists().find((f) => f.name === t.list) : null;
    const twin = source ? twinOf(docOf(source.id), t) : null;
    $('archAgainRow').hidden = !twin;
    if (twin) $('archAgain').textContent = EVERY[twin.repeat] + (isWaiting(twin) ? ', komt ' + whenBack(twin.start) + ' terug' : ', staat nu in je lijst');
    $('archDelete').onclick = () => { $('archDialog').close(); removeTask('archive', r); };
    // Is de oude lijst er niet meer, dan kies je zelf waar de taak heen gaat.
    const all = lists();
    const home = all.find((f) => f.name === t.list);
    $('archWhy').textContent = archivedLists().some((f) => f.name === t.list)
      ? 'De lijst van deze taak is gearchiveerd. Terugzetten in:' : 'De oude lijst bestaat niet meer. Terugzetten in:';
    $('archTarget').hidden = !!home || !all.length;
    const choices = all.map((f) => new Option(f.name, f.id));
    if (choices.length > 1) choices.unshift(new Option('Kies een lijst…', ''));
    $('archChoice').replaceChildren(...choices);
    $('archBack').onclick = () => {
      if (!all.length) { $('archDialog').close(); return toast('Maak eerst een lijst.'); }
      if (!home && !$('archChoice').reportValidity()) return;
      const target = files.get(home ? home.id : $('archChoice').value);
      $('archDialog').close();
      if (!target) return toast('Deze lijst bestaat niet meer.');
      // Een herhalende taak staat er al, of staat klaar voor de volgende keer. Er komt er dus nooit een tweede bij.
      const doc = docOf(target.id);
      const same = t.repeat ? twinOf(doc, t) : null;
      if (same && !isWaiting(same)) return toast('Deze herhalende taak staat al in ' + target.name);
      if (same) {
        change({ file: target.id, type: 'edit', ref: Md.ref(doc, same), set: { start: null, planned: t.planned, time: t.time } }, { file: 'archive', type: 'remove', ref: r });
        return toast('Teruggezet in ' + target.name);
      }
      change({ file: target.id, type: 'add', tasks: [Object.assign(plain(t), { done: false, completed: null, list: null })] },
        { file: 'archive', type: 'remove', ref: r });
      toast('Teruggezet in ' + target.name);
    };
    $('archDialog').showModal();
  }

  // ---------- slepen ----------
  // Met een vinger sleep je de hele regel, na even vasthouden; zo blijven tikken en scrollen gewoon
  // werken. Het icoon sleept meteen. Met een muis sleep je alleen aan het icoon.
  function makeSortable(el, scroll, moved) {
    if (!window.Sortable) return;
    let lifted = false;  // een regel is opgepakt
    let holding = false; // met de vinger op de regel zelf, niet op het sleepicoon
    const sortable = new window.Sortable(el, {
      handle: '.grip', animation: 150, touchStartThreshold: 6, forceFallback: true, fallbackTolerance: 3,
      ghostClass: 'ghost', fallbackClass: 'drag', scroll,
      onChoose() { lifted = true; if (holding && navigator.vibrate) navigator.vibrate(15); },
      onUnchoose() { lifted = false; },
      onStart() { dragging = true; },
      onEnd(e) { dragging = false; moved(e.oldIndex, e.newIndex); }
    });
    el.addEventListener('pointerdown', (e) => {
      const touch = e.pointerType !== 'mouse';
      holding = touch && !e.target.closest('.grip');
      sortable.option('handle', touch ? null : '.grip');
      sortable.option('delay', holding ? 250 : 0);
    }, true);
    el.addEventListener('touchmove', (e) => { if (lifted && e.cancelable) e.preventDefault(); }, { passive: false });
    el.addEventListener('contextmenu', (e) => { if (holding) e.preventDefault(); });
  }

  // ---------- koppelen aan de pagina ----------
  function wire() {
    $('listPick').onclick = () => menu($('listDrop').hidden);
    $('listNew').onclick = () => openListDialog();
    $('listEdit').onclick = () => openListDialog(cur);
    $('listArchive').onclick = () => { mode = mode === 'archive' ? 'list' : 'archive'; shown = 100; menu(false); render(); $('listScroll').scrollTop = 0; };
    $('emptyAction').onclick = () => (folder() ? openListDialog() : ctx.openPicker('lists'));
    document.addEventListener('pointerdown', (e) => { if (!$('listDrop').hidden && !e.target.closest('#listDrop, #listPick, #confirmDialog, #toast')) menu(false); });
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('listDrop').hidden && !document.querySelector('dialog[open]')) { menu(false); $('listPick').focus(); } });

    $('listAdd').onsubmit = (e) => {
      e.preventDefault();
      const title = $('newTask').value.replace(/\s+/g, ' ').trim();
      $('newTask').value = '';
      $('newTask').focus();
      if (title) addTask(title);
    };
    $('taskForm').onsubmit = (e) => { e.preventDefault(); saveTask(); };
    $('taskDelete').onclick = () => { $('taskDialog').close(); removeTask(editing.file, editing.ref); };
    // Dezelfde icoontjes als in de lijst, zodat je ziet wat ze betekenen.
    $('dateLabel').prepend(icon(CALENDAR));
    $('repeatLabel').prepend(icon(REPEAT));
    $('taskDate').oninput = renderPlan;
    $('taskRepeat').onchange = renderPlan;
    $('taskTime').oninput = renderPlan;
    const planIn = (calendar, send) => {
      const go = () => {
        const t = saveTask();
        if (!t) return;
        if (calendar === 'werk' && !ctx.settings.workEmail) { toast('Vul eerst je werk-mailadres in.'); ctx.openSettings('werk'); $('workEmail').focus(); return; }
        send(eventFrom(t, calendar));
      };
      const now = Md.find(docOf(editing.file), editing.ref);
      if (!$('taskRepeat').value || !now || agendaOf(now)[calendar] !== SERIES) return go();
      askSure('Nog een reeks toevoegen?', 'Deze taak is al als reeks gepland in je ' + (calendar === 'werk' ? 'werk' : 'privé-') + 'agenda. De bestaande reeks blijft staan.',
        'Toevoegen', false, () => { $('confirmDialog').close(); go(); });
    };
    $('planPrive').onclick = () => planIn('privé', toPrivateCalendar);
    $('planWerk').onclick = () => planIn('werk', toWorkCalendar);

    $('listForm').onsubmit = saveList;
    $('listDelete').onclick = () => { $('listDialog').close(); askDelete(editList); };
    $('confirmYes').onclick = () => onConfirm();
    $('confirmNo').onclick = () => $('confirmDialog').close();
    $('archiveSearch').oninput = () => { shown = 100; renderArchive(); };
    $('archiveMore').onclick = () => { shown += 100; renderArchive(); };
    document.querySelectorAll('[data-close]').forEach((b) => { b.onclick = () => b.closest('dialog').close(); });
    // Naast een venster klikken doet hetzelfde als het kruisje: sluiten zonder op te slaan.
    document.querySelectorAll('dialog').forEach((d) => {
      const outside = (e) => {
        const r = d.getBoundingClientRect();
        return e.target === d && (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom);
      };
      let pressed = false; // ook begonnen naast het venster, dus geen tekst die je naar buiten toe selecteert
      d.addEventListener('pointerdown', (e) => { pressed = outside(e); });
      d.addEventListener('click', (e) => {
        if (pressed && outside(e) && e.detail < 2) d.close(); // detail 2: dubbelklik op een taak
        pressed = false;
      });
    });

    makeSortable($('rows'), $('listScroll'), (from, to) => { rowsMoved = true; shift(from, to); });
    makeSortable($('listMenu'), $('listDrop'), (from, to) => { menuMoved = true; shiftList(from, to); });

    const visible = () => !document.hidden && !$('viewLists').hidden;
    setInterval(() => { if (visible()) refresh(); }, POLL);
    window.addEventListener('focus', () => { if (visible()) refresh(); });
    window.addEventListener('online', () => { flush(); if (visible()) refresh(); });
    document.addEventListener('visibilitychange', () => { if (visible()) refresh(); });
  }

  window.Lijstjes = {
    init(context) { ctx = context; wire(); },
    // Na het inloggen, of nadat er een andere map is gekozen.
    start() { started = true; loadCache(); render(); flush(); refresh(); },
    redraw: render,
    show() { if (started) { render(); refresh(); } },
    // Bij uitloggen blijft alleen iets achter als er nog wijzigingen naar OneDrive moeten.
    stop() { if (started && !ops.length) ctx.store.set(cacheKey(), ''); started = false; files = new Map(); archive = null; ops = []; },
    pending: () => ops.length > 0,
    resumeEvent: toPrivateCalendar,
    toast
  };
})();
