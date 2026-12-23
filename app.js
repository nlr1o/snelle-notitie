(() => {
  'use strict';

  const cfg = window.APP_CONFIG || {};
  const Lijstjes = window.Lijstjes;
  const $ = (id) => document.getElementById(id);
  const SCOPES = ['Files.ReadWrite', 'Mail.Send'];
  const GRAPH = 'https://graph.microsoft.com/v1.0';

  // ---------- opslag op het toestel ----------
  const store = {
    get(key, fallback) {
      try { const v = localStorage.getItem('qc.' + key); return v === null ? fallback : v; }
      catch { return fallback; }
    },
    set(key, value) { try { localStorage.setItem('qc.' + key, value); } catch { /* geen opslag */ } }
  };
  const session = {
    get(key) { try { return sessionStorage.getItem('qc.' + key); } catch { return null; } },
    set(key, value) { try { sessionStorage.setItem('qc.' + key, value); } catch { /* geen opslag */ } },
    remove(key) { try { sessionStorage.removeItem('qc.' + key); } catch { /* geen opslag */ } }
  };

  // Map, werkadres en label horen bij het ingelogde account; elke gebruiker heeft zijn eigen instellingen.
  const settings = { vaultId: '', vaultPath: '', workEmail: '', tag: 'brain', dateInSubject: false,
    listsId: '', listsPath: '', sound: true };
  const userKey = (key) => key + '.' + (account ? account.homeAccountId : 'anon');
  function loadUserSettings() {
    settings.vaultId = store.get(userKey('vaultId'), '');       // id van de gekozen OneDrive-map
    settings.vaultPath = store.get(userKey('vaultPath'), '');   // leesbaar pad, alleen voor weergave
    settings.workEmail = store.get(userKey('workEmail'), '');
    settings.tag = store.get(userKey('tag'), 'brain');          // label vooraan in het mailonderwerp
    settings.dateInSubject = store.get(userKey('dateInSubject'), '') === '1';
    settings.listsId = store.get(userKey('listsId'), '');       // map met de lijstjes
    settings.listsPath = store.get(userKey('listsPath'), '');
    settings.sound = store.get(userKey('sound'), '1') === '1';  // ping bij afvinken
  }

  // ---------- instellingen delen tussen apparaten ----------
  // De instellingen horen bij je account, niet bij het toestel. Ze staan in een klein bestand in je eigen
  // OneDrive; elk apparaat leest dat bij het openen. Wat je op dit toestel wijzigt, wint van het bestand.
  const SHARED = { vaultId: '', vaultPath: '', listsId: '', listsPath: '', workEmail: '', tag: 'brain', dateInSubject: '', sound: '1' };
  const SETTINGS_FOLDER = 'Snelle notitie';
  const SETTINGS_PATH = '/me/drive/root:/' + encodeURIComponent(SETTINGS_FOLDER) + '/instellingen.json';
  let settingsReady = false;   // is er na het openen al één keer gekeken?
  let settingsSync = null;     // de ronde die nu loopt
  let settingsTimer = null;
  let settingsChecked = 0;

  const dirtyKeys = () => store.get(userKey('settingsDirty'), '').split(',').filter(Boolean);
  function saveSetting(key, value) {
    store.set(userKey(key), value);
    store.set(userKey('settingsDirty'), [...new Set([...dirtyKeys(), key])].join(','));
    clearTimeout(settingsTimer);
    settingsTimer = setTimeout(syncSettings, 1200);
  }

  function syncSettings() {
    if (settingsSync) return settingsSync.then(() => (dirtyKeys().length ? syncSettings() : null));
    settingsChecked = Date.now();
    settingsSync = exchangeSettings()
      .catch(() => { /* geen verbinding: de volgende keer opnieuw */ })
      .then(() => { settingsSync = null; if (!settingsReady && account) { settingsReady = true; Lijstjes.show(); } });
    return settingsSync;
  }

  async function exchangeSettings() {
    const owner = account;
    for (let attempt = 0; attempt < 3; attempt++) {
      if (!owner || account !== owner) return;
      const token = await silentToken();
      let item = null;
      let remote = {};
      try {
        item = await graph('GET', SETTINGS_PATH, token);
        const response = await fetch(item['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
        if (!response.ok) throw new Error('HTTP ' + response.status);
        const text = await response.text();
        try { remote = JSON.parse(text).settings || {}; } catch { /* onleesbaar: opnieuw opbouwen */ }
      } catch (e) {
        if (e.status !== 404) throw e;
      }
      if (account !== owner) return;

      const dirty = dirtyKeys();
      const next = Object.assign({}, remote);
      const incoming = {};
      for (const key of Object.keys(SHARED)) {
        const local = store.get(userKey(key), null);
        if (dirty.includes(key)) next[key] = local || '';
        else if (typeof remote[key] === 'string') { if (remote[key] !== local) incoming[key] = remote[key]; }
        else if (local !== null && local !== SHARED[key]) next[key] = local;
      }

      if (JSON.stringify(next) !== JSON.stringify(remote)) {
        const body = JSON.stringify({ uitleg: 'Instellingen van de app Snelle notitie, gedeeld tussen je apparaten.', settings: next }, null, 2);
        try {
          if (item) {
            await graph('PUT', '/me/drive/items/' + encodeURIComponent(item.id) + '/content', token, body, 'text/plain', { 'If-Match': item.eTag });
          } else {
            await graph('POST', '/me/drive/root/children', token, JSON.stringify({ name: SETTINGS_FOLDER, folder: {},
              '@microsoft.graph.conflictBehavior': 'fail' }), 'application/json').catch((e) => { if (e.status !== 409) throw e; });
            await graph('PUT', SETTINGS_PATH + ':/content?@microsoft.graph.conflictBehavior=fail', token, body, 'text/plain');
          }
        } catch (e) {
          if (e.status === 409 || e.status === 412) continue; // een ander apparaat was net eerder
          throw e;
        }
        if (account !== owner) return;
        // Wat tijdens het opslaan nog is gewijzigd, blijft staan voor de volgende ronde.
        store.set(userKey('settingsDirty'), dirtyKeys()
          .filter((key) => !dirty.includes(key) || (store.get(userKey(key), '') || '') !== next[key]).join(','));
      } else {
        store.set(userKey('settingsDirty'), dirtyKeys().filter((key) => !dirty.includes(key)).join(','));
      }
      applySettings(incoming);
      return;
    }
  }

  function applySettings(incoming) {
    const before = settings.listsId;
    for (const key of Object.keys(incoming)) {
      if (dirtyKeys().includes(key)) continue;
      // Wachten er nog wijzigingen in lijstjes, dan wisselen we pas later van map.
      if (key.startsWith('lists') && Lijstjes.pending()) continue;
      store.set(userKey(key), incoming[key]);
    }
    if (!Object.keys(incoming).length) return;
    loadUserSettings();
    if ($('settings').open) fillSettings();
    if (settings.listsId !== before) Lijstjes.start();
  }

  function checkSettings() {
    if (account && !document.hidden && Date.now() - settingsChecked > 15000) syncSettings();
  }

  // ---------- status ----------
  // Succesmeldingen verdwijnen na 4 seconden; foutmeldingen en meldingen als "Luistert…" blijven staan.
  let statusTimer = null;
  function status(message, kind) {
    const el = $('status');
    el.textContent = message || '';
    el.className = kind || '';
    clearTimeout(statusTimer);
    if (kind === 'ok') statusTimer = setTimeout(() => { el.textContent = ''; el.className = ''; }, 4000);
  }

  // ---------- bestemming ----------
  let dest = 'prive';
  function setDest(value) {
    dest = value === 'werk' ? 'werk' : 'prive';
    document.body.dataset.dest = dest;
    $('destPrive').setAttribute('aria-pressed', String(dest === 'prive'));
    $('destWerk').setAttribute('aria-pressed', String(dest === 'werk'));
    $('send').textContent = dest === 'werk' ? 'Verzend naar Werk' : 'Verzend naar Privé';
    store.set('dest', dest);
  }

  // ---------- schermen: Notitie en Lijstjes ----------
  // Op een telefoon of tablet begint de app met Notitie, op een computer met Lijstjes.
  const isMobile = () => matchMedia('(hover: none) and (pointer: coarse)').matches;
  function setView(value) {
    const view = value === 'lijstjes' ? 'lijstjes' : 'notitie';
    document.body.dataset.view = view;
    $('viewNote').hidden = view !== 'notitie';
    $('viewLists').hidden = view !== 'lijstjes';
    for (const [id, name] of [['navNote', 'notitie'], ['navLists', 'lijstjes']]) {
      if (name === view) $(id).setAttribute('aria-current', 'page'); else $(id).removeAttribute('aria-current');
    }
    session.set('view', view); // na een ronde langs Microsoft kom je op hetzelfde scherm terug
    if (view === 'lijstjes') { stopListening(); Lijstjes.show(); }
  }

  // ---------- inloggen bij Microsoft ----------
  const redirectUri = location.origin + location.pathname.replace(/[^/]*$/, '');
  let msalApp = null;
  let account = null;

  // Laat het inlogscherm of de app zien, nooit allebei.
  function renderAuth() {
    $('gate').hidden = !!account;
    $('app').hidden = !account;
    $('accountName').textContent = account ? account.username : '';
  }

  // Uitloggen uit de app, zodat je met een ander account kunt inloggen.
  // Je blijft wel aangemeld bij Microsoft zelf in de browser.
  async function logout() {
    stopListening();
    Lijstjes.stop();
    clearTimeout(settingsTimer);
    settingsReady = false;
    try { await msalApp.logoutRedirect({ account, onRedirectNavigate: () => false }); } catch { /* cache al leeg */ }
    account = null;
    msalApp.setActiveAccount(null);
    loadUserSettings();
    if ($('settings').open) $('settings').close();
    status('');
    $('gateLogin').disabled = false;
    gateMessage('');
    renderAuth();
  }

  function gateMessage(message) { $('gateMsg').textContent = message || ''; }

  async function initAuth() {
    if (!cfg.clientId || !window.msal) {
      renderAuth();
      $('gateLogin').disabled = true;
      gateMessage(!cfg.clientId
        ? 'De app is nog niet gekoppeld aan Microsoft (client-ID ontbreekt in config.js).'
        : 'De inlogbibliotheek kon niet worden geladen. Controleer je internetverbinding en herlaad.');
      return;
    }
    msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: 'https://login.microsoftonline.com/consumers',
        redirectUri
      },
      // localStorage: je blijft ingelogd, ook nadat je de app sluit.
      cache: { cacheLocation: 'localStorage' }
    });
    if (typeof msalApp.initialize === 'function') await msalApp.initialize();

    let cameFromLogin = false;
    let loginError = '';
    try {
      const result = await msalApp.handleRedirectPromise();
      cameFromLogin = !!result;
      account = (result && result.account) || msalApp.getActiveAccount() || msalApp.getAllAccounts()[0] || null;
    } catch (e) {
      loginError = e.errorMessage || e.message;
      gateMessage('Inloggen is niet gelukt: ' + loginError);
      account = msalApp.getAllAccounts()[0] || null;
    }
    if (account) msalApp.setActiveAccount(account);
    loadUserSettings();
    renderAuth();
    if (!account) return;
    Lijstjes.start();
    syncSettings();

    // Was je op weg om een afspraak in je agenda te zetten? Dan maken we die nu af.
    const pendingEvent = store.get('pendingEvent', '');
    store.set('pendingEvent', '');
    if (pendingEvent && cameFromLogin) Lijstjes.resumeEvent(JSON.parse(pendingEvent));
    else if (pendingEvent && loginError) Lijstjes.toast('Zonder toestemming kan de app geen afspraak in je agenda zetten.');

    if (cameFromLogin) {
      session.remove('reauth');
      // Was je halverwege het verzenden naar de inlogpagina gestuurd? Dan maken we het nu af.
      const pending = store.get('pendingSend', '');
      store.set('pendingSend', '');
      if (pending) send();
    } else {
      store.set('pendingSend', '');
      refreshSession();
    }
  }

  function login() {
    gateMessage('');
    $('gateLogin').disabled = true;
    msalApp.loginRedirect({ scopes: SCOPES, prompt: 'select_account' })
      .catch((e) => { $('gateLogin').disabled = false; gateMessage('Inloggen is niet gelukt: ' + (e.errorMessage || e.message)); });
  }

  const NETWORK_ERRORS = ['no_network_connectivity', 'post_request_failed', 'endpoints_resolution_error', 'network_error'];
  const isNetworkError = (e) => !navigator.onLine || e instanceof TypeError || NETWORK_ERRORS.includes(e && e.errorCode);

  // Bij het openen vernieuwen we de sessie alvast op de achtergrond. Lukt dat niet stil, dan gaan we
  // één keer langs Microsoft; met een actieve Microsoft-sessie hoef je daar niets in te vullen.
  async function refreshSession() {
    if (!navigator.onLine) return;
    try {
      await msalApp.acquireTokenSilent({ scopes: SCOPES, account });
      session.remove('reauth');
    } catch (e) {
      if (isNetworkError(e) || session.get('reauth')) return;
      session.set('reauth', '1');
      saveDraft();
      msalApp.acquireTokenRedirect({ scopes: SCOPES, account }).catch(() => { /* later opnieuw bij verzenden */ });
    }
  }

  async function getToken(resumeSend) {
    try {
      const result = await msalApp.acquireTokenSilent({ scopes: SCOPES, account });
      return result.accessToken;
    } catch (e) {
      if (!isNetworkError(e)) {
        saveDraft();
        if (resumeSend) store.set('pendingSend', '1');
        status('Je sessie wordt vernieuwd. Je notitie blijft bewaard.');
        await msalApp.acquireTokenRedirect({ scopes: SCOPES, account });
      }
      throw e;
    }
  }

  // Voor werk op de achtergrond: nooit ongevraagd naar de inlogpagina.
  async function silentToken() {
    try {
      return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
    } catch (e) {
      if (!isNetworkError(e)) e.interaction = true;
      throw e;
    }
  }

  // Toegang tot je agenda vraagt de app pas als je hem voor het eerst gebruikt. Dat gaat via een pagina
  // van Microsoft; de afspraak wordt bewaard en daarna alsnog gemaakt.
  async function calendarToken(event) {
    const scopes = ['Calendars.ReadWrite'];
    try {
      return (await msalApp.acquireTokenSilent({ scopes, account })).accessToken;
    } catch (e) {
      if (!isNetworkError(e)) {
        saveDraft();
        store.set('pendingEvent', JSON.stringify(event));
        await msalApp.acquireTokenRedirect({ scopes, account });
      }
      throw e;
    }
  }

  // ---------- Microsoft Graph ----------
  async function graph(method, path, token, body, contentType, extraHeaders) {
    const headers = Object.assign({ Authorization: 'Bearer ' + token }, extraHeaders);
    if (contentType) headers['Content-Type'] = contentType;
    const response = await fetch(path.startsWith('http') ? path : GRAPH + path, { method, headers, body });
    if (!response.ok) {
      let message = 'HTTP ' + response.status;
      let code = '';
      try { const j = await response.json(); if (j.error) { message = j.error.message || message; code = j.error.code || ''; } } catch { /* geen json */ }
      const err = new Error(message);
      err.code = code;
      err.status = response.status;
      throw err;
    }
    return response.status === 202 || response.status === 204 ? null : response.json();
  }

  // ---------- notitie opbouwen ----------
  const pad = (n) => String(n).padStart(2, '0');

  // Maakt een tekst geschikt als bestandsnaam en mailonderwerp.
  function cleanTitle(value, max) {
    return value.replace(/[\\/:*?"<>|#^[\]%&{}~]/g, ' ').replace(/\s+/g, ' ').trim()
      .slice(0, max).replace(/[.,;\s]+$/, '').trim();
  }

  function suggestTitle(text) {
    return cleanTitle(text.replace(/\s+/g, ' ').trim().split(' ').slice(0, 6).join(' '), 50);
  }

  function buildNote(text) {
    const d = new Date();
    const date = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    // Onderwerp is optioneel: leeg gelaten, dan de eerste woorden van de notitie.
    const title = cleanTitle($('title').value, 80) || suggestTitle(text) || 'notitie';
    const name = date + ' ' + pad(d.getHours()) + pad(d.getMinutes()) + ' ' + title;
    const created = date + 'T' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
    const markdown = '---\ncreated: ' + created + '\nsource: snelle-notitie\ntags:\n  - inbox\n---\n\n' + text + '\n';
    return { name, title, markdown };
  }

  async function sendPrive(text, token) {
    const note = buildNote(text);
    const file = encodeURIComponent(note.name + '.md');
    try {
      await graph('PUT', '/me/drive/items/' + encodeURIComponent(settings.vaultId) + ':/' + file +
        ':/content?@microsoft.graph.conflictBehavior=rename', token, note.markdown, 'text/plain');
    } catch (e) {
      if (e.status === 404) throw new Error('De gekozen map bestaat niet meer in je OneDrive. Kies hem opnieuw bij Instellingen.');
      throw e;
    }
    return 'Opgeslagen in ' + (settings.vaultPath || 'je privé-vault') + ' ✓';
  }

  const cleanTag = (value) => value.trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');

  // De mail gaat vanaf het standaardadres van je Microsoft-account. Het label staat vooraan in het
  // onderwerp, zodat je er op je werk op kunt filteren.
  async function sendWerk(text, token) {
    const note = buildNote(text);
    const mail = {
      message: {
        subject: '[' + (settings.tag || 'brain') + '] ' + (settings.dateInSubject ? note.name : note.title),
        body: { contentType: 'Text', content: text },
        toRecipients: [{ emailAddress: { address: settings.workEmail } }]
      },
      // Geen kopie in Verzonden items: werkinformatie hoort niet in je privé-mailbox te blijven staan.
      saveToSentItems: false
    };
    await graph('POST', '/me/sendMail', token, JSON.stringify(mail), 'application/json');
    return 'Verstuurd naar ' + settings.workEmail + ' ✓';
  }

  let sending = false;
  async function send() {
    if (sending || !account) return;
    if (listening) {
      // Verzenden tijdens het opnemen: eerst de opname stoppen en wachten tot de laatste woorden
      // als tekst zijn binnengekomen, daarna pas versturen.
      sending = true;
      $('send').disabled = true;
      const finished = finishListening();
      status('Spraak afronden…');
      await finished;
      sending = false;
      $('send').disabled = false;
      status('');
    }
    const text = $('text').value.trim();
    if (!text) { status('Er staat nog geen tekst.', 'err'); return; }
    if (!settingsReady && !(dest === 'prive' ? settings.vaultId : settings.workEmail)) {
      status('Instellingen ophalen…');
      await syncSettings();
      status('');
      if (sending || !account) return;
    }
    if (dest === 'prive' && !settings.vaultId) {
      status('Kies eerst de map waar je privé-notities heen moeten.');
      openPicker('notes');
      return;
    }
    if (dest === 'werk' && !settings.workEmail) {
      status('Vul eerst je werk-mailadres in.');
      openSettings('werk');
      $('workEmail').focus();
      return;
    }
    sending = true;
    $('send').disabled = true;
    status('Bezig met verzenden…');
    try {
      const token = await getToken(true);
      const message = dest === 'werk' ? await sendWerk(text, token) : await sendPrive(text, token);
      $('text').value = '';
      $('title').value = '';
      saveDraft();
      status(message, 'ok');
      if (navigator.vibrate) navigator.vibrate(40);
    } catch (e) {
      status(isNetworkError(e) ? 'Geen verbinding. Je notitie blijft bewaard; probeer het zo opnieuw.'
        : 'Niet gelukt: ' + (e.errorMessage || e.message), 'err');
    } finally {
      sending = false;
      $('send').disabled = false;
    }
  }

  // ---------- concept bewaren ----------
  function saveDraft() {
    store.set('draft', $('text').value);
    store.set('draftTitle', $('title').value);
  }

  // ---------- spraak naar tekst ----------
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  let recognition = null;
  let listening = false;
  let recognizing = false; // de herkenner draait op dit moment echt
  let lastInterim = '';    // gesproken tekst die nog niet definitief is binnengekomen

  function appendSpoken(fragment) {
    fragment = fragment.trim();
    if (!fragment) return;
    const area = $('text');
    const current = area.value;
    if (!current.trim() || /[.!?]\s*$/.test(current)) fragment = fragment[0].toUpperCase() + fragment.slice(1);
    area.value = current + (current && !/\s$/.test(current) ? ' ' : '') + fragment;
    area.scrollTop = area.scrollHeight;
    saveDraft();
  }

  function startRecognition() {
    recognition = new SR();
    recognition.lang = 'nl-NL';
    recognition.continuous = false; // op Android betrouwbaarder; we starten zelf opnieuw na elke zin
    recognition.interimResults = true;
    recognition.onresult = (event) => {
      let interim = '';
      for (let i = event.resultIndex; i < event.results.length; i++) {
        const result = event.results[i];
        if (result.isFinal) appendSpoken(result[0].transcript);
        else interim += result[0].transcript;
      }
      $('interim').textContent = interim;
      lastInterim = interim;
    };
    recognition.onerror = (event) => {
      if (event.error === 'no-speech' || event.error === 'aborted') return;
      listening = false;
      const messages = {
        'not-allowed': 'Geen toegang tot de microfoon. Sta die toe in de site-instellingen van Chrome.',
        'service-not-allowed': 'Spraakherkenning is op dit toestel niet beschikbaar.',
        'network': 'Spraakherkenning heeft een internetverbinding nodig.'
      };
      status(messages[event.error] || 'Spraakherkenning gestopt: ' + event.error, 'err');
    };
    recognition.onend = () => {
      recognizing = false;
      // Kwam het laatste stukje nooit definitief binnen, bewaar dan wat er al herkend was.
      if (lastInterim) { appendSpoken(lastInterim); lastInterim = ''; }
      $('interim').textContent = '';
      if (listening) setTimeout(() => { if (listening) startRecognition(); }, 150);
      else renderMic();
    };
    try { recognition.start(); recognizing = true; } catch { /* al gestart */ }
  }

  // Stopt de opname en wacht tot de herkenner klaar is, zodat alle gesproken tekst in het veld staat.
  function finishListening() {
    if (!listening) return Promise.resolve();
    const current = recognition;
    const wasRecognizing = recognizing;
    return new Promise((resolve) => {
      if (!wasRecognizing) { stopListening(); resolve(); return; }
      const timer = setTimeout(resolve, 3000);
      current.addEventListener('end', () => { clearTimeout(timer); resolve(); }, { once: true });
      stopListening();
    });
  }

  function renderMic() {
    $('mic').setAttribute('aria-pressed', String(listening));
    $('mic').textContent = listening ? '■' : '🎤';
  }

  function startListening() {
    if (!SR) { status('Deze browser ondersteunt geen spraakherkenning. Gebruik Chrome.', 'err'); return; }
    listening = true;
    status('Luistert…');
    renderMic();
    startRecognition();
  }

  function stopListening() {
    if (!listening) return;
    listening = false;
    try { recognition.stop(); } catch { /* al gestopt */ }
    status('');
    renderMic();
  }

  // ---------- mapkiezer (bladert door je OneDrive) ----------
  let pickStack = []; // [{ id, name }] vanaf de hoofdmap
  let pickLoad = 0;
  let pickFor = 'notes'; // 'notes' of 'lists'

  function renderVaultPath() {
    $('vaultPathView').textContent = settings.vaultPath || 'Nog geen map gekozen';
    $('listsPathView').textContent = settings.listsPath || 'Nog geen map gekozen';
  }

  async function loadFolder() {
    const myLoad = ++pickLoad;
    const list = $('folderList');
    const current = pickStack[pickStack.length - 1];
    $('crumbs').textContent = ['OneDrive'].concat(pickStack.map((f) => f.name)).join(' › ');
    $('pickChoose').disabled = !current;
    list.innerHTML = '<div class="empty">Laden…</div>';
    try {
      const token = await getToken(false);
      let url = (current ? '/me/drive/items/' + encodeURIComponent(current.id) : '/me/drive/root') +
        '/children?$select=id,name,folder&$top=200';
      const folders = [];
      while (url) {
        const page = await graph('GET', url, token);
        folders.push(...page.value.filter((item) => item.folder));
        url = page['@odata.nextLink'] || null;
      }
      if (myLoad !== pickLoad) return;
      folders.sort((a, b) => a.name.localeCompare(b.name, 'nl', { sensitivity: 'base' }));
      list.textContent = '';
      if (current) {
        const up = document.createElement('button');
        up.textContent = '↑  Eén map omhoog';
        up.onclick = () => { pickStack.pop(); loadFolder(); };
        list.append(up);
      }
      for (const folder of folders) {
        const row = document.createElement('button');
        row.textContent = '📁  ' + folder.name;
        row.onclick = () => { pickStack.push({ id: folder.id, name: folder.name }); loadFolder(); };
        list.append(row);
      }
      if (!folders.length) {
        const empty = document.createElement('div');
        empty.className = 'empty';
        empty.textContent = 'Geen submappen. Je kunt deze map kiezen.';
        list.append(empty);
      }
    } catch (e) {
      if (myLoad !== pickLoad) return;
      list.innerHTML = '';
      const err = document.createElement('div');
      err.className = 'empty';
      err.textContent = isNetworkError(e) ? 'Geen verbinding met OneDrive.' : 'Mappen laden is niet gelukt: ' + (e.errorMessage || e.message);
      list.append(err);
    }
  }

  function openPicker(target) {
    pickFor = target === 'lists' ? 'lists' : 'notes';
    if (pickFor === 'lists' && Lijstjes.pending()) {
      if ($('settings').open) $('settings').close();
      Lijstjes.toast('Er worden nog wijzigingen opgeslagen. Probeer het zo opnieuw.');
      return;
    }
    pickStack = [];
    $('pickTitle').textContent = pickFor === 'lists' ? 'Kies de map voor je lijstjes' : 'Kies de map voor je notities';
    $('newFolderName').value = '';
    $('picker').showModal();
    loadFolder();
  }

  // Maakt een map in de map die open staat, en opent hem.
  async function createFolder(event) {
    event.preventDefault();
    const name = cleanTitle($('newFolderName').value, 80);
    if (!name) return;
    const parent = pickStack[pickStack.length - 1];
    $('newFolderAdd').disabled = true;
    try {
      const token = await getToken(false);
      const made = await graph('POST', (parent ? '/me/drive/items/' + encodeURIComponent(parent.id) : '/me/drive/root') + '/children',
        token, JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }), 'application/json');
      $('newFolderName').value = '';
      pickStack.push({ id: made.id, name: made.name });
      loadFolder();
    } catch (e) {
      $('crumbs').textContent = e.status === 409 ? 'Er is hier al een map met deze naam.'
        : isNetworkError(e) ? 'Geen verbinding met OneDrive.' : 'Map maken is niet gelukt: ' + (e.errorMessage || e.message);
    } finally {
      $('newFolderAdd').disabled = false;
    }
  }

  function choosePicked() {
    const current = pickStack[pickStack.length - 1];
    if (!current) return;
    const path = pickStack.map((f) => f.name).join('/');
    const [idKey, pathKey] = pickFor === 'lists' ? ['listsId', 'listsPath'] : ['vaultId', 'vaultPath'];
    settings[idKey] = current.id;
    settings[pathKey] = path;
    saveSetting(idKey, current.id);
    saveSetting(pathKey, path);
    renderVaultPath();
    $('picker').close();
    if (pickFor === 'lists') Lijstjes.start();
    else status('Map gekozen: ' + path, 'ok');
  }

  // ---------- instellingen ----------
  // Wijzigingen worden direct bewaard; er is geen aparte opslaan-knop.
  function showTab(tab) {
    tab = tab === 'werk' ? 'werk' : 'prive';
    $('settings').dataset.tab = tab;
    $('tabPrive').setAttribute('aria-selected', String(tab === 'prive'));
    $('tabWerk').setAttribute('aria-selected', String(tab === 'werk'));
    $('panelPrive').hidden = tab !== 'prive';
    $('panelWerk').hidden = tab !== 'werk';
    askLogout(false);
  }

  // Uitloggen gaat in twee stappen. De bevestiging staat links en "Nee" rechts, op de plek van de
  // eerste knop, zodat twee keer snel tikken je nooit uitlogt.
  function askLogout(asking) {
    $('accountRow').hidden = asking;
    $('logoutConfirm').hidden = !asking;
  }

  function fillSettings() {
    renderVaultPath();
    $('workEmail').value = settings.workEmail;
    $('tag').value = settings.tag;
    $('dateInSubject').checked = settings.dateInSubject;
    $('sound').checked = settings.sound;
  }

  function openSettings(tab) {
    fillSettings();
    showTab(tab || (document.body.dataset.view === 'lijstjes' ? 'prive' : dest));
    $('settings').showModal();
  }

  // ---------- nieuwe versie ----------
  // Browsers bewaren de pagina een tijdje. Daarom kijkt de app zelf of er een nieuwere versie online
  // staat en herlaadt dan, maar nooit terwijl je ergens mee bezig bent.
  const VERSION = new URL(document.currentScript.src).searchParams.get('v');
  let versionChecked = 0;
  async function checkVersion() {
    if (document.hidden || Date.now() - versionChecked < 60000) return;
    versionChecked = Date.now();
    try {
      const response = await fetch(redirectUri, { cache: 'no-store' });
      const found = response.ok && /app\.js\?v=(\w+)/.exec(await response.text());
      if (!found || found[1] === VERSION || session.get('updatedTo') === found[1]) return;
      if (sending || listening || document.querySelector('dialog[open]') || $('newTask').value) { versionChecked = 0; return; }
      session.set('updatedTo', found[1]); // hooguit één keer herladen per versie
      saveDraft();
      location.reload();
    } catch { /* geen verbinding */ }
  }

  // ---------- start ----------
  Lijstjes.init({ graph, getToken, silentToken, calendarToken, isNetworkError, settings, store, userKey, cleanTitle,
    openPicker, openSettings, account: () => account, settingsReady: () => settingsReady });
  $('gateLogin').onclick = login;
  $('navNote').onclick = () => setView('notitie');
  $('navLists').onclick = () => setView('lijstjes');
  $('destPrive').onclick = () => setDest('prive');
  $('destWerk').onclick = () => setDest('werk');
  $('mic').onclick = () => (listening ? stopListening() : startListening());
  $('send').onclick = send;
  $('openSettings').onclick = () => openSettings();
  $('closeSettings').onclick = () => $('settings').close();
  $('doneSettings').onclick = () => $('settings').close();
  $('tabPrive').onclick = () => showTab('prive');
  $('tabWerk').onclick = () => showTab('werk');
  $('workEmail').addEventListener('input', () => {
    settings.workEmail = $('workEmail').value.trim();
    saveSetting('workEmail', settings.workEmail);
  });
  $('tag').addEventListener('input', () => {
    settings.tag = cleanTag($('tag').value);
    saveSetting('tag', settings.tag);
  });
  $('tag').addEventListener('blur', () => { $('tag').value = settings.tag; });
  $('dateInSubject').addEventListener('change', () => {
    settings.dateInSubject = $('dateInSubject').checked;
    saveSetting('dateInSubject', settings.dateInSubject ? '1' : '');
  });
  $('logoutAsk').onclick = () => askLogout(true);
  $('logoutNo').onclick = () => askLogout(false);
  $('logoutYes').onclick = logout;
  $('sound').addEventListener('change', () => {
    settings.sound = $('sound').checked;
    saveSetting('sound', settings.sound ? '1' : '');
  });
  $('browse').onclick = () => openPicker('notes');
  $('browseLists').onclick = () => openPicker('lists');
  $('newFolder').onsubmit = createFolder;
  $('pickCancel').onclick = () => $('picker').close();
  $('pickChoose').onclick = choosePicked;
  $('text').addEventListener('input', saveDraft);
  $('title').addEventListener('input', saveDraft);

  $('text').value = store.get('draft', '');
  $('title').value = store.get('draftTitle', '');
  document.addEventListener('visibilitychange', () => { if (document.hidden) stopListening(); });
  for (const [target, event] of [[document, 'visibilitychange'], [window, 'focus']]) {
    target.addEventListener(event, () => { checkVersion(); checkSettings(); });
  }

  const params = new URLSearchParams(location.search);
  setDest(params.get('dest') || store.get('dest', 'prive'));
  setView(params.get('view') || (params.get('dest') ? 'notitie' : session.get('view') || (isMobile() ? 'notitie' : 'lijstjes')));
  initAuth().finally(checkVersion);
})();
