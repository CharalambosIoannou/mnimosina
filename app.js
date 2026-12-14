/* Μνημόσυνα app: a single page that talks to the Apps Script API. No build step. */
(function () {
  'use strict';

  const CFG = window.APP_CONFIG || {};
  const MOCK = !CFG.apiUrl; // no API configured: local demo with mock.json
  const LS = { session: 'mn.session', data: 'mn.data' };
  const MONTHS = ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος', 'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος'];
  const MONTHS_GEN = ['Ιανουαρίου', 'Φεβρουαρίου', 'Μαρτίου', 'Απριλίου', 'Μαΐου', 'Ιουνίου', 'Ιουλίου', 'Αυγούστου', 'Σεπτεμβρίου', 'Οκτωβρίου', 'Νοεμβρίου', 'Δεκεμβρίου'];
  const MONTHS_TILE = ['ΙΑΝ', 'ΦΕΒ', 'ΜΑΡ', 'ΑΠΡ', 'ΜΑΪ', 'ΙΟΥΝ', 'ΙΟΥΛ', 'ΑΥΓ', 'ΣΕΠ', 'ΟΚΤ', 'ΝΟΕ', 'ΔΕΚ'];
  const WD = ['Κυριακή', 'Δευτέρα', 'Τρίτη', 'Τετάρτη', 'Πέμπτη', 'Παρασκευή', 'Σάββατο'];
  const WD_S = ['Κυρ', 'Δευ', 'Τρί', 'Τετ', 'Πέμ', 'Παρ', 'Σάβ'];
  const RULES = [
    { v: 'Strict', label: 'Αυστηροί', text: 'Αποφεύγονται: Μεγάλη Εβδομάδα έως Κυριακή του Θωμά, Πεντηκοστή, μεγάλες γιορτές, <b>Δωδεκαήμερο, Κυριακές Τεσσαρακοστής, πανηγύρι ναού</b>. Αν η ημερομηνία πάει 3+ εβδομάδες νωρίτερα, δείχνονται και άλλες επιλογές.' },
    { v: 'Hard', label: 'Βασικοί', text: 'Αποφεύγονται μόνο: Μεγάλη Εβδομάδα έως Κυριακή του Θωμά, Πεντηκοστή και μεγάλες γιορτές που πέφτουν Κυριακή.' },
    { v: 'None', label: 'Κανένας', text: 'Χωρίς κανόνες: η Κυριακή πριν από την ημερομηνία, ακόμα και αν είναι Πάσχα ή γιορτή.' }
  ];

  const $ = (s, el) => (el || document).querySelector(s);
  const view = $('#view'), sheet = $('#sheet'), sheetBody = $('#sheet-body');
  const state = { data: null, offline: false, month: null, listTab: 'up', search: '', selDay: null, busy: false };

  /* ---------- helpers ---------- */
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const parse = (iso) => { const [y, m, d] = iso.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
  const isoOf = (dt) => dt.toISOString().slice(0, 10);
  const daysBetween = (a, b) => Math.round((parse(b) - parse(a)) / 864e5);
  const dm = (iso) => { const d = parse(iso); return d.getUTCDate() + '/' + (d.getUTCMonth() + 1); };
  const dmy = (iso) => { const d = parse(iso); return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear(); };
  const longDate = (iso) => { const d = parse(iso); return WD[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + MONTHS_GEN[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); };
  const shortDay = (iso) => { const d = parse(iso); return WD_S[d.getUTCDay()] + ' ' + dm(iso); };
  const when = (days) => days < 0 ? (days === -1 ? 'χθες' : 'πριν ' + -days + ' μέρες') : days === 0 ? 'σήμερα' : days === 1 ? 'αύριο' : days === 2 ? 'μεθαύριο' : 'σε ' + days + ' μέρες';
  const icon = (d) => '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="' + d + '"/></svg>';
  const ICON = {
    back: 'M15 18l-6-6 6-6', next: 'M9 18l6-6-6-6', close: 'M6 6l12 12M18 6L6 18',
    bell: 'M6 8a6 6 0 0 1 12 0c0 7 3 9 3 9H3s3-2 3-9M10.3 21a1.94 1.94 0 0 0 3.4 0',
    today: 'M4 6h16v15H4zM4 10h16M8 3v4M16 3v4M10 15h4', search: 'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-3.5-3.5', church: 'M12 2v4M10 4h4M6 22V11l6-4 6 4v11M10 22v-5h4v5'
  };
  const chev = '<svg class="chev" viewBox="0 0 24 24" aria-hidden="true"><path d="M9 18l6-6-6-6"/></svg>';
  const D = () => state.data;
  const today = () => D().today;
  const churchById = (id) => D().churches.find((c) => c.id === id);
  const churchLabel = (c) => c ? [c.name, c.town].filter(Boolean).join(', ') : '';
  const personById = (id) => D().people.find((p) => p.id === id);

  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg; t.classList.add('show');
    clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('show'), 3200);
  }

  /* ---------- API ---------- */
  async function api(action, body) {
    if (MOCK) return mockApi(action, body);
    const payload = Object.assign({ action, session: localStorage.getItem(LS.session) || '' }, body || {});
    let res;
    try {
      res = await fetch(CFG.apiUrl, { method: 'POST', body: JSON.stringify(payload) }); // text/plain: no CORS preflight
    } catch (e) {
      throw Object.assign(new Error('Χωρίς σύνδεση στο διαδίκτυο.'), { offline: true });
    }
    const out = await res.json();
    if (out.session) localStorage.setItem(LS.session, out.session);
    if (!out.ok) {
      if (out.auth) { localStorage.removeItem(LS.session); showLogin(out.error); }
      throw new Error(out.error || 'Σφάλμα');
    }
    return out.data;
  }

  async function mockApi(action, body) {
    if (action === 'load') return (await fetch('mock.json')).json();
    if (action === 'preview') return (await fetch('mock-preview.json')).json();
    toast('Δοκιμαστική λειτουργία: δεν αποθηκεύτηκε.');
    return D();
  }

  function setData(data) {
    state.data = data;
    state.offline = false;
    try { localStorage.setItem(LS.data, JSON.stringify(data)); } catch (e) { /* storage full: ignore */ }
  }

  async function refresh(quiet) {
    try {
      setData(await api('load'));
      render();
    } catch (e) {
      if (e.offline && state.data) { state.offline = true; render(); }
      else if (!quiet && !$('.login')) toast(e.message);
    }
  }

  /** Runs a write, then re-renders with the fresh data the API returns. */
  async function save(action, body, okMsg) {
    if (state.busy) return false;
    state.busy = true;
    document.querySelectorAll('[data-save]').forEach((b) => { b.disabled = true; b.dataset.label = b.textContent; b.innerHTML = '<span class="spinner"></span>'; });
    try {
      setData(await api(action, body));
      toast(okMsg || 'Αποθηκεύτηκε');
      return true;
    } catch (e) {
      toast(e.message);
      return false;
    } finally {
      state.busy = false;
      document.querySelectorAll('[data-save]').forEach((b) => { b.disabled = false; if (b.dataset.label) b.textContent = b.dataset.label; });
    }
  }

  function showBusy(title, text) {
    hideBusy();
    document.body.insertAdjacentHTML('beforeend', '<div class="busy" role="alertdialog" aria-modal="true" aria-live="assertive" aria-label="' + esc(title) + '">' +
      '<div class="busy-card"><div class="spinner big"></div><div class="title">' + esc(title) + '…</div><div class="small muted">' + esc(text || '') + '</div><div class="busy-bar"><i></i></div></div></div>');
  }
  function hideBusy() { const b = $('.busy'); if (b) b.remove(); }

  /* ---------- sign-in ---------- */
  function showLogin(msg) {
    closeSheet();
    document.body.classList.add('signed-out');
    $('.nav').hidden = true;
    view.innerHTML = '<div class="login"><img class="logo" src="icons/icon-192.png" alt="" width="72" height="72">' +
      '<h1 class="serif">Μνημόσυνα</h1><p class="muted">Συνδεθείτε με τον λογαριασμό Google που έχει δηλωθεί στην οικογένεια.</p>' +
      '<div id="gbtn"></div>' + (msg ? '<p class="small warn">' + esc(msg) + '</p>' : '') + '</div>';
    loadGis().then(() => {
      google.accounts.id.initialize({ client_id: CFG.clientId, callback: onGoogleCredential, auto_select: true, cancel_on_tap_outside: false, use_fedcm_for_prompt: true });
      google.accounts.id.renderButton($('#gbtn'), { theme: 'filled_blue', size: 'large', shape: 'pill', text: 'signin_with', locale: 'el' });
    }).catch(() => { $('#gbtn').innerHTML = '<p class="warn">Δεν φορτώθηκε η σύνδεση Google. Ελέγξτε τη σύνδεση στο διαδίκτυο.</p>'; });
  }

  function loadGis() {
    if (window.google && google.accounts) return Promise.resolve();
    return new Promise((ok, fail) => {
      const s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = ok; s.onerror = fail;
      document.head.appendChild(s);
    });
  }

  async function onGoogleCredential(resp) {
    $('#gbtn').innerHTML = '<span class="spinner"></span>';
    try {
      setData(await api('load', { idToken: resp.credential }));
      $('.nav').hidden = false;
      document.body.classList.remove('signed-out');
      if (!location.hash || location.hash === '#/') location.hash = '#/calendar';
      render();
    } catch (e) {
      if (!$('.login .warn')) showLogin(e.message);
    }
  }

  async function signOut() {
    try { await api('signOut', {}); } catch (e) { /* ignore */ }
    localStorage.removeItem(LS.session); localStorage.removeItem(LS.data);
    state.data = null;
    if (window.google && google.accounts) google.accounts.id.disableAutoSelect();
    showLogin();
  }

  /* ---------- data views ---------- */
  function upcoming() { return D().events.filter((e) => e.date >= today()); }
  function groupByDate(list) {
    const by = new Map();
    list.forEach((e) => { if (!by.has(e.date)) by.set(e.date, []); by.get(e.date).push(e); });
    return [...by.entries()].map(([date, evs]) => ({ date, evs }));
  }

  function tileHtml(date, evs) {
    const d = parse(date), exact = evs.every((e) => e.exact);
    return '<div class="tile"><div class="tile-box"><div class="tile-m">' + MONTHS_TILE[d.getUTCMonth()] + '</div><div class="tile-d">' + d.getUTCDate() +
      '</div><div class="tile-w">' + WD[d.getUTCDay()] + '</div><div class="tile-t">' + (exact ? '&nbsp;' : esc(D().settings.ServiceTime)) +
      '</div></div><div class="tile-when">' + when(daysBetween(today(), date)) + '</div></div>';
  }

  function personLines(e, withOptions) {
    return '<div><span class="ev-name">' + esc(e.name) + '</span> <span class="ev-kind">· ' + esc(e.kind) + '</span></div>' +
      (e.church ? '<div class="ev-sub">' + esc(e.church) + '</div>' : '') +
      (e.moved ? '<div class="ev-moved">⚠ ' + esc(e.moved) + '</div>' : '') +
      (withOptions && e.options ? '<div class="ev-opts">Ή: ' + esc(e.options) + '</div>' : '');
  }

  function dayCard(date, evs) {
    return '<article class="card ev-card">' + tileHtml(date, evs) + '<div class="ev-people">' +
      evs.map((e) => '<button class="ev-person" data-event="' + esc(e.id) + '">' + personLines(e, true) + '</button>').join('') + '</div></article>';
  }

  /* ---------- screens ---------- */
  function topbar(title, opts) {
    opts = opts || {};
    return '<header class="topbar">' + (opts.back ? '<div class="back"><a class="icon-btn plain" href="' + opts.back + '" aria-label="Πίσω">' + icon(ICON.back) + '</a><h1>' + esc(title) + '</h1></div>' : '<h1>' + esc(title) + '</h1>') +
      (opts.right || '') + '</header>' + (state.offline ? '<div class="offline">Χωρίς σύνδεση: δείχνονται τα τελευταία δεδομένα.</div>' : '');
  }

  function screenCalendar() {
    const t = today();
    if (!state.month) state.month = t.slice(0, 7);
    const [y, m] = state.month.split('-').map(Number);
    const first = new Date(Date.UTC(y, m - 1, 1)), daysIn = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const lead = (first.getUTCDay() + 6) % 7; // Monday first
    const byDate = {};
    D().events.forEach((e) => { (byDate[e.date] = byDate[e.date] || []).push(e); });
    let cells = '';
    for (let i = 0; i < lead; i++) cells += '<div class="day blank"></div>';
    for (let d = 1; d <= daysIn; d++) {
      const iso = state.month + '-' + String(d).padStart(2, '0');
      const evs = byDate[iso] || [], people = evs.filter((e) => !e.psy);
      const cls = ['day'];
      if (evs.length) cls.push('has'); if (evs.length && !people.length) cls.push('psy');
      if (!evs.length && D().blocked[iso]) cls.push('blocked');
      if (iso === t) cls.push('today'); if (iso === state.selDay) cls.push('sel');
      const label = longDate(iso) + (people.length ? ', ' + people.length + ' μνημόσυνα' : evs.length ? ', Ψυχοσάββατο' : '') + (D().blocked[iso] ? ', ' + D().blocked[iso] : '');
      cells += '<button class="' + cls.join(' ') + '" data-day="' + iso + '" aria-label="' + esc(label) + '"><span>' + d +
        (people.length > 1 ? '<i class="count">' + people.length + '</i>' : '') + '</span></button>';
    }
    const groups = groupByDate(upcoming()).slice(0, 4);
    return topbar('Μνημόσυνα', { right: '<a class="icon-btn" href="#/notifications" aria-label="Ειδοποιήσεις">' + icon(ICON.bell) + '</a>' }) +
      '<div class="cols"><section class="card pad" aria-label="Ημερολόγιο μήνα">' +
      '<div class="month-head"><button class="icon-btn plain" data-month="-1" aria-label="Προηγούμενος μήνας">' + icon(ICON.back) + '</button>' +
      '<button class="month-title" data-jump aria-label="Επιλογή μήνα και έτους">' + MONTHS[m - 1] + ' ' + y + ' <span aria-hidden="true">▾</span></button>' +
      '<button class="icon-btn plain" data-month="1" aria-label="Επόμενος μήνας">' + icon(ICON.next) + '</button></div>' +
      '<div class="month-tools">' + (state.month !== t.slice(0, 7) ? '<button class="today-btn" data-month="0">' + icon(ICON.today) + 'Πίσω στο σήμερα</button>' : '<span class="tiny muted">Σήμερα: ' + longDate(t) + '</span>') + '</div>' +
      '<div class="weekdays" aria-hidden="true"><span>Δ</span><span>Τ</span><span>Τ</span><span>Π</span><span>Π</span><span>Σ</span><span>Κ</span></div>' +
      '<div class="days" id="days">' + cells + '</div>' +
      '<div class="legend"><span><i class="l-has"></i>Μνημόσυνο</span><span><i class="l-block"></i>Δεν γίνεται</span><span><i class="l-today"></i>Σήμερα</span></div></section>' +
      '<section class="stack" aria-label="Επόμενα"><div class="topbar" style="margin:0;min-height:0"><h2 style="font-size:1rem">Επόμενα</h2><a href="#/list" class="small" style="font-weight:600;text-decoration:none">Όλα</a></div>' +
      (groups.length ? groups.map((g) => dayCard(g.date, g.evs)).join('') : '<p class="muted">Δεν υπάρχουν επόμενα μνημόσυνα.</p>') + '</section></div>';
  }

  function screenList() {
    const t = today();
    const list = state.listTab === 'up' ? upcoming() : D().events.filter((e) => e.date < t).reverse();
    const months = [];
    list.forEach((e) => {
      const key = e.date.slice(0, 7);
      if (!months.length || months[months.length - 1].key !== key) months.push({ key, rows: [] });
      months[months.length - 1].rows.push(e);
    });
    return topbar('Λίστα') +
      '<div class="seg" role="tablist" style="margin-bottom:6px"><button role="tab" data-tab="up" aria-selected="' + (state.listTab === 'up') + '">Επόμενα</button>' +
      '<button role="tab" data-tab="past" aria-selected="' + (state.listTab === 'past') + '">Προηγούμενα</button></div>' +
      (months.length ? months.map((mo) => {
        const [y, m] = mo.key.split('-').map(Number);
        return '<h2 class="section-title" style="margin-top:14px">' + MONTHS[m - 1] + ' ' + y + '</h2><div class="card' + (state.listTab === 'past' ? ' past' : '') + '">' +
          mo.rows.map((e) => {
            const d = parse(e.date);
            return '<button class="row" data-event="' + esc(e.id) + '"><div class="list-row grow"><div class="list-date' + (e.psy ? ' psy' : '') + '"><b>' + d.getUTCDate() + '</b><small>' + WD_S[d.getUTCDay()] + '</small></div>' +
              '<div class="grow"><div class="title">' + esc(e.name) + '</div><div class="ev-sub">' + esc([e.kind, e.church].filter(Boolean).join(' · ')) + '</div>' +
              (e.moved ? '<div class="ev-moved">⚠ ' + esc(e.moved) + '</div>' : '') + '</div></div></button>';
          }).join('') + '</div>';
      }).join('') : '<p class="muted center">Δεν υπάρχουν μνημόσυνα εδώ.</p>');
  }

  function screenPeople() {
    const q = state.search.trim().toLowerCase();
    const norm = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
    const people = D().people.slice().sort((a, b) => a.name.localeCompare(b.name, 'el'))
      .filter((p) => !q || norm(p.name).includes(norm(q)));
    return topbar('Πρόσωπα', { right: '<a class="link-btn" href="#/churches">Ναοί</a>' }) +
      '<label class="search" style="margin-bottom:12px">' + icon(ICON.search).replace('<svg', '<svg width="18" height="18" style="fill:none;stroke:currentColor;stroke-width:2;flex:none"') +
      '<span class="visually-hidden">Αναζήτηση</span><input type="search" id="search" placeholder="Αναζήτηση ονόματος" value="' + esc(state.search) + '" autocomplete="off"></label>' +
      '<div class="card" id="people-list">' + (people.length ? people.map((p) => {
        const c = churchById(p.churchId);
        return '<a class="row" href="#/person/' + esc(p.id) + '"><div class="avatar' + (p.active ? '' : ' off') + '" aria-hidden="true">' + esc(p.name.charAt(0)) + '</div>' +
          '<div class="grow"><div class="title">' + esc(p.name) + (p.active ? '' : ' <span class="badge">ανενεργό</span>') + '</div><div class="ev-sub">' + (p.death ? dmy(p.death) : '—') + ' · ' + esc(churchLabel(c) || 'χωρίς ναό') + '</div></div>' + chev + '</a>';
      }).join('') : '<p class="muted pad">Δεν βρέθηκε κανείς.</p>') + '</div>';
  }

  function churchOptions(selected) {
    return '<option value="">— Χωρίς ναό —</option>' + D().churches.slice().sort((a, b) => churchLabel(a).localeCompare(churchLabel(b), 'el'))
      .map((c) => '<option value="' + esc(c.id) + '"' + (c.id === selected ? ' selected' : '') + '>' + esc(churchLabel(c)) + '</option>').join('') +
      '<option value="__new">+ Νέος ναός…</option>';
  }

  function personForm(p) {
    return '<label class="field">Όνομα<input name="name" required maxlength="120" value="' + esc(p.name || '') + '" autocomplete="off"></label>' +
      '<label class="field">Ημερομηνία θανάτου<input name="death" type="date" required max="' + today() + '" value="' + esc(p.death || '') + '"></label>' +
      '<label class="field">Ναός<select name="churchId">' + churchOptions(p.churchId) + '</select></label>';
  }

  function screenPerson(id) {
    const p = personById(id);
    if (!p) return topbar('Πρόσωπο', { back: '#/people' }) + '<p class="muted">Δεν βρέθηκε.</p>';
    const evs = D().events.filter((e) => e.personId === id && e.date >= today());
    return topbar(p.name, { back: '#/people' }) + '<div class="cols"><form class="card pad stack" id="person-form" data-id="' + esc(id) + '">' + personForm(p) +
      '<div class="row" style="padding:0;border:0"><div class="grow"><div class="title">Ενεργό</div><div class="tiny muted">Υπολογισμός και υπενθυμίσεις</div></div>' +
      '<button type="button" class="switch" role="switch" name="active" aria-checked="' + p.active + '" aria-label="Ενεργό"></button></div>' +
      '<button class="btn primary block" data-save type="submit">Αποθήκευση</button></form>' +
      '<section><h2 class="section-title">Επόμενα μνημόσυνα</h2><div class="card">' + (evs.length ? evs.map((e) =>
        '<button class="row" data-event="' + esc(e.id) + '"><div class="grow"><div class="title">' + shortDay(e.date) + '/' + e.date.slice(0, 4) + ' · ' + esc(e.kind) + '</div>' +
        (e.moved ? '<div class="ev-moved">⚠ ' + esc(e.moved) + '</div>' : '') + '<div class="tiny muted">Πατήστε για αλλαγή ημερομηνίας</div></div>' + chev + '</button>').join('')
        : '<p class="muted pad">Κανένα.</p>') + '</div></section></div>';
  }

  function screenAdd() {
    return topbar('Νέο πρόσωπο', { back: '#/calendar' }) + '<div class="cols"><form class="card pad stack" id="add-form">' + personForm({}) +
      '<button class="btn primary block" data-save type="submit">Αποθήκευση</button></form>' +
      '<section><h2 class="section-title">Θα υπολογιστούν αυτόματα</h2><div class="card pad" id="preview"><p class="muted small">Βάλτε ημερομηνία θανάτου για να δείτε τις ημερομηνίες.</p></div></section></div>';
  }

  function screenNotifications() {
    const S = D().settings, me = (D().recipients.find((r) => r.email.toLowerCase() === (D().me || '').toLowerCase()));
    const active = D().recipients.filter((r) => r.emails).length;
    const due = groupByDate(upcoming().filter((e) => S.EmailPsychosavvata === 'Y' || !e.psy)).slice(0, 6);
    return topbar('Ειδοποιήσεις', { back: '#/calendar' }) +
      '<div class="stack"><div class="card"><div class="row"><div class="grow"><div class="title">Email υπενθυμίσεις σε μένα</div><div class="tiny muted">' +
      S.ReminderDaysBefore + ' μέρες πριν, γύρω στις ' + String(S.ReminderHour).padStart(2, '0') + ':00</div></div>' +
      (me ? '<button class="switch" role="switch" data-my-emails aria-checked="' + me.emails + '" aria-label="Email υπενθυμίσεις σε μένα"></button>' : '<span class="tiny muted">—</span>') + '</div>' +
      '<a class="row" href="#/settings"><div class="grow"><div class="title">Παραλήπτες</div><div class="tiny muted">' + active + ' λαμβάνουν email</div></div>' + chev + '</a></div>' +
      '<section><h2 class="section-title">Προγραμματισμένες</h2><div class="card">' + (due.length ? due.map((g) => {
        const people = g.evs.filter((e) => !e.psy);
        const title = people.length > 1 ? people.length + ' μνημόσυνα' : g.evs[0].name;
        let send = g.evs[0].reminder; if (send < today()) send = today();
        return '<div class="row"><div class="grow"><div class="title">' + esc(title) + '</div><div class="tiny muted">Αποστολή ' + shortDay(send) + ' · για ' + shortDay(g.date) + '</div></div></div>';
      }).join('') : '<p class="muted pad">Καμία.</p>') + '</div></section>' +
      '<section><h2 class="section-title">Σταλμένες</h2><div class="card">' + (D().log.length ? D().log.slice(0, 15).map((l) =>
        '<div class="row"><div class="grow"><div class="title small">' + esc(l.subject) + '</div><div class="tiny muted">' + esc(new Date(l.sentAt).toLocaleString('el-GR', { dateStyle: 'medium', timeStyle: 'short' })) + ' · ' + l.count + ' παραλήπτες</div></div></div>').join('')
        : '<p class="muted pad">Δεν έχει σταλεί ακόμα.</p>') + '</div></section></div>';
  }

  function screenSettings() {
    const S = D().settings, rule = RULES.find((r) => r.v === S.BlockingRuleSet) || RULES[0];
    return topbar('Ρυθμίσεις') + '<div class="cols"><div class="stack">' +
      '<section><h2 class="section-title">Κανόνες ημερομηνιών</h2><div class="card pad stack" style="gap:8px">' +
      '<div class="seg" role="radiogroup" aria-label="Κανόνες">' + RULES.map((r) => '<button role="radio" data-rule="' + r.v + '" aria-checked="' + (r.v === rule.v) + '">' + r.label + '</button>').join('') + '</div>' +
      '<p class="small" style="margin:0;color:var(--text2)">' + rule.text + '</p></div></section>' +
      '<section><h2 class="section-title">Υπενθυμίσεις email</h2><div class="card">' +
      '<div class="row"><span class="grow">Μέρες πριν</span><div class="stepper"><button data-step="-1" aria-label="Λιγότερες μέρες">−</button><output>' + S.ReminderDaysBefore + '</output><button data-step="1" aria-label="Περισσότερες μέρες">+</button></div></div>' +
      '<label class="row"><span class="grow">Ώρα αποστολής</span><select data-setting="ReminderHour" class="btn" style="min-height:40px">' +
      Array.from({ length: 24 }, (_, h) => '<option value="' + h + '"' + (h === +S.ReminderHour ? ' selected' : '') + '>' + String(h).padStart(2, '0') + ':00</option>').join('') + '</select></label>' +
      '<label class="row"><span class="grow">Ώρα μνημοσύνου</span><input type="time" data-setting="ServiceTime" value="' + esc(S.ServiceTime) + '" class="btn" style="min-height:40px"></label>' +
      '<div class="row"><span class="grow">Ψυχοσάββατα</span><button class="switch" role="switch" data-psy aria-checked="' + (S.EmailPsychosavvata === 'Y') + '" aria-label="Υπενθυμίσεις για Ψυχοσάββατα"></button></div>' +
      '</div></section></div><div class="stack">' +
      '<section><h2 class="section-title">Παραλήπτες και πρόσβαση</h2><div class="card">' + D().recipients.map((r) =>
        '<button class="row" data-recipient="' + esc(r.id) + '"><div class="grow"><div class="title">' + esc(r.name || r.email) + '</div><div class="tiny muted" style="overflow-wrap:anywhere">' + esc(r.email) + '</div>' +
        '<div style="display:flex;gap:6px;margin-top:3px">' + (r.emails ? '<span class="badge">email</span>' : '<span class="badge warn">χωρίς email</span>') + (r.app ? '<span class="badge">εφαρμογή</span>' : '') + '</div></div>' + chev + '</button>').join('') +
      '<button class="row link-btn" data-recipient="">+ Προσθήκη ατόμου</button></div></section>' +
      '<section><h2 class="section-title">Άλλα</h2><div class="card"><a class="row" href="#/churches"><span class="grow">Ναοί</span>' + chev + '</a>' +
      '<a class="row" href="' + esc(D().sheetUrl) + '" target="_blank" rel="noopener"><span class="grow">Άνοιγμα φύλλου Google</span>' + chev + '</a>' +
      '<div class="row"><div class="grow"><div class="tiny muted">Συνδεδεμένος ως</div><div style="overflow-wrap:anywhere">' + esc(D().me || '') + '</div></div><button class="btn danger" data-signout>Αποσύνδεση</button></div></div></section>' +
      '</div></div>';
  }

  function screenChurches() {
    const list = D().churches.slice().sort((a, b) => churchLabel(a).localeCompare(churchLabel(b), 'el'));
    return topbar('Ναοί', { back: '#/settings', right: '<button class="link-btn" data-church="">+ Νέος ναός</button>' }) +
      '<div class="card">' + list.map((c) => '<button class="row" data-church="' + esc(c.id) + '"><div class="grow"><div class="title">' + esc(churchLabel(c)) + '</div>' +
        '<div class="tiny muted">' + (c.feast ? 'Πανηγύρι ' + esc(c.feast) + (c.feastName ? ' · ' + esc(c.feastName) : '') : 'Χωρίς ημερομηνία πανηγυριού') + '</div>' +
        (c.status && c.status !== 'OK' && c.status !== 'Standard date' ? '<span class="badge warn">' + (c.status === 'To confirm' ? 'να επιβεβαιωθεί' : 'να συμπληρωθεί') + '</span>' : '') +
        '</div>' + chev + '</button>').join('') + '</div>';
  }

  /* ---------- sheets (dialogs) ---------- */
  function openSheet(title, html) {
    sheetBody.innerHTML = '<div class="sheet-inner"><div class="grab" aria-hidden="true"></div><div class="sheet-head"><h2 id="sheet-title">' + esc(title) +
      '</h2><button class="icon-btn plain" data-close aria-label="Κλείσιμο">' + icon(ICON.close) + '</button></div>' + html + '</div>';
    if (!sheet.open) sheet.showModal();
  }
  function closeSheet() { if (sheet.open) sheet.close(); }

  function eventSheet(id) {
    const e = D().events.find((x) => x.id === id);
    if (!e) return;
    let html = '<div class="box"><div class="title" style="font-weight:700">' + longDate(e.date) + (e.exact ? '' : ', ' + esc(D().settings.ServiceTime)) + '</div>' +
      '<div class="small muted">' + when(daysBetween(today(), e.date)) + '</div></div>' +
      '<div>' + personLines(e, false) + '</div>' + (e.explanation ? '<p class="small" style="margin:0;color:var(--text2)">' + esc(e.explanation) + '</p>' : '');
    if (!e.psy) {
      const opts = [e.hardDate, e.laterDate].filter(Boolean);
      html += '<form class="stack" id="override-form" data-id="' + esc(e.id) + '" style="gap:10px">' +
        (opts.length ? '<div class="field">Γρήγορη επιλογή<div class="grid2">' + opts.map((o) => '<button type="button" class="btn" data-pick="' + o + '">' + shortDay(o) + '</button>').join('') + '</div></div>' : '') +
        '<label class="field">Άλλη ημερομηνία (αν αλλάξει)<input type="date" name="date" value="' + (e.override ? e.date : '') + '"><span class="hint">Οι υπενθυμίσεις θα σταλούν για τη νέα ημερομηνία.</span></label>' +
        '<div class="btns">' + (e.override ? '<button type="button" class="btn" data-reset-override>Επαναφορά</button>' : '<a class="btn" style="display:flex;align-items:center;justify-content:center;text-decoration:none;color:inherit" href="#/person/' + esc(e.personId) + '">Πρόσωπο</a>') +
        '<button class="btn primary" data-save type="submit">Αποθήκευση</button></div></form>';
    }
    openSheet(e.psy ? 'Ψυχοσάββατο' : e.name, html);
  }

  const MONTHS_PICK = ['Ιαν', 'Φεβ', 'Μάρ', 'Απρ', 'Μάι', 'Ιούν', 'Ιούλ', 'Αύγ', 'Σεπ', 'Οκτ', 'Νοέ', 'Δεκ'];
  function jumpSheet() {
    const y = state.pickYear, cur = state.month, t = today().slice(0, 7);
    const counts = {};
    D().events.forEach((e) => { if (!e.psy && e.date.slice(0, 4) === String(y)) counts[e.date.slice(5, 7)] = (counts[e.date.slice(5, 7)] || 0) + 1; });
    openSheet('Μετάβαση σε μήνα', '<div class="year-row"><button class="icon-btn" data-py="-1" aria-label="Προηγούμενο έτος">' + icon(ICON.back) + '</button>' +
      '<b class="year-num">' + y + '</b><button class="icon-btn" data-py="1" aria-label="Επόμενο έτος">' + icon(ICON.next) + '</button></div>' +
      '<div class="month-grid">' + MONTHS.map((name, i) => {
        const mm = String(i + 1).padStart(2, '0'), key = y + '-' + mm, n = counts[mm] || 0;
        return '<button class="mcell' + (key === cur ? ' cur' : '') + (key === t ? ' now' : '') + '" data-pm="' + key + '" aria-label="' + esc(name + ' ' + y) + '">' + MONTHS_PICK[i] +
          '<small>' + (n ? n + ' μνημ.' : '&nbsp;') + '</small></button>';
      }).join('') + '</div>' +
      '<button class="btn primary block" data-pm="' + t + '">Πίσω στο σήμερα</button>');
  }

  function daySheet(iso) {
    const evs = D().events.filter((e) => e.date === iso), why = D().blocked[iso];
    if (!evs.length && !why) return;
    openSheet(longDate(iso), (why ? '<div class="box small">Δεν γίνεται μνημόσυνο: <b>' + esc(why) + '</b></div>' : '') +
      (evs.length ? '<div class="card" style="box-shadow:none">' + evs.map((e) => '<button class="row" data-event="' + esc(e.id) + '"><div class="grow">' + personLines(e, true) + '</div>' + chev + '</button>').join('') + '</div>' : ''));
  }

  function churchSheet(id) {
    const c = id ? churchById(id) : {};
    openSheet(id ? 'Ναός' : 'Νέος ναός', '<form class="stack" id="church-form" data-id="' + esc(id || '') + '" style="gap:10px">' +
      '<label class="field">Όνομα ναού<input name="name" required maxlength="120" placeholder="π.χ. Άγιος Γεώργιος" value="' + esc(c.name || '') + '"></label>' +
      '<label class="field">Περιοχή<input name="town" maxlength="120" placeholder="π.χ. Λάρνακα" value="' + esc(c.town || '') + '"></label>' +
      '<div class="grid2"><label class="field">Πανηγύρι (ΗΗ/ΜΜ)<input name="feast" inputmode="numeric" pattern="\\d{2}/\\d{2}" placeholder="23/04" maxlength="5" value="' + esc(c.feast || '') + '"></label>' +
      '<label class="field">Γιορτή<input name="feastName" maxlength="120" placeholder="Αγίου Γεωργίου" value="' + esc(c.feastName || '') + '"></label></div>' +
      '<p class="tiny muted" style="margin:0">Με τους αυστηρούς κανόνες δεν γίνεται μνημόσυνο την ημέρα του πανηγυριού. Μπορεί να μείνει κενό.</p>' +
      '<button class="btn primary block" data-save type="submit">Αποθήκευση</button></form>');
  }

  function recipientSheet(id) {
    const r = id ? D().recipients.find((x) => x.id === id) : { emails: true, app: true };
    const isMe = r.email && r.email.toLowerCase() === (D().me || '').toLowerCase();
    openSheet(id ? 'Παραλήπτης' : 'Νέο άτομο', '<form class="stack" id="recipient-form" data-id="' + esc(id || '') + '" style="gap:10px">' +
      '<label class="field">Όνομα<input name="name" maxlength="120" value="' + esc(r.name || '') + '"></label>' +
      '<label class="field">Email (λογαριασμός Google)<input name="email" type="email" required maxlength="120" value="' + esc(r.email || '') + '"' + (id ? ' readonly' : '') + '></label>' +
      '<div class="row" style="padding:0;border:0"><span class="grow">Λαμβάνει email υπενθυμίσεις</span><button type="button" class="switch" role="switch" name="emails" aria-checked="' + (r.emails !== false) + '" aria-label="Email υπενθυμίσεις"></button></div>' +
      '<div class="row" style="padding:0;border:0"><span class="grow">Πρόσβαση στην εφαρμογή</span><button type="button" class="switch" role="switch" name="app" aria-checked="' + (r.app !== false) + '" aria-label="Πρόσβαση στην εφαρμογή"' + (isMe ? ' disabled' : '') + '></button></div>' +
      '<div class="btns">' + (id && !isMe ? '<button type="button" class="btn danger" data-delete-recipient>Διαγραφή</button>' : '<span></span>') +
      '<button class="btn primary" data-save type="submit">Αποθήκευση</button></div></form>');
  }

  /* ---------- add-person preview ---------- */
  let previewTimer = null, previewSeq = 0;
  function schedulePreview(form) {
    clearTimeout(previewTimer);
    const death = form.death.value, box = $('#preview');
    if (!box) return;
    if (!death) { box.innerHTML = '<p class="muted small">Βάλτε ημερομηνία θανάτου για να δείτε τις ημερομηνίες.</p>'; return; }
    box.innerHTML = '<span class="spinner"></span>';
    previewTimer = setTimeout(async () => {
      const seq = ++previewSeq;
      try {
        const churchId = form.churchId.value === '__new' ? '' : form.churchId.value;
        const r = await api('preview', { death, churchId, name: form.name.value });
        if (seq !== previewSeq) return;
        box.innerHTML = r.events.map((e) => '<div class="row" style="padding:6px 0;min-height:0' + (e.date < today() ? ';color:var(--faint)' : '') + '"><span class="grow">' + esc(e.kind) + (e.date < today() ? ' (πέρασε)' : '') + '</span>' +
          '<span style="text-align:right"><b>' + shortDay(e.date) + '/' + e.date.slice(2, 4) + '</b>' + (e.moved ? '<span class="ev-moved" style="display:block">' + esc(e.moved) + '</span>' : '') + '</span></div>').join('') +
          '<p class="tiny muted" style="margin:6px 0 0">Μετά: ετήσιο κάθε χρόνο.</p>';
      } catch (e) { if (seq === previewSeq) box.innerHTML = '<p class="warn small">' + esc(e.message) + '</p>'; }
    }, 350);
  }

  /* ---------- router ---------- */
  function route() {
    const h = location.hash.replace(/^#\/?/, '').split('/');
    return { name: h[0] || 'calendar', arg: h[1] ? decodeURIComponent(h[1]) : '' };
  }

  function render() {
    if (!state.data) return;
    const r = route();
    const screens = { calendar: screenCalendar, list: screenList, people: screenPeople, person: () => screenPerson(r.arg), add: screenAdd,
      notifications: screenNotifications, settings: screenSettings, churches: screenChurches };
    const fn = screens[r.name] || screenCalendar;
    view.innerHTML = fn();
    const navKey = { person: 'people', churches: 'settings', notifications: 'calendar' }[r.name] || r.name;
    document.querySelectorAll('.nav a').forEach((a) => {
      if (a.dataset.nav === navKey) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
    const h1 = $('.topbar h1') ? $('.topbar h1').textContent : '';
    document.title = h1 && h1 !== 'Μνημόσυνα' ? h1 + ' · Μνημόσυνα' : 'Μνημόσυνα';
  }

  window.addEventListener('hashchange', () => { closeSheet(); render(); window.scrollTo(0, 0); view.focus({ preventScroll: true }); });

  /* ---------- events ---------- */
  document.addEventListener('click', async (ev) => {
    const t = ev.target.closest('button, a');
    if (!t) { if (ev.target === sheet) closeSheet(); return; }
    const ds = t.dataset;
    if ('close' in ds) return closeSheet();
    if (ds.event) return eventSheet(ds.event);
    if (ds.day) { state.selDay = ds.day; render(); return daySheet(ds.day); }
    if (ds.month) {
      if (ds.month === '0') state.month = today().slice(0, 7);
      else { const [y, m] = state.month.split('-').map(Number); state.month = isoOf(new Date(Date.UTC(y, m - 1 + +ds.month, 1))).slice(0, 7); }
      return render();
    }
    if ('jump' in ds) { state.pickYear = +state.month.slice(0, 4); return jumpSheet(); }
    if (ds.py) { state.pickYear += +ds.py; return jumpSheet(); }
    if (ds.pm) { state.month = ds.pm; closeSheet(); return render(); }
    if (ds.tab) { state.listTab = ds.tab; return render(); }
    if (ds.church !== undefined && t.tagName === 'BUTTON') return churchSheet(ds.church);
    if (ds.recipient !== undefined) return recipientSheet(ds.recipient);
    if ('signout' in ds) return signOut();
    if (t.classList.contains('switch') && t.closest('form')) { t.setAttribute('aria-checked', t.getAttribute('aria-checked') !== 'true'); return; }
    if (ds.pick) { const f = $('#override-form'); f.date.value = ds.pick; return; }
    if ('resetOverride' in ds) { const f = $('#override-form'); if (await save('setOverride', { eventId: f.dataset.id, date: '' }, 'Επαναφέρθηκε')) { closeSheet(); render(); } return; }
    if ('deleteRecipient' in ds) {
      const f = $('#recipient-form');
      if (!confirm('Διαγραφή αυτού του ατόμου; Δεν θα λαμβάνει email και δεν θα έχει πρόσβαση.')) return;
      if (await save('deleteRecipient', { id: f.dataset.id }, 'Διαγράφηκε')) { closeSheet(); render(); }
      return;
    }
    if (ds.rule) {
      if (ds.rule === D().settings.BlockingRuleSet || state.busy) return;
      const label = (RULES.find((r) => r.v === ds.rule) || {}).label || '';
      t.parentNode.querySelectorAll('[role=radio]').forEach((b) => b.setAttribute('aria-checked', b === t));
      showBusy('Υπολογισμός νέων ημερομηνιών', 'Κανόνες: ' + label + '. Παίρνει λίγα δευτερόλεπτα.');
      await save('saveSettings', { settings: { BlockingRuleSet: ds.rule } }, 'Οι ημερομηνίες υπολογίστηκαν ξανά');
      hideBusy(); render(); return;
    }
    if (ds.step) {
      const v = Math.max(0, Math.min(14, D().settings.ReminderDaysBefore + +ds.step));
      if (await save('saveSettings', { settings: { ReminderDaysBefore: v } })) render();
      return;
    }
    if ('psy' in ds) { if (await save('saveSettings', { settings: { EmailPsychosavvata: t.getAttribute('aria-checked') === 'true' ? 'N' : 'Y' } })) render(); return; }
    if ('myEmails' in ds) {
      const me = D().recipients.find((r) => r.email.toLowerCase() === (D().me || '').toLowerCase());
      if (me && await save('saveRecipient', { recipient: { id: me.id, name: me.name, email: me.email, app: me.app, emails: !me.emails } })) render();
    }
  });

  let touchX = null, touchY = null;
  document.addEventListener('touchstart', (ev) => { if (ev.target.closest('#days')) { touchX = ev.touches[0].clientX; touchY = ev.touches[0].clientY; } else touchX = null; }, { passive: true });
  document.addEventListener('touchend', (ev) => {
    if (touchX === null) return;
    const dx = ev.changedTouches[0].clientX - touchX, dy = ev.changedTouches[0].clientY - touchY;
    touchX = null;
    if (Math.abs(dx) < 50 || Math.abs(dx) < Math.abs(dy) * 1.5) return;
    const [y, m] = state.month.split('-').map(Number);
    state.month = isoOf(new Date(Date.UTC(y, m - 1 + (dx < 0 ? 1 : -1), 1))).slice(0, 7);
    render();
  }, { passive: true });

  document.addEventListener('change', async (ev) => {
    const t = ev.target;
    if (t.name === 'churchId' && t.value === '__new') { t.value = ''; churchSheet(''); return; }
    if (t.dataset.setting) { if (await save('saveSettings', { settings: { [t.dataset.setting]: t.value } })) render(); return; }
    if (t.form && t.form.id === 'add-form') schedulePreview(t.form);
  });

  document.addEventListener('input', (ev) => {
    if (ev.target.id === 'search') {
      state.search = ev.target.value;
      const pos = ev.target.selectionStart;
      render();
      const s = $('#search'); s.focus(); s.setSelectionRange(pos, pos);
    }
  });

  document.addEventListener('submit', async (ev) => {
    ev.preventDefault();
    const f = ev.target, sw = (n) => { const b = f.querySelector('[name="' + n + '"]'); return b ? b.getAttribute('aria-checked') === 'true' : undefined; };
    if (f.id === 'add-form' || f.id === 'person-form') {
      const person = { id: f.dataset.id || '', name: f.name.value.trim(), death: f.death.value, churchId: f.churchId.value === '__new' ? '' : f.churchId.value };
      if (f.id === 'person-form') person.active = sw('active');
      if (await save('savePerson', { person }, f.id === 'add-form' ? 'Προστέθηκε. Οι ημερομηνίες υπολογίστηκαν.' : 'Αποθηκεύτηκε')) {
        if (f.id === 'add-form') {
          const added = D().people.filter((p) => p.name === person.name).pop();
          location.hash = added ? '#/person/' + added.id : '#/people';
        } else render();
      }
    } else if (f.id === 'override-form') {
      if (!f.date.value) return toast('Διαλέξτε ημερομηνία.');
      if (await save('setOverride', { eventId: f.dataset.id, date: f.date.value }, 'Η ημερομηνία άλλαξε')) { closeSheet(); render(); }
    } else if (f.id === 'church-form') {
      const church = { id: f.dataset.id, name: f.name.value.trim(), town: f.town.value.trim(), feast: f.feast.value.trim(), feastName: f.feastName.value.trim() };
      const before = new Set(D().churches.map((c) => c.id));
      if (await save('saveChurch', { church })) {
        closeSheet();
        const added = D().churches.find((c) => !before.has(c.id));
        const pf = $('#add-form') || $('#person-form');
        if (pf) { // keep what was typed: only refresh the church list
          pf.churchId.innerHTML = churchOptions(added ? added.id : pf.churchId.value);
          if (pf.id === 'add-form') schedulePreview(pf);
        } else render();
      }
    } else if (f.id === 'recipient-form') {
      const recipient = { id: f.dataset.id, name: f.name.value.trim(), email: f.email.value.trim(), emails: sw('emails'), app: sw('app') };
      if (await save('saveRecipient', { recipient })) { closeSheet(); render(); }
    }
  });

  /* ---------- start ---------- */
  async function start() {
    if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
    if (MOCK) {
      document.body.insertAdjacentHTML('afterbegin', '<div class="offline" style="margin:0;border-radius:0;text-align:center">Δοκιμαστική λειτουργία με παραδείγματα</div>');
      setData(await api('load')); state.data.me = (state.data.recipients[0] || {}).email;
      if (!location.hash) location.hash = '#/calendar';
      return render();
    }
    const cached = localStorage.getItem(LS.data);
    if (!localStorage.getItem(LS.session)) return showLogin();
    if (cached) { try { state.data = JSON.parse(cached); render(); } catch (e) { /* ignore */ } }
    if (!location.hash) location.hash = '#/calendar';
    await refresh(!!cached);
  }

  start();
})();
