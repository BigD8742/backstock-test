import { supabaseApi } from './api.js?v=64';   // raise v here, on the next line and in index.html with every update
import { preparePage, isPdf, pdfPages, keepPage, forgetPage, keptPages } from './photos.js?v=64';
import { writeXlsx, readXlsx, fromSerial } from './excel.js?v=64';

const cfg = window.BSM_CONFIG;
const $ = (s, el = document) => el.querySelector(s);
const main = $('#main'), top_ = $('#top');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const COLORS = { Orange: '#f08a24', Green: '#4aa564', White: '#fff', Yellow: '#f5d327', Pink: '#f29abf', Cream: '#f6ecd0' };

// Small line drawings of a storage bin and what happens to it
const BIN = 'M5 13h22l-2.2 13H7.200z';
// a storage unit with its number on the door
const unit = n => `<path d="M3 13L16 4l13 9v15H3z"/><path d="M8 28V15h16v13"/><path d="${['M14.500 19.500l2-1.500v7', 'M14 19.300q2-2.300 4 0 .5 1.500-4 5.700h4.300', 'M14 18.300h4l-2.300 2.500q2.800 0 2.500 2.200-1 2.600-4.400 1.500'][n - 1]}"/>`;
const ICONS = {
  new: `<path d="${BIN}"/><path d="M16 2.500v7M12.500 6h7"/><path d="M12 19.500h8"/>`,
  move: '<path d="M1.500 10h15l-1.500 12H3z"/><path d="M20.500 16h10M26.500 12l4 4-4 4"/>',
  empty: `<path d="${BIN}"/><path d="M16 9V2.500M13 5.200l3-3 3 3"/>`,
  edit: '<circle cx="14" cy="14" r="8.500"/><path d="M20.500 20.500L28 28"/>',
  ed: '<rect x="6" y="11" width="20" height="15" rx="4"/><path d="M16 11V6M12.500 17.500v1.500M19.500 17.500v1.500M12.500 22.500h7M3 16.500v4M29 16.500v4"/><circle cx="16" cy="4.500" r="1.500"/>',
  sheet: '<path d="M7 3h13l5 5v21H7z"/><path d="M20 3v5h5M11 14h10M11 19h10M11 24h6"/>',
  request: '<path d="M2 8h16v14H2zM18 13h6l6 5v4H18"/><circle cx="8" cy="23.500" r="2.500"/><circle cx="24" cy="23.500" r="2.500"/>',
  run: '<path d="M3 13L16 4l13 9v15H3z"/><path d="M10 20.500h11M17 16.500l4 4-4 4"/>',
  backup: '<path d="M16 3v15M10 12.500l6 6 6-6"/><path d="M4 20v8h24v-8"/>',
  bars: '<path d="M3 8h26M6 8v20M26 8v20"/><path d="M13 8v4M19 8v4M10.500 23v-8l2.500-3 2.500 3v8zM16.500 23v-8l2.500-3 2.500 3v8z"/>',
  events: '<path d="M4 7h24v21H4zM4 13h24M10 3v7M22 3v7"/><path d="M10 18h3M19 18h3M10 23h3M19 23h3"/>',
  camera: '<path d="M4 10h6l2-4h8l2 4h6v16H4z"/><circle cx="16" cy="17.500" r="5"/>',
  home: '<path d="M4 15L16 5l12 10M7 13v14h18V13M13 27v-8h6v8"/>',
  onhand: '<path d="M5 9l11-5 11 5v14l-11 5-11-5zM5 9l11 5 11-5M16 14v14"/>',
  summary: '<path d="M5 27h22M9 27V17M16 27V6M23 27V12"/>',
  empties: '<path d="M5 11h22l-2 16H7zM3 7h26v4H3z"/>',
  check: '<path d="M14 5a9 9 0 1 0 0 18a9 9 0 0 0 0-18zM20.500 20.500l7 7"/><path d="M10 14l3 3 5-6"/>',
  numbers: '<path d="M12 5l-3 22M23 5l-3 22M5 12h23M4 20h23"/>',
  checklist: '<path d="M5 8l2.500 2.500L12 6M5 20l2.500 2.500L12 18M17 9h10M17 21h10"/>',
  // one picture per location
  BR: '<path d="M5 4v24M27 4v24M5 14h22M5 25h22"/><path d="M9 8h6v6H9zM18 19h6v6h-6z"/>',
  O1: unit(1), O2: unit(2), O3: unit(3),
  FL: '<path d="M5 28V7h22v21M2 28h6M24 28h6"/><path d="M11 7v3l-3 3v8h6v-8zM21 7v3l-3 3v8h6v-8z"/>',
};
const icon = kind => `<span class="ic ${kind}" aria-hidden="true"><svg viewBox="0 0 32 32">${ICONS[kind]}</svg></span>`;
const KIND_ICON = { filled: 'new', moved: 'move', emptied: 'empty', disposed: 'empty', edited: 'edit', counted: 'edit' };

let api, me, lists;
let section = 'home', unsaved = null;   // unsaved(): true when leaving this screen would lose something typed in
let screenNo = 0;   // so a slow answer never draws over a screen the person has already left

// The store's own date, whatever the phone's clock is set to
const today = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York' }).format(new Date());
const showDate = d => { if (!d) return ''; const [y, m, day] = d.split('-').map(Number); return `${m}/${day}/${y}`; };

function toast(text) {
  const t = $('#toast');
  t.textContent = text; t.classList.add('show');
  clearTimeout(toast.timer); toast.timer = setTimeout(() => t.classList.remove('show'), 3500);
}
function header(title, back) {
  top_.innerHTML = back ? `<button id="back">‹ Back</button><h1>${esc(title)}</h1><span class="gap"></span>`
    : `<h1>${me ? '<img class="mark" src="mark.png?v=1" alt="">' : ''}${esc(title)}</h1>${me ? `<button id="account" aria-label="Account and settings">${esc(me.initials)}</button>` : ''}`;
  if (back) setBack(home);
  else if (me) $('#account').onclick = account;
}
// Every way off a screen goes through here, so a stray tap can't lose what was typed
function leave(go) {
  if (unsaved?.() && !confirm('Leave without saving?')) return;
  $('#toast').classList.remove('show');   // so an old message can't cover a button on the next screen
  go();
}
const setBack = go => { $('#back').onclick = () => leave(go); };
// The bar at the bottom of every screen once signed in
const TABS = [['home', 'Home', 'home'], ['count', 'Count', 'checklist'], ['reports', 'Reports', 'summary']];
function bottomBar() {
  const nav = $('#nav'), go = { home, count: countHome, reports: reportsHome };
  nav.hidden = !me;
  nav.innerHTML = TABS.map(([k, t, i]) => `<button data-tab="${k}"${k === section ? ' aria-current="page"' : ''}><svg viewBox="0 0 32 32" aria-hidden="true">${ICONS[i]}</svg>${t}</button>`).join('');
  nav.querySelectorAll('button').forEach(b => { b.onclick = () => leave(go[b.dataset.tab]); });
}
function start(title, html, back = true) {
  screenNo++; unsaved = null; bottomBar(); header(title, back); main.innerHTML = html; scrollTo(0, 0);
  return screenNo;
}
const LOGO = '<img class="logo" src="logo.png?v=1" width="720" height="293" alt="Style Encore">';
const problem = text => `<p class="note bad" role="alert">${esc(text)}</p>`;
function showProblem(e, box = $('#problem')) {
  if (e.signedOut) { me = null; signIn(e.message); return; }
  if (box) { box.innerHTML = problem(e.message); box.scrollIntoView({ block: 'nearest' }); }
}
// Runs a button's work once: no double taps, and problems show on the screen
async function busy(btn, work) {
  if (btn.disabled) return;
  const label = btn.textContent, at = screenNo;
  btn.disabled = true; btn.textContent = 'Saving…';
  const box = $('#problem'); if (box) box.innerHTML = '';
  try { await work(); } catch (e) { if (at === screenNo || e.signedOut) showProblem(e); }
  finally { btn.disabled = false; btn.textContent = label; }
}

// ---------------------------------------------------------------- new versions
// Looks for a newer posted version when the app opens and each time someone comes back to it. The ?v= number in
// index.html is the version. The address gets ?v= too, so the phone and GitHub can't hand back an older saved copy.
const VERSION = Number(new URL(import.meta.url).searchParams.get('v'));
let lastCheck = 0;
async function checkVersion() {
  if (document.hidden || Date.now() - lastCheck < 60000) return;
  lastCheck = Date.now();
  try {
    const page = await (await fetch(`${location.pathname}?check=${Date.now()}`, { cache: 'no-store' })).text();
    const newest = Number(page.match(/js\/app\.js\?v=(\d+)/)?.[1]);
    if (!(newest > VERSION)) return;
    const bar = $('#update');
    bar.hidden = false;
    bar.onclick = () => {
      if ([...document.querySelectorAll('button')].some(b => b.textContent === 'Saving…')) return;   // let a save finish
      leave(() => { const u = new URL(location.href); u.searchParams.set('v', newest); location.replace(u); });
    };
  } catch { /* no signal: try again next time */ }
}
document.addEventListener('visibilitychange', checkVersion);
addEventListener('pageshow', checkVersion);
checkVersion();

// ---------------------------------------------------------------- sign in
// The eye inside a password box shows or hides what was typed. It always starts hidden, and hides again on submit.
const eye = `<button type="button" id="eye" aria-label="Show password" aria-pressed="false"><svg viewBox="0 0 32 32" aria-hidden="true"><path d="M3 16s5-9 13-9 13 9 13 9-5 9-13 9S3 16 3 16z"/><circle cx="16" cy="16" r="4"/><path class="slash" d="M6 27L26 5"/></svg></button>`;
function wireEye() {
  const set = on => { $('#pw').type = on ? 'text' : 'password'; $('#eye').setAttribute('aria-pressed', on); $('#eye').setAttribute('aria-label', on ? 'Hide password' : 'Show password'); };
  $('#eye').onpointerdown = ev => ev.preventDefault();   // keeps the keyboard open
  $('#eye').onclick = () => set($('#pw').type === 'password');
  $('#f').addEventListener('submit', () => set(false));
}
function signIn(message) {
  start('Backstock Manager', `
    ${LOGO}
    <form id="f">
      <div id="problem">${message ? problem(message) : ''}</div>
      <div class="field"><label for="email">Email</label><input id="email" type="email" autocomplete="username" autocapitalize="off" required></div>
      <div class="field"><label for="pw">Password</label><span class="pw"><input id="pw" type="password" autocapitalize="off" autocorrect="off" spellcheck="false" autocomplete="current-password" required>${eye}</span></div>
      <button class="go">Sign in</button>
      <p class="muted">You stay signed in on this phone. Forgot your password? Ask an admin to text you a link.</p>
    </form>`, false);
  wireEye();
  $('#f').onsubmit = ev => {
    ev.preventDefault();
    busy($('.go'), async () => { await api.signIn($('#email').value.trim().toLowerCase(), $('#pw').value); await enter(); });
  };
}
// Someone opened an invite or a password link that an admin texted them
const joinCode = () => /^#join=(.*)$/.exec(location.hash)?.[1];
async function join(token) {
  const at = start('Backstock Manager', `${LOGO}<div id="problem"></div><p class="muted" id="wait">Opening your link…</p>`, false);
  let who;
  try { who = await api.staffLink(token); }
  catch (e) {
    if (at !== screenNo) return;
    $('#wait').remove(); showProblem(e);
    main.insertAdjacentHTML('beforeend', `${e.status === 400 ? '' : button('retry', 'Try again', 'go')}${button('signin', 'Go to sign in')}`);
    if ($('#retry')) $('#retry').onclick = () => join(token);
    $('#signin').onclick = () => { history.replaceState(null, '', location.pathname + location.search); enter(); };
    return;
  }
  if (at !== screenNo) return;
  main.innerHTML = `${LOGO}<p class="hello">Hi, ${esc(who.name.split(' ')[0])}!</p><p class="muted">Choose ${who.is_new ? 'a' : 'a new'} password. You will sign in with this email and password.</p>
    <form id="f"><div class="field"><label for="email">Your email</label><input id="email" type="email" autocomplete="username" value="${esc(who.email)}" readonly></div>
      <div class="field"><label for="pw">Password, 8 or more characters</label><span class="pw"><input id="pw" type="password" autocapitalize="off" autocorrect="off" spellcheck="false" autocomplete="new-password" minlength="8" maxlength="72" required>${eye}</span></div>
      <div id="problem"></div><button class="go">Save and sign in</button></form>`;
  wireEye();
  let saved = false;
  $('#f').onsubmit = ev => {
    ev.preventDefault();
    busy($('.go'), async () => {
      if (!saved) { await api.staffLink(token, $('#pw').value); saved = true; $('#pw').readOnly = true; history.replaceState(null, '', location.pathname + location.search); }
      await api.signIn(who.email, $('#pw').value);
      if (!who.is_new) return enter();
      start('Backstock Manager', `${LOGO}<p class="note good">You're all set, ${esc(who.name.split(' ')[0])}!</p>
        <div class="card"><b>Put the app on your phone</b><ul class="tips"><li>iPhone: tap the Share button in Safari, then <b>Add to Home Screen</b>.</li><li>Android: tap the ⋮ menu, then <b>Add to Home screen</b>.</li>
        <li>Open it from the new icon and sign in once with <b>${esc(who.email)}</b> and the password you just chose.</li></ul></div>${button('open', 'Open the app now', 'go')}`, false);
      $('#open').onclick = enter;
    });
  };
}
// null = this database doesn't have setup file 0003 yet: the app works, without labels and refill
// Seasons in the paper code card's order, and A to Z inside each one. Dashes and slashes don't count, so "Dresses -Maxi" comes before "Dresses - Short".
const readSubs = async () => {
  const subs = await api.read('subcategories', 'order=sort'), seasons = [...new Set(subs.map(s => s.season))], plain = s => s.name.replace(/[^a-z0-9]+/gi, ' ');
  return subs.sort((a, b) => seasons.indexOf(a.season) - seasons.indexOf(b.season) || plain(a).localeCompare(plain(b)));
};
const readLabels = () => api.read('special_labels', 'order=name').catch(e => { if (e.status === 404) return null; throw e; });
// false until the database has setup file 0006
const hasSheets = () => api.read('scan_batches_now', 'limit=1').then(() => true, e => { if (e.status === 404) return false; throw e; });
// false until the database has setup file 0008
const hasReader = () => api.read('scan_pages_now', 'limit=1').then(() => true, e => { if (e.status === 404) return false; throw e; });
// false until the database has setup file 0007
const hasRequests = () => api.read('bin_requests_now', 'limit=1').then(() => true, e => { if (e.status === 404) return false; throw e; });
// false until the database has setup file 0010
const hasRuns = () => api.read('storage_runs', 'limit=1').then(() => true, e => { if (e.status === 404) return false; throw e; });
// The newest setup file this database has, from file 0011 on; 0 before that
const setupNow = () => api.read('setup_now', 'limit=1').then(r => r[0]?.version ?? 0, e => { if (e.status === 404) return 0; throw e; });
async function getReady() {
  const [person] = await api.read('staff', `user_id=eq.${api.userId()}`);
  if (!person || !person.active) return null;
  const [locations, colors, subcategories, labels, sheets, requests, reader, runs, setup] = await Promise.all([
    api.read('locations', 'order=sort'), api.read('label_colors', 'order=sort'), readSubs(), readLabels(), hasSheets(), hasRequests(), hasReader(), hasRuns(), setupNow()]);
  return { me: person, lists: { locations, colors, subcategories, labels, sheets, requests, reader, runs, setup } };
}
// With an unfinished storage run on this phone, the app opens without a signal too, straight to that run
async function enter() {
  if (!api.signedIn()) return signIn();
  run = null;
  const last = stored(LAST), waiting = last?.user === api.userId() && keptRun(last.me.id);
  try {
    const got = await (waiting ? Promise.race([getReady(), new Promise((_, no) => setTimeout(() => no(Object.assign(new Error('No connection.'), { offline: true })), 7000))]) : getReady());
    if (!got) { await api.signOut(); return signIn('This login is not on the active staff list. Ask an admin to add you.'); }
    ({ me, lists } = got);
    store(LAST, { user: api.userId(), me, lists });
    home();
  } catch (e) {
    if ((e.offline || e.paused) && waiting) { ({ me, lists } = last); runHome(); toast(e.paused ? 'The database is paused. Your list is on this phone.' : 'No signal. Your list is on this phone.'); return; }
    if (e.signedOut) return signIn(e.message);
    if (!main.querySelector('#f')) {
      start('Backstock Manager', `${problem(e.message)}<button class="go" id="again">Try again</button>`, false);
      $('#again').onclick = enter;
    } else throw e;
  }
}

// ---------------------------------------------------------------- home
const WHAT = { filled: 'New', moved: 'Moved', emptied: 'Emptied', disposed: 'Thrown out', edited: 'Edited', counted: 'Counted' };
// A bar that opens and closes a list. Each phone remembers its own choice; closed to start with.
const LATEST = 'bsm-latest-open', FINISHED = 'bsm-finished-open', SAVED = 'bsm-saved-open', CLOSED = 'bsm-closed-open', folds = {};
const isOpen = key => { try { folds[key] ??= localStorage.getItem(key) === '1'; } catch { /* private mode */ } return !!folds[key]; };
const foldBar = (id, title, box) => `<button type="button" class="fold" id="${id}" aria-controls="${box}"><b>${title}</b><span></span></button><div id="${box}" class="folded"></div>`;
function wireFold(id, box, key, draw) {
  const show = () => {
    $(`#${id}`).setAttribute('aria-expanded', isOpen(key)); $(`#${id} span`).textContent = isOpen(key) ? 'Hide ▴' : 'Show ▾';
    $(`#${box}`).innerHTML = '';
    if (isOpen(key)) draw();
  };
  $(`#${id}`).onclick = () => {
    folds[key] = !isOpen(key);
    try { localStorage.setItem(key, folds[key] ? '1' : '0'); } catch { /* private mode */ }
    show();
  };
  show();
}
function home() {
  section = 'home';
  const going = run ?? keptRun(me.id);
  const at = start('Backstock Manager', `
    <p class="hello">Hi, ${esc(me.name.split(' ')[0])}!</p><p class="muted">What are you doing with a bin?</p>
    <div class="tiles">${[['new', 'New bin', 'A full bin, ready to log'], ['move', 'Move bins', 'To or from storage'],
      ['empty', 'Empty bin', 'To the floor or tossed'], ['edit', 'Look up / Edit', 'Find or fix a bin']].map(([k, t, d]) =>
      `<button data-go="${k}">${icon(k)}<b>${t}</b><small>${d}</small></button>`).join('')}</div>
    <div id="barsdue"></div><div id="nextevent"></div>
    ${lists.runs ? `<div class="rows one"><button data-go="run">${icon('run')}<span><b>Storage run</b><small>${going ? `<em class="going">${going.sent ? 'Waiting to save' : 'Not finished'} · ${plural(Object.keys(going.picks).length, 'bin')}</em>` : 'Plan a trip to or from storage'}</small></span></button></div>` : ''}
    ${lists.requests ? `<div class="rows one"><button data-go="requests">${icon('request')}<span><b>Bin requests</b><small id="waiting">Ask for bins, or send some to storage</small></span></button></div>` : ''}
    ${lists.sheets ? `<div class="rows one"><button data-go="sheets">${icon('sheet')}<span><b>Paper sheets</b><small>${lists.reader ? 'Take a photo, check it and save it' : 'Check a written sheet and save it'}</small></span></button></div>` : ''}
    <div id="backupdue"></div>
    ${foldBar('latest', 'Latest changes', 'recent')}
    <div class="ed">${icon('ed')}<span><b>Ask Ed</b><small>Your inventory assistant. He moves in once counts and reports are done.</small></span></div>
    <div class="lightdark">${radios('look', 'Light or dark, on this phone', [{ value: 'phone', text: 'Automatic' }, { value: 'light', text: 'Light' }, { value: 'dark', text: 'Dark' }], LOOK.get())}</div>`, false);
  const go = { new: newBin, move: moveBins, empty: emptyBin, edit: editBin, sheets: sheetsHome, requests: requestsHome, run: runHome };
  document.querySelectorAll('[data-go]').forEach(b => { b.onclick = () => go[b.dataset.go](); });
  document.querySelectorAll('[name=look]').forEach(r => { r.onchange = () => LOOK.set(r.value); });
  waitingRequests(); eventsRow(); barsDue(); backupDue();
  wireFold('latest', 'recent', LATEST, () => { $('#recent').innerHTML = '<p class="muted">Loading…</p>'; latestChanges(at); });
}
async function latestChanges(at) {
  try {
    const rows = await api.read('recent_changes', 'kind=neq.counted&order=entered_at.desc,id.desc&limit=15');
    if (at !== screenNo || !isOpen(LATEST)) return;
    $('#recent').innerHTML = rows.length ? `<ul class="list">${rows.map(r => `<li>${icon(KIND_ICON[r.kind])}<span><b>${esc(r.bin_no)}</b> ${WHAT[r.kind]}${
      r.kind === 'moved' ? ` to ${esc(r.to_name)}` : ''}<small>${esc(r.subcategory || 'Empty bin')}</small></span>
      <small>${showDate(r.happened_on)}<br>${esc(r.initials)}</small></li>`).join('')}</ul>${rows.length > 5 ? button('more', 'Show more') : ''}` : '<p class="muted">Nothing yet.</p>';
    if ($('#more')) { const extra = [...document.querySelectorAll('#recent li')].slice(5); extra.forEach(l => { l.hidden = true; });
      $('#more').onclick = () => { extra.forEach(l => { l.hidden = false; }); $('#more').remove(); }; }
  } catch (e) { if ((at === screenNo && isOpen(LATEST)) || e.signedOut) showProblem(e, $('#recent')); }
}

// ---------------------------------------------------------------- form pieces
const binField = `<div class="field"><label for="bin">Bin #</label>
  <input id="bin" class="binno" inputmode="numeric" pattern="[0-9]*" maxlength="3" autocomplete="off" placeholder="000"></div>`;
const dateField = (label, value = today()) => `<div class="field"><label for="date">${label}</label><input id="date" type="date" max="${today()}" value="${value}"></div>`;
const radios = (name, legend, items, value) => `<fieldset class="field"><legend>${legend}</legend><div class="choices">${items.map(i =>
  `<label><input type="radio" name="${name}" value="${esc(i.value)}"${i.value === value ? ' checked' : ''}><span>${i.dot ? `<i class="dot" style="background:${i.dot}"></i>` : ''}${esc(i.text)}</span></label>`).join('')}</div></fieldset>`;
const picked = name => $(`input[name=${name}]:checked`)?.value ?? null;
// Where a bin can be. The floor has no bins, so it is offered only for a bin already marked there (keep), to correct it.
const binPlaces = keep => lists.locations.filter(l => (l.active && l.code !== 'FL') || (keep && l.code === keep));
const places = (legend, value, name = 'loc') => radios(name, legend, binPlaces(value)
  .map(l => ({ value: l.code, text: l.name.replace('Offsite Storage', 'Offsite') })), value);

const labelBox = (name, on) => `<label><input type="checkbox" name="label" value="${esc(name)}"${on ? ' checked' : ''}><span>${esc(name)}</span></label>`;
const canAddLabel = () => !!lists.labels?.some(l => 'added_by' in l);   // false until the database has setup file 0005
const labelBoxes = (has = []) => {
  const names = (lists.labels || []).filter(l => l.active || has.includes(l.name)).map(l => l.name);
  return names.length || canAddLabel() ? `<fieldset class="field"><legend>Special label, if any</legend><div class="choices" id="labelpick">${names.map(n => labelBox(n, has.includes(n))).join('')}${
    canAddLabel() ? '<button type="button" id="newlabel">+ New label</button>' : ''}</div>
    <div id="labeladd" hidden><label for="labelname">New label name</label><div class="addrow"><input id="labelname" maxlength="30" autocapitalize="words" autocomplete="off">${button('labelsave', 'Add')}</div>
      <div id="labelproblem"></div></div></fieldset>` : '';
};
// Holidays and clothing types already have a subcategory, which keeps those bins together in reports
const subLike = text => {
  const words = text.toLowerCase().split(' ').filter(w => w.length > 4);
  return lists.subcategories.filter(s => s.active && words.some(w => s.name.toLowerCase().includes(w))).sort((a, b) => a.sort - b.sort)[0];
};
// Adds a label to the store's list and ticks it on this bin, without leaving the form
function wireNewLabel() {
  if (!$('#newlabel')) return;
  const open = on => { $('#labeladd').hidden = !on; $('#newlabel').hidden = on; $('#labelproblem').innerHTML = ''; if (on) $('#labelname').focus(); };
  $('#newlabel').onclick = () => open(true);
  $('#labelname').onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); $('#labelsave').click(); } };
  $('#labelsave').onclick = async () => {
    const box = $('#labeladd'), btn = $('#labelsave'), typed = $('#labelname').value.trim().replace(/\s+/g, ' ');
    if (btn.disabled) return;
    if (!typed) return open(false);
    const sub = subLike(typed);
    if (sub && !lists.labels.some(l => l.name.toLowerCase() === typed.toLowerCase())
      && !confirm(`There is already a subcategory called "${sub.name}". If that fits, tap Cancel and pick it as the subcategory.\n\nAdd "${typed}" as a special label anyway?`)) return;
    btn.disabled = true;
    try {
      const name = await api.run('add_special_label', { p_name: typed });
      if (!lists.labels.some(l => l.name === name)) lists.labels.push({ name, active: true, added_by: me?.initials });
      if (!box.isConnected) return;
      let tick = [...document.querySelectorAll('input[name=label]')].find(i => i.value === name);
      if (!tick) { $('#newlabel').insertAdjacentHTML('beforebegin', labelBox(name)); tick = $('#newlabel').previousElementSibling.querySelector('input'); }
      tick.checked = true; $('#labelname').value = ''; open(false); $('#problem').innerHTML = '';
    } catch (e) { if (box.isConnected || e.signedOut) showProblem(e, $('#labelproblem')); }
    finally { btn.disabled = false; }
  };
}
const subField = (id, label = 'Subcategory', none = 'Choose…') => `<div class="field"><label for="sub">${label}</label><select id="sub"><option value="">${none}</option>${
  [...new Set(lists.subcategories.map(s => s.season))].map(se => `<optgroup label="${esc(se)}">${lists.subcategories.filter(s => s.season === se && (s.active || s.id === id)).map(s =>
    `<option value="${s.id}"${s.id === id ? ' selected' : ''}>${esc(s.name)}</option>`).join('')}</optgroup>`).join('')}</select></div>`;
// Whole seasons first, then every subcategory under its season. A season's value starts with "season:".
const kindOptions = (was = '') => {
  const seasons = [...new Set(lists.subcategories.filter(s => s.active).map(s => s.season))];
  return `<optgroup label="A whole season">${seasons.map(s => `<option value="season:${esc(s)}"${was === `season:${s}` ? ' selected' : ''}>All ${esc(s)}</option>`).join('')}</optgroup>${
    seasons.map(se => `<optgroup label="${esc(se)}">${lists.subcategories.filter(s => s.season === se && (s.active || `${s.id}` === was)).map(s =>
      `<option value="${s.id}"${`${s.id}` === was ? ' selected' : ''}>${esc(s.name)}</option>`).join('')}</optgroup>`).join('')}`;
};
function detailFields(b = {}, askPlace = true) {
  return `
    ${subField(b.subcategory_id)}
    ${radios('color', 'Label color', lists.colors.filter(c => c.active || c.code === b.label_color).map(c => ({ value: c.code, text: c.code, dot: COLORS[c.code] })), b.label_color)}
    <div id="colorwarn"></div>
    ${askPlace ? places('Location', b.location_code) : ''}
    ${dateField('Date packed', b.packed_on || today())}
    <label class="check"><input type="checkbox" id="first"${b.first_out ? ' checked' : ''}> ⭐ First Out (use this bin first)</label>
    ${labelBoxes(b.labels)}
    <div class="field"><label for="notes">Notes</label><input id="notes" value="${esc(b.notes)}" autocomplete="off"></div>`;
}
// Changing the subcategory picks its usual label color. It can still be changed; a mismatch is pointed out, not blocked.
function wireDetails() {
  let typed = false;
  $('#rest').oninput = () => { typed = true; };
  unsaved = () => typed && !!$('#sub');
  const usual = () => lists.subcategories.find(s => s.id === Number($('#sub').value))?.usual_color;
  const warn = () => {
    const u = usual(), c = picked('color');
    $('#colorwarn').innerHTML = u && c && u !== c ? `<p class="note warn">${lists.subcategories.find(s => s.id === Number($('#sub').value)).season === 'Men\'s' ? `Men's labels are always ${esc(u)}. If the label really is ${esc(c)}, check the subcategory.` : `This subcategory usually has a ${esc(u)} label. Save anyway if the label really is ${esc(c)}.`}</p>` : '';
  };
  $('#sub').onchange = () => {
    const box = usual() && $(`input[name=color][value="${usual()}"]`);
    if (box) box.checked = true;
    warn();
  };
  document.querySelectorAll('input[name=color]').forEach(r => { r.onchange = warn; });
  warn();
  wireNewLabel();
}
// Staff don't count items; the database uses the subcategory's items-per-bin estimate. A count already saved is kept.
function details(binNo, b = {}, place = picked('loc')) {
  const d = { p_bin_no: binNo, p_subcategory_id: Number($('#sub').value) || null, p_label_color: picked('color'), p_location: place,
    p_packed_on: $('#date').value || null, p_item_count: b.item_count ?? null, p_first_out: $('#first').checked, p_notes: $('#notes').value };
  if (lists.labels) d.p_labels = [...document.querySelectorAll('input[name=label]:checked')].map(i => i.value);
  if ($('#labelname')?.value.trim()) throw new Error('You typed a new label. Tap Add next to it, or clear it, then save.');
  if (!d.p_subcategory_id) throw new Error('Please pick a subcategory.');
  if (!d.p_label_color) throw new Error('Please pick the label color.');
  if (!d.p_location) throw new Error('Please pick a location.');
  if (!d.p_packed_on) throw new Error('Please enter the date.');
  return d;
}

const findBin = async no => (await api.read('bins_now', `bin_no=eq.${no}`))[0] || null;
const binCard = b => `<div class="card bincard"${COLORS[b.label_color] ? ` style="--tag:${COLORS[b.label_color] === '#fff' ? '#d9d2ca' : COLORS[b.label_color]}"` : ''}>
  <div class="head"><strong>Bin ${esc(b.bin_no)}</strong><span class="pill ${esc(b.status)}">${{ Active: 'Full', Empty: 'Empty', Disposed: 'Thrown out' }[b.status]}</span></div>${b.first_out ? '⭐ First Out<br>' : ''}${missingTag(b) && `${missingTag(b)}<br>`}${
  b.status === 'Active' ? `${esc(b.subcategory)} · ${esc(b.label_color || 'no color')}<br>${b.labels?.length ? `${b.labels.map(l => `<span class="tag">${esc(l)}</span>`).join('')}<br>` : ''}` : ''}${esc(b.location || 'No location')}${
  b.status === 'Active' ? `<br><span class="muted">Packed ${showDate(b.packed_on)} (${b.days_old} days)${b.items_estimate == null ? '' : ` · about ${b.items_estimate} items`}</span>` : ''}${
  b.notes ? `<br><span class="muted">${esc(b.notes)}</span>` : ''}</div>`;

// Looks the bin up as soon as 3 digits are in. show(bin or null, number) draws what comes next.
function watchBin(show) {
  const input = $('#bin'), rest = $('#rest'), at = screenNo;
  let typed = false;   // something was filled in below the number
  const look = async () => {
    typed = false;
    input.value = input.value.replace(/\D/g, '');
    const no = input.value;
    rest.innerHTML = '';
    if (no.length < 3) return;
    rest.innerHTML = '<p class="muted">Looking…</p>';
    try {
      const b = await findBin(no);
      if (at === screenNo && input.value === no) { rest.innerHTML = ''; show(b, no); }
    } catch (e) { if ((at === screenNo && input.value === no) || e.signedOut) showProblem(e, rest); }
  };
  input.oninput = look;
  // The next bin without backspacing (owner, 2026-12-30): tap Next bin, or just type on. What was filled in below is never dropped unasked.
  input.insertAdjacentHTML('afterend', '<button type="button" class="nextbin" id="nextbin">Next bin</button>');
  rest.addEventListener('input', () => { typed = true; });
  const saving = () => $('#save', rest)?.disabled;
  const restart = value => { unsaved = null; input.value = value; input.dispatchEvent(new Event('input', { bubbles: true })); input.focus(); };
  $('#nextbin').onclick = () => {
    if (saving() || (typed && rest.childElementCount && !confirm(`Go to the next bin? What you filled in for bin ${input.value} is not saved.`))) return;
    restart('');
  };
  input.addEventListener('beforeinput', ev => {
    if (input.value.length < 3 || !/^\d$/.test(ev.data || '') || input.selectionStart !== input.selectionEnd) return;
    ev.preventDefault();
    if (!saving() && !(typed && rest.childElementCount)) restart(ev.data);
  });
  if (input.value) look(); else input.focus();
}
const setBin = no => { if (no) $('#bin').value = no; };
const button = (id, text, cls = 'plain') => `<button type="button" class="${cls}" id="${id}">${text}</button>`;

// ---------------------------------------------------------------- new bin
function newBin(no) {
  start('New bin', `${binField}<div id="rest"></div>${stackLink()}`);
  setBin(no); wireStackLink();
  watchBin((b, n) => {
    const rest = $('#rest');
    if (b?.status === 'Active') {
      rest.innerHTML = `<p class="note warn">The app still shows bin ${n} as full. Check the number on the bin.</p>${binCard(b)}
        ${lists.labels ? button('refill', 'It was emptied and refilled') : ''}${button('toEmpty', 'Empty this bin')}${button('toEdit', 'Edit this bin')}`;
      $('#toEmpty').onclick = () => emptyBin(n); $('#toEdit').onclick = () => editBin(n);
      if ($('#refill')) $('#refill').onclick = () => fillForm(n, `Bin ${n} held ${b.subcategory}. Enter what is in it now. The app records the emptying too.`, 'refill_bin');
      return;
    }
    if (b?.status === 'Disposed') {
      rest.innerHTML = `<p class="note warn">The app says bin ${n} was thrown out. Check the number.</p>${canReturn() ? button('back2use', `Number is right, bin ${n} is in use`) : ''}`;
      if (canReturn()) $('#back2use').onclick = () => fillForm(n, 'Copy what is written on the bin.', 'fill_bin', true);
      return;
    }
    fillForm(n, b ? `${shownAs(b)} Enter what is in it now.` : 'This number is new to the app.', 'fill_bin');
    if (!b && canStack()) { rest.insertAdjacentHTML('afterbegin', button('bare', 'It is empty, nothing in it yet')); $('#bare').onclick = () => emptyStack(n); }
  });
}
// From setup file 0011 on, the label wins: a bin marked thrown out can be used again, and an older label date is accepted.
// An older date can also be a typing mistake, so it is asked first.
const canReturn = () => lists.setup >= 11;
async function askOlder(n, date) {
  if (!canReturn()) return;   // the database still refuses it, and says why
  const [last] = await api.read('recent_changes', `bin_no=eq.${n}&kind=neq.edited&order=happened_on.desc&limit=1`);
  if (last?.happened_on > date && !confirm(`The app has a newer change to bin ${n}, on ${showDate(last.happened_on)}. Is ${showDate(date)} really the date on the label?`))
    throw new Error('Not saved. Check the date.');
}
// Said wherever a bin is filled in that the app has as empty or thrown out: it may have been marked that way by mistake
const shownAs = b => b?.status === 'Empty' ? `The app shows bin ${b.bin_no} as empty.` : b?.status === 'Disposed' ? `The app says bin ${b.bin_no} was thrown out.` : '';
const shownNote = b => shownAs(b) && `<p class="note warn">${esc(shownAs(b))}</p>`;
function fillForm(n, intro, action, fromLabel = false, after = newBin) {
  $('#rest').innerHTML = `<p class="muted">${esc(intro)}</p>${detailFields({ location_code: 'BR' })}<div id="problem"></div><button class="go" id="save">Save bin ${n}</button>`;
  wireDetails();
  if (fromLabel) $('#date').value = '';   // the date on the label, not today
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const d = details(n);
    await askOlder(n, d.p_packed_on);
    await api.run(action, d);
    toast(`Bin ${n} saved`); after();
  });
}

// Moves or empties a bin. The database refuses a date before the bin's newest change, but staff often enter things late,
// so the change is saved with that newer date instead. Returns the date used when it differs from the one entered.
async function runDated(action, args) {
  try { await api.run(action, args); return null; } catch (e) {
    if (!/already has a newer change/.test(e.message)) throw e;
    const [last] = await api.read('recent_changes', `bin_no=eq.${args.p_bin_no}&kind=neq.edited&order=happened_on.desc&limit=1`);
    if (!last || !(last.happened_on > args.p_on)) throw e;
    await api.run(action, { ...args, p_on: last.happened_on });
    return last.happened_on;
  }
}
const lateNote = (did, late) => late.length ? `<p class="note warn" role="status">${did}, but ${late.length === 1 ? 'this bin' : 'these bins'} already had a newer change, so the app used that date: ${
  late.map(([n, d]) => `<b>${esc(n)}</b> on ${showDate(d)}`).join(', ')}.</p>` : '';

// ---------------------------------------------------------------- paper sheets
// Lines read from a photographed sheet wait here. The app compares them with the bins, asks everything it isn't sure of
// in date order, shows the full list, and saves nothing until someone taps Save. Rules: design/sheet-reading-rules.md
const DID = { filled: 'New full bin', emptied: 'Emptied', moved: 'Moved' };   // a line of a count sheet is 'counted'
const siteName = code => lists.locations.find(l => l.code === code)?.name || '';
const subOf = id => lists.subcategories.find(s => s.id === Number(id));
const knownLabel = t => lists.labels.find(l => l.active && l.name.toLowerCase() === t.toLowerCase())?.name;

async function sheetsHome(note = '') {
  if (section !== 'count') section = 'home';   // opened from Count, it stays under Count
  const at = start('Paper sheets', `${note}<p class="muted">Check what was written on a paper sheet, then save it all at once.</p>
    ${lists.reader ? `<div class="rows addphoto"><button id="photo">${icon('camera')}<span><b>Add a photo of a sheet</b><small>Take one photo of each page</small></span></button></div>` : ''}
    <div id="waiting"><p class="muted">Loading…</p></div>
    <div class="rows one"><button id="blank">${icon('sheet')}<span><b>Print blank sheets</b><small>Always the newest version</small></span></button></div>
    ${cfg.env === 'test' ? `${button('made', 'Make a practice page')}<p class="muted">Makes up a page with new bin numbers in the 900s, so you can try the questions.</p>` : ''}
    <div id="problem"></div>`);
  if (section === 'count') setBack(countHome);
  $('#blank').onclick = () => blankSheets(sheetsHome);
  if ($('#photo')) {
    let kept = [];
    $('#photo').onclick = () => photoPages(kept.map(p => showPage({ ...p, kept: true })));
    keptPages().then(all => { kept = all; if (kept.length && at === screenNo) $('#photo small').textContent = `${plural(kept.length, 'page')} on this phone, not sent yet`; });
  }
  if ($('#made')) $('#made').onclick = ev => busy(ev.currentTarget, async () => {
    const id = await practicePage();
    if (at === screenNo) openSheet(id);
  });
  try {
    const all = await api.read('scan_batches_now', 'status=neq.discarded&order=added_at.desc&limit=30');
    if (at !== screenNo) return;
    const ofList = canList() ? await api.read('count_lists_now', 'closed_at=is.null&order=id') : [], listOf = b => ofList.find(l => String(l.batch_id) === String(b.id));
    if (at !== screenNo) return;
    const open = all.filter(b => b.status === 'open'), saved = all.filter(b => b.status === 'saved').slice(0, 5);
    const unread = lists.reader && open.length ? await api.read('scan_pages_now', `batch_id=in.(${open.map(b => b.id).join(',')})&status=in.(reading,failed)`) : [];
    if (at !== screenNo) return;
    const day = t => showDate(new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York' }).format(new Date(t)));
    const left = b => unread.filter(p => String(p.batch_id) === String(b.id));
    $('#waiting').innerHTML = `${open.length ? `<div class="rows">${open.map(b => listOf(b) ? `<button data-oflist="${listOf(b).id}">${icon('checklist')}<span><b>List ${listOf(b).id}, ${esc(siteName(listOf(b).location_code))}</b><small>${pagesIn(listOf(b))}</small></span></button>` : `<button data-sheet="${b.id}">${icon('sheet')}<span><b>${
        !left(b).length ? 'Waiting to be checked' : left(b).some(p => p.being_read) ? 'Being read' : `${plural(left(b).length, 'page')} not read yet`}</b>
        <small>${b.lines} lines, ${b.pages} page${Number(b.pages) === 1 ? '' : 's'} · added ${day(b.added_at)} by ${esc(b.added_by)}</small></span></button>`).join('')}</div>` : '<p class="note good">No sheets waiting.</p>'}
      ${saved.length ? foldBar('savedbar', 'Saved', 'savedlist') : ''}`;
    if (saved.length) wireFold('savedbar', 'savedlist', SAVED, () => { $('#savedlist').innerHTML = `<ul class="list">${saved.map(b => `<li>${icon('sheet')}<span>${b.saved} change${Number(b.saved) === 1 ? '' : 's'}<small>from ${b.lines} lines</small></span><small>${day(b.closed_at)}<br>${esc(b.closed_by)}</small></li>`).join('')}</ul>`; });
    document.querySelectorAll('[data-sheet]').forEach(b => { b.onclick = () => openSheet(Number(b.dataset.sheet)); });
    document.querySelectorAll('[data-oflist]').forEach(b => { b.onclick = () => countList(Number(b.dataset.oflist)); });
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#waiting')); }
}

// Blank sheets to print. The list, the names and the pages all come from sheets/sheets.html, fetched fresh each time,
// so a changed or new sheet shows up here without anyone updating the app.
const fresh = async file => {
  const r = await fetch(`sheets/${file}${file.includes('?') ? '&' : '?'}t=${Date.now()}`, { cache: 'no-store' }).catch(() => null);
  if (!r?.ok) throw new Error('The sheets could not be loaded. Check your signal and try again.');
  return r;
};
async function blankSheets(back) {
  const at = start('Print blank sheets', '<div id="problem"></div><div id="blanks"><p class="muted">Loading…</p></div>');
  setBack(back);
  try {
    const page = new DOMParser().parseFromString(await (await fresh('sheets.html')).text(), 'text/html');
    if (at !== screenNo) return;
    const all = [...page.querySelectorAll('.sheet')].map(s => ({ ...s.dataset, file: s.dataset.id.split(' ')[0].toLowerCase(), version: s.dataset.id.split(' ')[1] }));
    $('#blanks').innerHTML = `<p class="muted">Pick a sheet. These are always the newest ones.</p><div class="rows">${all.map((s, i) =>
      `<button data-blank="${i}">${icon('sheet')}<span><b>${esc(s.name)}</b><small>${esc(s.about)}</small></span></button>`).join('')}</div>`;
    document.querySelectorAll('[data-blank]').forEach(b => { b.onclick = () => blankSheet(all[b.dataset.blank], () => blankSheets(back)); });
  } catch (e) { if (at === screenNo) { $('#blanks').innerHTML = button('retry', 'Try again'); $('#retry').onclick = () => blankSheets(back); showProblem(e); } }
}
// iPhones shrink or split a printed web page, so there the button hands over a PDF, and Print is in Apple's list
const isApple = () => /iP(hone|ad|od)/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
async function blankSheet(s, back) {
  const at = start(s.name, `<button class="go" id="print" disabled>Loading…</button><p class="muted" id="how"></p><div id="problem"></div>
    <div class="preview"><iframe title="${esc(s.name)}" tabindex="-1"></iframe></div><p class="muted">Version ${esc(s.version.replace('v', ''))}. The black corner squares help the app read the sheet, so print the whole page.</p>`);
  setBack(back);
  const frame = $('.preview iframe'), go = $('#print');
  const fit = () => { if (frame.isConnected) frame.style.transform = `scale(${frame.parentNode.clientWidth / 816})`; else removeEventListener('resize', fit); };
  addEventListener('resize', fit); fit();
  const ready = (how, work) => { go.disabled = false; go.textContent = 'Print'; $('#how').textContent = how; go.onclick = work; };
  try {
    const shown = new Promise(done => { frame.onload = done; });
    frame.src = `sheets/sheets.html?only=${s.file}&t=${Date.now()}`;
    if (isApple() && navigator.canShare) {
      const pdf = new File([await (await fresh(`${s.file}.pdf`)).blob()], `${s.name}.pdf`, { type: 'application/pdf' });
      if (at !== screenNo) return;
      if (navigator.canShare({ files: [pdf] })) return ready('Tap Print here, then slide up and tap Print in the list. Pick your printer and how many copies.', async () => {
        try { await navigator.share({ files: [pdf] }); } catch (e) { if (e.name !== 'AbortError') showProblem(new Error('The print list did not open. Please try again.')); }
      });
    }
    await shown;
    if (at !== screenNo) return;
    if (!frame.contentDocument?.querySelector('.sheet')) throw new Error('The sheets could not be loaded. Check your signal and try again.');
    ready('Pick your printer and how many copies. Leave the size at 100%.', () => { frame.contentWindow.focus(); frame.contentWindow.print(); });
  } catch (e) { if (at === screenNo) { showProblem(e); go.disabled = false; go.textContent = 'Try again'; go.onclick = () => blankSheet(s, back); } }
}

// Photos of the pages, one per page. They stay on this phone until someone taps Read.
const MAX_PAGES = 10;
const showPage = p => { if (p.url) URL.revokeObjectURL(p.url); p.url = URL.createObjectURL(p.whole.blob); return p; };
const pageWarning = p => p.sideways ? 'This page looks sideways. Turn it so the writing is the right way up.'
  : p.small && / page \d+$/.test(p.file.name) ? 'This scan is not very sharp. If you can\'t read every bin number, scan it again at 300 dpi.'
  : p.small ? 'This photo is small, so the writing may be hard to read. Take a new one, closer if you can.' : '';
// The two ways to add a photo. On a phone the first opens the camera; the second opens the photo library.
const photoInputs = (text, cls, many) => `<label class="${cls} filepick">${text}<input type="file" id="snap" accept="image/*" capture="environment"></label>
  <label class="plain filepick">${many ? 'Choose photos or a PDF' : 'Choose from my photos'}<input type="file" id="pick" accept="image/*${many ? ',application/pdf,.pdf' : ''}"${many ? ' multiple' : ''}></label>`;
const wirePhotoInputs = use => ['#snap', '#pick'].forEach(id => { $(id).onchange = ev => { const files = [...ev.target.files]; ev.target.value = ''; if (files.length) use(files); }; });

function photoPages(pages, note = '') {
  const at = start('Photos of the sheet', '<div id="photos"></div>');
  setBack(sheetsHome);
  unsaved = () => pages.some(p => !p.kept);   // only on a phone that can't keep them
  const draw = (message = '') => {
    const n = pages.length, check = pages.filter(pageWarning).length;
    $('#photos').innerHTML = `${message}
      ${n ? `<p class="muted">Tap a page to look closely. Can you read every bin number?</p>
        <div class="pages">${pages.map((p, i) => `<button type="button" data-page="${i}"${pageWarning(p) ? ' class="check-it"' : ''}><img src="${p.url}" alt=""><b>Page ${i + 1}</b><small>${pageWarning(p) ? 'Needs a look' : 'Ready'}</small></button>`).join('')}</div>`
        : `<div class="card"><b>For a photo that reads well</b><ul class="tips"><li>Lay the sheet flat, in good light.</li><li>Hold the phone straight above it, upright.</li><li>Fill the screen with the page, all four corners showing.</li><li>One photo per page. A scanned PDF can have several pages.</li></ul></div>`}
      <div id="problem"></div>
      ${n < MAX_PAGES ? photoInputs(n ? 'Take the next page' : 'Take a photo', n ? 'plain' : 'go', true) : `<p class="note warn">That's ${MAX_PAGES} pages, the most for one batch. Finish these first.</p>`}
      ${n ? `<button type="button" class="go" id="finish">Read ${n === 1 ? 'this page' : `these ${n} pages`}</button>
        <p class="muted">The photos are saved privately, and only staff can open them. Nothing changes in the bins until you check the lines and tap Save.</p>` : ''}`;
    document.querySelectorAll('[data-page]').forEach(b => { b.onclick = () => onePage(pages, pages[b.dataset.page]); });
    if (n < MAX_PAGES) wirePhotoInputs(add);
    if (n) $('#finish').onclick = () => {
      if (check && !confirm(`${check} page${check === 1 ? ' needs' : 's need'} a look. Read ${n === 1 ? 'it' : 'them'} anyway?`)) return;
      sendPages(pages);
    };
  };
  async function add(chosen) {
    const files = [], said = [], saying = t => { if (at === screenNo) $('#photos').innerHTML = `<p class="note warn" role="status">${t}</p>`; };
    let over = 0;
    unsaved = () => true;
    for (const f of chosen) {
      if (!isPdf(f)) { files.push(f); continue; }
      saying('Opening the PDF…');
      try { const pdf = await pdfPages(f, MAX_PAGES, (n, all) => saying(`Opening page ${n} of ${all} of the PDF…`)); files.push(...pdf.files); over += pdf.left; }
      catch (e) { said.push(e.message); }
      if (at !== screenNo) return;
    }
    const have = p => files.find(f => f.name === p.file.name && f.size === p.file.size && f.lastModified === p.file.lastModified);
    const twice = new Set(pages.map(have).filter(Boolean)), fresh = files.filter(f => !twice.has(f)), room = MAX_PAGES - pages.length;
    if (twice.size) said.push(twice.size === 1 ? 'One page was already here, so it was not added again.' : `${twice.size} pages were already here, so they were not added again.`);
    over += Math.max(fresh.length - room, 0);
    if (over) said.push(`Only ${MAX_PAGES} pages fit in one batch. ${over} not added.`);
    const take = fresh.slice(0, room);
    let failed = 0;
    for (const [i, f] of take.entries()) {
      saying(`Getting ${take.length === 1 ? 'the page' : `page ${i + 1} of ${take.length}`} ready…`);
      let page;
      try { page = await preparePage(f); } catch { failed++; }
      if (at !== screenNo) return;
      if (page) {
        Object.assign(page, { key: crypto.randomUUID(), at: Date.now() });
        pages.push(showPage(page));
        page.kept = await keepPage(page);
        if (at !== screenNo) return;
      }
    }
    if (failed) said.push(failed === 1 ? 'One photo could not be opened. Please take it again.' : `${failed} photos could not be opened. Please take them again.`);
    unsaved = () => pages.some(p => !p.kept);
    draw(said.map(problem).join(''));
  }
  draw(note);
}

// One page up close: check it, turn it, take it again or leave it out
function onePage(pages, p) {
  const at = start(`Page ${pages.indexOf(p) + 1}`, '<div id="one"></div>');
  const back = () => photoPages(pages);
  setBack(back);
  let near = false;
  const draw = (message = '') => {
    const warning = pageWarning(p);
    $('#one').innerHTML = `${message}${warning ? `<p class="note warn">${warning}</p>` : ''}
      <button type="button" class="look${near ? ' near' : ''}" id="look" aria-label="${near ? 'Show the whole page' : 'Look closer'}"><img src="${p.url}" alt="Photo of the page"></button>
      <p class="muted">${near ? 'Slide to look around. Tap to see the whole page.' : 'Tap the photo to look closer.'}</p>
      <div class="pair"><button type="button" class="soft" id="turn">Turn ↻</button><button type="button" class="soft" id="drop">Remove page</button></div>
      <button type="button" class="go" id="ok">Looks good</button>
      <p class="muted">Not clear enough?</p>${photoInputs('Take it again', 'plain', false)}`;
    $('#look').onclick = ev => {
      const r = $('#look img').getBoundingClientRect(), fx = (ev.clientX - r.left) / r.width, fy = (ev.clientY - r.top) / r.height;
      near = !near; draw();
      const box = $('#look');
      if (near && ev.detail) { box.scrollLeft = fx * box.scrollWidth - box.clientWidth / 2; box.scrollTop = fy * box.scrollHeight - box.clientHeight / 2; }
    };
    $('#turn').onclick = () => swap(p.file, (p.turns + 1) % 4);
    $('#ok').onclick = back;
    $('#drop').onclick = () => { if (!confirm('Remove this page?')) return; URL.revokeObjectURL(p.url); pages.splice(pages.indexOf(p), 1); forgetPage(p.key); back(); };
    wirePhotoInputs(([f]) => swap(f, 0));
  };
  // Keeps the old picture until the new one is ready
  async function swap(file, turns) {
    document.querySelectorAll('#one button, #one input').forEach(b => { b.disabled = true; });
    $('#look').classList.add('wait');
    let message = '';
    try {
      const next = await preparePage(file, turns);
      if (!pages.includes(p) || at !== screenNo) return;
      Object.assign(p, next); showPage(p); p.kept = await keepPage(p);
    } catch (e) { message = problem(e.message); }
    if (at === screenNo) { near = false; draw(message); }
  }
  draw();
}

// Sends the pages to private storage, then has them read. A page leaves this phone only once it is safely stored.
async function sendPages(pages) {
  const at = start('Sending the photos', '<div id="sending"></div>'), all = pages.length;
  unsaved = () => true;
  let batch = null;
  try {
    while (pages.length) {
      const p = pages[0], folder = `${today()}-${p.key}`;
      $('#sending').innerHTML = `<p class="note warn" role="status">Sending page ${all - pages.length + 1} of ${all}. Keep the app open.</p>`;
      for (const name of ['whole', 'top', 'bottom']) await api.sendPhoto(folder, name, p[name].blob);
      ({ batch } = await api.run('add_photo_page', { p_folder: folder, p_batch: batch }));
      await forgetPage(p.key);
      URL.revokeObjectURL(p.url); pages.shift();
      if (at !== screenNo) return;
    }
    readingPages(batch, true);
  } catch (e) {
    if (e.signedOut) return showProblem(e);
    if (at !== screenNo) return;
    const why = problem(e.offline ? 'No connection. The pages not sent yet are still on this phone. Try again when the signal is better.' : e.message);
    photoPages(pages, `${why}${batch ? '<p class="note warn">The pages already sent are waiting under Paper sheets.</p>' : ''}`);
  }
}

// Pages being read. Three at a time; each takes about a minute. This phone asks, but the reading itself happens online,
// so a page that has started carries on when the phone is put away.
const asking = new Set(), refused = new Map();   // page ids this phone is waiting for, and why one could not start
async function readPages(ids) {
  const line = ids.filter(id => !asking.has(id));
  line.forEach(id => { asking.add(id); refused.delete(id); });
  await Promise.all([0, 1, 2].map(async () => {
    for (let id; (id = line.shift());) {
      try { await api.readPage(id); }
      catch (e) { refused.set(id, e.status === 404 ? 'The reader isn\'t switched on yet.' : e.offline ? 'The signal dropped. If the page isn\'t read in a few minutes, try again.' : e.message); }
      asking.delete(id);
    }
  }));
}
async function readingPages(batch, begin = false) {
  const at = start('Reading the sheet', '<div id="pages"><p class="muted">Loading…</p></div><div id="problem"></div>');
  setBack(sheetsHome);
  const mine = new Set(); let list = null;
  const look = async () => {
    const pages = await api.read('scan_pages_now', `batch_id=eq.${batch}&order=page_no`);
    if (at !== screenNo) return;
    // a page of a printed list goes to its own list as soon as it is read
    const left = [...mine].filter(id => !pages.some(p => p.id === id));
    if (canList() && left.length && !list) list = (await api.read('scan_pages_now', `id=in.(${left.join(',')})`)).find(p => p.list_id)?.list_id || null;
    if (at !== screenNo) return;
    pages.forEach(p => mine.add(p.id));
    if (!pages.length) return list ? countList(list) : sheetsHome();
    if (begin) { begin = false; readPages(pages.filter(p => p.status === 'reading' && !p.being_read).map(p => p.id)); }
    if (pages.every(p => p.status === 'to_review')) return openSheet(batch);
    const busyNow = p => p.status !== 'to_review' && (p.being_read || asking.has(p.id)), working = pages.some(busyNow);
    const says = p => p.status === 'to_review' ? 'Read' : p.being_read ? 'Reading…' : asking.has(p.id) ? 'Next in line…' : refused.get(p.id) || p.problem || 'Not read yet';
    $('#pages').innerHTML = `${list ? `<p class="note good">${plural(left.length, 'page')} in, on list ${list}.</p>` : ''}${working ? '<p class="note warn" role="status">Reading takes about a minute a page. Keep the app open until every page has started. After that you can put the phone away: the sheet waits under Paper sheets.</p>'
        : '<p class="note warn" role="status">Some pages still need to be read. Try them again, or remove them.</p>'}
      ${pages.map(p => `<section class="card pagecard"><b>Page ${p.page_no}</b><p>${esc(says(p))}</p>${p.status === 'to_review' || busyNow(p) ? ''
        : `<button type="button" class="go" data-read="${p.id}">Read this page</button>`}${busyNow(p) || (working && p.status === 'to_review') ? '' : `<button type="button" class="soft" data-drop="${p.id}">Remove this page</button>`}</section>`).join('')}`;
    const page = b => pages.find(p => String(p.id) === (b.dataset.read || b.dataset.drop));
    document.querySelectorAll('[data-read]').forEach(b => { b.onclick = () => { b.disabled = true; readPages([page(b).id]); again(400); }; });
    document.querySelectorAll('[data-drop]').forEach(b => { b.onclick = () => {
      if (confirm('Remove this page? Nothing on it will be saved.')) busy(b, async () => { await api.run('drop_photo_page', { p_page: page(b).id }); if (at === screenNo) await look(); }); }; });
    if (working) again(2500);
  };
  let timer;
  const again = wait => { clearTimeout(timer); timer = setTimeout(async () => {
    if (at !== screenNo) return;
    try { await look(); if (at === screenNo) $('#problem').innerHTML = ''; }
    catch (e) { if (e.signedOut) return showProblem(e); if (at === screenNo) { showProblem(e); again(8000); } }
  }, wait); };
  try { await look(); } catch (e) { if (at === screenNo || e.signedOut) showProblem(e); if (at === screenNo) again(8000); }
}

// What the app knows about the bins on the sheet
async function binFacts(facts, numbers) {
  const need = [...new Set(numbers)].filter(n => /^\d{3,4}$/.test(n) && !facts.has(n));
  if (!need.length) return;
  const q = `bin_no=in.(${need.join(',')})`;
  const [bins, events] = await Promise.all([api.read('bins_now', q), api.read('recent_changes', `${q}&kind=neq.edited&order=happened_on.desc`)]);
  need.forEach(n => facts.set(n, { bin: bins.find(b => b.bin_no === n) || null, events: events.filter(e => e.bin_no === n) }));
}

// Staff check off a line on the paper once it is in the app, so a half-full sheet can be scanned every day (owner, 2026-12-26).
// The check mark is believed, but every one is compared with the bin's history. Any likely reading of the number or date will do.
function hasLine(v, facts) {
  const dates = [v.date, ...(v.date_options || [])].filter(Boolean), on = d => !dates.length || dates.includes(d), since = d => !dates.length || dates.some(x => d >= x);
  return [...new Set([v.bin, ...(v.bin_options || [])])].some(no => {
    const { bin: b, events = [] } = facts.get(no) || {};
    if (!b) return false;
    if (v.action === 'counted' && v.empty) return b.status === 'Empty';
    if (v.action === 'filled' || v.action === 'counted') return (b.packed_on && on(b.packed_on)) || events.some(e => e.kind === 'filled' && on(e.happened_on));
    if (v.action === 'emptied') return events.some(e => e.kind === 'emptied' && since(e.happened_on));
    return events.some(e => e.kind === (v.action || e.kind) && (!v.location || e.to_name === siteName(v.location)) && since(e.happened_on));
  });
}

// Goes through the lines in date order, keeping track of what each bin would hold by then.
// Each line gets one of: out (why it won't be saved), ask (a question), or neither (ready). notes = what was assumed.
function checkSheet(lines, facts) {
  let last = '', pageNo = 0;
  const rows = lines.map(l => {
    if (l.page_no !== pageNo) { pageNo = l.page_no; last = ''; }
    const v = { labels: [], ok: [], unsure: [], ...l.read_as, ...(l.corrected || {}) };
    if (v.action === 'filled') { v.location ||= 'BR'; v.label_color ||= subOf(v.subcategory_id)?.usual_color; }
    const counted = v.action === 'counted';
    if (counted) v.label_color ||= subOf(v.subcategory_id)?.usual_color;
    if (v.date && !counted) last = v.date;
    // a count shows how the bins were on the day of the count; its line dates are the ones on the labels
    return { l, v, day: counted ? v.counted_on || today() : v.date || last, notes: [], out: null, ask: null };
  });
  rows.sort((a, b) => a.day.localeCompare(b.day) || a.l.page_no - b.l.page_no || a.l.line_no - b.l.line_no);

  const now = new Map();
  const state = no => {
    if (!now.has(no)) {
      const f = facts.get(no) || { bin: null, events: [] }, b = f.bin;
      now.set(no, { status: b?.status, sub: b?.subcategory_id, packed: b?.packed_on, place: b?.location_code,
        latest: f.events.reduce((m, e) => (e.happened_on > m ? e.happened_on : m), ''),
        done: new Set(f.events.map(e => [e.kind, e.happened_on, { filled: e.subcategory, moved: e.to_name }[e.kind] || ''].join('|'))) });
    }
    return now.get(no);
  };
  const say = (text, set) => ({ text, set });
  const allow = (text, what) => say(text, v => { v.ok.push(what); });
  const leave = text => say(text, v => { v.skip = true; });
  // Something written once at the top of the page is asked once, and the answer goes on all its lines
  const asked = new Set(), askPage = (r, key, text, options = []) => {
    const once = `${r.l.page_no}|${key}`;
    if (asked.has(once)) r.wait = true; else { asked.add(once); r.ask = { text, options, page: key }; }
  };

  const askContents = (v, sub, { doubt, sure, ask }) => {
    if (!sub || doubt('subcategory_id')) ask('Which subcategory is this?', ...(v.sub_options || (sub ? [sub.id] : [])).map(subOf).filter(Boolean).map(o =>
      say(o.name, x => { sure('subcategory_id', o.id)(x); x.label_color = o.usual_color || x.label_color; })));
    if (sub && !v.label_color) ask('What color is the label?', ...lists.colors.filter(c => c.active).map(c => say(c.code, sure('label_color', c.code))));
    for (const t of v.labels.filter(t => !knownLabel(t))) {
      const like = subLike(t), drop = x => { x.labels = x.labels.filter(o => o !== t); };
      ask(`"${t}" isn't on your special label list. What is it?`,
        ...(like ? [say(`The subcategory ${like.name}`, x => { drop(x); sure('subcategory_id', like.id)(x); x.label_color = like.usual_color || x.label_color; })] : []),
        say(`A new label: add "${t}"`, async x => { const name = await api.run('add_special_label', { p_name: t });
          if (!knownLabel(name)) lists.labels.push({ name, active: true, added_by: me.initials });
          drop(x); x.labels.push(name); }),
        say('No label needed', drop));
    }
  };
  // One line of a full count: what is on the bin's label, compared with what the app shows
  const countLine = (r, { doubt, sure, ask }) => {
    const { v } = r, s = state(v.bin), sub = subOf(v.subcategory_id), was = subOf(s.sub)?.name || 'something else', full = s.status === 'Active';
    if (s.counted) { ask(`Bin ${v.bin} is on this count twice. Is the number right?`, leave('Number is right, leave this one out')); return; }
    s.counted = true;
    if (!v.empty) {
      if (!v.date || doubt('date') || v.date > today())
        ask(v.date > today() ? `The date ${showDate(v.date)} hasn't happened yet. What is on the label?` : 'What is the date on the label?',
          ...(v.date_options || (v.date ? [v.date] : [])).filter(d => d <= today()).map(d => say(showDate(d), sure('date', d))));
      askContents(v, sub, { doubt, sure, ask });
      if (r.ask) return;
    }
    if (s.latest > r.day && !v.ok.includes('late'))
      ask(`The app has a newer change to bin ${v.bin}, on ${showDate(s.latest)}. This count is from ${showDate(r.day)}. Use the sheet anyway?`, allow('Yes, the sheet is right', 'late'), leave('No, leave this line out'));
    const there = s.status && s.place && s.place !== v.location ? ` The app had it in ${siteName(s.place)}.` : '';
    if (v.empty) {
      if (full && !v.ok.includes('empty')) ask(`The app says bin ${v.bin} is full, with ${was}. Is it empty?`, allow('Yes, it is empty', 'empty'), leave('Leave this line out'));
      else if (!s.status) r.notes.push('New to the app. It is added as an empty bin.');
    } else if (s.status === 'Disposed') {
      if (!v.ok.includes('back')) ask(`The app says bin ${v.bin} was thrown out. Is the number right?`, allow('Yes, the bin is here', 'back'), leave('Leave this line out'));
    } else if (full && s.packed < v.date) r.notes.push(`Filled again since: the app had ${was} from ${showDate(s.packed)}. It records that it was emptied too.${there}`);
    else if (full && (s.packed !== v.date || s.sub !== sub.id)) {
      if (!v.ok.includes('sheet')) ask(`The app has bin ${v.bin} with ${was}, packed ${showDate(s.packed)}. The sheet says ${sub.name}, ${showDate(v.date)}. Which is right?`,
        allow('The sheet is right', 'sheet'), say('The app is right', x => { x.subcategory_id = s.sub; x.date = s.packed; }));
    } else if (there) r.notes.push(`Moves here.${there}`);
    else if (!s.status) r.notes.push('New to the app.');
  };

  for (let i = 0; i < rows.length; i++) {
    // Pages may be out of order. Filled and emptied on the same day, on different pages: put the one that fits first.
    const first = rows[i].v, held = !first.skip && !first.crossed_out && /^\d{3,4}$/.test(first.bin || '') ? state(first.bin).status === 'Active' : null;
    if (held !== null && first.action === (held ? 'filled' : 'emptied')) {
      const j = rows.findIndex((x, k) => k > i && x.day === rows[i].day && x.v.bin === first.bin && x.l.page_no !== rows[i].l.page_no
        && !x.v.skip && !x.v.crossed_out && x.v.action === (held ? 'emptied' : 'filled'));
      if (j > 0) rows.splice(i, 0, ...rows.splice(j, 1));
    }
    const r = rows[i];
    const { v } = r, doubt = k => v.unsure.includes(k), sure = (k, val) => x => { x[k] = val; x.unsure = x.unsure.filter(u => u !== k); };
    const ask = (text, ...options) => { r.ask ||= { text, options }; };
    if (v.crossed_out) { r.out = 'Crossed out on the sheet'; continue; }
    if (v.skip) { r.out = 'Left out'; r.back = true; continue; }
    if (v.checked && !v.ok.includes('unchecked')) {
      if (hasLine(v, facts)) r.out = 'Checked off on the paper, and in the app';
      else ask('This line is checked off on the paper, but the app has no record of it. Should it go in?', allow('Yes, put it in the app', 'unchecked'), leave('No, leave this line out'));
      continue;
    }
    if (!/^\d{3,4}$/.test(v.bin || '') || doubt('bin')) {
      ask('Which bin number is this?', ...(v.bin_options || (v.bin ? [v.bin] : [])).map(n => say(n, sure('bin', n)))); continue;
    }
    if (r.l.sheet_type === 'MOVE' && !v.date) { askPage(r, 'date', `What day was this storage run? The date at the top of page ${r.l.page_no} isn't clear.`); continue; }
    if (v.action === 'counted' && !v.location) { askPage(r, 'location', `Where was page ${r.l.page_no} counted?`, binPlaces().map(l => say(l.name, sure('location', l.code)))); continue; }
    if (v.action === 'moved' && !v.location && r.l.sheet_type === 'MOVE') { askPage(r, 'location', `Which storage location is page ${r.l.page_no} for?`, lists.locations.filter(l => l.active && l.is_storage).map(l => say(l.name, sure('location', l.code)))); continue; }
    if (v.action === 'counted') { countLine(r, { doubt, sure, ask }); continue; }
    if (!v.date || doubt('date') || v.date > today())
      ask(v.date > today() ? `The date ${showDate(v.date)} hasn't happened yet. What should it be?` : 'What is the date?',
        ...(v.date_options || (v.date ? [v.date] : [])).filter(d => d <= today()).map(d => say(showDate(d), sure('date', d))));
    if (!DID[v.action] || doubt('action')) {
      // Staff sometimes forget to tick stock or floor. Never guessed (owner, 2026-12-30): what the app shows is only told, to help decide
      const b = state(v.bin), shows = b.status === 'Active' ? `The app shows it full, with ${subOf(b.sub)?.name || 'something'}.` : b.status === 'Empty' ? 'The app shows it empty.' : b.status ? 'The app shows it thrown out.' : 'It is new to the app.';
      ask(`The sheet doesn't clearly say stock or floor for bin ${v.bin}. ${shows} What happened to it?`,
        r.l.sheet_type === 'MOVE' ? say('To stock: kept in the Back Room', x => { sure('action', 'moved')(x); x.location = 'BR'; }) : say('To stock: it is a new full bin', sure('action', 'filled')),
        say('To the floor: it was emptied', sure('action', 'emptied')));
      continue;
    }
    const s = state(v.bin), sub = subOf(v.subcategory_id), was = subOf(s.sub)?.name || 'something else';
    if (v.action === 'filled') {
      askContents(v, sub, { doubt, sure, ask });
    }
    if (v.action === 'moved' && (!v.location || doubt('location')))
      ask('Where did it go?', ...binPlaces().map(l => say(l.name, sure('location', l.code))));
    if (r.ask && (r.ask.text.includes('date') || v.action === 'moved')) continue;

    // compare with the app
    const key = [v.action, v.date, { filled: sub?.name, moved: siteName(v.location) }[v.action] || ''].join('|');
    if (!r.ask) {
      if (s.done.has(key) || (v.action === 'filled' && s.status === 'Active' && s.sub === sub.id && s.packed === v.date)) { r.out = 'Already entered'; continue; }
      if (s.status === 'Disposed' && !v.ok.includes('back')) ask(`The app says bin ${v.bin} was thrown out. Is the number right?`,
        ...(v.action === 'filled' && canReturn() ? [allow('Yes, the bin is in use', 'back')] : []), leave('Number is right, leave this out'));
      const older = s.latest > v.date, past = older && v.ok.includes('history');
      if (past) { r.notes.push('Goes in the history only. The bin stays as the app shows it now.'); s.done.add(key); continue; }
      if (older && !v.ok.includes('late')) {
        const empty = s.status !== 'Active', did = { filled: 'filled', emptied: 'emptied', moved: 'moved' }[v.action];
        ask(`This line is older than the app's last change to bin ${v.bin}, on ${showDate(s.latest)}. The app shows it ${empty ? 'empty' : `full, with ${was}`} now. What is right?`,
          allow(v.action === 'filled' && empty ? 'It was filled, then emptied' : `It was ${did} then, but the app is right now`, 'history'),
          allow({ filled: `It is full now, with ${sub?.name}`, emptied: 'It is empty now', moved: `It is in ${siteName(v.location)} now` }[v.action], 'late'),
          leave('Leave this line out'));
      }
      if (v.action === 'filled' && s.status === 'Active') {
        if (s.packed === v.date && !v.ok.includes('same')) ask(`The app already has bin ${v.bin} packed that day, with ${was}. Is the number right?`, allow(`Yes, it holds ${sub.name} now`, 'same'));
        else r.notes.push(`Held ${was} before. The app records that it was emptied too.`);
      }
      if (v.action !== 'filled') {
        const verb = v.action === 'emptied' ? 'empty' : 'move';
        if (!s.status && v.action === 'emptied') {
          if (!v.ok.includes('new')) ask(`The app doesn't have bin ${v.bin} yet. Its "stock" line may be on a sheet that isn't in the app. Is the number right?`,
            allow('Yes, record it as emptied', 'new'), leave('Leave this line out'));
          else r.notes.push('New to the app. It is added as an empty bin.');
        } else if (!s.status) ask(`The app doesn't have bin ${v.bin}, so there is nothing to ${verb}. Is the number right?`, leave('Number is right, leave this out'));
        else if (v.action === 'emptied' && s.status === 'Empty') ask(`The app already shows bin ${v.bin} as empty. Is the number right?`, leave('Number is right, leave this out'));
        else if (v.action === 'moved' && s.place === v.location) ask(`The app already has bin ${v.bin} in ${siteName(s.place)}. Is the number right?`, leave('Number is right, leave this out'));
        else if (s.status === 'Active' && sub && s.sub !== sub.id && !v.ok.includes('mismatch'))
          ask(`This line says ${sub.name}, but ${s.from ? 'an earlier line on this sheet' : 'the app'} says bin ${v.bin} holds ${was}. Which is right?`,
            say(was, x => { x.subcategory_id = s.sub; }),
            // corrects whatever said the bin was filled: the earlier line, or the bin itself
            { text: sub.name, right: { sub, from: s.from, bin: v.bin } });
      }
    }
    if (s.status === 'Disposed' && !v.ok.includes('back')) continue;
    // what the bin looks like after this line, for the lines that follow
    if (v.action === 'filled') Object.assign(s, { status: 'Active', sub: sub?.id, packed: v.date, place: v.location, from: r });
    else if (v.action === 'emptied') { if (s.status || v.ok.includes('new')) s.status = 'Empty'; }
    else if (s.status) s.place = v.location;
    if (v.date > s.latest) s.latest = v.date;
    s.done.add(key);
  }
  return rows;
}

async function openSheet(id, note = '') {
  const at = start('Check the sheet', '<p class="muted">Loading…</p>');
  setBack(sheetsHome);
  try {
    if (lists.reader && (await api.read('scan_pages_now', `batch_id=eq.${id}&status=in.(reading,failed)`)).length) { if (at === screenNo) readingPages(id); return; }
    const lines = (await api.read('scan_lines_now', `batch_id=eq.${id}&order=page_no,line_no`));
    const facts = new Map();
    await binFacts(facts, lines.flatMap(l => [l.read_as.bin, l.corrected?.bin, ...(l.read_as.bin_options || [])]).filter(Boolean));
    if (at === screenNo) reviewSheet({ id, lines, facts }, note);
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, main); }
}

// The line itself, cut out of the photo, above what was read. Slide it sideways; tap it for the whole page.
const paperLine = (l, where = `line ${l.read_as.number || l.line_no}`) => `<div class="strip"><small>Page ${l.page_no}, ${where} says</small>${l.crop
  ? `<button type="button" class="cut" data-folder="${esc(l.file_path)}" data-top="${l.crop.top}" data-bottom="${l.crop.bottom}" aria-label="See the whole page"></button>` : ''}${esc(l.read_as.words || 'Nothing readable')}</div>`;
const pictures = new Map();   // photos already fetched, so each is fetched once
function photoOf(folder) {
  if (!pictures.has(folder)) pictures.set(folder, api.photo(folder, 'whole').then(b => URL.createObjectURL(b)).catch(e => { pictures.delete(folder); throw e; }));
  return pictures.get(folder);
}
function showCuts() {
  document.querySelectorAll('.cut:empty').forEach(async box => {
    try {
      const img = new Image(); img.src = await photoOf(box.dataset.folder); img.alt = ''; await img.decode();
      if (!box.isConnected || box.firstChild) return;
      const from = Number(box.dataset.top), to = Number(box.dataset.bottom), spare = (to - from) * 0.35;
      box.append(img);
      const tall = img.getBoundingClientRect().height;
      box.style.height = `${Math.round(tall * (to - from + 2 * spare))}px`;
      img.style.marginTop = `${-Math.round(tall * (from - spare))}px`;
      box.onclick = () => {
        const d = document.createElement('dialog');
        d.className = 'whole';
        d.innerHTML = `<button type="button" class="go">Close</button><div><img src="${img.src}" alt="Photo of the page"></div>`;
        document.body.append(d); d.showModal();
        const pane = d.querySelector('div'), big = d.querySelector('img');
        big.decode().then(() => { pane.scrollTop = from * big.clientHeight - pane.clientHeight / 2; }).catch(() => {});
        d.querySelector('button').onclick = () => d.close();
        d.onclose = () => d.remove();
      };
    } catch { box.remove(); }   // no picture: the words are still there
  });
}
function reviewSheet(sheet, note = '') {
  const at = start('Check the sheet', '<div id="sheet"></div>');
  setBack(sheetsHome);
  // Keeps an answer in the database first, then on the screen, so stopping halfway loses nothing
  const keep = async (l, v) => {
    await binFacts(sheet.facts, [v.bin].filter(Boolean));
    await api.run('answer_scan_line', { p_line: l.id, p_answer: v });
    l.corrected = v;
  };
  const draw = (message = '') => {
    const rows = checkSheet(sheet.lines, sheet.facts), asks = rows.filter(r => r.ask && !r.out), ready = rows.filter(r => !r.ask && !r.wait && !r.out), out = rows.filter(r => r.out);
    const drawnAt = Date.now();
    const full = v => v.action === 'filled' || (v.action === 'counted' && !v.empty);
    const what = ({ v }) => `<b>${esc(v.bin || '?')}</b> ${v.action === 'counted' ? (v.empty ? 'Empty' : 'Full') : DID[v.action] || ''}${v.action === 'moved' ? ` to ${esc(siteName(v.location))}` : ''}`;
    const about = ({ v }) => `${v.empty ? esc(siteName(v.location)) : showDate(v.date)}${full(v) ? ` · ${esc(subOf(v.subcategory_id)?.name || '')}<br><i class="dot" style="background:${COLORS[v.label_color] || 'none'}"></i>${esc(v.label_color)} · ${esc(siteName(v.location))}${
      [v.first_out ? '⭐ First Out' : '', ...v.labels, v.notes].filter(Boolean).map(t => ` · ${esc(t)}`).join('')}` : ''}`;
    // what became of the lines staff had checked off on the paper
    const checked = rows.filter(r => r.v.checked && !r.v.crossed_out), skipped = checked.filter(r => /^Checked off/.test(r.out)).length, unknown = checked.filter(r => r.ask && !r.v.ok.includes('unchecked')).length;
    const others = rows.length - checked.length, are = n => (n === 1 ? 'is' : 'are');
    const told = checked.length ? `<p class="note${unknown ? '' : ' good'}" id="told"><b>${plural(checked.length, 'line')} checked off on the paper.</b> ${skipped ? `${skipped === checked.length ? (skipped === 1 ? 'It is' : 'All are') : `${skipped} ${are(skipped)}`} in the app already, so skipped. ` : ''}${
      unknown ? `The app has no record of ${unknown}, so it asks below. ` : ''}${others ? `${plural(others, 'other line')} on the sheet.` : 'Nothing else on the sheet.'}</p>` : '';
    $('#sheet').innerHTML = `${message}${told}
      ${asks.length ? `<p class="note warn" role="status">${asks.length} question${asks.length === 1 ? '' : 's'} left, in date order. ${ready.length} line${ready.length === 1 ? ' is' : 's are'} fine so far.</p>` : ''}
      ${asks.map((r, i) => `<section class="card ask">${r.ask.page ? '' : paperLine(r.l)}<p><b>${esc(r.ask.text)}</b></p>
        ${r.ask.options.map((o, j) => `<button type="button" class="plain" data-ask="${i}" data-pick="${j}">${esc(o.text)}</button>`).join('')}
        ${r.ask.page === 'date' ? `<input type="date" max="${today()}" aria-label="Date of the storage run"><button type="button" class="plain" data-day="${i}">Use this date</button>` : ''}
        ${r.ask.page ? '</section>' : `<div class="pair"><button type="button" class="soft" data-fix="${r.l.id}">Fix this line</button>${r.ask.options.some(o => /leave/i.test(o.text)) ? '' : `<button type="button" class="soft" data-drop="${r.l.id}">Leave it out</button>`}</div></section>`}`).join('')}
      ${asks.length ? '' : `<p class="muted">${ready.length ? 'Look this over. Nothing has changed in the bins yet.' : rows.length && rows.every(r => /in the app$|^Already entered$|^Crossed out/.test(r.out)) ? 'Everything on this sheet is already in the app. You can throw this photo away.' : 'No lines to save. You can throw this sheet away.'}</p>
        ${ready.length ? `<h2>Will be saved (${ready.length})</h2><ul class="list">${ready.map(r => `<li>${icon(KIND_ICON[r.v.action])}<span>${what(r)}<small>${about(r)}</small>${r.notes.map(n => `<small class="assumed">${esc(n)}</small>`).join('')}</span>
          <button data-fix="${r.l.id}">Fix</button><button class="x" data-drop="${r.l.id}" aria-label="Leave out bin ${esc(r.v.bin)}">✕</button></li>`).join('')}</ul>` : ''}`}
      ${out.length && !asks.length ? `<h2>Left out (${out.length})</h2><ul class="list">${out.map(r => `<li><span>${esc(r.l.read_as.words)}<small>${r.out}</small></span>${
        r.back ? `<button data-back="${r.l.id}">Put back</button>` : `<button data-fix="${r.l.id}">Fix</button>`}</li>`).join('')}</ul>` : ''}
      <div id="problem"></div>
      ${asks.length ? '' : `<button class="go" id="save" style="margin-top:18px"${ready.length ? '' : ' disabled'}>Save ${ready.length} change${ready.length === 1 ? '' : 's'}</button>`}
      ${button('toss', 'Throw this sheet away')}`;
    showCuts();

    const row = id => rows.find(r => r.l.id === Number(id) || r.l.id === id);
    const change = (btn, r, set) => busy(btn, async () => {
      const v = structuredClone(r.v);
      await set(v); await keep(r.l, v);
      if (at === screenNo) draw();
    });
    // the next question slides into the same spot, so a double tap must not answer it
    const tap = (sel, work) => document.querySelectorAll(sel).forEach(b => { b.onclick = () => { if (Date.now() - drawnAt > 450) work(b); }; });
    tap('[data-pick]', b => {
      const r = asks[b.dataset.ask], { set, right } = r.ask.options[b.dataset.pick];
      if (r.ask.page) return wholePage(b, r, v => { if (!v.location && ['counted', 'moved'].includes(v.action)) set(v); });
      if (set) return change(b, r, set);
      const { sub, from, bin } = right;
      if (from) return change(b, from, v => { v.subcategory_id = sub.id; v.label_color = sub.usual_color || v.label_color; });
      if (!confirm(`This corrects bin ${bin} in the app to ${sub.name} now, before the sheet is saved. OK?`)) return;
      busy(b, async () => {
        const now = await findBin(bin);
        await api.run('edit_bin', { p_bin_no: bin, p_subcategory_id: sub.id, p_label_color: sub.usual_color || now.label_color, p_location: now.location_code,
          p_packed_on: now.packed_on, p_item_count: now.item_count, p_first_out: now.first_out, p_notes: now.notes, p_labels: now.labels });
        sheet.facts.delete(bin); await binFacts(sheet.facts, [bin]);
        if (at === screenNo) draw();
      });
    });
    const wholePage = (btn, r, set) => busy(btn, async () => {
      for (const x of rows.filter(o => o.l.page_no === r.l.page_no && !o.out)) { const v = structuredClone(x.v); set(v); await keep(x.l, v); }
      if (at === screenNo) draw();
    });
    tap('[data-day]', b => {
      const day = b.previousElementSibling.value;
      if (!day || day > today()) return showProblem(new Error('Please pick the date of the storage run.'));
      wholePage(b, asks[b.dataset.day], v => { if (!v.date) { v.date = day; v.unsure = v.unsure.filter(u => u !== 'date'); } });
    });
    tap('[data-drop]', b => change(b, row(b.dataset.drop), v => { v.skip = true; }));
    tap('[data-back]', b => change(b, row(b.dataset.back), v => { v.skip = false; }));
    tap('[data-fix]', b => fixLine(row(b.dataset.fix), keep, () => reviewSheet(sheet)));
    $('#toss').onclick = ev => { if (confirm('Throw this sheet away? None of its lines will be saved.')) busy(ev.currentTarget, async () => {
      await api.run('discard_scan_batch', { p_batch: sheet.id });
      if (at === screenNo) sheetsHome();
    }); };
    if ($('#save')) $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      const send = rows.map(({ l, v, out: left }) => ({ ...v, id: Number(l.id), skip: !!left, late_ok: v.ok.includes('late'), history_only: v.ok.includes('history'), new_ok: v.ok.includes('new'), labels: v.labels.map(t => knownLabel(t) || t),
        ...(v.action === 'counted' ? { packed: v.empty ? null : v.date, date: today() } : {}) }));
      const counts = [...new Set(send.filter(v => v.action === 'counted' && !v.skip).map(v => v.location))];
      let n;
      try { n = await api.run('save_scan_batch', { p_batch: sheet.id, p_lines: send }); }
      catch (e) {
        if (e.offline || e.signedOut || at !== screenNo) throw e;
        return openSheet(sheet.id, problem(e.message));   // a bin changed meanwhile: look again, and ask again if needed
      }
      // what to check off on the paper, so the next photo of the same sheet skips these lines
      const paper = new Map();
      for (const { l, out: left } of rows) if (l.file_path && l.file_path !== 'made-up' && (!left || left === 'Already entered')) paper.set(l.page_no, [...(paper.get(l.page_no) || []), l.read_as.number || l.line_no]);
      const marks = [...paper].sort((a, b) => a[0] - b[0]).map(([p, nos]) => `${paper.size > 1 ? `page ${p}, ` : ''}line${nos.length === 1 ? '' : 's'} ${nos.sort((a, b) => a - b).join(', ')}`).join('; ');
      if (at === screenNo) sheetsHome(`<p class="note good" role="status">Saved. ${n} change${n === 1 ? '' : 's'} from this sheet ${n === 1 ? 'is' : 'are'} in the app.${counts.length ? ` The count for ${counts.map(siteName).join(' and ')} is still open. When every page is in, finish it under Count.` : ''}</p>${marks ? `<p class="note"><b>Now check them off on the paper</b>, left of the bin number: ${marks}. The next photo of this sheet skips them.</p>` : ''}`);
    });
  };
  draw(note);
}

// Corrects one line by hand. The checks run again afterwards.
function fixLine({ l, v }, keep, back) {
  const counting = v.action === 'counted';
  const at = start('Fix this line', `${paperLine(l)}<div id="fix">${binField}
    ${counting ? radios('did', 'The bin is', [{ value: 'counted', text: 'Full' }, { value: 'empty', text: 'Empty' }], v.empty ? 'empty' : 'counted')
      : radios('did', 'What happened?', Object.entries(DID).map(([value, text]) => ({ value, text })), v.action)}<div id="rest"></div></div>
    <div id="problem"></div><button class="go" id="save">Use this</button>`);
  setBack(back);
  showCuts();
  let typed = false;
  $('#bin').value = v.bin || '';
  $('#bin').oninput = () => { $('#bin').value = $('#bin').value.replace(/\D/g, ''); };
  const draw = () => {
    const did = picked('did'), date = $('#date')?.value || (v.date <= today() ? v.date : '');
    if (did === 'empty') $('#rest').innerHTML = places('Counted in', v.location);
    else if (did === 'filled' || did === 'counted') {
      $('#rest').innerHTML = detailFields({ ...v, location_code: v.location || (counting ? null : 'BR'), packed_on: date, labels: v.labels.map(knownLabel).filter(Boolean) });
      wireDetails();
    } else $('#rest').innerHTML = did ? `${dateField('Date', date)}${did === 'moved' ? places('Moved to', v.action === 'moved' ? v.location : null) : ''}${subField(v.subcategory_id, 'What the sheet says is in it', 'Not written')}` : '';
    if (did && !date && $('#date')) $('#date').value = '';
    unsaved = () => typed;
  };
  $('#fix').oninput = () => { typed = true; };
  document.querySelectorAll('input[name=did]').forEach(r => { r.onchange = draw; });
  draw();
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const bin = $('#bin').value, action = picked('did');
    if (!/^\d{3}$/.test(bin)) throw new Error('The bin number must be 3 digits.');
    if (!action) throw new Error('Please pick what happened.');
    if (action === 'empty') {
      if (!picked('loc')) throw new Error('Please pick a location.');
      await keep(l, { ...v, checked: false, bin, empty: true, location: picked('loc'), unsure: [], ok: [], skip: false, crossed_out: false });
      if (at === screenNo) back();
      return;
    }
    const n = { ...v, checked: false, bin, action, empty: false, date: $('#date').value, unsure: [], ok: [], skip: false, crossed_out: false };
    if (!n.date) throw new Error('Please enter the date.');
    if (n.date > today()) throw new Error('The date can\'t be in the future.');
    if (action === 'filled' || action === 'counted') {
      const d = details(bin);
      Object.assign(n, { subcategory_id: d.p_subcategory_id, label_color: d.p_label_color, location: d.p_location, labels: d.p_labels || [], first_out: d.p_first_out, notes: d.p_notes });
    }
    else n.subcategory_id = Number($('#sub').value) || null;
    if (action === 'moved' && !(n.location = picked('loc'))) throw new Error('Please pick where it went.');
    await keep(l, n);
    if (at === screenNo) back();
  });
}

// Test only: a made-up page with the usual surprises, on bin numbers nobody uses
async function practicePage() {
  const used = new Set((await api.read('bins_now', 'order=bin_no')).map(b => b.bin_no));
  const free = Array.from({ length: 100 }, (_, i) => String(900 + i)).filter(n => !used.has(n));
  if (free.length < 8) throw new Error('The practice bin numbers in the 900s are used up.');
  const [a, b, c, d, e, f, g, h] = free, by = code => lists.subcategories.find(s => s.paper_code === code).id;
  const ago = n => { const t = new Date(`${today()}T12:00:00Z`); t.setUTCDate(t.getUTCDate() - n); return t.toISOString().slice(0, 10); };
  const short = n => showDate(ago(n)).split('/').slice(0, 2).join('/');
  const jeans = by(46), sleeves = by(41), full = (bin, n, subcategory_id, words, more = {}) => ({ action: 'filled', bin, date: ago(n), subcategory_id, words: `${bin}   ${short(n)}   Stock   ${words}`, ...more });
  // the newer page goes in first, to show that page order doesn't matter
  const older = [
    full(a, 4, jeans, 'Denim'),
    full(b, 4, sleeves, 'L/S'),
    full(c, 3, null, 'Free People', { labels: ['Free People'], sub_options: [sleeves, jeans] }),
    full(d, 3, jeans, 'Denim', { unsure: ['bin'], bin_options: [d, h], words: `${d.slice(0, 2)}?   ${short(3)}   Stock   Denim` }),
    full(e, 3, sleeves, 'L/S Johnny Was', { labels: ['Johnny Was'] }),
    full(f, 2, jeans, 'Denim', { crossed_out: true, words: `${f}   ${short(2)}   Stock   Denim (crossed out)` }),
  ];
  const newer = [
    { action: 'emptied', bin: g, date: ago(1), subcategory_id: jeans, words: `${g}   ${short(1)}   Floor   Denim` },
    { action: 'emptied', bin: b, date: ago(1), subcategory_id: jeans, words: `${b}   ${short(1)}   Floor   Denim` },
    { action: 'moved', bin: a, date: ago(0), location: 'O1', words: `${a}   ${short(0)}   to ${siteName('O1')}` },
  ];
  const id = await api.run('add_scan_page', { p_photo: 'made-up', p_lines: newer });
  return api.run('add_scan_page', { p_photo: 'made-up', p_lines: older, p_batch: id });
}

// ---------------------------------------------------------------- move bins (one or a whole storage run)
// Staff check each bin against its label while moving, so a bin can be fixed (or added) without losing the list.
// The list is kept on the phone for the rest of the day, so closing the app or leaving this screen doesn't lose it.
function moveBins(no, note = '') {
  const KEEP = `bsm-move-${cfg.env}-${me.id}`, kept = stored(KEEP), list = new Map(kept?.on === today() ? kept.bins.map(b => [b.bin_no, { bin: b }]) : []), late = [], there = [];
  let fixing = false;
  start('Move bins', `${note}${binField}
    <p class="muted">Type each bin number. Check what the app shows against the label, and tap <b>Fix</b> if something is wrong.</p><div id="problem"></div>
    <div id="rows"></div>${places('Where are they going?', null, 'to')}${dateField('Date moved')}<button class="go" id="save" disabled>Move</button>${button('clear', 'Clear this list')}`);
  const at = screenNo, input = $('#bin');
  const draw = () => {
    store(KEEP, list.size ? { on: today(), bins: [...list.values()].map(x => x.bin) } : null);
    if (fixing) return;
    $('#clear').hidden = !list.size;
    const ready = [...list.values()].filter(x => !x.failed).length;
    $('#rows').innerHTML = list.size ? `<ul class="list" style="margin-bottom:14px">${[...list].reverse().map(([n, { bin: b, failed }]) =>
      `<li><span><b>${n}</b> ${esc(b.subcategory || 'Empty bin')}${b.status === 'Empty' ? '<small>The app shows it as empty. Tap Fix if it has items in it.</small>' : ''}${b.status === 'Active' ? `<small>${b.first_out ? '⭐ ' : ''}<i class="dot" style="background:${COLORS[b.label_color] || 'none'}"></i>${esc(b.label_color || 'No color')} · packed ${showDate(b.packed_on)}</small>${
        b.labels?.length ? `<small>${b.labels.map(esc).join(', ')}</small>` : ''}` : ''}<small>${failed ? `<span class="err">${esc(failed)}</span>` : `now in ${esc(b.location || 'no location')}`}</small></span>
        <button data-fix="${n}">Fix</button><button class="x" data-drop="${n}" aria-label="Take bin ${n} off the list">✕</button></li>`).join('')}</ul>` : '';
    document.querySelectorAll('[data-drop]').forEach(b => { b.onclick = () => { list.delete(b.dataset.drop); draw(); }; });
    document.querySelectorAll('[data-fix]').forEach(b => { b.onclick = () => fix(b.dataset.fix, list.get(b.dataset.fix).bin); });
    const to = lists.locations.find(l => l.code === picked('to'));
    const s = $('#save');
    if (s.textContent !== 'Saving…') { s.disabled = !list.size; s.textContent = list.size ? `Move ${ready || list.size} bin${(ready || list.size) === 1 ? '' : 's'}${to ? ` to ${to.name.replace('Offsite Storage', 'Offsite')}` : ''}` : 'Move'; }
  };
  // Sets the move screen aside, shows the bin's details, then brings the move screen back just as it was
  const fix = (n, b) => {
    if ($('#save').textContent === 'Saving…') return;
    const held = document.createDocumentFragment(), full = b?.status === 'Active', title = `${full ? 'Fix' : b ? 'Fill' : 'Add'} bin ${n}`;
    held.append(...main.childNodes);
    fixing = true;
    header(title, true);
    main.innerHTML = `<div id="rest">${shownNote(b)}<p class="muted">Copy what is written on the bin. ${b ? '' : 'For the location, pick where it was <b>before</b> this move. '}You go back to your move list after saving.</p>
      ${detailFields(b || {}, !b?.location_code)}<div id="refilled"></div><div id="problem"></div><button class="go" id="save">Save and go back to the list</button></div>`;
    scrollTo(0, 0);
    wireDetails();
    if (!full) $('#date').value = '';   // the date on the label, not today
    const typed = unsaved;
    const close = () => {
      if (!fixing || at !== screenNo) return;
      fixing = false;
      main.replaceChildren(held); header('Move bins', true);
      unsaved = null;
      $('#problem').innerHTML = ''; draw();
    };
    $('#back').onclick = () => { if (!typed() || confirm('Leave without saving?')) close(); };
    // A newer date than the app has usually means the bin was refilled, so ask
    if (full && lists.labels) $('#date').onchange = () => {
      const newer = $('#date').value > b.packed_on;
      if (newer !== !!$('#again')) $('#refilled').innerHTML = newer ? '<label class="check"><input type="checkbox" id="again"> The bin was emptied and refilled</label>' : '';
    };
    $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      const d = details(n, b || {}, b?.location_code || picked('loc'));
      if (b && (!full || $('#again')?.checked)) await askOlder(n, d.p_packed_on);
      await api.run(!full ? 'fill_bin' : $('#again')?.checked ? 'refill_bin' : 'edit_bin', d);
      toast(`Bin ${n} saved`);
      if (at !== screenNo) return;
      let now = null;
      try { now = await findBin(n); } catch (e) { if (e.signedOut) throw e; }
      if (at !== screenNo) return;
      if (now) list.set(n, { bin: now }); else list.delete(n);
      close();
      if (!now) showProblem(new Error(`Bin ${n} was saved, but the signal dropped. Type it in again to move it.`));
    });
  };
  const add = async n => {
    if (fixing) return;
    $('#problem').innerHTML = '';
    if (list.has(n)) return showProblem(new Error(`Bin ${n} is already on the list.`));
    try {
      const b = await findBin(n);
      if (at !== screenNo || fixing) return;
      if (!b) {
        $('#problem').innerHTML = `<p class="note warn">Bin ${n} is not in the app yet. Check the number.</p>${button('addNew', `Number is right, add bin ${n}`)}`;
        $('#addNew').onclick = () => fix(n, null);
        return;
      }
      if (b.status === 'Disposed') {
        $('#problem').innerHTML = `<p class="note warn">The app says bin ${n} was thrown out. Check the number.</p>${canReturn() ? button('addNew', `Number is right, bin ${n} is in use`) : ''}`;
        if (canReturn()) $('#addNew').onclick = () => fix(n, b);
        return;
      }
      list.set(n, { bin: b }); draw();
    } catch (e) { if ((at === screenNo && !fixing) || e.signedOut) showProblem(e); }
  };
  input.oninput = () => {
    input.value = input.value.replace(/\D/g, '');
    if (input.value.length === 3) { const n = input.value; input.value = ''; add(n); }
  };
  document.querySelectorAll('input[name=to]').forEach(r => { r.onchange = draw; });
  $('#clear').hidden = !list.size;
  $('#clear').onclick = () => { if (confirm('Clear this list? Nothing is moved.')) { list.clear(); draw(); } };
  if (list.size) {
    draw();
    api.read('bins_now', `bin_no=in.(${[...list.keys()].join(',')})`).then(now => {   // the bins may have changed since
      if (at !== screenNo) return;
      now.forEach(b => { const x = list.get(b.bin_no); if (x) x.bin = b; });
      draw();
    }, () => {});   // no signal: what the phone kept is shown
  }
  if (no) { if (!list.has(no)) add(no); } else input.focus();
  $('#save').onclick = async ev => {
    await busy(ev.currentTarget, async () => {
      const to = picked('to'), on = $('#date').value;
      if (!to) throw new Error('Please pick where the bins are going.');
      if (!on) throw new Error('Please enter the date.');
      let moved = 0;
      for (const [n, x] of [...list]) {
        try { const used = await runDated('move_bin', { p_bin_no: n, p_to: to, p_on: on }); if (used) late.push([n, used]); list.delete(n); moved++; }
        catch (e) {
          if (e.signedOut || e.offline) { if (at === screenNo) draw(); throw e; }
          if (/is already in /.test(e.message)) { there.push(n); list.delete(n); } else x.failed = e.message;   // the app is right already
        }
        if (at !== screenNo) return;
      }
      if (moved) toast(`${moved} bin${moved === 1 ? '' : 's'} moved`);
      if (!list.size) { store(KEEP, null); return moveBins(null, lateNote('Moved', late) + (there.length ? `<p class="note good" role="status">The app already had ${there.length === 1 ? 'this bin' : 'these bins'} there, so nothing changed: ${there.map(esc).join(', ')}.</p>` : '')); }
      throw new Error(`${moved} moved, ${list.size} not moved. See the reason under each bin.`);
    });
    if (at === screenNo) draw();
  };
}

// ---------------------------------------------------------------- bin requests
// Staff say what is needed; whoever is at storage picks the actual bins. The app points out the oldest ones and never ticks
// them itself, so only bins someone really moved get moved in the app.
const TO_STORE = 'to_store', ASK_WAY = { to_store: 'Bring to the store', to_storage: 'Take to storage' };
const askTitle = r => esc(r.subcategory || (r.season ? `${r.season} bins` : r.asked_bins.length ? `Bin ${r.asked_bins.join(', ')}` : r.direction === TO_STORE ? 'See the note' : 'Make room'));
const askWant = r => [r.how_many ? plural(r.how_many, 'bin') : '', (r.subcategory || r.season) && r.asked_bins.length ? `asked for ${r.asked_bins.join(', ')}` : ''].filter(Boolean).map(esc).join(' · ');
const askLines = r => `${askWant(r) ? `<small>${askWant(r)}</small>` : ''}${r.note ? `<small>“${esc(r.note)}”</small>` : ''}<small>${esc(r.requested_name)} · ${storeDate(r.requested_at)}${
  r.changed_initials ? ` · changed by ${esc(r.changed_initials)}` : ''}</small>${r.moved_bins.length && r.status === 'pending' ? `<em class="going">${plural(r.moved_bins.length, 'bin')} moved so far</em>` : ''}${r.reply ? `<small class="reply">↩ ${esc(r.reply_name)}: “${esc(r.reply)}”</small>` : ''}`;
// From setup file 18 on: a note back to whoever asked (owner, 2027-01-01). They see it on Home and here until they tap Got it.
const canReply = () => lists.setup >= 18, askedByMe = r => String(r.requested_by) === String(me.id);
const replyBox = r => canReply() ? `<div class="field"><label for="reply">Note ${askedByMe(r) ? '' : `to ${esc(r.requested_name.split(' ')[0])} `}(optional)</label><textarea id="reply" rows="2" maxlength="300" placeholder="Only found one, more next week">${esc(r.reply)}</textarea></div>` : '';
// null = the note wasn't touched, so the database leaves it as it is
const replyText = r => { const t = $('#reply')?.value.trim() ?? ''; return t === (r.reply || '') ? null : t; };
const myNotes = () => canReply() ? api.read('bin_requests_now', `requested_by=eq.${me.id}&reply_new=eq.true&order=reply_at`) : [];

// The number waiting, on the Home screen. Looked up again when someone comes back to the app.
async function waitingRequests() {
  const at = screenNo, box = $('#waiting');
  if (!box) return;
  try {
    const [open, notes] = await Promise.all([api.read('bin_requests_now', 'status=eq.pending'), myNotes()]), n = open.length;
    if (at === screenNo) box.innerHTML = [n ? `<em class="going">${n} waiting</em>` : '', notes.length ? `<em class="ok">${plural(notes.length, 'note')} for you</em>` : ''].filter(Boolean).join(' ') || 'Ask for bins, or send some to storage';
  } catch (e) { if (e.signedOut) showProblem(e); }
}
document.addEventListener('visibilitychange', () => { if (!document.hidden && me) waitingRequests(); });

async function requestsHome(note = '') {
  section = 'home';
  const at = start('Bin requests', `${note}<div id="notes"></div><button class="go" id="ask">Ask for bins to be moved</button><div id="problem"></div><div id="open"><p class="muted">Loading…</p></div>
    ${foldBar('closed', 'Done and cancelled', 'closedlist')}`);
  $('#ask').onclick = () => askForBins();
  wireFold('closed', 'closedlist', CLOSED, async () => {
    $('#closedlist').innerHTML = '<p class="muted">Loading…</p>';
    try {
      const rows = await api.read('bin_requests_now', 'status=neq.pending&order=closed_at.desc&limit=20');
      if (at !== screenNo || !isOpen(CLOSED)) return;
      $('#closedlist').innerHTML = rows.length ? `<ul class="list">${rows.map(r => `<li><span><b>${askTitle(r)}</b><small>${ASK_WAY[r.direction]}</small>${askLines(r)}<small>${
        r.moved_bins.length ? `Moved: ${r.moved_bins.map(esc).join(', ')}` : r.status === 'done' ? 'No bins listed' : ''}</small></span>
        <small>${r.status === 'done' ? 'Done' : 'Cancelled'}<br>${storeDate(r.closed_at)}<br>${esc(r.closed_initials)}</small>${canReply() ? `<button data-note="${r.id}">Note</button>` : ''}</li>`).join('')}</ul>` : '<p class="muted">Nothing yet.</p>';
      document.querySelectorAll('[data-note]').forEach(b => { b.onclick = () => clearRequest(rows.find(r => String(r.id) === b.dataset.note)); });
    } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#closedlist')); }
  });
  try {
    const [rows, notes] = await Promise.all([api.read('bin_requests_now', 'status=eq.pending&order=requested_at'), myNotes()]);
    if (at !== screenNo) return;
    $('#notes').innerHTML = notes.map(r => `<div class="card" data-from="${r.id}"><b>${esc(r.reply_name)} wrote back</b><p>“${esc(r.reply)}”</p><small class="muted">Your request: ${askTitle(r)} · ${
      r.status === 'pending' ? 'still waiting' : r.status === 'done' ? 'done' : 'cancelled'}</small><button type="button" class="soft" data-seen="${r.id}">Got it</button></div>`).join('');
    document.querySelectorAll('[data-seen]').forEach(b => { b.onclick = () => busy(b, async () => { await api.run('seen_reply', { p_id: b.dataset.seen }); $(`[data-from="${b.dataset.seen}"]`)?.remove(); }); });
    $('#open').innerHTML = rows.length ? Object.entries(ASK_WAY).map(([way, title]) => {
      const mine = rows.filter(r => r.direction === way);
      return mine.length ? `<h2>${title}</h2><div class="rows">${mine.map(r => `<button data-req="${r.id}">${icon(way === TO_STORE ? 'BR' : 'O1')}<span><b>${askTitle(r)}</b>${askLines(r)}</span></button><button type="button" class="soft" data-clear="${r.id}">${canReply() ? 'Clear or reply' : 'Clear'}</button>`).join('')}</div>` : '';
    }).join('') : '<p class="note good" style="margin-top:18px">Nothing is waiting.</p>';
    document.querySelectorAll('[data-req]').forEach(b => { b.onclick = () => openRequest(b.dataset.req); });
    document.querySelectorAll('[data-clear]').forEach(b => { b.onclick = () => clearRequest(rows.find(r => String(r.id) === b.dataset.clear)); });
  } catch (e) { if (at === screenNo || e.signedOut) { $('#open').innerHTML = ''; showProblem(e); } }
}

// Two taps clear a request, without going through its list of bins. On a closed one only the note is left to change.
function clearRequest(r) {
  const open = r.status === 'pending', at = start(!open ? 'Note' : canReply() ? 'Clear or reply' : 'Clear request', `<div class="card"><strong>${askTitle(r)}</strong><br><b>${ASK_WAY[r.direction]}</b><div class="reqlines">${askLines({ ...r, reply: null })}</div></div>
    ${replyBox(r)}<div id="problem"></div>${open ? `${button('done', 'Done, clear it', 'go')}${button('nope', 'Not doing it, clear it')}` : ''}${canReply() ? button('only', open ? 'Only send the note' : 'Save the note', open ? 'plain' : 'go') : ''}
    ${open ? `<p class="muted" style="margin-top:18px">Clearing moves no bins in the app. If you moved bins for it, tick them first, so the app knows where they are.</p>${button('tick', 'I moved bins for it')}` : ''}`);
  setBack(requestsHome);
  unsaved = () => replyText(r) !== null;
  const send = (btn, then, said) => busy(btn, async () => {
    const reply = replyText(r);
    if (then === 'reply' && reply === null) throw new Error(r.reply ? 'The note is the same as before.' : 'Please write a note first.');
    if (canReply()) await api.run('answer_request', { p_id: r.id, p_then: then, p_reply: reply, p_bins: [], p_to: null, p_on: null });
    else if (then === 'done') await api.run('do_request', { p_id: r.id, p_bins: [], p_to: null, p_on: null, p_done: true });
    else await api.run('cancel_request', { p_id: r.id });
    toast(said + (then !== 'reply' && reply ? ', note sent' : ''));
    if (at === screenNo) requestsHome();
  });
  const on = (id, fn) => { if ($(id)) $(id).onclick = fn; };
  on('#done', ev => send(ev.currentTarget, 'done', 'Request cleared'));
  on('#nope', ev => send(ev.currentTarget, 'cancel', 'Request cleared'));
  on('#only', ev => send(ev.currentTarget, 'reply', open ? 'Note sent' : 'Note saved'));
  on('#tick', () => leave(() => openRequest(r.id)));
}

function askForBins(r = null) {
  const was = r?.subcategory_id ? `${r.subcategory_id}` : r?.season ? `season:${r.season}` : '';
  const back = () => r ? openRequest(r.id) : requestsHome();
  const at = start(r ? 'Change request' : 'New request', `${radios('way', 'What do you need?', Object.entries(ASK_WAY).map(([value, text]) => ({ value, text })), r?.direction)}
    <div class="field"><label for="what">Which bins?</label><select id="what"><option value="">No certain kind</option>
      ${kindOptions(was)}</select><div id="have" class="muted"></div></div>
    <div class="field"><label for="many">How many bins? (if it matters)</label><input id="many" inputmode="numeric" maxlength="2" autocomplete="off" value="${r?.how_many ?? ''}"></div>
    <div class="field"><label for="certain">Certain bin numbers (if you know them)</label><input id="certain" inputmode="numeric" autocomplete="off" placeholder="412 527" value="${esc(r?.asked_bins.join(' '))}"></div>
    <div class="field"><label for="why">Note (optional)</label><input id="why" maxlength="200" autocomplete="off" placeholder="Denim section is low" value="${esc(r?.note)}"></div>
    <div id="problem"></div><button class="go" id="save">${r ? 'Save changes' : 'Send request'}</button>`);
  setBack(back);
  let typed = false, bins = null;
  main.oninput = () => { if (at === screenNo) typed = true; };
  unsaved = () => typed;
  $('#many').oninput = ev => { ev.target.value = ev.target.value.replace(/\D/g, ''); };
  // the iPhone number pad has no space or comma, so the spaces are put in here
  $('#certain').oninput = ev => { ev.target.value = ev.target.value.replace(/\D/g, '').replace(/(\d{3})(?=\d)/g, '$1 '); };
  const have = () => {
    const v = $('#what').value;
    if (!v || !bins) { $('#have').textContent = ''; return; }
    const some = bins.filter(b => v.startsWith('season:') ? b.season === v.slice(7) : `${b.subcategory_id}` === v);
    $('#have').textContent = some.length ? `Full bins now: ${lists.locations.map(l => [l.name, some.filter(b => b.location_code === l.code).length]).filter(x => x[1]).map(([n, c]) => `${n}: ${c}`).join(' · ')}` : 'The app shows no full bins of this.';
  };
  $('#what').onchange = have;
  api.read('bins_now', 'status=eq.Active').then(x => { if (at === screenNo) { bins = x; have(); } }, () => {});   // only a help line
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const v = $('#what').value, certain = $('#certain').value.split(' ').filter(Boolean);
    if (!picked('way')) throw new Error('Pick bring to the store or take to storage.');
    if (certain.some(n => n.length !== 3)) throw new Error('Each bin number needs 3 digits.');
    await api.run('save_request', { p_direction: picked('way'), p_subcategory_id: v && !v.startsWith('season:') ? Number(v) : null, p_season: v.startsWith('season:') ? v.slice(7) : null,
      p_how_many: Number($('#many').value) || null, p_bins: certain, p_note: $('#why').value, p_id: r?.id ?? null });
    toast(r ? 'Request changed' : 'Request sent');
    if (at === screenNo) back();
  });
}

async function openRequest(id) {
  const at = start('Bin request', '<div id="problem"></div><p class="muted" id="wait">Loading…</p>');
  setBack(requestsHome);
  let r, all;
  try { [[r], all] = await Promise.all([api.read('bin_requests_now', `id=eq.${id}`), api.read('bins_now', 'status=eq.Active&order=packed_on,bin_no')]); }
  catch (e) { if (at === screenNo || e.signedOut) { $('#wait')?.remove(); showProblem(e); } return; }
  if (at !== screenNo) return;
  if (r?.status !== 'pending') return requestsHome(`<p class="note warn">That request was already ${r?.status === 'cancelled' ? 'cancelled' : 'done'}${r?.closed_initials ? ` by ${esc(r.closed_initials)}` : ''}.</p>`);
  const toStore = r.direction === TO_STORE, storage = new Set(lists.locations.filter(l => l.is_storage).map(l => l.code)), asked = n => r.asked_bins.includes(n);
  const kind = b => r.subcategory_id ? b.subcategory_id === r.subcategory_id : r.season ? b.season === r.season : !toStore && !r.asked_bins.length;
  // On the wrong side already = nothing to move. Oldest comes to the store first; going to storage, the newest leave first so the oldest stay handy.
  const fits = all.filter(b => storage.has(b.location_code) === toStore && b.location_code && (asked(b.bin_no) || kind(b)));
  if (!toStore) fits.reverse();
  fits.sort((a, b) => asked(b.bin_no) - asked(a.bin_no) || (toStore ? b.first_out - a.first_out : a.first_out - b.first_out));
  const from = lists.locations.filter(l => fits.some(b => b.location_code === l.code)), ticked = new Set(), short = n => n.replace('Offsite Storage', 'Offsite');
  const left = r.how_many ? Math.max(r.how_many - r.moved_bins.length, 0) : 0;
  let more = false;
  main.innerHTML = `<div class="card"><strong>${askTitle(r)}</strong><br><b>${ASK_WAY[r.direction]}</b><div class="reqlines">${askLines(r)}</div>${r.moved_bins.length ? `<small class="muted">Moved: ${r.moved_bins.map(esc).join(', ')}</small>` : ''}<button type="button" class="soft" id="clear">${canReply() ? 'Clear or reply' : 'Clear this request'}</button></div>
    <h2>Which bins did you move?</h2><p class="muted">${toStore ? 'First Out and oldest bins are first.' : 'Newest bins are first, so the oldest stay at the store.'} Tick what you really moved. Any bin is fine. Check each one against its label, and tap <b>Fix</b> if something is wrong.</p>
    ${from.length > 1 ? radios('from', 'Show bins in', [{ value: '', text: 'All' }, ...from.map(l => ({ value: l.code, text: short(l.name) }))], '') : ''}
    <div id="fits"></div><div class="field"><label for="bin">Add another bin #</label><input id="bin" class="binno" inputmode="numeric" maxlength="3" autocomplete="off" placeholder="000"></div><div id="addproblem"></div>
    ${radios('to', 'Where did they go?', binPlaces().filter(l => l.is_storage !== toStore).map(l => ({ value: l.code, text: short(l.name) })), toStore ? 'BR' : null)}${dateField('Date moved')}${replyBox(r)}
    <div id="problem"></div><button class="go" id="finish"></button>${button('part', '')}
    <h2>Or</h2>${button('change', 'Change this request')}`;
  const undone = () => ticked.size > 0 || replyText(r) !== null;
  unsaved = undone;
  const draw = () => {
    const place = picked('from'), show = fits.filter(b => !place || b.location_code === place || ticked.has(b.bin_no)), first = more ? show : show.filter((b, i) => i < 10 || ticked.has(b.bin_no));
    let hint = left;
    $('#fits').innerHTML = show.length ? `<ul class="list">${first.map(b => `<li><label class="check"><input type="checkbox" data-tick="${esc(b.bin_no)}"${ticked.has(b.bin_no) ? ' checked' : ''}><span><b>${esc(b.bin_no)}</b> ${what(b)}<small>${
      esc(b.location)}${b.status === 'Active' ? ` · packed ${showDate(b.packed_on)}` : ''}</small>${b.status === 'Empty' ? '<small>The app shows it as empty. Tap Fix if it has items in it.</small>' : ''}${asked(b.bin_no) ? '<em class="ok">Asked for</em>' : !b.added && hint-- > 0 ? '<em class="going">Suggested</em>' : ''}</span></label><button data-fix="${esc(b.bin_no)}">Fix</button></li>`).join('')}</ul>${
      first.length < show.length ? button('more', `Show all ${show.length}`) : ''}<br>` : `<p class="note warn">The app shows no bins like this ${toStore ? 'in storage' : 'at the store'}. You can still type a bin number.</p>`;
    document.querySelectorAll('[data-tick]').forEach(c => { c.onchange = () => { ticked[c.checked ? 'add' : 'delete'](c.dataset.tick); names(); }; });
    document.querySelectorAll('[data-fix]').forEach(f => { f.onclick = () => aside(f.dataset.fix, fits.find(b => b.bin_no === f.dataset.fix)); });
    if ($('#more')) $('#more').onclick = () => { more = true; draw(); };
    names();
  };
  const names = () => {
    if ([$('#finish'), $('#part')].some(b => b.textContent === 'Saving…')) return;
    const n = ticked.size, t = n ? plural(n, 'bin') : 'bins';
    $('#finish').textContent = `Move ${t} and finish`; $('#part').textContent = `Move ${t}, more to come`;
    $('#finish').disabled = $('#part').disabled = !n;
  };
  document.querySelectorAll('input[name=from]').forEach(x => { x.onchange = draw; });
  // Sets the request aside to fix a bin, or add one the app doesn't have, then brings the request back just as it was
  const aside = (n, b) => {
    const isFull = b?.status === 'Active', wrong = b && storage.has(b.location_code) !== toStore, place = !wrong && b?.location_code;
    const held = document.createDocumentFragment(), title = $('#top h1').textContent;
    held.append(...main.childNodes);
    header(`${isFull ? 'Fix' : b ? 'Fill' : 'Add'} bin ${n}`, true);
    main.innerHTML = `<div id="rest">${shownNote(b)}<p class="muted">Copy what is written on the bin. You go back to the request after saving.</p>${detailFields(b || {}, false)}<div id="refilled"></div>
      ${place ? '' : radios('loc', 'Where was it before this move?', binPlaces().filter(l => l.is_storage === toStore).map(l => ({ value: l.code, text: short(l.name) })), toStore ? null : 'BR')}
      <div id="problem"></div><button class="go" id="save">Save and go back to the request</button></div>`;
    scrollTo(0, 0);
    wireDetails();
    if (!isFull) $('#date').value = '';   // the date on the label, not today
    const typed = unsaved;
    const hadNote = replyText(r) !== null;
    unsaved = () => ticked.size > 0 || hadNote || typed();
    const close = () => {
      if (at !== screenNo) return;
      main.replaceChildren(held); header(title, true); setBack(requestsHome);
      unsaved = undone;
      $('#addproblem').innerHTML = ''; draw(); $('#bin').scrollIntoView({ block: 'center' });
    };
    $('#back').onclick = () => { if (!typed() || confirm('Leave without saving?')) close(); };
    if (isFull && lists.labels) $('#date').onchange = () => {   // a newer date usually means the bin was refilled, so ask
      const newer = $('#date').value > b.packed_on;
      if (newer !== !!$('#again')) $('#refilled').innerHTML = newer ? '<label class="check"><input type="checkbox" id="again"> The bin was emptied and refilled</label>' : '';
    };
    $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      const d = details(n, b || {}, place || picked('loc'));
      if (b && (!isFull || $('#again')?.checked)) await askOlder(n, d.p_packed_on);
      await api.run(!isFull ? 'fill_bin' : $('#again')?.checked ? 'refill_bin' : 'edit_bin', d);
      let now = null;
      try { now = await findBin(n); } catch (e) { if (e.signedOut) throw e; }
      if (at !== screenNo) return;
      if (now) {
        const i = fits.findIndex(x => x.bin_no === n), fresh = { ...now, added: true };
        if (i < 0) { fits.unshift(fresh); ticked.add(n); } else fits[i] = { ...now, added: fits[i].added };
      }
      close();
      if (now) toast(`Bin ${n} saved`);
      else showProblem(new Error(`Bin ${n} was saved, but the signal dropped. Type it in again to tick it.`), $('#addproblem'));
    });
  };
  $('#bin').oninput = async ev => {
    const n = ev.target.value = ev.target.value.replace(/\D/g, ''), box = $('#addproblem');
    box.innerHTML = '';
    if (n.length < 3) return;
    ev.target.value = '';
    try {
      if (!fits.some(b => b.bin_no === n)) {
        const b = await findBin(n);
        if (at !== screenNo) return;
        if (!b) {
          box.innerHTML = `<p class="note warn">Bin ${n} is not in the app yet. Check the number.</p>${button('addNew', `Number is right, add bin ${n}`)}`;
          $('#addNew').onclick = () => aside(n, null);
          return;
        }
        if (b.status === 'Disposed') {
          box.innerHTML = `<p class="note warn">The app says bin ${n} was thrown out. Check the number.</p>${canReturn() ? button('addNew', `Number is right, bin ${n} is in use`) : ''}`;
          if (canReturn()) $('#addNew').onclick = () => aside(n, b);
          return;
        }
        if (storage.has(b.location_code) !== toStore) {   // the app is wrong about the place
          box.innerHTML = `<p class="note warn">The app already has bin ${n} in ${esc(b.location || 'no location')}${b.status === 'Empty' ? ', and shows it as empty' : ''}. Check the number.</p>${button('haveit', `I have bin ${n} with me: add it`)}`;
          $('#haveit').onclick = () => aside(n, b);
          return;
        }
        if (!fits.some(x => x.bin_no === n)) fits.unshift({ ...b, added: true });
      }
      ticked.add(n); draw(); toast(`Bin ${n} ticked`);
    } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, box); }
  };
  const save = (btn, done) => busy(btn, async () => {
    const n = ticked.size, to = picked('to');
    if (!to) throw new Error('Please pick where the bins went.');
    const moved = { p_id: r.id, p_bins: [...ticked], p_to: to, p_on: $('#date').value || null };
    const late = canReply() ? await api.run('answer_request', { ...moved, p_then: done ? 'done' : 'moved', p_reply: replyText(r) }) : await api.run('do_request', { ...moved, p_done: done });
    toast(`${plural(n, 'bin')} moved${done ? ', request done' : ''}`);
    if (at === screenNo) requestsHome(lateNote('Moved', late || []));
  });
  $('#finish').onclick = ev => save(ev.currentTarget, true);
  $('#part').onclick = ev => save(ev.currentTarget, false);
  $('#change').onclick = () => leave(() => askForBins(r));
  $('#clear').onclick = () => leave(() => clearRequest(r));
  draw();
}

// ---------------------------------------------------------------- storage run
// One trip: choose bins, check each against its label, save them all at once. The bins and requests are loaded at the start and
// every tap is kept on the phone, because storage can have no signal at all. Nothing is saved to the database before the last step.
// run.picks: bin number -> { ok: checked against the label, how + fix: a correction that is saved with the run }
// run.gone:  bin number -> { what, to } for bins that aren't where the app says
// run.sent:  a save went out but no answer came back. The list is locked until it does; sending it again can't move anything twice.
let run = null;
const RUN = id => `bsm-run-${cfg.env}-${id}`, LAST = `bsm-last-${cfg.env}`;
const stored = key => { try { return JSON.parse(localStorage.getItem(key)); } catch { return null; } };
const store = (key, value) => { try { value == null ? localStorage.removeItem(key) : localStorage.setItem(key, JSON.stringify(value)); return true; } catch { return false; } };
const keptRun = id => { const r = stored(RUN(id)); return r?.v === 1 ? r : null; };
const keepRun = () => { if (!store(RUN(me.id), run)) toast('This phone can\'t keep the list. Leave the app open.'); };
const shortPlace = code => placeName(code).replace('Offsite Storage', 'Offsite');
const missingTag = b => b.missing_on ? `<em class="miss">Couldn't find it ${showDate(b.missing_on)} ${esc(b.missing_initials)}</em>` : '';
// Which season to send to storage first. Only the order of the lists depends on it.
const offSeason = () => { const m = Number(today().slice(5, 7)); return m >= 8 || m === 1 ? 'Spring/Summer' : 'Fall/Winter'; };

const runBin = no => run.bins.find(b => b.bin_no === no);
// The bin as it will be after its correction is saved
const fixed = no => {
  const b = runBin(no), f = run.picks[no]?.fix;
  if (!f) return b;
  const s = subOf(f.p_subcategory_id);
  return { ...b, status: 'Active', subcategory_id: s.id, subcategory: s.name, season: s.season, label_color: f.p_label_color, packed_on: f.p_packed_on, first_out: f.p_first_out, labels: f.p_labels || [], notes: f.p_notes, item_count: f.p_item_count };
};
const askFits = (r, b) => r.asked_bins.includes(b.bin_no) || (r.subcategory_id ? b.subcategory_id === r.subcategory_id : !!r.season && b.season === r.season);
// Going to storage the newest leave first; coming back First Out and the oldest come first
const runOrder = (a, b) => run.way === TO_STORE ? b.first_out - a.first_out || a.packed_on.localeCompare(b.packed_on) || a.bin_no.localeCompare(b.bin_no)
  : a.first_out - b.first_out || b.packed_on.localeCompare(a.packed_on) || a.bin_no.localeCompare(b.bin_no);
// Shares the chosen bins out over the requests, oldest request first. Certain bins count before the rest.
function runRequests() {
  const used = new Set(), picks = Object.keys(run.picks);
  return run.requests.filter(r => r.direction === run.way).map(r => {
    const want = r.how_many ? Math.max(r.how_many - r.moved_bins.length, 0) : Infinity;
    const mine = picks.filter(n => !used.has(n) && askFits(r, fixed(n))).sort((a, b) => r.asked_bins.includes(b) - r.asked_bins.includes(a)).slice(0, want);
    mine.forEach(n => used.add(n));
    const have = [...mine, ...r.moved_bins], full = mine.length > 0 && (r.how_many ? have.length >= r.how_many : r.asked_bins.length > 0 && r.asked_bins.every(n => have.includes(n)));   // no number given: the person decides
    return { r, mine, done: run.done[r.id] ?? full };
  });
}

// Suggestions only fill the list: each bin still gets checked against its label, and can be unticked. A pick keeps why it was suggested in tip.
const SWAP = 'Swap';
// Bins brought to the store always go to the Back Room, so nobody is asked for a place first: run.from is '' for all storage places, or
// one place if the person narrowed the list (or just took bins there).
const stores = () => binPlaces().filter(l => l.is_storage);
const fromHere = b => run.from ? b.location_code === run.from : stores().some(l => l.code === b.location_code);
const fromName = () => run.from ? shortPlace(run.from) : 'storage';
const runFree = () => run.bins.filter(b => b.status === 'Active' && fromHere(b) && !run.gone[b.bin_no] && !b.missing_on && b.season !== 'Storage').sort(runOrder);
const runThere = id => run.bins.filter(b => b.status === 'Active' && b.location_code === run.to && b.subcategory_id === id);
// total: how many bins should be on the list, swaps not counted. What staff asked for comes first. Then, going out, out-of-season bins and after
// that the newest bin of whichever subcategory has the most left, never its last one or a First Out bin. Coming back, the oldest bin of
// whichever in-season subcategory has the fewest in the Back Room. Returns how many are on the list.
function suggestRun(total) {
  for (const [no, p] of Object.entries(run.picks)) if (p.tip && p.tip !== SWAP && !p.ok) delete run.picks[no];
  const off = offSeason(), toStore = run.way === TO_STORE, count = () => Object.values(run.picks).filter(p => p.tip !== SWAP).length;
  const free = () => runFree().filter(b => !run.picks[b.bin_no] && (toStore || !b.first_out));
  const take = (b, tip) => { run.picks[b.bin_no] = { ok: false, tip }; };
  for (const { r, mine } of runRequests()) {
    let left = r.how_many ? r.how_many - r.moved_bins.length - mine.length : r.asked_bins.length ? 0 : Infinity;
    for (const b of runFree()) if (!run.picks[b.bin_no] && count() < total && (r.asked_bins.includes(b.bin_no) || (askFits(r, b) && left > 0))) { take(b, 'Asked for'); left--; }
  }
  if (!toStore) for (const b of free()) if (b.season === off && count() < total) take(b, 'Out of season');
  while (count() < total) {
    const kinds = new Map();
    for (const b of free()) if (b.season !== off) kinds.set(b.subcategory_id, [...(kinds.get(b.subcategory_id) || []), b]);
    const picked_ = id => Object.keys(run.picks).filter(n => fixed(n).subcategory_id === id).length;
    const all = [...kinds].map(([id, bins]) => ({ bins, here: runFree().filter(b => b.subcategory_id === id && !run.picks[b.bin_no]).length, there: runThere(id).length + picked_(id) })).filter(k => toStore || k.here > 1);
    if (!all.length) break;
    all.sort((a, b) => toStore ? a.there - b.there || runOrder(a.bins[0], b.bins[0]) : b.here - a.here || runOrder(a.bins[0], b.bins[0]));
    take(all[0].bins[0], toStore ? 'Few in the Back Room' : 'Many in the Back Room');
  }
  return count();
}
// First in, first out: subcategories where storage has bins packed before the newest ones in the Back Room. most: how many swaps would help
function runSwaps() {
  return [...new Set(runFree().map(b => b.subcategory_id))].map(id => {
    const here = runFree().filter(b => b.subcategory_id === id && !b.first_out), old = runThere(id).filter(b => !b.missing_on).sort((a, b) => a.packed_on.localeCompare(b.packed_on));
    let most = 0;
    while (here[most] && old[most] && old[most].packed_on < here[most].packed_on) most++;
    return { id, here, old, most, name: here[0]?.subcategory, season: here[0]?.season, now: here.filter(b => run.picks[b.bin_no]?.tip === SWAP).length };
  }).filter(x => x.most && x.season !== offSeason()).sort((a, b) => b.most - a.most || a.name.localeCompare(b.name));
}
// A whole season, a family such as all Fall/Winter dresses, or one subcategory. Returns null or a test for a bin.
const familyOf = name => name.split(/[\s/-]+/)[0];
function runKinds(was) {
  const subs = lists.subcategories.filter(s => s.active), families = [];
  for (const se of new Set(subs.map(s => s.season))) {
    const mine = subs.filter(s => s.season === se);
    for (const f of [...new Set(mine.map(s => familyOf(s.name)))].sort()) { const n = mine.filter(s => familyOf(s.name) === f).length; if (n > 1 && n < mine.length) families.push([`family:${se}|${f}`, `All ${f}, ${se}`]); }
  }
  return `<option value="">Pick a season or subcategory…</option><optgroup label="Together">${families.map(([v, t]) => `<option value="${esc(v)}"${v === was ? ' selected' : ''}>${esc(t)}</option>`).join('')}</optgroup>${kindOptions(was)}`;
}
const kindTest = v => {
  if (!v) return null;
  if (v.startsWith('season:')) return b => b.season === v.slice(7);
  if (v.startsWith('family:')) { const [se, f] = v.slice(7).split('|'); return b => b.season === se && familyOf(b.subcategory) === f; }
  return b => `${b.subcategory_id}` === v;
};

async function readRun() {
  const [bins, requests] = await Promise.all([api.read('bins_now', 'order=bin_no'), api.read('bin_requests_now', 'status=eq.pending&order=requested_at')]);
  return { bins, requests, at: Date.now() };
}
// Puts newer bins in the run. A chosen bin that changed has to be checked again; one that already went is taken off. Returns what to tell the person.
function takeBins(fresh, all) {
  const said = [];
  for (const no of [...Object.keys(run.picks), ...Object.keys(run.gone)]) {
    const was = runBin(no), now = fresh.find(b => b.bin_no === no);
    if ((now?.updated_at ?? null) === (was?.updated_at ?? null)) continue;
    delete run.gone[no];
    if (now?.location_code === run.to || now?.status === 'Disposed') { delete run.picks[no]; said.push(`Bin ${no} is off your list: the app now has it ${now.status === 'Disposed' ? 'thrown out' : `in ${now.location}`}.`); }
    else { if (run.picks[no]) run.picks[no] = { ok: false }; said.push(`Bin ${no} was changed by someone else. Check it again.`); }
  }
  const keep = all ? run.bins.filter(b => b.status === 'None' && run.picks[b.bin_no] && !fresh.some(f => f.bin_no === b.bin_no)) : run.bins.filter(b => !fresh.some(f => f.bin_no === b.bin_no));
  run.bins = [...fresh, ...keep];
  return said;
}

function runHome() {
  section = 'home';
  run ??= keptRun(me.id);
  if (run) return run.sent ? runCheck() : runChoose();
  start('Storage run', `<p class="muted">Choose the bins for a trip, check each one, and save them all at once.</p>
    ${radios('way', 'What are you doing?', [{ value: 'to_storage', text: 'Take bins to storage' }, { value: TO_STORE, text: 'Bring bins to the store' }], 'to_storage')}
    <div id="tostorage">${radios('site', 'Which storage place are they going to?', stores().map(l => ({ value: l.code, text: l.name.replace('Offsite Storage', 'Offsite') })))}</div>
    <div id="tostore" hidden><p><b>They go to the ${esc(placeName('BR'))}.</b></p></div>
    ${lists.sheets ? `<div class="card" id="wall"><b>Is the inventory sheet up to date?</b><p class="muted" id="lastsheet">If there are lines on the wall sheet that aren't in the app yet, enter them first.</p>${button('sheet', lists.reader ? 'Add a photo of the sheet' : 'Open paper sheets')}</div>` : ''}
    <div id="problem"></div><button class="go" id="begin">Start</button><p class="muted">This loads the bins onto your phone. After that you can choose without a signal.</p>`);
  const at = screenNo;
  document.querySelectorAll('input[name=way]').forEach(r => { r.onchange = () => { const back = picked('way') === TO_STORE; $('#tostorage').hidden = back; $('#tostore').hidden = !back; if ($('#wall')) $('#wall').hidden = back; }; });
  if ($('#sheet')) {
    $('#sheet').onclick = () => sheetsHome();
    api.read('scan_batches_now', 'status=neq.discarded&order=added_at.desc&limit=30').then(all => {
      if (at !== screenNo) return;
      const open = all.filter(b => b.status === 'open').length, [last] = all.filter(b => b.status === 'saved').sort((a, b) => b.closed_at.localeCompare(a.closed_at));
      $('#lastsheet').innerHTML = `${last ? `Last sheet saved ${storeDate(last.closed_at)} by ${esc(last.closed_by)}.` : 'No sheet saved yet.'} ${open ? `<b>${plural(open, 'sheet')} still waiting to be checked.</b>` : 'Enter any newer lines first.'}`;
    }, () => {});   // only a help line
  }
  $('#begin').onclick = ev => busy(ev.currentTarget, async () => {
    const back = picked('way') === TO_STORE;
    if (!back && !picked('site')) throw new Error('Please pick the storage place.');
    await beginRun(picked('way'), back ? '' : picked('site'));
  });
}
async function beginRun(way, site, swaps = {}) {   // swaps: subcategory -> how many newer ones were just taken to storage
  const at = screenNo, got = await readRun();
  if (at !== screenNo) return;
  run = { v: 1, key: newKey(), way, from: way === TO_STORE ? site : 'BR', to: way === TO_STORE ? 'BR' : site, picks: {}, gone: {}, done: {}, ...got };
  runOpen = new Set(); runList = '';
  for (const [id, n] of Object.entries(swaps)) runFree().filter(b => b.subcategory_id === Number(id)).slice(0, n).forEach(b => { run.picks[b.bin_no] = { ok: false, tip: SWAP }; });
  keepRun(); runChoose();
}
const newKey = () => crypto.randomUUID?.() ?? '10000000-1000-4000-8000-100000000000'.replace(/[018]/g, c => (c ^ crypto.getRandomValues(new Uint8Array(1))[0] & 15 >> c / 4).toString(16));
const runBanner = () => `<div class="banner ${esc(run.to)}">${placeIcon(run.to)}<div><strong>${run.way === TO_STORE ? `To the ${esc(placeName(run.to))}` : `${esc(shortPlace(run.from))} → ${esc(shortPlace(run.to))}`}</strong>
  <div>List loaded ${new Date(run.at).toLocaleString('en-US', { ...(storeDate(run.at) === showDate(today()) ? {} : { month: 'numeric', day: 'numeric' }), hour: 'numeric', minute: '2-digit', timeZone: 'America/New_York' })}</div></div></div>`;
const runWhat = b => `<b>${esc(b.bin_no)}</b> ${esc(b.subcategory || 'Empty bin')}${b.packed_on ? `<small>${b.first_out ? '⭐ ' : ''}<i class="dot" style="background:${COLORS[b.label_color] || 'none'}"></i>${esc(b.label_color || 'No color')} · packed ${showDate(b.packed_on)}</small>` : ''}${
  b.labels?.length ? `<small>${b.labels.map(esc).join(', ')}</small>` : ''}`;
const GONE = { Empty: 'Emptied to the floor', moved: 'Somewhere else', unsure: 'Couldn\'t find it' };

// Typing a number adds any bin, whatever the lists above suggest
function wireRunAdd(after) {
  $('#bin').oninput = ev => {
    const n = ev.target.value = ev.target.value.replace(/\D/g, ''), box = $('#addproblem');
    box.innerHTML = '';
    if (n.length < 3) return;
    ev.target.value = '';
    const b = runBin(n), no = text => { box.innerHTML = problem(text); };
    if (run.picks[n]) return no(`Bin ${n} is already on your list.`);
    if (b?.status === 'Disposed' && !canReturn()) return no(`The app shows bin ${n} as thrown out.`);
    if (b?.location_code === run.to && b.status === 'Active') {   // the app is wrong about the place: the person has the bin with them
      box.innerHTML = `<p class="note warn">The app already has bin ${n} in ${esc(b.location)}: ${esc(b.subcategory)}, packed ${showDate(b.packed_on)}. Check the number.</p>${button('haveit', `I have bin ${n} with me: add it`)}`;
      $('#haveit').onclick = () => runFix(n, after);
      return;
    }
    if (!b || b.status !== 'Active') {
      box.innerHTML = `<p class="note warn">${b?.status === 'Empty' ? `The app shows bin ${n} as empty.` : b?.status === 'Disposed' ? `The app says bin ${n} was thrown out.` : `Bin ${n} wasn't in the app when this list was loaded.`} Check the number.</p>${button('addNew', `Number is right, ${b ? 'fill in' : 'add'} bin ${n}`)}`;
      $('#addNew').onclick = () => runFix(n, after);
      return;
    }
    run.picks[n] = { ok: false }; delete run.gone[n];
    keepRun(); after(); toast(`Bin ${n} added${fromHere(b) ? '' : `. The app had it in ${b.location || 'no location'}`}`);
  };
}
const runAddField = '<div class="field"><label for="bin">Add a bin by number</label><input id="bin" class="binno" inputmode="numeric" maxlength="3" autocomplete="off" placeholder="000"></div><div id="addproblem"></div>';

let runOpen = new Set(), runList = '';   // which lists are unfolded, and the season or subcategory looked up
function runChoose(y = 0, note = '') {
  section = 'home';
  start('Storage run', `${note}${runBanner()}${runAddField}
    ${run.way === TO_STORE ? `<div class="field" id="pickup"><label for="only">Show the bins at</label><select id="only"><option value="">All storage places</option>${stores().filter(l => l.code === run.from || run.bins.some(b => b.status === 'Active' && b.location_code === l.code)).map(l => `<option value="${esc(l.code)}"${l.code === run.from ? ' selected' : ''}>${esc(l.name)}</option>`).join('')}</select></div>` : ''}
    <div class="field"><label for="howmany">${run.way === TO_STORE ? 'How many bins can you bring back?' : 'How many bins need to go?'}</label><div class="addrow"><input id="howmany" inputmode="numeric" maxlength="2" autocomplete="off" placeholder="10">${button('suggest', 'Suggest bins')}</div></div>
    <div id="said"></div><div id="extra"></div><div id="asks"></div><div id="swaps"></div>
    <div class="field" id="lookup"><label for="kind">See one kind of bin</label><select id="kind">${runKinds(runList)}</select></div><div id="kindlist"></div><div id="groups"></div>
    <div class="savebar"><button class="go" id="check"></button></div>
    <div id="problem"></div>${button('reload', 'Load the list again')}${button('stop', 'Stop this run')}`);
  const at = screenNo, toStore = run.way === TO_STORE, off = offSeason();
  const here = run.bins.filter(b => fromHere(b) && b.status === 'Active').sort(runOrder);
  const row = (b, r, tip) => `<li><label class="check"><input type="checkbox" data-tick="${esc(b.bin_no)}"${run.picks[b.bin_no] ? ' checked' : ''}><span>${runWhat(b)}${toStore && !run.from ? `<small>${esc(b.location || 'No location')}</small>` : ''}${r?.asked_bins.includes(b.bin_no) ? '<em class="ok">Asked for</em>' : ''}${tip ? `<em class="going">${esc(tip === SWAP ? toStore ? 'Swap: older, bring it back' : 'Swap: for an older one' : tip)}</em>` : ''}${missingTag(b)}</span></label>
    <button data-gone="${esc(b.bin_no)}" aria-label="Bin ${esc(b.bin_no)} is not here">Not here</button></li>`;
  const some = (key, bins, r, n) => {
    const all = runOpen.has(`all${key}`), show = bins.filter((b, i) => all || i < n || run.picks[b.bin_no]);
    return `<ul class="list">${show.map(b => row(b, r)).join('')}</ul>${show.length < bins.length ? button('', `Show all ${bins.length}`).replace('id=""', `data-all="${key}"`) : ''}`;
  };
  const bar = () => {
    const n = Object.keys(run.picks).length, g = Object.keys(run.gone).length;
    $('#check').textContent = n ? `Check ${plural(n, 'bin')}` : g ? `Go on with ${g} not here` : 'Pick bins to go on';
    $('#check').disabled = !n && !g;
    for (const { r, mine } of runRequests()) { const el = $(`[data-have="${r.id}"]`); if (el) el.innerHTML = mine.length ? `<em class="ok">${mine.length}${r.how_many ? ` of ${Math.max(r.how_many - r.moved_bins.length, 0)}` : ''} chosen</em>` : ''; }
  };
  const draw = () => {
    const left = here.filter(b => !run.gone[b.bin_no]), seen = new Set(left.map(b => b.bin_no)), tips = Object.keys(run.picks).filter(n => run.picks[n].tip), extra = Object.keys(run.picks).filter(n => !run.picks[n].tip && (!seen.has(n) || run.picks[n].event));   // event: picked from an event's bins
    $('#extra').innerHTML = `${tips.length ? `<h2>Suggested</h2><ul class="list">${tips.map(n => row(fixed(n), null, run.picks[n].tip)).join('')}</ul>${button('notips', 'Clear the suggestions')}` : ''}${extra.length ? `<h2>Also on this run</h2><ul class="list">${extra.map(n => row(fixed(n)).replace(/<button data-gone.*<\/button>/s, '')).join('')}</ul>` : ''}${
      Object.keys(run.gone).length ? `<h2>Not here</h2><ul class="list">${Object.entries(run.gone).map(([n, g]) => `<li><span><b>${esc(n)}</b> ${esc(runBin(n)?.subcategory)}<small>${GONE[g.what]}${g.to ? `: ${esc(placeName(g.to))}` : ''}</small></span><button data-undo="${esc(n)}">Undo</button></li>`).join('')}</ul>` : ''}`;
    const asks = run.requests.filter(r => r.direction === run.way);
    $('#asks').innerHTML = asks.length ? `<h2>Staff asked for</h2>${asks.map(r => {
      const fits = left.filter(b => askFits(r, b)).sort((a, b) => r.asked_bins.includes(b.bin_no) - r.asked_bins.includes(a.bin_no)), kind = r.subcategory_id || r.season || r.asked_bins.length;
      return `<div class="card"><strong>${askTitle(r)}</strong><div class="reqlines">${askLines(r)}</div><div data-have="${r.id}"></div>${!kind ? '' : fits.length ? '' : `<p class="muted">The app shows none ${run.from ? 'at' : 'in'} ${esc(fromName())}.</p>`}</div>${kind && fits.length ? some(`r${r.id}`, fits, r, 4) : ''}`;
    }).join('')}` : '';
    const swaps = toStore ? [] : runSwaps(), openSwaps = runOpen.has('swaps');
    $('#swaps').innerHTML = swaps.length ? `<h2>First in, first out</h2><button type="button" class="fold kind" id="swapfold" aria-expanded="${openSwaps}"><b>Swap for older bins<small>${plural(swaps.length, 'subcategory').replace('subcategorys', 'subcategories')} with older ones at ${esc(shortPlace(run.to))}</small></b><span>${openSwaps ? '▴' : '▾'}</span></button>${
      openSwaps ? `<p class="muted">Take the newest from here and bring back the same number of the oldest. This doesn't free up any room.</p><ul class="list">${swaps.map(x => `<li><label for="sw${x.id}"><b>${esc(x.name)}</b><small>Oldest there ${showDate(x.old[0].packed_on)}</small><small>Newest here ${showDate(x.here[0].packed_on)}</small><small>Up to ${x.most} to swap</small></label><input class="qty" id="sw${x.id}" data-swap="${x.id}" inputmode="numeric" maxlength="2" value="${x.now || ''}" placeholder="0"></li>`).join('')}</ul>` : ''}` : '';
    const test = kindTest(runList), kind_ = test && left.filter(test);
    $('#kindlist').innerHTML = !kind_ ? '' : kind_.length ? `<p class="muted">${plural(kind_.length, 'bin')}, ${toStore ? 'First Out and oldest' : 'newest'} first</p>${some('kind', kind_, null, 20)}` : '<p class="note warn">None here.</p>';
    const groups = [...new Set(left.map(b => b.subcategory_id))].map(id => { const bins = left.filter(b => b.subcategory_id === id);
      return { id, bins, name: bins[0].subcategory, season: bins[0].season, there: run.bins.filter(b => b.status === 'Active' && b.location_code === run.to && b.subcategory_id === id).length }; });
    // Out of season goes to storage first; in season comes back first. Special "Storage" kinds last when coming back.
    const late = g => g.season === off ? 1 : g.season === 'Storage' ? 2 : 0;
    groups.sort((a, b) => toStore ? late(a) - late(b) || a.there - b.there || b.bins.length - a.bins.length : (b.season === off) - (a.season === off) || b.bins.length - a.bins.length || a.name.localeCompare(b.name));
    let head = '';
    $('#groups').innerHTML = groups.length ? groups.map(g => {
      const isOff = g.season === off, title = toStore ? (late(g) ? 'Out of season and other' : 'In season, fewest in the Back Room first') : isOff ? `Out of season: ${off}` : 'Everything else, most bins first', mine = g.bins.filter(b => run.picks[b.bin_no]).length;
      const h = title === head ? '' : `<h2>${head = title}</h2>`, open = runOpen.has(`g${g.id}`);
      return `${h}<button type="button" class="fold kind" data-group="${g.id}" aria-expanded="${open}"><b>${esc(g.name)}<small>${esc(run.from ? shortPlace(run.from) : 'Storage')}: ${g.bins.length} · ${esc(shortPlace(run.to))}: ${g.there}</small><small data-mine="${g.id}">${mine ? `${mine} chosen` : ''}</small></b><span>${open ? '▴' : '▾'}</span></button>${open ? some(`g${g.id}`, g.bins, null, 10) : ''}`;
    }).join('') : `<p class="note warn">The app shows no full bins ${run.from ? `at ${esc(placeName(run.from))}` : 'in storage'}. You can still type bin numbers.</p>`;
    document.querySelectorAll('[data-tick]').forEach(c => { c.onchange = () => {
      const n = c.dataset.tick;
      if (c.checked) run.picks[n] = { ok: false };
      else if (run.picks[n]?.fix && !confirm(`Take bin ${n} off the list? Your correction is lost.`)) { c.checked = true; return; }
      else delete run.picks[n];
      document.querySelectorAll(`[data-tick="${n}"]`).forEach(x => { x.checked = c.checked; });
      document.querySelectorAll('[data-mine]').forEach(el => { const m = groups.find(g => `${g.id}` === el.dataset.mine).bins.filter(b => run.picks[b.bin_no]).length; el.textContent = m ? `${m} chosen` : ''; });
      keepRun(); bar();
    }; });
    document.querySelectorAll('[data-gone]').forEach(b => { b.onclick = () => runGone(b.dataset.gone, scrollY); });
    document.querySelectorAll('[data-undo]').forEach(b => { b.onclick = () => { delete run.gone[b.dataset.undo]; keepRun(); draw(); }; });
    const flip = key => { runOpen.has(key) ? runOpen.delete(key) : runOpen.add(key); draw(); };
    if ($('#swapfold')) $('#swapfold').onclick = () => flip('swaps');
    if ($('#notips')) $('#notips').onclick = () => { for (const n of tips) if (!run.picks[n]?.fix) delete run.picks[n]; else delete run.picks[n].tip; $('#said').innerHTML = ''; keepRun(); draw(); };
    document.querySelectorAll('[data-swap]').forEach(i => { i.onchange = () => {
      const x = swaps.find(s => s.id === Number(i.dataset.swap)), n = Math.min(Number(i.value.replace(/\D/g, '')) || 0, x.most);
      x.here.forEach(b => { if (run.picks[b.bin_no]?.tip === SWAP && !run.picks[b.bin_no].fix) delete run.picks[b.bin_no]; });
      const have = x.here.filter(b => run.picks[b.bin_no]?.tip === SWAP).length;
      x.here.filter(b => !run.picks[b.bin_no]).slice(0, Math.max(n - have, 0)).forEach(b => { run.picks[b.bin_no] = { ok: false, tip: SWAP }; });
      const y = i.getBoundingClientRect().top;
      keepRun(); draw(); scrollBy(0, ($(`[data-swap="${x.id}"]`)?.getBoundingClientRect().top ?? y) - y);
      toast(n ? `${plural(n, 'bin')} to swap` : 'No swap');
    }; });
    document.querySelectorAll('[data-group]').forEach(b => { b.onclick = () => flip(`g${b.dataset.group}`); });
    document.querySelectorAll('[data-all]').forEach(b => { b.onclick = () => flip(`all${b.dataset.all}`); });
    bar();
  };
  wireRunAdd(() => { if (at === screenNo) draw(); else runChoose(); });
  if ($('#only')) $('#only').onchange = ev => { run.from = ev.target.value; keepRun(); runChoose(scrollY); };
  $('#kind').onchange = ev => { runList = ev.target.value; runOpen.delete('allkind'); draw(); };
  $('#suggest').onclick = () => {
    const n = Number($('#howmany').value.replace(/\D/g, ''));
    if (!n) { $('#said').innerHTML = problem('Type how many bins first.'); return; }
    $('#howmany').blur();
    const got = suggestRun(n);
    $('#said').innerHTML = `<p class="note ${got < n ? 'warn' : 'good'}">${got < n ? `Only ${got} found${toStore ? '' : ' without taking the last bin of a subcategory or a First Out bin'}. Add others yourself if you like.` : got > n ? `You already chose ${got}.` : `${plural(got, 'bin')} on your list.`} Untick any that are hard to reach and pick another.</p>`;
    keepRun(); draw();
  };
  $('#check').onclick = () => runCheck();
  $('#reload').onclick = ev => busy(ev.currentTarget, async () => {
    const got = await readRun();
    if (at !== screenNo) return;
    const said = takeBins(got.bins, true);
    run.requests = got.requests; run.at = got.at;
    keepRun(); runChoose(0, said.length ? `<div class="note warn">${said.map(esc).join('<br>')}</div>` : ''); toast('List loaded');
  });
  $('#stop').onclick = () => { if (confirm('Stop this run? Your list is cleared and nothing is moved.')) { run = null; keepRun(); home(); } };
  draw();
  if (y) scrollTo(0, y);
}

function runGone(no, y) {
  start(`Bin ${no} not here`, `<div class="card">${runWhat(fixed(no))}<br><small class="muted">The app has it in ${esc(fixed(no).location || 'no location')}.</small></div>
    ${radios('fate', 'What happened to it?', [{ value: 'Empty', text: 'Emptied to the floor' }, { value: 'moved', text: 'Somewhere else' }, { value: 'unsure', text: 'Not sure' }])}
    <div id="where" hidden>${radios('to', 'Where is it?', binPlaces().filter(l => l.code !== runBin(no).location_code).map(l => ({ value: l.code, text: l.name.replace('Offsite Storage', 'Offsite') })))}</div>
    <p class="muted" id="unsure" hidden>Nothing changes, but the bin is marked “Couldn't find it” until someone logs, moves or counts it.</p>
    <div id="problem"></div><button class="go" id="save">Put it on my list</button><p class="muted">It is saved together with the rest of the run.</p>`);
  setBack(() => runChoose(y));
  document.querySelectorAll('input[name=fate]').forEach(r => { r.onchange = () => { $('#where').hidden = picked('fate') !== 'moved'; $('#unsure').hidden = picked('fate') !== 'unsure'; }; });
  $('#save').onclick = () => {
    const what = picked('fate'), to = picked('to');
    if (!what) return showProblem(new Error('Please pick what happened.'));
    if (what === 'moved' && !to) return showProblem(new Error('Please pick where it is.'));
    run.gone[no] = what === 'moved' ? { what, to } : { what };
    delete run.picks[no];
    keepRun(); runChoose(y);
  };
}

// The details on the label win. The correction waits on the phone and is saved with the run.
function runFix(no, after) {
  const was = runBin(no), full = was?.status === 'Active', old = run.picks[no], b = was ? fixed(no) : {};
  // Already at the end of the trip in the app: the correction puts it back where it really was, and the run then moves it
  const wrong = was?.location_code === run.to, place = !wrong && was?.location_code || run.from;
  start(`${full ? 'Fix' : 'Add'} bin ${no}`, `<div id="rest">${wrong && full ? `<p class="note warn">The app had this bin in ${esc(was.location)}. Saving the run records that it really arrives now.</p>` : was && !full ? shownNote(was) : ''}<p class="muted">Copy what is written on the bin. It is saved together with the rest of the run.</p>${detailFields(b, false)}<div id="refilled"></div>
    ${place ? '' : radios('loc', wrong ? 'Which storage place did it come from?' : 'Where is it now?', stores().map(l => ({ value: l.code, text: l.name.replace('Offsite Storage', 'Offsite') })), old?.fix?.p_location)}
    <div id="problem"></div><button class="go" id="save">Done, back to the list</button></div>`);
  setBack(after);
  wireDetails();
  if (!full && !old?.fix) $('#date').value = '';   // the date on the label, not today
  const ask = on => { const newer = full && $('#date').value > was.packed_on;
    if (newer !== !!$('#again')) $('#refilled').innerHTML = newer ? `<label class="check"><input type="checkbox" id="again"${on ? ' checked' : ''}> The bin was emptied and refilled</label>` : ''; };
  $('#date').onchange = () => ask(false);
  ask(old?.how === 'refill');
  $('#save').onclick = () => {
    let d;
    try { d = details(no, b, place || picked('loc')); } catch (e) { return showProblem(e); }
    if (d.p_packed_on > today()) return showProblem(new Error('The date can\'t be in the future.'));
    delete d.p_bin_no;
    const same = full && !wrong && d.p_subcategory_id === was.subcategory_id && d.p_label_color === was.label_color && d.p_packed_on === was.packed_on && d.p_first_out === was.first_out
      && d.p_notes.trim() === (was.notes || '') && [...(d.p_labels || [])].sort().join() === [...(was.labels || [])].sort().join();
    if (!was) run.bins.push({ bin_no: no, status: 'None', location_code: null, updated_at: null });
    run.picks[no] = same ? { ok: true } : { ok: true, how: !full ? 'fill' : $('#again')?.checked ? 'refill' : 'edit', fix: d };
    if (old?.tip) run.picks[no].tip = old.tip;
    delete run.gone[no];
    unsaved = null;
    keepRun(); after(); toast(`Bin ${no} ${same ? 'matches' : 'corrected'}`);
  };
}

function runCheck(note = '', y = 0) {
  section = 'home';
  const sent = !!run.sent;
  start('Check and save', `${note}${runBanner()}${sent ? '<p class="note warn">Waiting to save. The signal dropped while saving, so the list is locked until it goes through. Nothing gets moved twice.</p>'
    : `<p class="muted">Compare each bin with its label. Tap <b>Matches</b>, or <b>Fix</b> if something is different.</p>`}
    <div id="rows"></div>${sent ? '' : runAddField}<div id="goners"></div><div id="asks"></div>${sent ? '' : dateField('Date moved', run.on || today())}
    <div class="savebar"><div id="problem"></div><button class="go" id="save"></button></div>${sent ? '' : button('more', 'Back to choosing bins')}`);
  setBack(sent ? home : runChoose);
  const at = screenNo, toStore = run.way === TO_STORE;
  const draw = () => {
    const picks = Object.keys(run.picks), n = picks.length, open = picks.filter(x => !run.picks[x].ok).length, g = Object.entries(run.gone);
    $('#rows').innerHTML = n ? `<ul class="list checks">${picks.map(no => { const p = run.picks[no], b = fixed(no);
      return `<li><span>${runWhat(b)}${b.location_code && !fromHere(b) ? `<small>The app had it in ${esc(b.location)}</small>` : toStore && b.location ? `<small>From ${esc(b.location)}</small>` : ''}${p.ok ? `<em class="ok">✓ ${p.fix ? 'Corrected' : 'Matches'}</em>` : ''}${p.how === 'fill' && shownAs(runBin(no)) ? `<small>${esc(shownAs(runBin(no)))}</small>` : ''}${missingTag(b)}</span>${sent ? '' :
        `<div>${p.ok ? '' : `<button class="yes" data-ok="${esc(no)}">Matches</button>`}<button data-fix="${esc(no)}">Fix</button><button class="x" data-drop="${esc(no)}" aria-label="Take bin ${esc(no)} off the list">✕</button></div>`}</li>`; }).join('')}</ul><br>` : '';
    $('#goners').innerHTML = g.length ? `<h2>Not here</h2><ul class="list">${g.map(([no, x]) => `<li><span><b>${esc(no)}</b> ${esc(runBin(no)?.subcategory)}<small>${GONE[x.what]}${x.to ? `: ${esc(placeName(x.to))}` : ''}</small></span></li>`).join('')}</ul><br>` : '';
    const asks = runRequests();
    $('#asks').innerHTML = asks.length ? `<h2>Requests</h2><p class="muted">Tick the ones that are finished.</p><ul class="list">${asks.map(({ r, mine, done }) => `<li><label class="check"><input type="checkbox" data-done="${r.id}"${done ? ' checked' : ''}${sent ? ' disabled' : ''}><span><b>${askTitle(r)}</b>${askLines(r)}<small>${
      mine.length ? `On this run: ${mine.map(esc).join(', ')}` : 'No bins for this on the run'}</small></span></label></li>`).join('')}</ul><br>` : '';
    $('#save').textContent = sent ? 'Try saving again' : n ? `Move ${plural(n, 'bin')} to ${shortPlace(run.to)}` : 'Save';
    $('#save').disabled = !n && !g.length;
    $('#problem').innerHTML = open && !sent ? `<p class="muted" style="margin:0 0 8px">${open} of ${n} not checked yet</p>` : '';
    document.querySelectorAll('[data-ok]').forEach(b => { b.onclick = () => { run.picks[b.dataset.ok].ok = true; keepRun(); draw(); }; });
    document.querySelectorAll('[data-fix]').forEach(b => { b.onclick = () => { const back = scrollY; runFix(b.dataset.fix, () => runCheck('', back)); }; });
    document.querySelectorAll('[data-drop]').forEach(b => { b.onclick = () => { const no = b.dataset.drop; if (run.picks[no].fix && !confirm(`Take bin ${no} off the list? Your correction is lost.`)) return; delete run.picks[no]; keepRun(); draw(); }; });
    document.querySelectorAll('[data-done]').forEach(c => { c.onchange = () => { run.done[c.dataset.done] = c.checked; keepRun(); }; });
  };
  if (!sent) {
    wireRunAdd(() => { if (at === screenNo) draw(); else runCheck(); });
    $('#date').onchange = () => { run.on = $('#date').value === today() ? null : $('#date').value; keepRun(); };
    $('#more').onclick = () => runChoose();
  }
  $('#save').onclick = ev => {
    const open = Object.values(run.picks).filter(p => !p.ok).length;
    if (!sent && open && !confirm(`${open === 1 ? '1 bin isn\'t' : `${open} bins aren't`} checked against the label yet. Save anyway?`)) return;
    busy(ev.currentTarget, async () => {
      if (!run.sent) {
        const nos = [...Object.keys(run.picks), ...Object.keys(run.gone)];
        let fresh;
        try { fresh = await api.read('bins_now', `bin_no=in.(${nos.join(',')})`); }
        catch (e) { throw e.offline ? new Error('No signal yet, so nothing is saved. Your list is safe on this phone. Try again when you have a signal.') : e; }
        if (at !== screenNo) return;
        const said = takeBins(fresh, false);
        if (said.length) { keepRun(); return runCheck(`<div class="note warn">Nothing is saved yet.<br>${said.map(esc).join('<br>')}</div>`); }
        const seen = no => ({ no, seen: runBin(no)?.updated_at ?? null });
        // the database wants one starting place per trip: where most of the bins were
        const at_ = nos.map(no => run.picks[no]?.fix?.p_location ?? runBin(no)?.location_code).filter(c => stores().some(l => l.code === c));
        const most = at_.sort((a, b) => at_.filter(c => c === b).length - at_.filter(c => c === a).length)[0];
        run.body = { p_key: run.key, p_from: run.from || most || stores()[0].code, p_to: run.to, p_on: run.on || today(), p_bins: Object.entries(run.picks).map(([no, p]) => ({ ...seen(no), how: p.how ?? null, fix: p.fix ?? null })),
          p_gone: Object.entries(run.gone).map(([no, g]) => ({ ...seen(no), ...g })), p_requests: runRequests().filter(x => x.mine.length || x.done).map(({ r, mine, done }) => ({ id: r.id, bins: mine, done })) };
        run.sent = true; keepRun();   // before it goes out: the phone may close the app before an answer comes
      }
      let answer;
      try { answer = await api.run('save_run', run.body); }
      catch (e) {
        if (!e.offline && !e.signedOut && !(e.status >= 500)) { run.sent = false; run.key = newKey(); keepRun(); if (at === screenNo) runCheck(`<div class="note bad" role="alert">Nothing was saved. ${esc(e.message)}</div>`); return; }
        if (e.signedOut) throw e;
        if (at === screenNo) runCheck();
        toast('Not saved yet. Try again with a better signal.');
        return;
      }
      const did = run;
      run = null; runOpen = new Set(); keepRun();
      if (at === screenNo) runDone(did, answer);
    });
  };
  draw();
  if (y) scrollTo(0, y);
}

function runDone(did, answer) {
  const swaps = {};
  if (did.way !== TO_STORE) for (const [no, p] of Object.entries(did.picks)) if (p.tip === SWAP) { const id = p.fix?.p_subcategory_id ?? did.bins.find(b => b.bin_no === no).subcategory_id; swaps[id] = (swaps[id] || 0) + 1; }
  const back = Object.values(swaps).reduce((a, n) => a + n, 0);
  const finished = did.body.p_requests.filter(r => r.done && !answer.closed.includes(r.id)).length, site = did.way === TO_STORE ? did.from : did.to;
  start('Saved', `<p class="note good" role="status">Saved. ${answer.moved ? `${plural(answer.moved, 'bin')} moved to ${esc(placeName(did.to))}.` : 'No bins were moved.'}${
      did.body.p_gone.length ? ` ${plural(did.body.p_gone.length, 'bin')} recorded as not here.` : ''}${finished ? ` ${plural(finished, 'request')} done.` : ''}</p>
    ${lateNote('Moved', answer.late)}${answer.closed.length ? `<p class="note warn">${plural(answer.closed.length, 'request')} had already been closed by someone else.</p>` : ''}
    <div id="problem"></div>${did.way === TO_STORE ? '' : `${button('back2', `Bring bins back from ${esc(shortPlace(site))}`, 'go')}<p class="muted">${back ? `The ${plural(back, 'older bin')} to swap ${back === 1 ? 'is' : 'are'} put on the list for you. ` : ''}Loads the list while you have a signal, before you go in.</p>`}
    ${button('fin', 'Done', did.way === TO_STORE ? 'go' : 'plain')}`);
  setBack(home);
  $('#fin').onclick = home;
  if ($('#back2')) $('#back2').onclick = ev => busy(ev.currentTarget, () => beginRun(TO_STORE, site, swaps));
}

// ---------------------------------------------------------------- empty bin
function emptyBin(no, note = '') {
  start('Empty bin', `${note}${binField}<div id="rest"></div>${stackLink()}`);
  setBin(no); wireStackLink();
  watchBin((b, n) => {
    const rest = $('#rest');
    if (!b) {
      rest.innerHTML = `<p class="note warn">Bin ${n} is not in the app yet. Check the number.</p>${canStack() ? button('bare', 'It is empty now, just add it') : ''}${button('addNew', canStack() ? 'Record what was in it first' : `Number is right, add bin ${n}`)}`;
      if ($('#bare')) $('#bare').onclick = () => emptyStack(n);
      $('#addNew').onclick = () => fillForm(n, 'Copy what was written on the bin. After saving, you can mark it empty.', 'fill_bin', true, () => emptyBin(n));
      return;
    }
    if (b.status === 'Disposed') { rest.innerHTML = `${binCard(b)}${canReturn() ? button('toNew', 'This bin is in use') : ''}`; if (canReturn()) $('#toNew').onclick = () => newBin(n); return; }
    const empty = b.status === 'Empty';
    rest.innerHTML = `${binCard(b)}${strayEmpty(b) ? button('toBack', 'It is in the Back Room') : ''}${radios('status', 'What happened?', [...(empty ? [] : [{ value: 'Empty', text: 'Emptied' }]), { value: 'Disposed', text: 'Bin thrown out' }], empty ? null : 'Empty')}${!empty && lists.setup >= 15 && b.location_code !== 'BR' ? '<p class="muted" id="goes">An empty bin goes to the Back Room.</p>' : ''}
      ${dateField('Date')}<div id="problem"></div><button class="go danger" id="save">Save</button>`;
    const name = () => { $('#save').textContent = picked('status') === 'Disposed' ? `Mark bin ${n} thrown out` : `Mark bin ${n} empty`; };
    if (strayEmpty(b)) $('#toBack').onclick = ev => toBackRoom([n], ev.currentTarget, () => emptyBin(n));
    if (empty) $('input[name=status]').checked = true;
    document.querySelectorAll('input[name=status]').forEach(r => { r.onchange = name; }); name();
    $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      const status = picked('status');
      const used = await runDated('empty_bin', { p_bin_no: n, p_status: status, p_on: $('#date').value || null });
      toast(`Bin ${n} marked ${status === 'Empty' ? 'empty' : 'thrown out'}`); emptyBin(null, lateNote('Saved', used ? [[n, used]] : []));
    });
  });
}

// ---------------------------------------------------------------- empty stack
// The empty bins stacked in the Back Room: type every number, look the list over, save once (setup file 0013).
// Finds bins that were emptied and never logged, and adds empty bins the app has never seen.
// The numbers are kept on the phone for the rest of the day, like the Move bins list.
const canStack = () => lists.setup >= 13;
// For newly bought bins: the number after the highest one, or that of a bin that was thrown out (its history stays with the number)
const nextNumber = (all, out) => {
  const top = Math.max(0, ...all.map(Number));
  return !top ? '' : `Bought new bins? ${top < 999 ? `The next number is <b>${String(top + 1).padStart(3, '0')}</b> (highest so far: ${top}).` : 'The numbers go up to 999, and that one is taken.'}${
    out.length ? ` You can also reuse the number of a bin that was thrown out: <b>${out.join(', ')}</b>.` : ''}`;
};
const stackLink = () => canStack() ? `<div id="stacklink">${button('toStack', 'Enter a stack of empty bins')}</div>` : '';
// Empty bins are kept in the Back Room (owner). For ones the app has somewhere else: set them right in one tap.
const strayEmpty = b => canStack() && b?.status === 'Empty' && b.location_code !== 'BR';
const toBackRoom = (list, el, then) => {
  if (list.length > 1 && !confirm(`Put these ${list.length} empty bins in the Back Room? ${list.join(', ')}`)) return;
  busy(el, async () => {
    const a = await api.run('empty_stack', { p_location: 'BR', p_bins: list.map(bin => ({ bin, packed_on: null })) });
    toast(a.changed.length ? `Bin ${a.changed.join(', ')} was just filled, so it stays as it is` : `${list.length === 1 ? `Bin ${list[0]}` : plural(list.length, 'empty bin')} put in the Back Room`); then();
  });
};
function wireStackLink() {
  if (!canStack()) return;
  const show = () => { $('#stacklink').hidden = $('#bin').value.length === 3; };
  $('#bin').addEventListener('input', show); show();
  $('#toStack').onclick = () => emptyStack();
}
// Bins on the Back Room floor being filled with sorted buys (owner): empty until the lid goes on
const SORTING = 'Sorting bins count as empty until the lid goes on.';
// c: an open count. Then the bins are at the count's place, and saving counts them too (setup file 0014).
function emptyStack(no, note = '', c = null) {
  const PLACE = c?.location_code || 'BR', KEEP = `bsm-stack-${cfg.env}-${me.id}${c ? `-count${c.id}` : ''}`, kept = stored(KEEP), typed = new Set(kept?.on === today() ? kept.bins : []);
  let known = null;   // every bin in the app, by number
  const sure = new Set();   // shown as full, but the person said it is empty
  const at = start(c ? 'Count empty bins' : 'Empty stack', `${note}<p class="muted">${c ? `Type every empty bin you find in ${esc(placeName(PLACE))}, look the list over, then count them all.` : 'For empty bins in the Back Room, ready to be used again. Type each number, look the list over, then save.'}${PLACE === 'BR' ? ` ${SORTING}` : ''}</p>
    ${binField}<div id="last" role="status"></div><div id="problem"></div><button class="go" id="save" disabled>Save</button><div id="rows"></div>
    <p class="muted" id="nextno"></p>${button('clear', 'Clear this list')}`);
  const input = $('#bin');
  if (c) setBack(() => counting(c));
  const kindOf = n => { const b = known.get(n); return !b || b.status === 'Disposed' ? 'new' : b.status === 'Active' ? 'full' : b.location_code !== PLACE ? 'away' : 'fine'; };
  const sorted = () => { const g = { full: [], new: [], away: [], fine: [] }; [...typed].reverse().forEach(n => g[kindOf(n)].push(n)); return g; };
  const row = (n, words, more = '') => `<li><span><b>${n}</b> ${words}</span>${more}<button class="x" data-drop="${n}" aria-label="Take bin ${n} off the list">✕</button></li>`;
  const group = (title, hint, rows) => rows.length ? `<h2>${title} <small>${plural(rows.length, 'bin')}</small></h2><p class="muted">${hint}</p><ul class="list">${rows.join('')}</ul>` : '';
  const draw = () => {
    store(KEEP, typed.size ? { on: today(), bins: [...typed] } : null);
    $('#clear').hidden = !typed.size;
    const s = $('#save');
    if (!known) { $('#rows').innerHTML = typed.size ? `<p class="muted">${plural(typed.size, 'bin')} typed: ${[...typed].join(', ')}</p>` : ''; s.disabled = true; return; }
    const g = sorted(), changes = g.full.length + g.new.length + g.away.length;
    const out = [...known.values()].filter(b => b.status === 'Disposed' && !typed.has(b.bin_no)).map(b => b.bin_no);
    $('#nextno').innerHTML = c ? '' : nextNumber([...known.keys(), ...typed], out);
    $('#rows').innerHTML = group('Shown as full', 'Saving marks them empty. If one has items in it, tap <b>Not empty</b>.', g.full.map(n => { const b = known.get(n);
        return row(n, `${esc(b.subcategory)}<small>packed ${showDate(b.packed_on)} · ${esc(b.location || 'no location')}</small>`, `<button data-keep="${n}">Not empty</button>`); }))
      + group('New to the app', 'Saving adds them as empty bins. Check that each number is right.', g.new.map(n => row(n, known.get(n) ? 'Empty bin<small>The app says it was thrown out.</small>' : 'Empty bin')))
      + group('Shown somewhere else', `Already empty. Saving puts them in ${esc(placeName(PLACE))}.`, g.away.map(n => row(n, `Empty bin<small>now in ${esc(known.get(n).location || 'no location')}</small>`)))
      + (g.fine.length ? `<h2>Already right <small>${plural(g.fine.length, 'bin')}</small></h2><p class="muted">${g.fine.join(', ')}</p>` : '');
    document.querySelectorAll('[data-drop]').forEach(x => { x.onclick = () => { typed.delete(x.dataset.drop); $('#last').innerHTML = ''; draw(); }; });
    document.querySelectorAll('[data-keep]').forEach(x => { x.onclick = () => keepFull(x.dataset.keep); });
    if (s.textContent !== 'Saving…') { s.disabled = !typed.size; s.textContent = c ? (typed.size ? `Count ${plural(typed.size, 'empty bin')}` : 'Count') : !typed.size ? 'Save' : changes ? `Save ${plural(changes, 'change')}` : 'Done, nothing to change'; }
  };
  // It has items in it after all: off this list, and on to its details, where it can be fixed or moved. Back returns here.
  const keepFull = n => { typed.delete(n); sure.delete(n); draw(); toast(`Bin ${n} taken off this list`); editBin(n, { back: () => emptyStack(null, '', c) }); };
  const SAYS = { full: 'the app shows it as full', new: 'new to the app', away: 'already empty', fine: 'already empty' };
  const say = (n, words) => {
    if (!words && known && kindOf(n) === 'full') {   // the one case that needs an answer
      const b = known.get(n);
      $('#last').innerHTML = `<p class="note warn">The app shows bin ${n} as full: ${esc(b.subcategory)}, packed ${showDate(b.packed_on)}, in ${esc(b.location || 'no location')}. Check the number. Is it empty?</p>${
        button('yes', 'Yes, it is empty')}${button('no', 'No, it has items in it')}`;
      $('#yes').onclick = () => { sure.add(n); $('#last').innerHTML = `<p class="note good">Bin ${n} will be marked empty when you save.</p>`; input.focus(); };
      $('#no').onclick = () => keepFull(n);
      return;
    } $('#last').innerHTML = `<p class="note ${words || (known && ['full', 'new'].includes(kindOf(n))) ? 'warn' : 'good'}">Bin ${n}: ${words || (known ? SAYS[kindOf(n)] : 'on the list')}</p>`; };
  const add = n => { if (typed.has(n)) return say(n, 'you already typed this one'); typed.add(n); draw(); say(n); };
  const load = async () => {
    $('#problem').innerHTML = '';
    try {
      const all = await api.read('bins_now', 'order=bin_no');
      if (at !== screenNo) return;
      known = new Map(all.map(b => [b.bin_no, b])); draw();
    } catch (e) {
      if (at !== screenNo && !e.signedOut) return;
      showProblem(e); if (at === screenNo && $('#problem')) { $('#problem').insertAdjacentHTML('beforeend', button('again', 'Try again')); $('#again').onclick = load; }
    }
  };
  input.oninput = () => {
    input.value = input.value.replace(/\D/g, '');
    if (input.value.length === 3) { const n = input.value; input.value = ''; add(n); }
  };
  $('#clear').onclick = () => { if (confirm('Clear this list? Nothing is saved.')) { typed.clear(); $('#last').innerHTML = ''; draw(); } };
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const g = sorted(), changes = [...g.full, ...g.new, ...g.away];
    const ask = g.full.filter(n => !sure.has(n));
    if (ask.length && !confirm(`The app shows ${ask.length === 1 ? 'this bin' : 'these bins'} as full: ${ask.join(', ')}. Mark ${ask.length === 1 ? 'it' : 'them'} empty?`)) return;
    const send = l => l.map(n => ({ bin: n, packed_on: known.get(n)?.status === 'Active' ? known.get(n).packed_on : null }));
    const a = c ? await api.run('count_empties', { p_session: c.id, p_bins: send([...typed]) }) : changes.length ? await api.run('empty_stack', { p_location: PLACE, p_bins: send(changes) })
      : { emptied: [], added: [], moved: [], changed: [] };
    store(KEEP, a.changed.length ? { on: today(), bins: a.changed } : null);
    if (at !== screenNo) return toast('Empty stack saved');
    if (c && !a.changed.length) { toast(`${plural(typed.size, 'empty bin')} counted`); return counting(c); }
    const did = [[a.emptied, 'marked empty'], [a.added, 'added as empty'], [a.moved, `put in ${esc(placeName(PLACE))}`]].filter(x => x[0].length).map(([l, t]) => `${l.length} ${t}`);
    emptyStack(null, `<p class="note good" role="status">${did.length ? `Saved: ${did.join(', ')}.` : changes.length ? (a.changed.length ? 'Looked at the list.' : 'Saved. The app already had these changes.') : 'Nothing needed changing.'}${g.fine.length ? ` ${g.fine.length} already right.` : ''}</p>${
      a.changed.length ? `<p class="note warn">Someone just filled ${a.changed.length === 1 ? 'this bin' : 'these bins'}, so nothing was changed there: ${a.changed.join(', ')}. Look again and take off any that are full.</p>` : ''}`, c);
  });
  if (no) { typed.add(no); }
  draw(); if (no) say(no, 'on the list');
  load().then(() => { if (no && at === screenNo && known && typed.has(no)) say(no); });
  input.focus();
}

// ---------------------------------------------------------------- look up / edit
// Lists the full bins of a season, a subcategory or a special label, oldest first. Hidden while a bin number is typed.
// The place narrows any of them, or lists everything there. It is kept until the app is closed, for someone working at one storage site.
// from: { kind } or { label }, plus how far down the list was, so Back from a bin returns to the same place.
let findPlace = '';
function wireFind(at, from) {
  const show = () => { $('#find').hidden = $('#bin').value.length === 3; };
  $('#bin').addEventListener('input', show); show();
  let turn = 0;
  const list = async (now, y) => {
    const box = $('#found'), mine = ++turn;
    if (!now.kind && !now.label && !findPlace) { box.innerHTML = ''; return; }
    box.innerHTML = '<p class="muted">Looking…</p>';
    const what = now.label ? `labels=cs.${encodeURIComponent(`{${JSON.stringify(now.label)}}`)}`
      : !now.kind ? '' : now.kind.startsWith('season:') ? `season=eq.${encodeURIComponent(now.kind.slice(7))}` : `subcategory_id=eq.${now.kind}`;
    try {
      const all = await api.read('bins_now', `status=eq.Active${what && `&${what}`}&order=packed_on,bin_no`), bins = findPlace ? all.filter(b => b.location_code === findPlace) : all;
      if (at !== screenNo || mine !== turn) return;
      const where = [...lists.locations.map(l => [l.name, l.code]), ['No location', null]].map(([n, c]) => [n, all.filter(b => (b.location_code || null) === c).length]).filter(x => x[1]);
      const spread = where.map(([n, c]) => `${esc(n)}: ${c}`).join(' · '), here = findPlace && esc(placeName(findPlace));
      const sum = !here ? `<b>${plural(all.length, 'full bin')}</b> everywhere, oldest first<br>${spread}`
        : `<b>${bins.length ? plural(bins.length, 'full bin') : 'No full bins'} at ${here}</b>${bins.length ? ', oldest first' : ''}${now.kind || now.label ? `<br>${all.length} everywhere${all.length ? ` (${spread})` : ''}` : ''}`;
      box.innerHTML = all.length ? `<p class="muted">${sum}</p>${!bins.length ? '' : `<ul class="list">${bins.map(b =>
        `<li><span><b>${esc(b.bin_no)}</b> ${esc(b.subcategory)}<small>${esc(b.location || 'No location')} · packed ${showDate(b.packed_on)}</small>${missingTag(b)}</span><button data-open="${esc(b.bin_no)}">Open</button></li>`).join('')}</ul>`}`
        : `<p class="muted">No full bins ${now.label ? 'with this label' : now.kind ? 'of this kind' : 'yet'}${now.kind || now.label ? ' anywhere' : ''}.</p>`;
      box.querySelectorAll('[data-open]').forEach(o => { o.onclick = () => editBin(o.dataset.open, { ...now, y: scrollY }); });
      if (y) scrollTo(0, y);
    } catch (e) { if ((at === screenNo && mine === turn) || e.signedOut) showProblem(e, box); }
  };
  const chosen = () => ({ kind: $('#kind').value, label: picked('find') });
  $('#place').onchange = () => { findPlace = $('#place').value; list(chosen()); };
  // one or the other: picking a kind clears the label, and the other way around
  $('#kind').onchange = () => { document.querySelectorAll('input[name=find]').forEach(r => { r.checked = false; }); list({ kind: $('#kind').value }); };
  document.querySelectorAll('input[name=find]').forEach(r => { r.onchange = () => { $('#kind').value = ''; list({ label: r.value }); }; });
  if (from) list({ kind: from.kind, label: from.label }, $('#find').hidden ? 0 : from.y);
}
function editBin(no, from) {
  const at = start('Look up / Edit', `${binField}<div id="rest"></div>
    <div id="find"><div class="field"><label for="kind">Or find bins by season or subcategory</label><select id="kind"><option value="">Choose…</option>${kindOptions(from?.kind)}</select></div>
      ${lists.labels?.length ? radios('find', 'Or by special label', lists.labels.map(l => ({ value: l.name, text: l.name })), from?.label) : ''}
      <div class="field"><label for="place">Where?</label><select id="place"><option value="">Everywhere</option>${binPlaces().map(l =>
        `<option value="${esc(l.code)}"${l.code === findPlace ? ' selected' : ''}>${esc(l.name)}</option>`).join('')}</select></div><div id="found"></div></div>`);
  setBin(no);
  wireFind(at, from?.back ? null : from);
  if (no && from) setBack(from.back || (() => editBin(undefined, from)));
  watchBin((b, n) => {
    const rest = $('#rest');
    if (!b) { rest.innerHTML = `<p class="note warn">Bin ${n} is not in the app yet.</p>${button('toNew', `Add bin ${n}`)}`; $('#toNew').onclick = () => newBin(n); return; }
    rest.innerHTML = binCard(b) + (b.status === 'Active' ? button('toMove', 'Move') + button('toEmpty', 'Empty') + button('change', 'Fix details')
      : b.status === 'Empty' ? (strayEmpty(b) ? button('toBack', 'It is in the Back Room') : '') + button('toNew', 'Fill this bin') + button('toMove', 'Move') : canReturn() ? button('toNew', 'This bin is in use') : '');
    const on = (id, fn) => { if ($(id)) $(id).onclick = fn; };
    on('#toBack', ev => toBackRoom([n], ev.currentTarget, () => editBin(n, from)));
    on('#toMove', () => moveBins(n)); on('#toEmpty', () => emptyBin(n)); on('#toNew', () => newBin(n));
    on('#change', () => {
      rest.innerHTML = `<p class="muted">For fixing mistakes. If the bin really moved, use Move so the history is right.</p>${detailFields(b)}<div id="problem"></div><button class="go" id="save">Save changes</button>`;
      wireDetails();
      $('#save').onclick = ev => busy(ev.currentTarget, async () => {
        await api.run('edit_bin', details(n, b));
        toast(`Bin ${n} updated`); editBin(n, from);
      });
    });
  });
  if (from && !no) $('#bin').blur();   // back at the list: keep the phone's keyboard down
}

// ---------------------------------------------------------------- count
const placeIcon = code => icon(ICONS[code] ? code : 'checklist');
// The colored heading of a count: where, how many counted, how many still missing
const empties = bins => bins.filter(b => b.status !== 'Active').length;
// Empty bins are named apart, so the number of full bins can be trusted. empty is null on counts finished before setup file 0012.
const countText = (all, empty) => empty == null ? plural(all, 'bin') : empty ? `${all - empty} full · ${empty} empty` : plural(all, 'full bin');
// How many are missing: full ones, and empty ones apart
const gapText = (full, empty) => empty ? `${full} full · ${empty} empty` : `${full}`;
const banner = (code, seen, missing, bare = 0, all = (seen?.length || 0) + missing + bare) => `<div class="banner ${esc(code)}">${placeIcon(code)}<div><strong>${esc(placeName(code))}</strong>
  <div id="progress">${seen == null ? 'Loading…' : `${countText(seen.length, empties(seen))} counted<br>${gapText(missing, bare)} still to find`}</div>
  <div class="bar"><i style="width:${seen?.length ? Math.round(100 * seen.length / all) : 0}%"></i></div></div></div>`;
const placeName = code => lists.locations.find(l => l.code === code)?.name || 'No location';
const storeDate = t => showDate(new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York' }).format(new Date(t)));
const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;

async function countHome() {
  section = 'count';
  const at = start('Backstock Manager', `<p class="hello">Count</p><p class="muted">${lists.sheets ? 'Add a photo of a filled-in sheet, or pick a location and type each bin you find.' : 'Pick a location, then type each bin you find.'}</p>
    ${lists.sheets ? `<div class="rows top"><button id="paper">${icon('camera')}<span><b>Paper sheets</b><small>${lists.reader ? 'Take a photo, check it and save it' : 'Check a written sheet and save it'}</small></span></button></div>` : ''}
    <div id="problem"></div><div id="spots"><p class="muted">Loading…</p></div>
    ${canBars() ? `<h2>On the sales floor</h2><div class="rows"><button id="tobars">${icon('bars')}<span><b>Bar count</b><small>The bars hanging on the floor, on the 1st and 15th</small>${stored(BARS()) ? '<em class="going">Not finished</em>' : ''}</span></button></div><h2>On paper</h2>` : ''}
    <div class="rows${canList() ? '' : ' one'}">${canList() ? `<button id="tolists">${icon('checklist')}<span><b>Count from a list</b><small>Print a place's bins and tick them</small></span></button>` : ''}<button id="blank">${icon('sheet')}<span><b>Print blank sheets</b><small>To count on paper</small></span></button></div>`, false);
  if ($('#tolists')) $('#tolists').onclick = () => listsHome();
  if ($('#paper')) $('#paper').onclick = () => sheetsHome();
  if ($('#tobars')) $('#tobars').onclick = () => barCount();
  $('#blank').onclick = () => blankSheets(countHome);
  let rows, shown = 8;
  // Open counts come first (5 at most, one per location), then the newest finished ones, plus one more to know if there are older
  const load = () => api.read('count_sessions', `cancelled=is.false&order=finished_at.desc,id.desc&limit=${shown + 6}`);
  try { rows = await load(); }
  catch (e) {
    if (at !== screenNo && !e.signedOut) return;
    if (e.status !== 400) return showProblem(e, $('#spots'));
    // this database doesn't have setup file 0004 yet
    $('#spots').innerHTML = `<p class="note warn">Counting isn't switched on yet. The owner needs to run the next setup file.</p>${button('list', 'Open the bin checklist')}`;
    $('#list').onclick = () => report('checklist'); return;
  }
  if (at !== screenNo) return;
  const open = rows.filter(r => !r.finished_at), finished = () => rows.filter(r => r.finished_at);
  // Counts are for bins in storage; the floor holds loose items, so it isn't offered
  $('#spots').innerHTML = `<div class="rows">${binPlaces().map(l => {
    const o = open.find(r => r.location_code === l.code);
    return `<button data-spot="${l.code}">${placeIcon(l.code)}<span><b>${esc(l.name)}</b><small>${o ? `Started ${showDate(o.counted_on)} by ${esc(o.counted_by)}` : 'Start a count'}</small>${o ? '<em class="going">In progress</em>' : ''}</span></button>`;
  }).join('')}</div>${finished().length ? foldBar('finished', 'Finished counts', 'past') : ''}`;
  document.querySelectorAll('[data-spot]').forEach(b => { b.onclick = async () => {
    if (b.disabled) return;
    b.disabled = true;
    try { const id = await api.run('start_count', { p_location: b.dataset.spot }); if (at === screenNo) counting({ id, location_code: b.dataset.spot }); }
    catch (e) { if (at === screenNo || e.signedOut) showProblem(e); } finally { b.disabled = false; }
  }; });
  const drawPast = () => {
    const done = finished();
    $('#past').innerHTML = `<ul class="list">${done.slice(0, shown).map(r =>
      `<li>${placeIcon(r.location_code)}<span><b>${esc(placeName(r.location_code))}</b><small>${storeDate(r.finished_at)} · ${countText(r.counted, r.counted_empty)}</small><em class="${r.missing.length + (r.missing_empty?.length || 0) ? 'miss' : 'ok'}">${r.missing.length + (r.missing_empty?.length || 0) ? `${r.missing.length + (r.missing_empty?.length || 0)} missing` : 'All found'}</em></span><button data-done="${r.id}">Open</button></li>`).join('')}</ul>
      <div id="pastproblem"></div>${done.length > shown ? button('older', 'Show older') : ''}`;
    document.querySelectorAll('[data-done]').forEach(b => { b.onclick = () => countResult(rows.find(r => String(r.id) === b.dataset.done)); });
    if ($('#older')) $('#older').onclick = async ev => {
      ev.currentTarget.disabled = true; shown += 8;
      try { rows = await load(); if (at === screenNo && isOpen(FINISHED)) drawPast(); }
      catch (e) {
        shown -= 8;
        if ((at === screenNo && $('#older')) || e.signedOut) { showProblem(e, $('#pastproblem')); if ($('#older')) $('#older').disabled = false; }
      }
    };
  };
  if ($('#finished')) wireFold('finished', 'past', FINISHED, drawPast);
}

// What this count has seen, and the full bins the app expects here that nobody has seen yet
async function countState(c) {
  const [seen, bins] = await Promise.all([api.read('count_session_bins', `session_id=eq.${c.id}&order=seen_at.desc`), api.read('bins_now', 'order=bin_no')]);
  const byId = new Map(bins.map(b => [b.id, b])), ids = new Set(seen.map(s => s.bin_id));
  return { seen: seen.map(s => byId.get(s.bin_id)), has: no => seen.some(s => byId.get(s.bin_id)?.bin_no === no),
    missing: bins.filter(b => b.status === 'Active' && b.location_code === c.location_code && !ids.has(b.id)),
    bare: bins.filter(b => b.status === 'Empty' && b.location_code === c.location_code && !ids.has(b.id)) };
}

// A count started by mistake: closed without keeping it. Asks what was counted first, since others may be counting too
function closeCount(c, box) {
  $('#cancel').onclick = ev => { const at = screenNo; busy(ev.currentTarget, async () => {
    box.innerHTML = '';
    try {
      const n = (await countState(c)).seen.length;
      if (at !== screenNo || !confirm(n ? `Close this count without saving it? ${plural(n, 'bin')} counted so far won't be kept. Fixes already made to bins stay.` : 'Close this count? Nothing has been counted yet.')) return;
      await api.run('cancel_count', { p_session: c.id });
      toast('Count closed, not saved'); if (at === screenNo) countHome();
    } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, box); }
  }); };
}
function counting(c) {
  const at = start('Count', `${banner(c.location_code)}<p class="muted">Count every bin, full or empty.${c.location_code === 'BR' ? ` ${SORTING}` : ''}</p>
    ${binField}<div id="rest"></div>${lists.setup >= 14 ? button('bares', 'Type the empty bins all at once') : ''}<div id="counted"></div>${button('review', 'See what is missing')}
    ${button('cancel', 'Close without saving this count')}<div id="closing"></div>`);
  setBack(countHome);
  closeCount(c, $('#closing'));
  $('#review').onclick = () => countReview(c);
  if ($('#bares')) $('#bares').onclick = () => emptyStack(null, '', c);
  let state = null;
  const refresh = async () => {
    try {
      const now = await countState(c);
      if (at !== screenNo) return;
      state = now;
      $('.banner').outerHTML = banner(c.location_code, state.seen, state.missing.length, state.bare.length);
      $('#counted').innerHTML = state.seen.length ? `<h2>Just counted</h2><ul class="list">${state.seen.slice(0, 5).map(b =>
        `<li><i class="done" aria-hidden="true">✓</i><span><b>${esc(b.bin_no)}</b> ${esc(b.subcategory || 'Empty bin')}</span><button data-undo="${esc(b.bin_no)}">Remove</button></li>`).join('')}</ul>` : '';
      document.querySelectorAll('[data-undo]').forEach(u => { u.onclick = () => busy(u, async () => {
        await api.run('uncount_bin', { p_session: c.id, p_bin_no: u.dataset.undo }); toast(`Bin ${u.dataset.undo} taken off the count`); await refresh();
      }); });
    } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#progress')); }
  };
  const next = async n => { toast(`Bin ${n} counted`); if (at !== screenNo) return; $('#rest').innerHTML = ''; $('#bin').value = ''; $('#bin').focus(); await refresh(); };
  const form = (n, b, intro) => {
    $('#rest').innerHTML = `<p class="muted">${esc(intro)}</p>${detailFields(b, false)}<div id="problem"></div><button class="go" id="save">Save and count bin ${n}</button>`;
    wireDetails();
    if (!b.packed_on) $('#date').value = '';   // the date on the label, not today
    $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      const { p_location, p_item_count, ...d } = details(n, b, c.location_code);
      await api.run('count_found', { ...d, p_session: c.id }); await next(n);
    });
  };
  watchBin((b, n) => {
    const rest = $('#rest');
    const LABEL = 'Copy what is written on the bin, including its date.';
    // The app has it full, but it was emptied to the floor and nobody logged it
    const away = b && b.location_code !== c.location_code;
    const emptied = () => { if ($('#bare')) $('#bare').onclick = ev => {
      if (!confirm(`Mark bin ${n} empty? The app has it full, with ${b.subcategory}, packed ${showDate(b.packed_on)}.`)) return;
      busy(ev.currentTarget, async () => {
        await runDated('empty_bin', { p_bin_no: n, p_status: 'Empty', p_on: today() });
        await api.run('count_bin', { p_session: c.id, p_bin_no: n, p_move_here: true }); await next(n); });   // it is here, wherever the app put it
    }; };
    if (state?.has(n)) {
      rest.innerHTML = `<p class="note good">Bin ${n} is already counted.</p>${b ? binCard(b) : ''}${button('differs', 'Fix its details')}${b?.status === 'Active' ? button('bare', 'It is empty') : ''}<div id="problem"></div>`;
      emptied();
      $('#differs').onclick = () => form(n, b?.status === 'Active' ? b : {}, LABEL);
      return;
    }
    const count = (id, text, cls) => { $(id).textContent = text; $(id).className = cls; $(id).onclick = ev => busy(ev.currentTarget, async () => {
      await api.run('count_bin', { p_session: c.id, p_bin_no: n, p_move_here: away }); await next(n); }); };
    if (!b || b.status === 'Disposed') {
      rest.innerHTML = `<p class="note warn">${b ? `The app says bin ${n} was thrown out.` : `Bin ${n} is not in the app yet.`} Check the number.</p>${button('differs', canStack() ? 'It has items in it' : `Number is right, add bin ${n}`)}${canStack() ? button('bare', 'It is empty') : ''}<div id="problem"></div>`;
      if ($('#bare')) $('#bare').onclick = ev => busy(ev.currentTarget, async () => {
        await api.run('empty_stack', { p_bins: [{ bin: n, packed_on: null }], p_location: c.location_code });
        await api.run('count_bin', { p_session: c.id, p_bin_no: n }); await next(n); });
      $('#differs').onclick = () => form(n, {}, LABEL);
      return;
    }
    rest.innerHTML = `${away ? `<p class="note warn">The app has bin ${n} in ${esc(b.location || 'no location')}, not here. Check the number.</p>` : ''}${b.status === 'Empty' ? shownNote(b) : ''}${binCard(b)}
      ${b.status === 'Active' ? '<p>Does the bin say the same?</p>' : '<p>Is it empty?</p>'}<div id="problem"></div>${button('same', '')}${button('differs', b.status === 'Active' ? 'No, something is different' : 'No, it has items in it')}${b.status === 'Active' ? button('bare', 'It is empty') : ''}`;
    emptied();
    count('#same', b.status === 'Active' ? (away ? 'Yes, move it here and count it' : 'Yes, count it') : (away ? 'It is empty, move it here' : 'It is empty, count it'), 'go');
    $('#differs').onclick = () => form(n, b.status === 'Active' ? b : {}, LABEL);
  });
  refresh();
}

async function countReview(c) {
  const at = start('What is missing', '<p class="muted">Loading…</p>');
  setBack(() => counting(c));
  let state;
  try { state = await countState(c); } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, main); return; }
  if (at !== screenNo) return;
  const m = state.missing, bare = state.bare, gone = m.length + bare.length;
  main.innerHTML = `${banner(c.location_code, state.seen, m.length, bare.length)}
    ${m.length ? `<p>The app says these full bins are here, but nobody has counted them.</p><ul class="list">${m.map(b =>
      `<li><i class="dot big" style="background:${COLORS[b.label_color] || '#fff'}"></i><span><b>${esc(b.bin_no)}</b> ${esc(b.subcategory)}<small>${esc(b.label_color || '')} · packed ${showDate(b.packed_on)}</small></span><button data-fix="${esc(b.bin_no)}">Sort out</button></li>`).join('')}</ul>`
    : `<p class="note good">${bare.length ? 'No full bins are missing.' : state.seen.length ? 'Every bin was found.' : 'No bins are expected here.'}</p>`}
    ${bare.length ? `<h2>Empty bins not counted <small>${plural(bare.length, 'bin')}</small></h2><p class="muted">The app says these empty bins are here too. Tap one to sort it out.</p>
      <div class="ticks chips">${bare.map(b => `<button type="button" data-fix="${esc(b.bin_no)}">${esc(b.bin_no)}</button>`).join('')}</div>` : ''}${gone ? button('print', 'Print this list') : ''}
    ${button('more', 'Keep counting')}<h2>Done?</h2><div id="problem"></div>
    <button class="go" id="finish"${state.seen.length ? '' : ' disabled'}>${gone ? `Finish with ${gone} missing` : 'Finish count'}</button>${button('cancel', 'Close without saving this count')}<div id="closing"></div>`;
  document.querySelectorAll('[data-fix]').forEach(x => { x.onclick = () => missingBin(c, [...m, ...bare].find(b => b.bin_no === x.dataset.fix)); });
  if ($('#print')) $('#print').onclick = () => countResult({ ...c, counted: state.seen.length, counted_empty: empties(state.seen), missing: m.map(b => b.bin_no), missing_empty: bare.map(b => b.bin_no) }, () => countReview(c));
  $('#more').onclick = () => counting(c);
  $('#finish').onclick = ev => {
    if (gone && !confirm(`Finish with ${plural(gone, 'bin')} missing? They stay in the app as they are, and are listed on this count.`)) return;
    busy(ev.currentTarget, async () => { await api.run('finish_count', { p_session: c.id }); toast('Count finished'); countHome(); });
  };
  closeCount(c, $('#closing'));
}

// One missing bin: found after all, emptied, thrown out, or somewhere else
function missingBin(c, b) {
  const n = b.bin_no;
  start(`Bin ${n}`, `${binCard(b)}${radios('fate', 'What happened to it?', [{ value: 'found', text: 'Found it here' }, ...(b.status === 'Active' ? [{ value: 'Empty', text: 'Emptied' }] : []),
    { value: 'Disposed', text: 'Bin thrown out' }, { value: 'moved', text: 'Somewhere else' }], null)}
    <div id="where" hidden>${radios('to', 'Where is it?', binPlaces().filter(l => l.code !== c.location_code).map(l => ({ value: l.code, text: l.name.replace('Offsite Storage', 'Offsite') })), null)}</div>
    <p class="muted">${b.status === 'Empty' ? 'Filled again? Go back, type its number in the count and enter what is in it. ' : ''}Not sure? Go back and leave it on the missing list.</p><div id="problem"></div><button class="go" id="save">Save</button>`);
  setBack(() => countReview(c));
  document.querySelectorAll('input[name=fate]').forEach(r => { r.onchange = () => { $('#where').hidden = picked('fate') !== 'moved'; }; });
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const fate = picked('fate'), to = picked('to');
    if (!fate) throw new Error('Please pick what happened.');
    if (fate === 'moved' && !to) throw new Error('Please pick where it is.');
    if (fate === 'found') await api.run('count_bin', { p_session: c.id, p_bin_no: n, p_move_here: false });
    else if (fate === 'moved') await api.run('move_bin', { p_bin_no: n, p_to: to, p_on: today() });
    else await api.run('empty_bin', { p_bin_no: n, p_status: fate, p_on: today() });
    toast(fate === 'Empty' ? (c.location_code === 'BR' || lists.setup < 15 ? `Bin ${n} is empty now. Count it when you find it` : `Bin ${n} is empty now, in the Back Room`) : `Bin ${n} saved`); countReview(c);
  });
}

// The printable result of a count, finished or still open
async function countResult(c, back = countHome) {
  const at = start('Count result', `<div class="noprint"><button class="go" id="print" disabled>Print</button></div><div id="paper"><p class="muted">Loading…</p></div>`);
  setBack(() => back());
  let bins;
  try { bins = c.missing.length ? await api.read('bins_now', 'order=bin_no') : []; }
  catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#paper')); return; }
  if (at !== screenNo) return;
  const rows = c.missing.map(no => bins.find(b => b.bin_no === no)).filter(Boolean);
  const now = b => b.status !== 'Active' ? (b.status === 'Empty' ? 'Empty' : 'Thrown out') : esc(b.location || 'No location');
  $('#paper').innerHTML = `<div class="papertop">${LOGO}<h1>Count: ${esc(placeName(c.location_code))}</h1><p>Style Encore Chesapeake · ${
    c.finished_at ? `finished ${storeDate(c.finished_at)} by ${esc(c.finished_by)}` : `${showDate(today())}, still counting`}${cfg.env === 'live' ? '' : ' · TEST DATA'}</p>
    <p>${countText(c.counted, c.counted_empty)} counted · ${gapText(c.missing.length, c.missing_empty?.length)} missing</p></div>${rows.length ? `<h2>Missing bins</h2>${
    table(['Found?', 'Bin', 'Subcategory', 'Packed', 'App says now'], rows.map(b => ['<i class="tick"></i>', `<b>${esc(b.bin_no)}</b>`, b.status === 'Active' ? what(b) : '', showDate(b.packed_on), now(b)]))}`
    : `<p class="note good">${c.missing_empty && !c.missing_empty.length ? 'Every bin was found.' : 'Every full bin was found.'}</p>`}${
    c.missing_empty?.length ? `<h2>Empty bins not found</h2><div class="ticks">${c.missing_empty.map(n => `<span><i class="tick"></i><b>${esc(n)}</b></span>`).join('')}</div>` : ''}`;
  $('#print').disabled = false;
  $('#print').onclick = () => print();
}

// ---------------------------------------------------------------- counting from a printed list (owner, 2027-01-01)
// The app prints a place's bins, staff tick them on paper, and the scanned pages come back to the same list.
// A tick here means "here and right", not "already in the app" as on the wall sheets. No mark is never taken as an answer.
const canList = () => lists.setup >= 23;   // 23: a list is a count of its own
const pagesIn = l => `${l.pages_in.length} of ${plural(l.pages, 'page')} in`;

async function listsHome() {
  section = 'count';
  const at = start('Count from a list', '<p class="muted">Print a place\'s bins, tick them on paper, then take photos of the pages.</p><div id="spots"><p class="muted">Loading…</p></div><div id="problem"></div>');
  setBack(countHome);
  try {
    const [open, bins] = await Promise.all([api.read('count_lists_now', 'closed_at=is.null&order=id'), api.read('bins_now', 'order=bin_no')]);
    if (at !== screenNo) return;
    $('#spots').innerHTML = `<div class="rows">${binPlaces().map(p => {
      const l = open.find(x => x.location_code === p.code), here = bins.filter(b => b.location_code === p.code && b.status !== 'Disposed'), bare = here.filter(b => b.status === 'Empty').length;
      return `<button data-list="${p.code}">${placeIcon(p.code)}<span><b>${esc(p.name)}</b><small>${l ? `List ${l.id}, printed ${storeDate(l.printed_at)} · ${pagesIn(l)}`
        : here.length ? `${plural(here.length, 'bin')}, ${plural(Math.ceil((here.length - bare) / 22) + Math.ceil(bare / 60), 'page')}` : 'No bins here in the app'}</small>${l ? '<em class="going">In progress</em>' : ''}</span></button>`;
    }).join('')}</div>`;
    document.querySelectorAll('[data-list]').forEach(b => { b.onclick = () => { const l = open.find(x => x.location_code === b.dataset.list); if (l) countList(l.id); else newList(b.dataset.list); }; });
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#spots')); }
}

function newList(place) {
  const at = start('New bin list', `<p><b>${esc(siteName(place))}</b></p><div class="card"><b>How it works</b><ul class="tips"><li>Print the list on the day you count.</li><li>Tick one box for each bin: Right, Empty or Not here.</li>
    <li>If a date or kind is wrong, write the right one on the line.</li><li>A few dates are left blank. Fill them in from the label on the bin.</li><li>Take a photo of every page. Nothing is saved before you have checked it here.</li></ul></div>
    <div id="problem"></div><button class="go" id="make">Make the list</button>`);
  setBack(listsHome);
  $('#make').onclick = ev => busy(ev.currentTarget, async () => { const id = await api.run('print_count_list', { p_location: place }); if (at === screenNo) printList(id); });
}

async function printList(id) {
  const at = start('Print the list', `<div class="noprint"><p class="muted">Leave the size at 100%. Every page has the list number, so the app knows which bins are on it.</p><button class="go" id="print" disabled>Print</button>${button('on', 'Go to this list')}</div><div id="paper"><p class="muted">Loading…</p></div>`);
  setBack(() => countList(id));
  $('#on').onclick = () => countList(id);
  let list, rows;
  try { [[list], rows] = await Promise.all([api.read('count_lists_now', `id=eq.${id}`), api.read('count_list_lines_now', `list_id=eq.${id}&order=page_no,line_no`)]); }
  catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#paper')); return; }
  if (at !== screenNo) return;
  const box = '<i class="tick"></i>', printed = storeDate(list.printed_at);
  const kind = r => `${r.first_out ? '⭐ First Out, ' : ''}${esc(r.subcategory)} · ${esc(r.label_color || '')}${r.labels?.length ? ` · ${r.labels.map(esc).join(', ')}` : ''}`;
  $('#paper').innerHTML = Array.from({ length: list.pages }, (_, i) => {
    const mine = rows.filter(r => r.page_no === i + 1), bare = mine[0]?.bare;
    return `<section class="binlist"><div class="listtop"><h1>${bare ? 'Empty bins' : 'Bin list'}: ${esc(siteName(list.location_code))}</h1><b>List ${list.id} · page ${i + 1} of ${list.pages}</b></div>
      <p>Printed ${printed}${cfg.env === 'live' ? '' : ' · TEST DATA'} <span>Counted on <i class="fill"></i></span> <span>Initials <i class="fill"></i></span></p>
      ${bare ? `<p>Tick each empty bin that is here. If one has items in it, leave its box blank and write it at the bottom.</p><div class="bares">${mine.map(r => `<span>${box}<b>${esc(r.bin_no)}</b></span>`).join('')}</div>`
        : `<div class="scroll"><table><colgroup>${[4, 7, 8, 28, 12, 8, 8, 25].map(w => `<col style="width:${w}%">`).join('')}</colgroup><thead><tr>${['', 'Right', 'Bin', 'Kind', 'Packed', 'Empty', 'Not here', 'Write changes here'].map(t => `<th>${t}</th>`).join('')}</tr></thead><tbody>${mine.map(r =>
          `<tr><td><small>${r.line_no}</small></td><td>${box}</td><td><b>${esc(r.bin_no)}</b></td><td>${kind(r)}</td><td>${r.no_date ? '<i class="fill"></i>' : showDate(r.packed_on)}</td><td>${box}</td><td>${box}</td><td></td></tr>`).join('')}</tbody></table></div>`}
      <p class="also"><b>Here, but not on this list</b></p><div class="scroll"><table><colgroup>${[12, 46, 30, 12].map(w => `<col style="width:${w}%">`).join('')}</colgroup><thead><tr><th>Bin</th><th>Kind</th><th>Date packed</th><th>Empty</th></tr></thead><tbody>${`<tr><td></td><td></td><td></td><td>${box}</td></tr>`.repeat(3)}</tbody></table></div></section>`;
  }).join('');
  $('#print').disabled = false;
  $('#print').onclick = () => print();
}

async function loadList(id) {
  const [[list], printed, bins] = await Promise.all([api.read('count_lists_now', `id=eq.${id}`), api.read('count_list_lines_now', `list_id=eq.${id}&order=page_no,line_no`), api.read('bins_now', 'order=bin_no')]);
  const [scans, counts] = await Promise.all([list.batch_id ? api.read('scan_lines_now', `batch_id=eq.${list.batch_id}&order=page_no,line_no`) : [],
    api.read('count_sessions', `location_code=eq.${list.location_code}&cancelled=is.false&order=id.desc&limit=5`)]);
  return { list, printed, bins, scans, phone: counts.find(c => !c.finished_at) };
}

// What each line of the scanned pages comes to. Each row gets an answer (ans) or a question (ask). Empty bins without a tick
// are asked about together (bare). An answer given before counts only as long as the bin hasn't changed since (last).
function judgeList({ list, printed, bins, scans }) {
  const now = new Map(bins.map(b => [b.bin_no, b])), onList = new Map(printed.map(p => [p.bin_no, p])), here = b => b.location_code === list.location_code;
  const rows = scans.map(l => {
    const a = l.corrected || {}, r = { ...l.read_as, ...(l.read_as.part === 'found' && a.pick ? { bin: a.pick, unsure: (l.read_as.unsure || []).filter(u => u !== 'bin') } : {}) }, no = a.bin || r.bin;
    return { l, r, a, no, b: now.get(no), p: r.part === 'found' ? null : onList.get(no) };
  });
  const written = new Set();
  for (const x of rows.filter(x => x.r.part === 'found')) {
    if (x.a.do) { x.ans = x.a; x.given = true; } else x.ask = askWritten(x, here);
    if (x.ans?.do === 'skip' || !x.no || x.ask?.number) continue;
    if (written.has(x.no)) { x.ask = null; x.given = false; x.ans = { do: 'skip' }; }
    written.add(x.no);
  }
  for (const x of rows.filter(x => x.p)) {
    const { r, a, b, p, no } = x, set = (what, more) => { x.ans = { do: what, bin: no, last: p.last_now, ...more }; };
    if (written.has(no)) { x.ans = { do: 'skip' }; x.covered = true; continue; }        // written in at the bottom: that line says more
    if (a.do && a.last === p.last_now) { x.ans = a; x.given = true; continue; }
    const gone = b.status === 'Disposed' || !here(b);
    if (p.bare) {
      if (r.mark === 'right' && b.status === 'Empty') set('right');
      else if (r.mark === 'right') x.ask = askLine(x, 'changed', list);
      else if (gone || b.status !== 'Empty') set('missing');                            // the app already knows it isn't an empty bin here
      else x.bare = true;
      continue;
    }
    const full = b.status === 'Active', gives = (r.dates || []).length + (r.subs || []).length + (r.labels || []).length + (r.first_out ? 1 : 0);
    const other = /[a-z]{2,}/i.test(r.words || '') && !(r.subs || []).length && !(r.labels || []).length && !r.first_out;
    const differs = (r.dates || []).some(d => d !== b.packed_on) || (r.subs || []).some(s => s !== b.subcategory_id) || (r.labels || []).some(t => !(b.labels || []).includes(knownLabel(t))) || (r.first_out && !b.first_out) || other;
    const moved = p.last_now > p.last_event && !(full && here(b) && b.packed_on === p.packed_on && b.subcategory_id === p.subcategory_id && !!b.first_out === !!p.first_out && `${b.labels || ''}` === `${p.labels || ''}`);
    if (r.mark === 'away') { if (gone || !full) set('missing'); else x.ask = askLine(x, 'away', list); }
    else if (r.mark === 'empty') { if (b.status === 'Empty') set('empty'); else x.ask = askLine(x, 'empty', list); }
    else if (moved) { if (r.mark === 'none' && !r.words && (gone || !full)) set('missing'); else x.ask = askLine(x, 'changed', list); }
    else if (r.mark === 'unclear') x.ask = askLine(x, 'unclear', list);
    else if (differs) x.ask = askLine(x, 'change', list);
    else if (r.mark !== 'right') x.ask = askLine(x, r.mark === 'unread' ? 'unread' : 'none', list);
    else if (p.no_date && !gives) x.ask = askLine(x, 'nodate', list);
    else set('right');
  }
  const seen = new Set(rows.map(x => x.no));
  return { rows, asks: rows.filter(x => x.ask), bare: rows.filter(x => x.bare),
    newcomers: bins.filter(b => b.status !== 'Disposed' && here(b) && !onList.has(b.bin_no) && !seen.has(b.bin_no)) };
}
const holds = b => `${b.subcategory}, packed ${showDate(b.packed_on)}`;
const appSays = b => (!b ? 'It is new to the app.' : b.status === 'Disposed' ? 'The app says it was thrown out.' : `The app has it ${b.status === 'Empty' ? 'empty' : `with ${holds(b)}`}, in ${b.location || 'no location'}.`);
// What the paper says, as full details: what it doesn't mention stays as the app has it
const asWritten = (b, r, date, sub) => ({ subcategory_id: sub, label_color: (sub !== b?.subcategory_id && subOf(sub)?.usual_color) || b?.label_color || subOf(sub)?.usual_color, packed_on: date,
  first_out: !!b?.first_out || !!r.first_out, labels: [...new Set([...(b?.labels || []), ...(r.labels || []).map(knownLabel).filter(Boolean)])], notes: b?.notes || null });
const mixes = (dates, subs) => dates.filter(d => d && d <= today()).flatMap(d => subs.filter(s => subOf(s)).map(s => [d, s])).slice(0, 4);

function askLine({ r, b, p, no }, kind, list) {
  const full = b.status === 'Active', give = (text, what, more = {}) => ({ text, ans: { do: what, bin: no, last: p.last_now, ...more } }), form = { text: 'Something else', form: true };
  const right = give('It is here, as the app says', 'right'), bare = give('It is here, but empty', 'empty', { news: true }), lost = give('It is not here', 'missing');
  if (kind === 'away') return { kind, text: `The paper says bin ${no} is not here. Do you know where it is?`, options: [give('No, list it as missing', 'missing'),
    ...binPlaces().filter(l => l.code !== list.location_code).map(l => give(`It is in ${l.name}`, 'missing', { fate: 'moved', to: l.code })), give('It was emptied', 'missing', { fate: 'Empty' }), give('The bin was thrown out', 'missing', { fate: 'Disposed' }), { ...right, text: 'It is here after all' }] };
  if (kind === 'empty') return { kind: 'change', text: `The paper says bin ${no} is empty. ${appSays(b)} Is it empty?`, options: [{ ...bare, text: 'Yes, it is empty' }, ...(full ? [{ ...right, text: 'No, it is full, as the app says' }] : []), form] };
  if (kind === 'changed') return { kind: 'change', text: `Bin ${no} was changed in the app after this list was printed. ${appSays(b)} What did you find?`,
    options: [...(b.status !== 'Disposed' ? [{ ...right, text: full ? 'It is here, as the app says now' : 'It is here, and empty' }] : []), ...(full ? [bare] : []), lost, form] };
  if (kind === 'change') {
    const opts = mixes(r.dates?.length ? r.dates : [b.packed_on], r.subs?.length ? r.subs : [b.subcategory_id]).map(([d, s]) => {
      const v = asWritten(b, r, d, s), news = [s !== b.subcategory_id && subOf(s).name, d !== b.packed_on && `packed ${showDate(d)}`, v.first_out && !b.first_out && 'First Out', ...v.labels.filter(t => !(b.labels || []).includes(t))].filter(Boolean);
      return news.length ? give(`Change it: ${news.join(', ')}`, 'change', v) : null; }).filter(Boolean);
    return { kind, text: `Something is written for bin ${no}. ${appSays(b)} What is right?`, options: [...opts, { ...right, text: 'The app is right' }, form] };
  }
  // the blank date is there to show that the label was read, so the app doesn't give its own date away
  if (kind === 'nodate') return { kind: 'none', text: `Bin ${no} is ticked Right, but its blank date was not filled in. What date is on the label?`, options: [{ text: 'Enter what the label says', form: true }, { ...right, text: 'Nobody looked. Count it anyway' }] };
  return { kind: 'none', text: `${{ none: `No box is ticked for bin ${no}.`, unclear: `It isn't clear which box is ticked for bin ${no}.`, unread: `The photo doesn't show the line of bin ${no} clearly.` }[kind]} ${appSays(b)} What did you find?`, options: [right, bare, lost, form] };
}
function askWritten({ r, b, no }, here) {
  const skip = { text: 'Leave it out', ans: { do: 'skip' } }, form = { text: 'Something else', form: true }, doubt = k => (r.unsure || []).includes(k);
  if (!/^\d{3,4}$/.test(no || '') || doubt('bin')) return { kind: 'written', number: true, text: 'A bin is written in at the bottom. Which number is it?', options: [...new Set([r.bin, ...(r.bin_options || [])])].filter(Boolean).map(n => ({ text: n, ans: { pick: n } })).concat({ text: 'Another number', form: true }, skip) };
  const give = (text, what, more) => ({ text, ans: { do: what, bin: no, ...more } }), same = (d, s) => b?.status === 'Active' && b.packed_on === d && b.subcategory_id === s;
  const old = b?.status === 'Active', says = mixes(r.date_options?.length ? r.date_options : [r.date], r.sub_options?.length ? r.sub_options : [r.subcategory_id]);
  return { kind: 'written', text: `Bin ${no} is written in at the bottom${r.empty && says.length ? ', with clothing and a date, but Empty is ticked too' : ''}. ${appSays(b)} What is right?`, options: [
    ...(r.empty ? [give('It is here, and empty', 'empty', { news: old || !b })] : []),
    ...says.map(([d, s]) => (same(d, s) ? give(`Count it here: ${holds(b)}`, 'right') : give(`Count it here: ${subOf(s).name}, packed ${showDate(d)}`, 'change', asWritten(b?.subcategory_id === s && old ? b : null, r, d, s)))),
    ...(old && !says.some(([d, s]) => same(d, s)) ? [give(here(b) ? 'The app is right' : 'The app is right, but it is here now', 'right')] : []), form, skip] };
}
const didText = ({ ans: a, b }) => (a.do === 'change' ? `${subOf(a.subcategory_id)?.name}, packed ${showDate(a.packed_on)}${a.first_out ? ', First Out' : ''}${a.labels?.length ? `, ${a.labels.join(', ')}` : ''}` : a.do === 'empty' ? 'Empty'
  : a.fate === 'moved' ? `Now in ${siteName(a.to)}` : a.fate === 'Empty' ? 'Emptied' : a.fate === 'Disposed' ? 'Thrown out' : a.do === 'missing' ? 'Not found' : a.do === 'skip' ? 'Left out' : `Here${b?.status === 'Active' ? `, ${holds(b)}` : ''}`);
const listPaper = l => paperLine({ ...l, read_as: { ...l.read_as, words: l.read_as.words || (l.read_as.part === 'found' ? '' : `${l.read_as.bin}: ${({ right: 'Right is ticked', empty: 'Empty is ticked', away: 'Not here is ticked', none: 'no box is ticked' })[l.read_as.mark] || 'the mark isn\'t clear'}`) } }, l.read_as.part === 'found' ? 'at the bottom' : undefined);

const cameHere = new Map();   // ticked newcomers, by list, until it is saved
async function countList(id, note = '') {
  section = 'count';
  const at = start(`List ${id}`, '<p class="muted">Loading…</p>');
  setBack(listsHome);
  let data;
  try { data = await loadList(id); } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, main); return; }
  if (at !== screenNo) return;
  const { list } = data;
  if (list.closed_at) { main.innerHTML = `${note}<p class="note">List ${id} was ${list.count_session_id ? 'saved' : 'closed'} by ${esc(list.closed_by)} on ${storeDate(list.closed_at)}.</p>${button('on', 'Back to Count')}`; $('#on').onclick = () => countHome(); return; }
  const j = judgeList(data), left = Array.from({ length: list.pages }, (_, i) => i + 1).filter(n => !list.pages_in.includes(n)), todo = j.asks.length + j.bare.length, done = !left.length && !todo;
  const has = k => j.asks.filter(x => x.ask.kind === k).length, say = (t, n) => (n ? `<li><span>${t}</span><b>${n}</b></li>` : '');
  const ticked = cameHere.get(id) || cameHere.set(id, new Set()).get(id), fine = j.rows.filter(x => x.ans?.do === 'right'), changes = j.rows.filter(x => x.ans && !x.covered && (x.ans.do === 'change' || x.ans.do === 'empty' || x.ans.fate)), lost = j.rows.filter(x => x.ans?.do === 'missing' && !x.ans.fate && x.b?.location_code === list.location_code);
  const given = j.rows.filter(x => x.given);
  const one = x => `<li><span><b>${esc(x.no || '?')}</b> ${esc(didText(x))}</span>${x.given ? `<button data-again="${x.l.id}">Fix</button>` : ''}</li>`;
  main.innerHTML = `${note}<p class="muted">${esc(siteName(list.location_code))} · ${plural(Number(list.bins), 'bin')} · printed ${storeDate(list.printed_at)} by ${esc(list.printed_by)}</p>
    ${!left.length ? '<p class="note good">Every page is in.</p>' : `<p class="note warn">${list.pages_in.length ? `Page${left.length === 1 ? '' : 's'} ${left.join(', ')} of ${list.pages} ${left.length === 1 ? "isn't" : "aren't"} in yet.` : `No pages are in yet. The list has ${plural(list.pages, 'page')}.`}</p>`}
    ${data.phone ? `<p class="note warn">A count on the phone, started ${showDate(data.phone.counted_on)} by ${esc(data.phone.counted_by)}, is still open here. Saving this list closes it, because the list has every bin. Changes already made to bins stay.</p>` : ''}
    ${j.rows.length ? `<ul class="list" id="sums">${say('Right', fine.length)}${say('Changes to check', has('change'))}${say('Written in at the bottom', has('written'))}${say('Marked not here', has('away'))}${say('No clear mark', has('none'))}${say('Empty bins without a tick', j.bare.length)}${say('Questions answered', given.length)}</ul>` : ''}
    ${todo ? `<button class="go" id="check">Check ${plural(todo, 'bin')}</button><p class="muted">Nothing is saved yet.</p>` : ''}
    ${left.length || todo ? '' : `${changes.length ? `<h2>Will be changed (${changes.length})</h2><ul class="list">${changes.map(one).join('')}</ul>` : ''}
      ${lost.length ? `<h2>Not found (${lost.length})</h2><p class="muted">They stay in the app as they are, and are listed as missing on this count.</p><ul class="list">${lost.map(one).join('')}</ul>` : ''}
      ${j.newcomers.length ? `<h2>Came here after the list was printed</h2><p class="muted">Tick the ones that are here. The others are listed as missing.</p><div class="ticks">${j.newcomers.map(b => `<button type="button" aria-pressed="${ticked.has(b.bin_no)}" data-came="${esc(b.bin_no)}"><i class="tick"></i><b>${esc(b.bin_no)}</b></button>`).join('')}</div>` : ''}`}
    <div id="problem"></div>${done ? '<button class="go" id="save">Save the count</button>' : ''}
    ${left.length && lists.reader ? button('photo', 'Add photos of the pages', todo ? 'plain' : 'go') : ''}
    ${given.length && !done ? `<h2>Answered</h2><ul class="list">${given.map(one).join('')}</ul>` : ''}
    ${!left.length && lists.reader ? button('photo', 'Take a page again') : ''}${button('reprint', 'Print it again')}${button('close', 'Close without saving')}`;
  if ($('#photo')) $('#photo').onclick = () => keptPages().then(all => { if (at === screenNo) photoPages(all.map(p => showPage({ ...p, kept: true }))); });
  $('#reprint').onclick = () => printList(id);
  if ($('#check')) $('#check').onclick = () => checkList(data);
  document.querySelectorAll('[data-came]').forEach(b => { b.onclick = () => { const n = b.dataset.came, on = !ticked.has(n); ticked[on ? 'add' : 'delete'](n); b.setAttribute('aria-pressed', on); }; });
  document.querySelectorAll('[data-again]').forEach(b => { b.onclick = () => busy(b, async () => {
    const x = j.rows.find(o => String(o.l.id) === b.dataset.again); await api.run('answer_scan_line', { p_line: x.l.id, p_answer: {} }); x.l.corrected = {}; if (at === screenNo) checkList(data, x.l.id); }); });
  $('#close').onclick = ev => { if (confirm(`Close list ${id}? Nothing from its pages will be saved.`)) busy(ev.currentTarget, async () => { await api.run('close_count_list', { p_list: id }); toast('List closed, not saved'); if (at === screenNo) listsHome(); }); };
  if ($('#save')) $('#save').onclick = ev => {
    const gone = lost.length + j.newcomers.filter(b => !ticked.has(b.bin_no)).length;
    if (gone && !confirm(`Save with ${plural(gone, 'bin')} missing? They stay in the app as they are, and are listed on this count.`)) return;
    busy(ev.currentTarget, async () => {
      let r;
      try { r = await api.run('save_count_list', { p_list: id, p_lines: j.rows.map(x => ({ ...x.ans, id: x.l.id })), p_also: j.newcomers.map(b => b.bin_no).filter(n => ticked.has(n)), p_counted_on: data.scans.map(l => l.read_as.counted_on).find(Boolean) || null }); }
      catch (e) { if (e.offline || e.signedOut || at !== screenNo) throw e; return countList(id, problem(e.message)); }   // something changed meanwhile: look again
      cameHere.delete(id); toast('Count saved');
      const [c] = await api.read('count_sessions', `id=eq.${r.count}`);
      if (at === screenNo) countResult(c);
    });
  };
}

// The questions, one bin at a time. Each answer is kept online at once, so anyone can carry on later.
function checkList(data, first, skipped = new Set()) {
  const id = data.list.id, j = judgeList(data), rest = j.asks.filter(x => !skipped.has(x.l.id)), x = rest.find(o => o.l.id === first) || rest[0];
  const keep = (l, v) => api.run('answer_scan_line', { p_line: l.id, p_answer: v }).then(() => { l.corrected = v; });
  if (!x && j.bare.length && !skipped.has('bare')) {
    const here = new Set(), at = start('Empty bins', `<p><b>${j.bare.length === 1 ? 'This empty bin has' : `These ${j.bare.length} empty bins have`} no clear tick. Tap the ones that are here.</b></p><div class="ticks">${j.bare.map(o => `<button type="button" aria-pressed="false" data-here="${esc(o.no)}"><i class="tick"></i><b>${esc(o.no)}</b></button>`).join('')}</div><div id="problem"></div><button class="go" id="save"></button>${button('later', 'Later')}`);
    const label = () => { $('#save').textContent = here.size === j.bare.length ? 'All are here' : here.size ? `${here.size} here, ${j.bare.length - here.size} not found` : `None found, ${j.bare.length} missing`; };
    setBack(() => countList(id)); label();
    document.querySelectorAll('[data-here]').forEach(b => { b.onclick = () => { const on = !here.has(b.dataset.here); here[on ? 'add' : 'delete'](b.dataset.here); b.setAttribute('aria-pressed', on); label(); }; });
    $('#later').onclick = () => countList(id);
    $('#save').onclick = ev => busy(ev.currentTarget, async () => {
      for (let i = 0; i < j.bare.length; i += 6) await Promise.all(j.bare.slice(i, i + 6).map(o => keep(o.l, { do: here.has(o.no) ? 'right' : 'missing', bin: o.no, last: o.p.last_now })));
      if (at === screenNo) countList(id);
    });
    return;
  }
  if (!x) return countList(id);
  const drawnAt = Date.now(), at = start(x.no ? `Bin ${x.no}` : 'Check a bin', `<p class="muted">${plural(rest.length, 'question')} left</p>${listPaper(x.l)}<p><b>${esc(x.ask.text)}</b></p><div id="problem"></div>
    ${x.ask.options.map((o, i) => `<button type="button" class="plain" data-pick="${i}">${esc(o.text)}</button>`).join('')}${button('later', 'Later')}`);
  setBack(() => countList(id));
  showCuts();
  const next = () => checkList(data, null, skipped);
  $('#later').onclick = () => { skipped.add(x.l.id); next(); };
  // the next question comes in the same spot, so a double tap must not answer it
  document.querySelectorAll('[data-pick]').forEach(b => { b.onclick = () => {
    if (Date.now() - drawnAt < 450) return;
    const o = x.ask.options[b.dataset.pick];
    if (o.form) return listForm(data, x, next, () => checkList(data, x.l.id, skipped));
    busy(b, async () => { await keep(x.l, o.ans); if (at === screenNo) next(); });
  }; });
}

// What is really on the bin, entered by hand
function listForm(data, x, next, back) {
  const { r, b, p } = x, found = r.part === 'found', full = b?.status === 'Active', was = full ? b : p && !p.bare ? p : {}, blank = p?.no_date && !(r.dates || []).length;
  const from = { ...was, subcategory_id: r.subs?.[0] || r.subcategory_id || was.subcategory_id, packed_on: r.dates?.[0] || r.date || was.packed_on };
  if (from.subcategory_id !== was.subcategory_id) from.label_color = subOf(from.subcategory_id)?.usual_color || was.label_color;
  const at = start(x.no ? `Bin ${x.no}` : 'Written in', `${listPaper(x.l)}${found ? binField : ''}${radios('did', 'The bin is', [{ value: 'full', text: 'Full' }, { value: 'empty', text: 'Empty' }], r.empty || r.mark === 'empty' ? 'empty' : 'full')}<div id="rest"></div><div id="problem"></div><button class="go" id="save">Use this</button>`);
  setBack(back);
  showCuts();
  if (found) { $('#bin').value = x.no || ''; $('#bin').oninput = () => { $('#bin').value = $('#bin').value.replace(/\D/g, ''); }; }
  const draw = () => {
    if (picked('did') === 'empty') { $('#rest').innerHTML = ''; return; }
    $('#rest').innerHTML = detailFields(from, false); wireDetails();
    if (blank || !from.packed_on) $('#date').value = '';   // the date on the label, not today
  };
  document.querySelectorAll('input[name=did]').forEach(i => { i.onchange = draw; });
  draw();
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const bin = found ? $('#bin').value : x.no, base = { bin, ...(p ? { last: p.last_now } : {}) };
    if (!/^\d{3,4}$/.test(bin)) throw new Error('The bin number must be 3 digits.');
    let v = { ...base, do: 'empty', news: true };
    if (picked('did') === 'full') {
      const d = details(bin, {}, data.list.location_code);
      if (d.p_packed_on > today()) throw new Error('The date can\'t be in the future.');
      v = { ...base, do: 'change', subcategory_id: d.p_subcategory_id, label_color: d.p_label_color, packed_on: d.p_packed_on, first_out: d.p_first_out, notes: d.p_notes, labels: d.p_labels || [] };
      if (full && b.bin_no === bin && ['subcategory_id', 'label_color', 'packed_on'].every(k => v[k] === b[k]) && v.first_out === !!b.first_out && (v.notes || '') === (b.notes || '') && [...v.labels].sort().join() === [...(b.labels || [])].sort().join()) v = { ...base, do: 'right' };
    }
    await api.run('answer_scan_line', { p_line: x.l.id, p_answer: v }); x.l.corrected = v;
    unsaved = null;
    if (at === screenNo) next();
  });
}

// ---------------------------------------------------------------- reports (read only)
const REPORTS = {
  onhand: ['What we have', 'Every full bin by location and subcategory, oldest first'],
  summary: ['Bins by subcategory', 'How many of each, by location and in total. Most bins first'],
  checklist: ['Bin checklist', 'Full and empty bins at each location, with a box to tick'],
  empties: ['Empty bins', 'What the app shows as empty, by location, with a box to tick'],
  numbers: ['All bin numbers', 'Full, empty and thrown out, in one list, and the next number to use'],
};
function reportsHome() {
  section = 'reports';
  start('Backstock Manager', `<p class="hello">Reports</p><p class="muted">Pick one to see it, then print it if you like.</p>
    <div class="rows">${Object.entries(REPORTS).map(([k, [t, d]]) => `<button data-report="${k}">${icon(k)}<span><b>${t}</b><small>${d}</small></span></button>`).join('')}
      ${canBars() ? `<button id="tobars">${icon('bars')}<span><b>Bar counts</b><small>The bars on the floor, and what changed</small></span></button>` : ''}
      <button id="tocheck">${icon('check')}<span><b>Check the data</b><small>Looks for mistakes and bins worth a look</small><em id="howmanyodd"></em></span></button></div>`, false);
  if ($('#tobars')) $('#tobars').onclick = () => barReport();
  $('#tocheck').onclick = () => checkData();
  const at = screenNo;
  loadOdd().then(d => { if (at !== screenNo) return; const n = d.odd.length + d.undone.length, tag = $('#howmanyodd'); tag.className = n ? 'going' : 'ok'; tag.textContent = n ? `${n} to check` : 'All good'; }, () => { /* the screen itself says what went wrong */ });
  document.querySelectorAll('[data-report]').forEach(b => { b.onclick = () => report(b.dataset.report); });
}
const table = (heads, rows) => `<div class="scroll"><table><thead><tr>${heads.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${rows.map(r =>
  `<tr>${r.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
const what = b => `${b.first_out ? '⭐ ' : ''}${esc(b.subcategory)}${b.labels?.length ? `<small>${b.labels.map(esc).join(', ')}</small>` : ''}`;

// sub: show only this subcategory's bins (opened from Bins by subcategory)
async function report(kind, sub = null) {
  const title = sub ? sub.name : REPORTS[kind][0];
  const at = start(sub ? 'Oldest first' : title, `<div class="noprint">${['summary', 'numbers'].includes(kind) || sub ? '' : `<div class="field"><label for="where">Location</label><select id="where"><option value="">All locations</option>${
    binPlaces().map(l => `<option value="${l.code}">${esc(l.name)}</option>`).join('')}</select></div>`}<button class="go" id="print" disabled>Print</button></div><div id="paper"><p class="muted">Loading…</p></div>`);
  setBack(sub ? () => report('summary') : reportsHome);
  let bins;
  try { bins = await api.read('bins_now', `${kind === 'numbers' ? '' : 'status=neq.Disposed&'}order=bin_no`); }
  catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#paper')); return; }
  if (at !== screenNo) return;
  const full = bins.filter(b => b.status === 'Active' && (!sub || b.subcategory_id === sub.id));
  const empty = bins.filter(b => b.status === 'Empty');
  // Ticks on the Empty bins list are only a help while comparing: kept on this phone for the day, never saved to the bins
  const TICKS = `bsm-ticks-${cfg.env}-${me.id}`, keptTicks = stored(TICKS), ticked = new Set(keptTicks?.on === today() ? keptTicks.bins : []);
  const draw = () => {
    const where = $('#where')?.value || '';
    const places = [...lists.locations, { code: null, name: 'No location' }].filter(l => !where || l.code === where);
    const here = (l, from) => from.filter(b => b.location_code === l.code);
    const parts = [];
    if (sub) {
      const place = b => esc(places.find(l => l.code === b.location_code)?.name || 'No location');
      const list = [...full].sort((a, b) => a.packed_on.localeCompare(b.packed_on) || a.bin_no.localeCompare(b.bin_no));
      const spread = places.map(l => [l, here(l, full).length]).filter(([, n]) => n);
      if (list.length) parts.push(`<p>${spread.map(([l, n]) => `${esc(l.name)}: <b>${n}</b>`).join(' · ')}</p>`,
        table(['Bin', 'Where', 'Packed', 'Days'], list.map(b => [`<b>${b.first_out ? '⭐ ' : ''}${esc(b.bin_no)}</b>`,
          `${place(b)}${b.labels?.length ? `<small>${b.labels.map(esc).join(', ')}</small>` : ''}`, showDate(b.packed_on), b.days_old])),
        list.some(b => b.first_out) ? '<p class="muted">⭐ = marked First Out</p>' : '');
    } else if (kind === 'numbers') {
      const of = s => bins.filter(b => b.status === s);
      if (bins.length) parts.push(`<p>Full: <b>${of('Active').length}</b> · Empty: <b>${of('Empty').length}</b> · Thrown out: <b>${of('Disposed').length}</b></p><p>${nextNumber(bins.map(b => b.bin_no), of('Disposed').map(b => b.bin_no))}</p>`,
        table(['Bin', 'Now', 'Where'], [...bins].sort((a, b) => a.bin_no - b.bin_no).map(b => [`<b>${esc(b.bin_no)}</b>`,
          b.status === 'Active' ? what(b) : b.status === 'Empty' ? 'Empty' : 'Thrown out', b.status === 'Disposed' ? '' : esc(b.location || 'No location')])));
    } else if (kind === 'summary') {
      const used = places.filter(l => here(l, full).length);
      const line = (name, of) => {
        const known = of.filter(b => b.items_estimate != null);
        return [name, `<b>${of.length}</b>`, ...used.map(l => here(l, of).length || ''),
          known.length ? `${known.reduce((n, b) => n + b.items_estimate, 0)}${known.length < of.length ? '+' : ''}` : '', showDate(of.map(b => b.packed_on).sort()[0])];
      };
      // most bins first; the same number of bins: oldest first
      const oldest = of => of.map(b => b.packed_on).sort()[0];
      const groups = lists.subcategories.map(s => ({ s, of: full.filter(b => b.subcategory_id === s.id) })).filter(r => r.of.length)
        .sort((a, b) => b.of.length - a.of.length || oldest(a.of).localeCompare(oldest(b.of)));
      const rows = groups.map(({ s, of }) => line(`<button type="button" class="inrow" data-sub="${s.id}">${esc(s.name)}</button>`, of));
      if (rows.length) rows.push(line('<b>All full bins</b>', full));
      if (rows.length) parts.push('<p class="muted noprint">Tap a subcategory to see its bins, oldest first.</p>',
        table(['Subcategory', 'Total', ...used.map(l => esc(l.name.replace('Offsite Storage', 'Offsite'))), 'Items', 'Oldest'], rows),
        '<p class="muted">Items are estimates. A + means some bins have no estimate yet, so the real number is higher.</p>');
    } else for (const l of places) {
      const list = here(l, kind === 'onhand' ? full : kind === 'empties' ? empty : bins);
      if (!list.length) continue;
      if (kind === 'empties') {
        parts.push(`<h2>${esc(l.name)} <small>${plural(list.length, 'bin')}</small></h2><div class="ticks">${list.map(b => `<button type="button" data-seen="${esc(b.bin_no)}" aria-pressed="${ticked.has(b.bin_no)}"><i class="tick"></i><b>${esc(b.bin_no)}</b></button>`).join('')}</div>${l.code === 'BR' || !canStack() ? '' : `<div class="noprint stray"><p>Empty bins are normally kept in the Back Room. If these are there, correct it here.</p><button type="button" class="plain" data-back="${esc(l.code || '')}"></button></div>`}`);
        continue;
      }
      const order = id => lists.subcategories.findIndex(s => s.id === id);
      if (kind === 'onhand') list.sort((a, b) => order(a.subcategory_id) - order(b.subcategory_id) || a.packed_on.localeCompare(b.packed_on) || a.bin_no.localeCompare(b.bin_no));
      parts.push(`<h2>${esc(l.name)} <small>${plural(list.length, 'bin')}</small></h2>`, kind === 'onhand'
        ? table(['Bin', 'Subcategory', 'Packed', 'Days', 'Color'], list.map(b => [`<b>${esc(b.bin_no)}</b>`, what(b), showDate(b.packed_on), b.days_old, esc(b.label_color)]))
        : table(['Here?', 'Bin', 'Subcategory', 'Packed'], list.map(b => ['<i class="tick"></i>', `<b>${esc(b.bin_no)}</b>`, b.status === 'Active' ? what(b) : 'Empty', showDate(b.packed_on)])));
    }
    if (kind === 'empties' && parts.length) parts.unshift(`<p class="note good noprint" id="left" role="status"></p>${!where || where === 'BR' ? `<p>Look at the sorting bins too. ${SORTING}</p>` : ''}`);
    if (kind === 'empties' && parts.length) parts.push(`<h2>After ticking</h2><p><b>In the stack, but not on this list:</b> type it in ${canStack() ? 'Empty stack (New bin → Enter a stack of empty bins)' : 'Empty bin'}.</p>
      <p><b>On this list, but not in the stack:</b> look for it. If it has been filled, enter it in New bin. If it is gone for good, mark it thrown out in Empty bin.</p>`);
    const counted = kind === 'empties' ? empty : full;
    $('#paper').innerHTML = `<div class="papertop">${LOGO}<h1>${title}</h1><p>Style Encore Chesapeake · ${showDate(today())} · ${plural(where ? counted.filter(b => b.location_code === where).length : counted.length, kind === 'empties' ? 'empty bin' : 'full bin')}${
      cfg.env === 'live' ? '' : ' · TEST DATA'}</p></div>${parts.join('') || '<p class="muted">No bins to show.</p>'}`;
    $('#print').disabled = !parts.length;
    const left = () => { if ($('#left')) $('#left').textContent = `Tap each bin you find. Not found yet: ${[...document.querySelectorAll('[data-seen]')].filter(x => x.getAttribute('aria-pressed') !== 'true').length}`;
      document.querySelectorAll('[data-back]').forEach(x => {   // the ticked ones, or all of them when none is ticked
        const all = empty.filter(b => (b.location_code || '') === x.dataset.back).map(b => b.bin_no), some = all.filter(n => ticked.has(n)), list = some.length ? some : all;
        x.textContent = `Put ${some.length ? `the ${some.length} ticked` : all.length === 1 ? 'it' : `all ${all.length}`} in the Back Room`;
        x.onclick = () => toBackRoom(list, x, () => report('empties'));
      }); };
    document.querySelectorAll('[data-seen]').forEach(x => { x.onclick = () => {
      const n = x.dataset.seen; if (!ticked.delete(n)) ticked.add(n);
      x.setAttribute('aria-pressed', ticked.has(n)); store(TICKS, { on: today(), bins: [...ticked] }); left();
    }; });
    left();
    document.querySelectorAll('.inrow').forEach(b => { b.onclick = () => report('onhand', lists.subcategories.find(s => String(s.id) === b.dataset.sub)); });
  };
  if ($('#where')) $('#where').onchange = draw;
  $('#print').onclick = () => print();
  draw();
}

// ---------------------------------------------------------------- events
// The store's calendar, read only: it is uploaded and changed in the operations app. Needs setup file 0020, and the calendar in the same database.
// The last one read stays on the phone, so Home shows it at once and it can be looked up without a signal.
const EVENTS = () => `bsm-events-${cfg.env}-${me.id}`;
const KINDS = [['sale', /sale|drop/i], ['clear', /clearance/i], ['buy', /buy/i], ['day', /holiday/i]], kindOf = e => KINDS.find(([, is]) => is.test(e.type))?.[0] ?? 'other';
const dayName = d => new Date(`${d}T12:00:00Z`).toLocaleDateString('en-US', { timeZone: 'UTC', weekday: 'short', month: 'short', day: 'numeric' });
const daysTo = d => Math.round((new Date(`${d}T12:00:00Z`) - new Date(`${today()}T12:00:00Z`)) / 864e5);
const eventDays = e => e.end > e.start ? `${dayName(e.start)} to ${dayName(e.end)}` : dayName(e.start);
const isOn = e => e.start <= today() && e.end >= today();
const howSoon = e => { const n = daysTo(e.start); return isOn(e) ? (e.end > today() ? `On now, until ${dayName(e.end)}` : 'Today') : n === 1 ? 'Tomorrow' : n > 0 ? `In ${n} days` : ''; };
// null = no calendar in this database, so events stay hidden
async function readEvents() { const list = await api.run('event_calendar', {}); store(EVENTS(), list); return list; }
// The next sale, clearance or drop, not buy drives or holidays (owner). Something running for weeks doesn't hide what comes next.
const nextEvent = list => list.find(e => ['sale', 'clear'].includes(kindOf(e)) && e.end >= today() && (e.start >= today() || daysTo(e.end) < 2));
async function eventsRow() {
  if (!(lists.setup >= 20)) return;
  const at = screenNo, draw = list => {
    if (!list) { $('#nextevent').innerHTML = ''; return; }
    const e = nextEvent(list);
    $('#nextevent').innerHTML = `<div class="rows one"><button id="toevents">${icon('events')}<span><b>Events</b><small>${e ? `Next: ${esc(e.name)}` : 'The store\'s calendar'}</small>${e ? `<em class="going">${isOn(e) ? '' : `${dayName(e.start)} · `}${howSoon(e)}</em>` : ''}<span id="eventbins"></span></span></button></div>`;
    $('#toevents').onclick = () => events();
  };
  const kept = stored(EVENTS());
  draw(kept);
  try {
    const list = await readEvents(); if (at !== screenNo) return;
    if (JSON.stringify(list) !== JSON.stringify(kept)) draw(list);
    const tip = await eventAdvice(list); if (at === screenNo && $('#eventbins')) $('#eventbins').innerHTML = tip;
  }
  catch (e) { if (e.signedOut) showProblem(e); }   // the list on the phone stays
}
async function events(month = today().slice(0, 7)) {
  section = 'home';
  const at = start('Events', `<div class="month"><button type="button" class="plain" id="prev" aria-label="Month before">‹ Prev</button><h2 id="month" aria-live="polite"></h2><button type="button" class="plain" id="next" aria-label="Month after">Next ›</button></div>
    <div id="problem"></div><div id="list"><p class="muted">Loading…</p></div><p class="muted">To change an event, use the operations app.</p>`);
  let list = stored(EVENTS());
  const draw = () => {
    $('#month').textContent = new Date(`${month}-15T12:00:00Z`).toLocaleDateString('en-US', { timeZone: 'UTC', month: 'long', year: 'numeric' });
    if (!list) return;
    const here = list.filter(e => e.start.slice(0, 7) <= month && e.end.slice(0, 7) >= month);
    $('#list').innerHTML = here.length ? `<div class="rows events">${here.map(e => `<button data-event="${e.id}" class="${kindOf(e)}${e.end < today() ? ' over' : ''}"><span><b>${esc(e.name)}</b><small>${eventDays(e)}</small><em>${esc(e.type || 'Event')}</em>${isOn(e) ? '<em class="going">Now</em>' : ''}</span></button>`).join('')}</div>` : '<p>Nothing on the calendar this month.</p>';
    document.querySelectorAll('[data-event]').forEach(b => { b.onclick = () => oneEvent(here.find(e => String(e.id) === b.dataset.event), month); });
  };
  const go = n => { const d = new Date(`${month}-15T12:00:00Z`); d.setUTCMonth(d.getUTCMonth() + n); month = d.toISOString().slice(0, 7); draw(); };
  $('#prev').onclick = () => go(-1); $('#next').onclick = () => go(1);
  draw();
  try {
    const fresh = await readEvents(); if (at !== screenNo) return;
    if (!fresh) { $('#list').innerHTML = '<p>There is no calendar here yet.</p>'; return; }
    if (JSON.stringify(fresh) !== JSON.stringify(list)) { list = fresh; draw(); }
  } catch (e) {
    if (at !== screenNo && !e.signedOut) return;
    if (!list) $('#list').innerHTML = '';
    if (list && (e.offline || e.paused)) $('#problem').innerHTML = '<p class="note warn">No connection. This is the calendar this phone saw last.</p>'; else showProblem(e);
  }
}
function oneEvent(e, month, note = '') {
  const clothes = needsClothes(e);
  start('Event', `${note}<div class="events"><h2 class="${kindOf(e)}">${esc(e.name)}</h2><p>${eventDays(e)}${howSoon(e) ? `<br><b>${howSoon(e)}</b>` : ''}</p><em class="${kindOf(e)}">${esc(e.type || 'Event')}</em></div>
    ${clothes ? '<h2>Clothing for this event</h2><div id="problem"></div><div id="clothes"><p class="muted">Loading…</p></div>' : ''}
    ${e.notes ? `<h2>Details</h2><p class="said">${esc(e.notes)}</p>` : ''}<h2>Staff notes</h2><p class="${e.staff ? 'said' : 'muted'}">${esc(e.staff || 'No notes yet.')}</p>
    <p class="muted">Notes and changes are made in the operations app.</p>`);
  setBack(() => events(month));
  if (clothes) eventClothes(e, month);
}

// The clothing an event needs is picked by an admin and kept by the event's name, so it is there again next time (owner, 2027-01-01). Needs setup file 0021.
// A buy drive brings clothing in and a holiday is only a date, so neither needs bins.
const needsClothes = e => lists.setup >= 21 && !!e.key && !['buy', 'day'].includes(kindOf(e));
const EVENT_SOON = 14;   // days before an event that Home starts to tell about its bins (owner)
const binsOf = subs => subs.length ? api.read('bins_now', `status=eq.Active&subcategory_id=in.(${subs.join(',')})&order=packed_on,bin_no`) : Promise.resolve([]);
const inStorage = b => stores().some(l => l.code === b.location_code);
const ofBins = bins => { const n = bins.filter(inStorage).length; return !n ? 'None in storage' : n === bins.length ? `${n === 1 ? 'In' : 'All in'} storage` : `${n} in storage`; };
async function eventClothes(e, month) {
  const at = screenNo, admin = me.role === 'owner';
  try {
    const set = await api.read('event_clothing_now', `event_key=eq.${encodeURIComponent(e.key)}`), ids = set.map(c => c.subcategory_id), bins = await binsOf(ids);
    if (at !== screenNo) return;
    const subs = lists.subcategories.filter(s => ids.includes(s.id)), again = (stored(EVENTS()) || []).find(x => x.key === e.key && x.start > e.end);
    $('#clothes').innerHTML = `${subs.length ? `<ul class="list">${subs.map(s => `<li><span>${esc(s.name)}</span><small>${plural(bins.filter(b => b.subcategory_id === s.id).length, 'bin')}</small></li>`).join('')}</ul>
      ${bins.length ? button('tobins', `See the ${plural(bins.length, 'bin')}`, 'go') : '<p>There are no bins with this clothing.</p>'}${bins.length ? `<p class="muted">${ofBins(bins)}.</p>` : ''}` : `<p class="muted">Nothing chosen yet.${admin ? '' : ' An admin can choose it.'}</p>`}
      ${admin ? button('choose', subs.length ? 'Change the clothing' : 'Choose the clothing') : ''}${subs.length && again ? `<p class="muted">Remembered for the next one, ${dayName(again.start)}.</p>` : ''}`;
    if ($('#tobins')) $('#tobins').onclick = () => eventBins(e, month, subs, bins);
    if ($('#choose')) $('#choose').onclick = () => chooseClothes(e, month, ids);
  } catch (x) { if (at !== screenNo && !x.signedOut) return; $('#clothes').innerHTML = ''; showProblem(x); }
}
// Words in an event's name that point to clothing. Only ever a suggestion: nothing is ticked until an admin does it.
const HINTS = [[/athletic|golf/i, /athletic/i], [/\bmen['’]?s\b|father/i, /^men's/i], [/shoe/i, /shoes|boots|sandals/i], [/coat/i, /coats/i], [/boot/i, /boots/i], [/dress|wedding|date night/i, /^dresses|heels/i], [/resort|summer/i, /sandals|tank|^shorts|dresses.*s\/s/i],
  [/denim|jean/i, /denim/i], [/handbag|accessor/i, /handbag|accessor/i], [/cozy|comfy/i, /sweater|sweatshirt/i], [/halloween/i, /halloween/i], [/4th|independence|red, white/i, /july 4th/i], [/christmas/i, /christmas/i], [/patrick|easter/i, /patrick/i]];
const hinted = (e, s) => s.season !== 'Storage' && HINTS.some(([said, kind]) => said.test(e.name) && kind.test(s.name) && (/^men's/i.test(s.name) === /\bmen['’]?s\b|father/i.test(e.name) || /athletic/i.test(s.name)));
function chooseClothes(e, month, ids) {
  const subs = lists.subcategories.filter(s => (s.active && s.season !== 'Storage') || ids.includes(s.id)), maybe = subs.filter(s => !ids.includes(s.id) && hinted(e, s)), rest = subs.filter(s => !maybe.includes(s));
  const rows = some => `<ul class="list">${some.map(s => `<li><label class="check"><input type="checkbox" name="sub" value="${s.id}"${ids.includes(s.id) ? ' checked' : ''}><span>${esc(s.name)}</span></label></li>`).join('')}</ul>`;
  start('Event clothing', `<p>Tick the kinds of clothing to have ready for <b>${esc(e.name)}</b>.</p>
    ${maybe.length ? `<h2>Maybe these</h2><p class="muted">Suggested by the event's name. Tick the ones that are right.</p>${rows(maybe)}` : ''}
    ${[...new Set(rest.map(s => s.season))].map(se => `<h2>${esc(se)}</h2>${rows(rest.filter(s => s.season === se))}`).join('')}
    <div class="savebar"><div id="problem"></div><button class="go" id="save"></button></div>`);
  setBack(() => oneEvent(e, month));
  const ticked = () => [...document.querySelectorAll('[name=sub]:checked')].map(i => Number(i.value));
  const count = () => { const n = ticked().length; $('#save').textContent = n ? `Save ${plural(n, 'kind')} of clothing` : ids.length ? 'Save with nothing ticked' : 'Tick at least one'; $('#save').disabled = !n && !ids.length; };
  document.querySelectorAll('[name=sub]').forEach(i => { i.onchange = count; }); count();
  $('#save').onclick = ev => busy(ev.currentTarget, async () => {
    const at = screenNo, want = ticked();
    await api.run('save_event_clothing', { p_event: e.name, p_subcategories: want });
    if (at === screenNo) oneEvent(e, month, `<p class="note good" role="status">${want.length ? 'Saved.' : 'Saved. This event has no clothing now.'}</p>`);
  });
}
// Where an event's bins are, oldest first. Bins in storage can be ticked for a run; nothing moves until the run is saved.
function eventBins(e, month, subs, bins) {
  const row = b => inStorage(b) && lists.runs ? `<li><label class="check"><input type="checkbox" name="fetch" value="${esc(b.bin_no)}"><span>${runWhat(b)}${missingTag(b)}</span></label></li>` : `<li><span>${runWhat(b)}${missingTag(b)}</span></li>`;
  const none = subs.filter(s => !bins.some(b => b.subcategory_id === s.id)), spots = [...lists.locations.map(l => l.code), null].filter(c => bins.some(b => b.location_code === c)).sort((a, b) => stores().some(l => l.code === a) - stores().some(l => l.code === b));
  const fetch = lists.runs && bins.some(inStorage);
  start('Bins for the event', `<p><b>${esc(e.name)}</b>${howSoon(e) ? `<br>${howSoon(e)}` : ''}<br>${plural(bins.length, 'bin')}. ${ofBins(bins)}.</p>
    ${fetch ? '<p class="muted">Tick the bins to bring to the store.</p>' : ''}
    ${spots.map(c => { const here = bins.filter(b => b.location_code === c); return `<h2>${esc(placeName(c))}: ${here.length}</h2><ul class="list">${here.map(row).join('')}</ul>`; }).join('')}
    ${none.length ? `<p class="muted">No bins: ${none.map(s => esc(s.name)).join(', ')}.</p>` : ''}
    ${fetch ? '<div class="savebar"><div id="problem"></div><button class="go" id="plan"></button></div>' : ''}`);
  setBack(() => oneEvent(e, month));
  if (!fetch) return;
  const ticked = () => [...document.querySelectorAll('[name=fetch]:checked')].map(i => i.value);
  const count = () => { const n = ticked().length; $('#plan').textContent = n ? `Plan a storage run with ${plural(n, 'bin')}` : 'Tick bins to plan a storage run'; $('#plan').disabled = !n; };
  document.querySelectorAll('[name=fetch]').forEach(i => { i.onchange = count; }); count();
  $('#plan').onclick = ev => busy(ev.currentTarget, () => fetchBins(ticked()));
}
// Puts chosen bins on a run to the store: a new one, or the one that is being planned
async function fetchBins(nos) {
  run ??= keptRun(me.id);
  if (run && (run.sent || run.way !== TO_STORE)) {
    $('#problem').innerHTML = `<p class="note warn">You have another storage run that isn't finished. Finish or stop that one first, then come back here.</p>${button('other', 'Open that run')}`;
    $('#other').onclick = () => runHome();
    return;
  }
  const at = screenNo, got = await readRun(), said = [];
  if (at !== screenNo) return;
  if (run) { said.push(...takeBins(got.bins, true)); run.requests = got.requests; run.at = got.at; }
  else { run = { v: 1, key: newKey(), way: TO_STORE, from: '', to: 'BR', picks: {}, gone: {}, done: {}, ...got }; runOpen = new Set(); runList = ''; }
  for (const no of nos) {
    const b = runBin(no);
    if (b?.status === 'Active' && inStorage(b)) { run.picks[no] ??= { ok: false, event: true }; delete run.gone[no]; } else said.push(`Bin ${no} isn't in storage any more.`);
  }
  keepRun(); runChoose(0, said.length ? `<p class="note warn" role="status">${said.map(esc).join('<br>')}</p>` : '');
}
// On Home, from two weeks before: how many of an event's bins are still in storage. At most two events.
async function eventAdvice(list) {
  const near = (list || []).filter((e, i, all) => needsClothes(e) && e.end >= today() && daysTo(e.start) <= EVENT_SOON && all.findIndex(x => x.key === e.key && x.end >= today()) === i);
  if (!near.length) return '';
  const set = await api.read('event_clothing_now'), of = e => set.filter(c => c.event_key === e.key).map(c => c.subcategory_id), all = [...new Set(near.flatMap(of))];
  const bins = await binsOf(all);
  return near.map(e => { const ids = of(e), mine = bins.filter(b => ids.includes(b.subcategory_id)), n = mine.filter(inStorage).length; return n ? `<small>${esc(e.name)}: ${n === mine.length ? '' : `${n} of `}${plural(mine.length, 'bin')} in storage</small>` : ''; }).filter(Boolean).slice(0, 2).join('');
}

// ---------------------------------------------------------------- bar counts
// The hanging bars on the sales floor, counted on the 1st and the 15th. Bars are not bins: the two are never added together. Needs setup file 0019.
const canBars = () => lists.setup >= 19, BARS = () => `bsm-bars-${cfg.env}-${me.id}`;
const barData = () => Promise.all([api.read('bar_categories', 'order=sort'), api.read('bar_counts_now', 'order=counted_on.desc,saved_at.desc,id.desc')]);
const SECTIONS = ["Women's", "Men's"];
const barsOf = (cats, bars, section) => cats.filter(c => !section || c.section === section).reduce((t, c) => t + (bars[c.code] ?? 0), 0);
const barsBefore = (counts, on, not) => counts.find(c => c.id !== not && c.counted_on <= on);   // newest first
// Worth a second look, never refused: 2 or more bars, and a third or more of the bigger number
const bigChange = (a, b) => Math.abs(a - b) >= 2 && Math.abs(a - b) * 3 >= Math.max(a, b);
// The newest 1st or 15th. A count made up to 3 days early is fine too.
const barsDay = () => { const t = today(); return `${t.slice(0, 8)}${t.slice(8) >= '15' ? '15' : '01'}`; };
const daysBefore = (d, n) => { const x = new Date(`${d}T12:00:00Z`); x.setUTCDate(x.getUTCDate() - n); return x.toISOString().slice(0, 10); };
async function barsDue() {
  if (!canBars()) return;
  const at = screenNo;
  try {
    const [last] = await api.read('bar_counts_now', 'order=counted_on.desc&limit=1'), due = barsDay();
    if (at !== screenNo || last?.counted_on >= daysBefore(due, 3)) return;
    $('#barsdue').innerHTML = `<div class="rows one"><button id="countbars">${icon('bars')}<span><b>Bar count</b><small><em class="going">${stored(BARS()) ? 'Not finished' : `Due ${showDate(due)}`}</em></small></span></button></div>`;
    $('#countbars').onclick = () => barCount();
  } catch (e) { if (e.signedOut) showProblem(e); }   // only a reminder
}

// fix: a saved count to correct. A new count is kept on this phone until it is saved.
async function barCount(fix = null, draft = null, focus = null) {
  section = 'count';
  const at = start(fix ? 'Fix bar count' : 'Bar count', '<div id="problem"></div><p class="muted" id="wait">Loading…</p>');
  setBack(fix ? () => barReport(fix.id) : countHome);
  let d = draft ?? (fix ? { on: fix.counted_on, bars: { ...fix.bars }, ok: {} } : stored(BARS()));
  if (!draft) {
    let cats, counts;
    try { [cats, counts] = await barData(); }
    catch (e) { if (at !== screenNo && !e.signedOut) return; if (!(e.offline || e.paused) || !d?.cats) { $('#wait')?.remove(); return showProblem(e); } }
    if (at !== screenNo) return;
    if (!fix && d?.key && counts?.some(c => c.sent_as === d.key)) { d = null; store(BARS(), null); toast('Your last count was saved'); }   // it got through, but the phone never heard back
    d ??= { key: newKey(), on: today(), bars: {}, ok: {} };
    if (cats) { d.cats = cats; d.counts = counts; }
  }
  const keep = () => { if (!fix && Object.keys(d.bars).length && !store(BARS(), { ...d, counts: d.counts.slice(0, 6) })) toast('This phone can\'t keep the count. Leave the app open.'); };
  const before = () => barsBefore(d.counts, d.on, fix?.id);
  const row = c => `<label><span>${esc(c.name)}<small data-was="${c.code}"></small></span><input data-bar="${c.code}" inputmode="numeric" pattern="[0-9]*" maxlength="3" autocomplete="off" value="${d.bars[c.code] ?? ''}"></label>`;
  main.innerHTML = `${!fix && d.on !== today() && Object.keys(d.bars).length ? `<p class="note warn">This count is dated ${showDate(d.on)}. It was kept on this phone and isn't saved yet.</p>` : ''}
    <p class="muted">${fix ? `Made by ${esc(fix.counted_name || 'someone')}. How it was before is kept.` : 'Count the bars hanging on the floor. Type 0 if there are none.'}</p>
    ${dateField('Date of the count', d.on)}<div id="problem"></div>
    ${SECTIONS.map(s => `<h2>${s}</h2><div class="barlist">${d.cats.filter(c => c.section === s).map(row).join('')}</div>`).join('')}
    ${!fix && Object.keys(d.bars).length ? button('over', 'Start over') : ''}${fix ? button('away', 'Take this count away') : ''}
    <div class="savebar"><p id="sofar" role="status"></p><button type="button" class="go" id="check">Check the count</button></div>`;
  const inputs = [...document.querySelectorAll('[data-bar]')];
  const draw = () => {
    const was = before(), filled = Object.keys(d.bars).length;
    d.cats.forEach(c => { $(`[data-was="${c.code}"]`).textContent = was ? `last time ${was.bars[c.code] ?? 0}` : ''; });
    $('#sofar').innerHTML = `<b>${plural(barsOf(d.cats, d.bars), 'bar')}</b> · ${filled} of ${d.cats.length} filled in`;
  };
  const asIs = fix && JSON.stringify([fix.counted_on, d.cats.map(c => fix.bars[c.code])]), changed = () => JSON.stringify([d.on, d.cats.map(c => d.bars[c.code])]) !== asIs;
  if (fix) unsaved = changed;
  inputs.forEach((i, n) => {
    i.oninput = () => { i.value = i.value.replace(/\D/g, ''); if (i.value === '') delete d.bars[i.dataset.bar]; else d.bars[i.dataset.bar] = Number(i.value); delete d.ok[i.dataset.bar]; keep(); draw(); };
    i.onfocus = () => i.select();
    i.onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); (inputs[n + 1] || $('#check')).focus(); } };
  });
  $('#date').onchange = ev => { if (ev.target.value) { d.on = ev.target.value; d.ok = {}; keep(); draw(); } };
  if ($('#over')) $('#over').onclick = () => { if (confirm('Clear this count and start over? It has not been saved.')) { store(BARS(), null); barCount(); } };
  if ($('#away')) $('#away').onclick = ev => { if (confirm(`Take away the bar count of ${showDate(fix.counted_on)}? It will no longer show in the app or the spreadsheet.`)) busy(ev.target, async () => { await api.run('remove_bar_count', { p_id: fix.id }); unsaved = null; toast('Count taken away'); barReport(); }); };
  $('#check').onclick = () => {
    if (!Object.keys(d.bars).length) return showProblem(new Error('Type at least one number first.'));
    if (!$('#date').value || d.on > today()) return showProblem(new Error('Please check the date of the count.'));
    barCheck(d, fix, changed);
  };
  draw();
  if (focus) { const i = $(`[data-bar="${focus}"]`); i.scrollIntoView({ block: 'center' }); i.focus(); }
}
function barCheck(d, fix, changed) {
  const at = start('Check the count', '<div id="asks"></div><div id="problem"></div><div id="sum"></div>'), was = barsBefore(d.counts, d.on, fix?.id);
  const back = focus => barCount(fix, d, focus);
  setBack(() => back()); if (fix) unsaved = null;
  const keep = () => { if (!fix) store(BARS(), { ...d, counts: d.counts.slice(0, 6) }); };
  const twin = d.counts.find(c => c.id !== fix?.id && c.counted_on === d.on);
  const draw = () => {
    const asks = d.cats.flatMap(c => { const n = d.bars[c.code], old = was?.bars[c.code] ?? 0;
      if (n == null) return [[c.code, `<b>${esc(c.name)}</b> was left blank. Are there none?${was ? ` Last time there were ${old}.` : ''}`, 'None, 0 bars', 'Type the number']];
      return was && d.ok[c.code] !== n && bigChange(n, old) ? [[c.code, `<b>${esc(c.name)}</b> went from ${old} to ${n}. Is that right?`, `Yes, ${n}`, 'Fix it']] : []; });
    if (twin && d.ok.twin !== twin.id) asks.unshift(['twin', `There is already a count for ${showDate(d.on)}, by ${esc(twin.counted_name || 'someone')}: ${plural(twin.total, 'bar')}.`, 'Keep both', 'See that one']);
    $('#asks').innerHTML = asks.length ? asks.map(([k, q, yes, no]) => `<div class="card ask" data-ask="${k}"><p style="margin:0 0 4px">${q}</p><div class="pair"><button type="button" class="plain" data-yes="${k}">${yes}</button><button type="button" class="plain" data-no="${k}">${no}</button></div></div>`).join('')
      : '<p class="note good">Every box is filled in.</p>';
    $('#sum').innerHTML = `<ul class="list">${SECTIONS.map(s => `<li><span>${s}</span><b>${barsOf(d.cats, d.bars, s)}</b></li>`).join('')}<li><span><b>All bars</b>${was ? `<small>${showDate(was.counted_on)}: ${was.total}</small>` : ''}</span><b>${barsOf(d.cats, d.bars)}</b></li></ul>
      <p class="muted">${showDate(d.on)}${asks.length ? ` · ${plural(asks.length, 'question')} to answer first` : ''}</p>${`<button type="button" class="go" id="save"${asks.length ? ' disabled' : ''}>Save the count</button>`}`;
    document.querySelectorAll('[data-yes]').forEach(b => { b.onclick = () => { const k = b.dataset.yes; if (k === 'twin') d.ok.twin = twin.id; else d.ok[k] = d.bars[k] ??= 0; keep(); draw(); }; });
    document.querySelectorAll('[data-no]').forEach(b => { b.onclick = () => b.dataset.no === 'twin' ? barReport(twin.id) : back(b.dataset.no); });
    $('#save').onclick = ev => busy(ev.target, async () => {
      const bars = Object.fromEntries(d.cats.map(c => [c.code, d.bars[c.code]])), id = fix ? fix.id : await api.run('save_bar_count', { p_sent_as: d.key, p_on: d.on, p_bars: bars });
      if (fix && changed()) await api.run('fix_bar_count', { p_id: fix.id, p_on: d.on, p_bars: bars });
      if (!fix) store(BARS(), null);
      toast(fix ? 'Count fixed' : 'Bar count saved'); if (at === screenNo) barReport(id);
    });
  };
  draw();
}

// One count beside the one before it. No id: the newest.
async function barReport(id) {
  section = 'reports';
  const at = start('Bar counts', '<div id="problem"></div><p class="muted" id="wait">Loading…</p>');
  setBack(reportsHome);
  let cats, counts;
  try { [cats, counts] = await barData(); } catch (e) { if (at === screenNo || e.signedOut) { $('#wait')?.remove(); showProblem(e); } return; }
  if (at !== screenNo) return;
  const c = counts.find(x => String(x.id) === String(id)) || counts[0], was = c && barsBefore(counts.slice(counts.indexOf(c) + 1), c.counted_on), mine = c && (me.role === 'owner' || c.counted_by === me.id);
  const old = me.role === 'owner' ? button('bring', 'Bring over the old counts') : '';
  if (!c) {
    main.innerHTML = `<div id="problem"></div><p class="note good">No bar counts yet.</p>${button('first', 'Count the bars', 'go')}${old}`;
    $('#first').onclick = () => barCount(); if ($('#bring')) $('#bring').onclick = () => bringBars(); return;
  }
  const diff = n => n > 0 ? `+${n}` : n < 0 ? `−${-n}` : '', lines = s => cats.filter(k => k.section === s);
  const line = (name, n, o) => [name, `<b>${n}</b>`, ...(was ? [o, diff(n - o)] : [])], heads = ['Category', showDate(c.counted_on), ...(was ? [showDate(was.counted_on), 'Change'] : [])];
  const moved = was ? cats.map(k => [k, c.bars[k.code] - (was.bars[k.code] ?? 0)]).filter(x => x[1]).sort((a, b) => Math.abs(b[1]) - Math.abs(a[1])) : [];
  main.innerHTML = `<div id="problem"></div><button class="go noprint" id="print">Print</button>
    <div id="paper"><div class="papertop">${LOGO}<h1>Bar count</h1><p>Style Encore Chesapeake · ${showDate(c.counted_on)} · ${plural(c.total, 'bar')} · by ${esc(c.counted_name || 'someone')}${c.fixed_at ? ` · fixed ${storeDate(c.fixed_at)} by ${esc(c.fixed_by)}` : ''}${cfg.env === 'live' ? '' : ' · TEST DATA'}</p></div>
    ${was ? `<h2>What changed</h2>${moved.length ? `<ul class="list changes">${moved.map(([k, n]) => `<li><span>${esc(k.name)}</span><b>${was.bars[k.code] ?? 0} to ${c.bars[k.code]} (${diff(n)})</b></li>`).join('')}</ul>` : '<p>Nothing. Every number is the same as last time.</p>'}` : ''}
    ${SECTIONS.map(s => `<h2>${s}</h2>${table(heads, [...lines(s).map(k => line(esc(k.name), c.bars[k.code], was?.bars[k.code] ?? 0)), line('<b>Total</b>', barsOf(cats, c.bars, s), was ? barsOf(cats, was.bars, s) : 0)])}`).join('')}
    <h2>All bars: ${c.total}${was ? ` <small>was ${was.total}</small>` : ''}</h2></div>
    <div class="noprint">${mine ? button('fix', 'Fix this count') : `<p class="muted">To fix this count, ask an admin${c.counted_by ? ` or ${esc(c.counted_name.split(' ')[0])}` : ''}.</p>`}
      ${button('again', 'New bar count')}${button('sheet', 'Get the spreadsheet')}<p class="muted">An Excel file with every count, for the floor analysis.</p>
      ${counts.length > 1 ? `<h2>Every count</h2><ul class="list">${counts.map(x => `<li><span><b>${showDate(x.counted_on)}</b><small>${esc(x.counted_name || '')}</small></span><b>${x.total}</b>${x === c ? '<small>Showing</small>' : `<button data-count="${x.id}">See</button>`}</li>`).join('')}</ul>` : ''}${old}</div>`;
  $('#print').onclick = () => print(); $('#again').onclick = () => barCount();
  if ($('#fix')) $('#fix').onclick = () => barCount(c);
  if ($('#bring')) $('#bring').onclick = () => bringBars();
  document.querySelectorAll('[data-count]').forEach(b => { b.onclick = () => barReport(b.dataset.count); });
  $('#sheet').onclick = async () => { try { await handOver(barSheet(cats, counts)); } catch { showProblem(new Error('The spreadsheet did not open. Please try again.')); } };
}
// The same columns as the old Google Sheet, oldest first: the floor analysis finds them by name and reads the last row
function barSheet(cats, counts) {
  const time = t => new Intl.DateTimeFormat('sv-SE', { timeZone: 'America/New_York', dateStyle: 'short', timeStyle: 'medium' }).format(new Date(t));
  const rows = [...counts].reverse().map(c => [{ time: time(c.saved_at) }, { date: c.counted_on }, c.counted_name || '', ...cats.map(k => c.bars[k.code]), ...SECTIONS.map(s => barsOf(cats, c.bars, s)), c.total]);
  return new File([writeXlsx('Bar Count', [['Timestamp', 'Date', 'Counted By', ...cats.map(k => k.name), "Women's Total", "Men's Total", 'Total Bars'], ...rows])], `Bar Count ${today()}.xlsx`, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

// Reads the "Bar Count" tab of the old Google Sheet. Nothing is saved here; each line says what looks odd.
function oldBars(rows, cats, counts) {
  const top = rows.findIndex(r => r.includes('Total Bars') && r.includes('Sweaters')), heads = rows[top] ?? [], at = n => heads.indexOf(n), stamp = v => typeof v === 'number' ? fromSerial(v) : null;
  const where = Object.fromEntries(cats.map(c => [c.code, (c.code === 'm_pants' ? ["Men's Pants", "Men's Other Pants", "Men's Denim"] : [c.name]).map(at).filter(i => i >= 0)]));
  if (top < 0 || at('Timestamp') < 0 || Object.values(where).some(w => !w.length)) throw new Error('No bar counts were found in this file. It should have a "Bar Count" tab with the 20 categories across the top.');
  const list = rows.slice(top + 1).filter(r => stamp(r[at('Timestamp')])).map(r => {
    const row = stamp(r[at('Timestamp')]), typed = stamp(r[at('Date')])?.slice(0, 10) ?? row.slice(0, 10), on = typed > row.slice(0, 10) ? row.slice(0, 10) : typed;   // the old app's date ran a day ahead in the evening
    const bars = Object.fromEntries(Object.entries(where).map(([k, w]) => [k, w.reduce((t, i) => t + Math.round(Number(r[i]) || 0), 0)]));
    return { row, on, moved: on !== typed, name: String(r[at('Counted By')] ?? '').trim(), bars, total: barsOf(cats, bars), here: counts.some(c => c.old_row === row) };
  }).sort((a, b) => a.row.localeCompare(b.row));
  // entered again within 12 hours: that is how the old app fixed a count, so the later one counts
  list.forEach((x, i) => { const next = list[i + 1]; x.again = !!next && new Date(`${next.row.replace(' ', 'T')}Z`) - new Date(`${x.row.replace(' ', 'T')}Z`) < 432e5; x.tick = !x.here && !x.again && x.total > 0; });
  return list;
}
async function bringBars() {
  const at = start('Old bar counts', `<p>Do this once, on a computer. Nothing is saved until you have looked at the list.</p>
    <ol class="tips"><li>Open the old app's Google Sheet.</li><li>Pick <b>File</b>, <b>Download</b>, <b>Microsoft Excel (.xlsx)</b>.</li><li>Choose that file here.</li></ol>
    <label class="go filepick">Choose the Excel file<input type="file" id="file" accept=".xlsx"></label><div id="problem" style="margin-top:14px"></div><div id="found"></div>`);
  setBack(() => barReport());
  $('#file').onchange = async ev => {
    const file = ev.target.files[0]; ev.target.value = ''; if (!file) return;
    $('#problem').innerHTML = ''; $('#found').innerHTML = '<p class="muted">Reading…</p>';
    try {
      const [cats, counts] = await barData(), list = oldBars(await readXlsx(file, 'Bar Count'), cats, counts);
      if (at !== screenNo) return;
      const left = list.filter(x => !x.here);
      $('#found').innerHTML = `<h2>${plural(list.length, 'count')} found</h2><p class="muted">Men's Denim and Men's Other Pants are added together as Men's Pants.${list.length > left.length ? ` ${list.length - left.length} already in the app.` : ''}</p>
        ${left.length ? `<ul class="list">${left.map((x, i) => `<li><label class="check"><input type="checkbox" data-old="${i}"${x.tick ? ' checked' : ''}><span><b>${showDate(x.on)}</b> · ${plural(x.total, 'bar')}<small>${esc(x.name)}${
          x.total ? '' : ' · empty'}${x.again ? ' · entered again soon after' : ''}${x.moved ? ' · the old app said a day later' : ''}</small></span></label></li>`).join('')}</ul><div style="height:14px"></div>${button('save', '', 'go')}` : '<p class="note good">They are all in the app already.</p>'}`;
      if (!left.length) return;
      const ticked = () => left.filter((_, i) => $(`[data-old="${i}"]`).checked), name = () => { $('#save').textContent = `Bring over ${plural(ticked().length, 'count')}`; $('#save').disabled = !ticked().length; };
      document.querySelectorAll('[data-old]').forEach(x => { x.onchange = name; }); name();
      $('#save').onclick = e => busy(e.target, async () => { const n = await api.run('import_bar_counts', { p_rows: ticked().map(({ row, on, name, bars }) => ({ row, on, name, bars })) }); toast(`${plural(n, 'count')} brought over`); if (at === screenNo) barReport(); });
    } catch (e) { if (at === screenNo || e.signedOut) { $('#found').innerHTML = ''; showProblem(e); } }
  };
}

// ---------------------------------------------------------------- check the data
// Looks for bins whose data can't be right, or is worth a look. Checked fresh each time it is opened; nothing is ever changed by itself.
// Each check: [code, title, hint, may an admin say "It's right"?]. Setup file 0016 remembers those answers until the bin changes.
const CHECKS = [
  ['color', 'Label color doesn\'t match', 'Fix the color, or the subcategory if that is the wrong one.', true],
  ['away', 'Empty, but not in the Back Room', 'Empty bins are normally kept in the Back Room.', true],
  ['place', 'No location', 'Every full bin needs a place.', false],
  ['date', 'Packed in the future', 'Check the date on the label.', false],
  ['number', 'Number far above the others', 'It may be a typing mistake.', true],
  ['lost', 'Marked "Couldn\'t find it"', 'Look again, or say what happened to it.', false],
  ['uncounted', 'Missing from the last count', 'Nobody found it there, and nothing has been recorded for it since.', true],
  ['old', 'Packed more than 12 months ago', 'Is it still there, and still worth keeping?', true],
  ['first', 'First Out, but off season', 'The First Out mark puts it at the top of the lists.', true],
];
const MISTAKES = ['color', 'away', 'place', 'date', 'number'];
function findOdd(bins, counts) {
  const odd = [], add = (code, b, words) => odd.push({ code, b, words }), day = today(), in12 = `${day.slice(0, 4) - 1}${day.slice(4)}`;
  const use = bins.filter(b => b.status !== 'Disposed'), nums = use.map(b => Number(b.bin_no)).sort((a, b) => a - b);
  // A jump of 100 or more with only 1 to 3 numbers after it. Too few bins in the app: the numbers say nothing yet.
  const from = nums.length < 50 ? Infinity : nums.slice(-3).find((n, i, top) => n - (nums[nums.length - top.length + i - 1]) >= 100) ?? Infinity;
  const last = {};
  counts.filter(c => c.finished_at).forEach(c => { const l = last[c.location_code]; if (!l || c.finished_at > l.finished_at) last[c.location_code] = c; });
  for (const b of use) {
    const full = b.status === 'Active', usual = lists.subcategories.find(s => s.id === b.subcategory_id)?.usual_color;
    const place = b.location || 'No location', packed = full ? `packed ${showDate(b.packed_on)}` : '';
    if (full && usual && b.label_color !== usual) add('color', b, `${b.label_color || 'No color'}, should be ${usual}`);
    if (!full && b.location_code !== 'BR') add('away', b, place);
    if (full && (!b.location_code || b.location_code === 'FL')) add('place', b, `${b.location_code ? 'On the floor' : 'No location'} · ${packed}`);
    if (full && b.packed_on > day) add('date', b, packed);
    if (Number(b.bin_no) >= from) add('number', b, place);
    const c = last[b.location_code];
    if (b.missing_on) add('lost', b, `${place} · ${showDate(b.missing_on)} ${b.missing_initials || ''}`);
    else if (c && new Date(b.updated_at) < new Date(c.finished_at) && [...c.missing, ...(c.missing_empty || [])].includes(b.bin_no)) add('uncounted', b, `${place} · counted ${storeDate(c.finished_at)}`);
    if (full && b.packed_on < in12) add('old', b, `${place} · ${packed}`);
    if (full && b.first_out && b.season === offSeason()) add('first', b, `${b.season} · ${place}`);
  }
  return odd;
}
async function loadOdd() {
  const [bins, counts, right, sheets, asks] = await Promise.all([api.read('bins_now', 'order=bin_no'),
    api.read('count_sessions', 'cancelled=is.false&order=finished_at.desc,id.desc&limit=60'),
    lists.setup >= 16 ? api.read('data_ok_now') : [],
    lists.sheets ? api.read('scan_batches_now', 'status=eq.open&order=added_at') : [],
    lists.requests ? api.read('bin_requests_now', 'status=eq.pending&order=requested_at') : []]);
  const ok = new Map(right.map(r => [`${r.check_code} ${r.bin_no}`, r])), all = findOdd(bins, counts), may = new Set(CHECKS.filter(c => c[3]).map(c => c[0]));
  // Men's labels are yellow without exception (owner), so that one can't be waved through
  const allowed = o => may.has(o.code) && !(o.code === 'color' && o.b.season === 'Men\'s'), said = o => allowed(o) && ok.get(`${o.code} ${o.b.bin_no}`);
  const ago = (t, days) => Date.now() - new Date(t) > days * 864e5;
  const undone = [
    ...counts.filter(c => !c.finished_at && ago(c.started_at, 1)).map(c => ({ kind: 'checklist', title: `Count of ${placeName(c.location_code)}`, words: `Started ${showDate(c.counted_on)} by ${c.counted_by || ''}`, open: () => counting({ id: c.id, location_code: c.location_code }) })),
    ...sheets.filter(b => ago(b.added_at, 1)).map(b => ({ kind: 'sheet', title: 'Sheet not saved yet', words: `${b.lines} lines · added ${storeDate(b.added_at)} by ${b.added_by}`, open: () => sheetsHome() })),
    ...asks.filter(r => ago(r.requested_at, 7)).map(r => ({ kind: 'move', title: 'Bin request still waiting', words: `Asked ${storeDate(r.requested_at)}`, open: () => openRequest(r.id) }))];
  return { bins, odd: all.filter(o => !said(o)), right: all.filter(said).map(o => ({ ...o, by: said(o) })), allowed, undone };
}
async function checkData(y = 0) {
  section = 'reports';
  const at = start('Check the data', '<div id="problem"></div><div id="checks"><p class="muted">Checking…</p></div>');
  setBack(reportsHome);
  let d;
  try { d = await loadOdd(); }
  catch (e) { if (at === screenNo || e.signedOut) { $('#checks').innerHTML = button('again', 'Try again'); $('#again').onclick = () => checkData(); showProblem(e); } return; }
  if (at !== screenNo) return;
  const name = o => `<b>${esc(o.b.bin_no)}</b> ${esc(o.b.subcategory || 'Empty bin')}<small>${esc(o.words)}</small>`, SHORT = 8;
  const key = o => `${o.code} ${o.b.bin_no}`, find = k => [...d.odd, ...d.right].find(o => key(o) === k);
  const group = ([code, title, hint]) => {
    const rows = d.odd.filter(o => o.code === code);
    return !rows.length ? '' : `<h2>${esc(title)} <small>${plural(rows.length, 'bin')}</small></h2><p class="muted">${esc(hint)}</p><ul class="list" id="g-${code}">${rows.map((o, i) =>
      `<li${i >= SHORT ? ' hidden' : ''}><span>${name(o)}</span>${lists.setup >= 16 && me.role === 'owner' && d.allowed(o) ? `<button data-right="${key(o)}">It's right</button>` : ''}<button class="yes" data-fixit="${key(o)}">Fix</button></li>`).join('')}</ul>${
      rows.length > SHORT ? `<button type="button" class="plain" data-all="${code}">Show all ${rows.length}</button>` : ''}`;
  };
  const part = (title, codes, more = '') => { const html = CHECKS.filter(c => codes.includes(c[0])).map(group).join('') + more; return html && `<p class="hello part">${title}</p>${html}`; };
  const todo = d.undone.length ? `<h2>Not finished</h2><ul class="list">${d.undone.map((u, i) => `<li>${icon(u.kind)}<span><b>${esc(u.title)}</b><small>${esc(u.words)}</small></span><button data-undone="${i}">Open</button></li>`).join('')}</ul>` : '';
  const n = d.odd.length + d.undone.length;
  $('#checks').innerHTML = `<p class="note ${n ? 'warn' : 'good'}">${n ? `${n} to check, out of ${plural(d.bins.length, 'bin')}. Nothing is changed until you fix it.` : `All ${plural(d.bins.length, 'bin')} look right.`}</p>
    ${part('Probably mistakes', MISTAKES)}${part('Worth a look', CHECKS.map(c => c[0]).filter(c => !MISTAKES.includes(c)), todo)}
    ${d.right.length ? `<h2>Looked at, and right <small>${plural(d.right.length, 'bin')}</small></h2><p class="muted">Checked again as soon as the bin changes.</p><ul class="list">${d.right.map(o => `<li><span>${name(o)}<small>${esc(o.by.initials || '')} ${storeDate(o.by.said_at)}</small></span>${me.role === 'owner' ? `<button data-undo="${key(o)}">Undo</button>` : ''}</li>`).join('')}</ul>` : ''}
    <h2>Look for yourself</h2><p class="muted">A spreadsheet of every bin, to sort and filter. Changes in it don't come back to the app.</p>${button('sheet', 'Get the spreadsheet')}`;
  const again = () => checkData(scrollY);
  document.querySelectorAll('[data-fixit]').forEach(x => { x.onclick = () => { const o = find(x.dataset.fixit), was = scrollY; editBin(o.b.bin_no, { back: () => checkData(was) }); }; });
  const say = (attr, right) => document.querySelectorAll(`[${attr}]`).forEach(x => { x.onclick = ev => busy(ev.currentTarget, async () => {
    const o = find(x.getAttribute(attr));
    await api.run('say_right', { p_bin_no: o.b.bin_no, p_check: o.code, p_seen: o.b.updated_at, p_right: right });
    if (at === screenNo) { toast(right ? `Bin ${o.b.bin_no} is right` : `Bin ${o.b.bin_no} is back on the list`); again(); }
  }); });
  say('data-right', true); say('data-undo', false);
  document.querySelectorAll('[data-all]').forEach(x => { x.onclick = () => { $(`#g-${x.dataset.all}`).querySelectorAll('li').forEach(l => { l.hidden = false; }); x.remove(); }; });
  document.querySelectorAll('[data-undone]').forEach(x => { x.onclick = () => d.undone[x.dataset.undone].open(); });
  $('#sheet').onclick = () => binSpreadsheet(d.bins);
  scrollTo(0, y);
}
// Text a spreadsheet can't mistake for a formula, or for more than one column
const cell = v => { const t = v == null ? '' : String(v); return `"${(/^[=+\-@\t\r]/.test(t) ? `'${t}` : t).replace(/"/g, '""')}"`; };
const binRows = bins => [['Bin', 'Status', 'Subcategory', 'Season', 'Label color', 'Location', 'Packed', 'Days', 'First Out', 'Special labels', 'Notes', 'Last moved'],
  ...bins.map(b => [b.bin_no, { Active: 'Full', Empty: 'Empty', Disposed: 'Thrown out' }[b.status], b.subcategory, b.season, b.label_color, b.location, b.packed_on?.slice(0, 10), b.days_old, b.first_out ? 'Yes' : '', b.labels?.join('; '), b.notes, b.last_moved_on?.slice(0, 10)])]
  .map(r => r.map(cell).join(',')).join('\r\n');
async function binSpreadsheet(bins) {
  const file = new File(['\ufeff', binRows(bins)], `Bins ${today()}.csv`, { type: 'text/csv' });
  try { await handOver(file); } catch { showProblem(new Error('The spreadsheet did not open. Please try again.')); }
}

// ---------------------------------------------------------------- backups (admins; setup file 0017)
// The free Supabase plan keeps no backups, so an admin downloads one. Putting one back takes a step in Supabase on purpose.
const canBackUp = () => lists.setup >= 17 && me.role === 'owner', BACKUP_DAYS = 3, BACKUP_ASK = 5;   // a button on Home after 3 days, a pop-up after 5 (owner, 2026-12-30)
const lastBackup = async () => (await api.read('backups', 'order=taken_at.desc&limit=1'))[0];
const daysSince = t => Math.round((Date.parse(today()) - Date.parse(new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York' }).format(new Date(t)))) / 864e5);
const daysAgo = t => { const n = daysSince(t); return n < 1 ? 'today' : n === 1 ? 'yesterday' : `${n} days ago`; };
async function backupDue() {
  if (!canBackUp()) return;
  const at = screenNo;
  try {
    const last = await lastBackup();
    if (at !== screenNo || (last && Date.now() - new Date(last.taken_at) < BACKUP_DAYS * 864e5)) return;
    $('#backupdue').innerHTML = `<div class="rows one"><button id="due">${icon('backup')}<span><b>Make a backup</b><small><em class="going">${last ? `Last one ${daysAgo(last.taken_at)}` : 'None yet'}</em></small></span></button></div>`;
    $('#due').onclick = () => backups();
    if (!last || daysSince(last.taken_at) >= BACKUP_ASK) askBackup(last);
  } catch (e) { if (e.signedOut) showProblem(e); }   // only a reminder: it can wait for a signal
}
// Pops up on Home only, so it never interrupts work on a bin. "Not now" keeps it quiet for the rest of the day on this phone.
function askBackup(last) {
  const KEY = `bsm-backup-later-${cfg.env}-${me.id}`;
  if (stored(KEY) === today() || $('dialog')) return;
  const d = document.createElement('dialog');
  d.className = 'popup'; d.setAttribute('aria-labelledby', 'popuptitle');
  d.innerHTML = `<h2 id="popuptitle">Time for a backup</h2><p>${last ? `The last backup was <b>${daysAgo(last.taken_at)}</b>, by ${esc(last.taken_by)}.` : 'No backup has been made yet.'} If something goes wrong, anything entered since then could be lost. It takes about a minute.</p>
    ${button('popgo', 'Back up now', 'go')}${button('poplater', 'Not now')}`;
  document.body.append(d);
  let now = false;
  d.onclose = () => { d.remove(); if (now) backups(); else store(KEY, today()); };
  $('#popgo', d).onclick = () => { now = true; d.close(); };
  $('#poplater', d).onclick = () => d.close();
  d.showModal();
}
// The app often stays open for days on a phone, so look again when someone comes back to Home
document.addEventListener('visibilitychange', () => { if (!document.hidden && me && $('#backupdue')) backupDue(); });
// Hands a file to the person: the Share sheet on an iPhone, a normal download elsewhere. false = they closed the Share sheet
async function handOver(file) {
  if (isApple() && navigator.canShare?.({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return true; } catch (e) { if (e.name === 'AbortError') return false; throw new Error('The file did not open. Please try again.'); }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = file.name; document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  return true;
}
const fullBins = b => b.tables.bins.filter(x => x.status !== 'Disposed').length;
const dayTime = t => new Date(t).toLocaleString('en-US', { timeZone: 'America/New_York', month: 'long', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' });
async function backups(note = '') {
  const at = start('Backups', `${note}<div id="last"><p class="muted">Loading…</p></div>
    <p>A backup is one file with every bin, its history, counts, requests and lists. Keep it in OneDrive, and keep the last few. Don't share it: it has staff names in it.</p>
    <div id="problem"></div><div id="step">${button('make', 'Make a backup', 'go')}</div>
    <p class="muted">Sheet photos and passwords are not in it.</p>
    <h2>If something went wrong</h2>${button('back2', 'Put a backup back')}`);
  setBack(account);
  $('#back2').onclick = () => putBack();
  $('#make').onclick = ev => busy(ev.currentTarget, async () => {
    const b = { ...await api.run('make_backup', {}), site: cfg.env };
    if (at !== screenNo) return;
    const text = JSON.stringify(b), size = text.length / 1e6;
    const file = new File([text], `Backstock ${cfg.env === 'live' ? '' : 'TEST '}backup ${today()}.json`, { type: 'application/json' });
    // two taps on purpose: an iPhone only opens the Share sheet straight after a tap
    $('#step').innerHTML = `<p class="note good">Ready: ${plural(fullBins(b), 'bin')}, ${size < 1 ? 'less than 1 MB' : `${Math.round(size)} MB`}.</p>${button('keep', 'Save the file', 'go')}<div id="sure"></div>`;
    $('#keep').onclick = async ev2 => {
      const btn = ev2.currentTarget; $('#problem').innerHTML = ''; btn.disabled = true;
      try {
        if (!await handOver(file) || at !== screenNo) return;
        $('#sure').innerHTML = `<p>${isApple() ? 'Pick <b>Save to Files</b>, then OneDrive.' : 'It is in your Downloads. Move it to your OneDrive.'} The file is called <b>${esc(file.name)}</b>.</p>${button('saved', 'Yes, it is saved', 'go')}`;
        btn.className = 'plain'; btn.textContent = 'Save it again';
        $('#saved').onclick = ev3 => busy(ev3.currentTarget, async () => { await api.run('backup_saved', { p_taken_at: b.taken_at, p_bins: fullBins(b) }); backups('<p class="note good" role="status">Backup recorded. Thank you!</p>'); });
      } catch (e) { if (at === screenNo) showProblem(e); } finally { btn.disabled = false; }
    };
  });
  try {
    const last = await lastBackup();
    if (at === screenNo) $('#last').innerHTML = last ? `<div class="card"><b>Last backup: ${daysAgo(last.taken_at)}</b><br><span class="muted">${dayTime(last.taken_at)} · ${plural(last.bins, 'bin')} · ${esc(last.taken_by)}</span></div>` : '<p class="note warn">No backup has been made yet.</p>';
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#last')); }
}
function putBack() {
  const at = start('Put a backup back', `<p class="note warn">This is for when the app's data is badly wrong or lost. Everything goes back to the day of the backup, and anything entered since then is gone. To fix a bin or two, use Look up / Edit.</p>
    <label class="plain filepick">Choose the backup file<input type="file" id="file" accept=".json,application/json"></label><div id="problem"></div><div id="found"></div>`);
  setBack(() => backups());
  $('#file').onchange = async () => {
    $('#problem').innerHTML = $('#found').innerHTML = '';
    let b;
    try { b = JSON.parse(await $('#file').files[0].text()); if (b.backup !== 'Backstock Manager' || !Array.isArray(b.tables?.bins)) throw 0; }
    catch { return showProblem(new Error('That file is not a Backstock Manager backup. Look for one named "Backstock backup" with a date.')); }
    if (at !== screenNo) return;
    $('#found').innerHTML = `<div class="card"><b>Backup from ${dayTime(b.taken_at)}</b><br><span class="muted">${plural(fullBins(b), 'bin')}</span></div>
      ${b.site && b.site !== cfg.env ? `<p class="note warn">This file is from the ${b.site === 'live' ? 'real' : 'TEST'} app, and this is the ${cfg.env === 'live' ? 'real' : 'TEST'} app.</p>` : ''}${button('load', 'Get it ready', 'go')}<p class="muted">Nothing changes yet.</p>`;
    $('#load').onclick = ev => busy(ev.currentTarget, async () => {
      await api.run('load_backup', { p_file: b });
      if (at !== screenNo) return;
      $('#found').innerHTML = `<p class="note good">The backup is waiting. Nothing has changed yet.</p><p>To finish, on a computer:</p>
        <ol class="tips"><li>Open Supabase and the <b>${cfg.env === 'live' ? 'live' : 'test'}</b> project.</li><li>Open <b>SQL Editor</b> and paste this line:<br><code>select public.restore_backup();</code></li><li>Press <b>Run</b>. It should say <b>Done</b> and the date.</li><li>Close the app on every phone and open it again.</li></ol>
        <p>Not sure? Stop here. Nothing happens until that line is run.</p>`;
    });
  };
}

// ---------------------------------------------------------------- account and staff
function account() {
  start('Account', `<div class="card"><strong>${esc(me.name)}</strong> (${esc(me.initials)})<br><span class="muted">${ROLE[me.role]}</span></div>
    ${me.role === 'owner' ? button('staff', 'Staff list') + button('perbin', 'Items per bin') + (lists.labels ? button('labels', 'Special labels') : '') + button('sites', 'Storage site names') + (canBackUp() ? button('backups', 'Backups') : '') : ''}
    <h2>Change password</h2>
    <form id="f"><div class="field"><label for="pw">New password</label><span class="pw"><input id="pw" type="password" autocapitalize="off" autocorrect="off" spellcheck="false" autocomplete="new-password" minlength="8" required>${eye}</span></div>
      <div id="problem"></div><button class="go">Change password</button></form>
    <h2>This phone</h2>${button('out', 'Sign out')}`);
  if ($('#staff')) { $('#staff').onclick = staff; $('#perbin').onclick = itemsPerBin; $('#sites').onclick = siteNames; if ($('#labels')) $('#labels').onclick = labelList; if ($('#backups')) $('#backups').onclick = () => backups(); }
  wireEye();
  $('#f').onsubmit = ev => { ev.preventDefault(); busy($('.go'), async () => { await api.changePassword($('#pw').value); toast('Password changed'); account(); }); };
  $('#out').onclick = async () => { await api.signOut(); store(LAST, null); me = run = null; signIn(); };
}
const ROLE = { owner: 'Admin', staff: 'Staff' };
// Admins only (the database calls them owner): who can use the app. Invites and new passwords go out as a link the admin texts.
async function staff() {
  const at = start('Staff list', '<div id="people"><p class="muted">Loading…</p></div>');
  setBack(account);
  try {
    const [people, invites] = await Promise.all([api.read('staff', 'order=name'),
      api.read('staff_invites_now', 'order=name').catch(e => { if (e.status === 404) return null; throw e; })]);   // null until the database has setup file 0009
    if (at !== screenNo) return;
    $('#people').innerHTML = `<ul class="list">${people.map(p => `<li><span><b>${esc(p.name)}</b> (${esc(p.initials)})<small>${p.active ? ROLE[p.role] : 'Switched off'}${p.id === me.id ? ' · you' : ''}</small></span>${
      p.id === me.id ? '' : `<button data-person="${p.id}">Change</button>`}</li>`).join('')}</ul>
      ${invites?.length ? `<h2>Invited</h2><ul class="list">${invites.map(v => `<li><span><b>${esc(v.name)}</b> (${esc(v.initials)})<small>${ROLE[v.role]} · ${v.run_out ? 'the link has run out' : `link works until ${storeDate(v.expires_at)}`}</small></span><button data-invite="${v.id}">Change</button></li>`).join('')}</ul>` : ''}
      ${invites ? button('add', 'Invite a person', 'go') : '<p class="note warn">Invites aren\'t switched on yet. The next setup file needs to be run.</p>'}`;
    document.querySelectorAll('[data-person]').forEach(b => { b.onclick = () => person(people.find(p => String(p.id) === b.dataset.person), !!invites); });
    document.querySelectorAll('[data-invite]').forEach(b => { b.onclick = () => invited(invites.find(v => String(v.id) === b.dataset.invite)); });
    if (invites) $('#add').onclick = invite;
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#people')); }
}
const about = (p, more) => `<div class="card"><b>${esc(p.name)}</b> (${esc(p.initials)})<p class="muted">${more}</p></div>`;
function person(p, links) {
  const other = p.role === 'owner' ? 'staff' : 'owner';
  start(p.name, `${about(p, p.active ? ROLE[p.role] : 'Switched off. This person can\'t use the app.')}<div id="problem"></div>
    ${p.active && links ? `${button('reset', 'Reset password')}<p class="muted">Makes a link you text them, so they can choose a new password.</p>` : ''}
    ${p.active ? `${button('role', other === 'owner' ? 'Make admin' : 'Make regular staff')}<p class="muted">${other === 'owner' ? 'Admins can invite and remove people and change the app\'s lists.' : 'They keep using the app, without the admin settings.'}</p>` : ''}
    ${button('onoff', p.active ? 'Switch off' : 'Switch on')}${p.active ? '<p class="muted">For someone who has left. Their name stays on past changes.</p>' : ''}`);
  setBack(staff);
  const first = p.name.split(' ')[0];
  if ($('#reset')) $('#reset').onclick = ev => busy(ev.currentTarget, async () => { linkReady(p, await api.run('reset_staff_password', { p_staff: p.id }), false); });
  if ($('#role')) $('#role').onclick = ev => { if (confirm(other === 'owner' ? `Make ${first} an admin?` : `Take the admin settings away from ${first}?`)) busy(ev.currentTarget, async () => { await api.setStaff(p.id, { role: other }); toast('Changed'); staff(); }); };
  $('#onoff').onclick = ev => { if (!p.active || confirm(`Switch ${first} off? They won't be able to use the app.`)) busy(ev.currentTarget, async () => { await api.setStaff(p.id, { active: !p.active }); toast(p.active ? 'Switched off' : 'Switched on'); staff(); }); };
}
function invite() {
  start('Invite a person', `<form id="f"><div class="field"><label for="name">Name</label><input id="name" maxlength="60" autocapitalize="words" autocomplete="off" required></div>
      <div class="field"><label for="ini">Initials</label><input id="ini" maxlength="3" autocapitalize="characters" autocomplete="off" required></div>
      <div class="field"><label for="email">Email they will sign in with</label><input id="email" type="email" autocapitalize="off" autocomplete="off" required></div>
      ${radios('role', 'They are', [{ value: 'staff', text: 'Staff' }, { value: 'owner', text: 'Admin' }], 'staff')}
      <p class="muted">Staff can do everything with bins. Admins can also invite people and change the app's lists.</p>
      <div id="problem"></div><button class="go">Make the invite</button></form>`);
  setBack(staff);
  unsaved = () => ['#name', '#ini', '#email'].some(id => $(id).value.trim());
  $('#f').onsubmit = ev => {
    ev.preventDefault();
    const p = { name: $('#name').value.trim(), initials: $('#ini').value.trim().toUpperCase(), email: $('#email').value.trim(), role: picked('role') };
    busy($('.go'), async () => { linkReady(p, await sendInvite(p), true); });
  };
}
const sendInvite = p => api.run('invite_staff', { p_email: p.email, p_name: p.name, p_initials: p.initials, p_role: p.role });
function invited(v) {
  start('Invite', `${about(v, `${ROLE[v.role]} · ${esc(v.email)}<br>${v.run_out ? 'The link has run out.' : `The link works until ${storeDate(v.expires_at)}.`}`)}<div id="problem"></div>
    ${button('again', 'Make a new link', 'go')}<p class="muted">The old link stops working.</p>${button('drop', 'Cancel this invite')}`);
  setBack(staff);
  $('#again').onclick = ev => busy(ev.currentTarget, async () => { linkReady(v, await sendInvite(v), true); });
  $('#drop').onclick = ev => { if (confirm(`Cancel the invite for ${v.name}? The link will stop working.`)) busy(ev.currentTarget, async () => { await api.run('cancel_invite', { p_id: v.id }); toast('Cancelled'); staff(); }); };
}
// The link is shown only here, once. The part after # is never sent to the website that holds the app.
function linkReady(p, token, isNew) {
  const link = `${location.origin}${location.pathname}#join=${token}`, first = p.name.split(' ')[0];
  const text = isNew ? `Hi ${first}! Here is your link to the Style Encore Backstock Manager app. Open it to choose your password. It works once, for 7 days: ${link}`
    : `Hi ${first}! Open this link to choose a new password for the Backstock Manager app. It works once, for 1 day: ${link}`;
  start(isNew ? 'Invite ready' : 'Link ready', `<p class="note good">${isNew ? 'The invite' : 'The password link'} for ${esc(first)} is ready. Now send it.</p><div id="problem"></div>
    ${navigator.share ? button('send', 'Send the link', 'go') : ''}${button('copy', 'Copy the message', navigator.share ? 'plain' : 'go')}
    <p class="muted">Send it only to ${esc(first)}. It works once, for ${isNew ? '7 days' : '1 day'}. If it gets lost, make a new one from the staff list.</p>${button('done', 'Done')}`);
  setBack(staff);
  let sent = false;
  unsaved = null;
  if ($('#send')) $('#send').onclick = async () => { try { await navigator.share({ text }); sent = true; } catch (e) { if (e.name !== 'AbortError') showProblem(new Error('That didn\'t open. Tap Copy the message, then paste it into a text.')); } };
  $('#copy').onclick = async () => {
    try { await navigator.clipboard.writeText(text); sent = true; toast('Copied. Paste it into a text.'); }
    catch { $('#problem').innerHTML = `<div class="field"><label for="msg">Copy this message</label><textarea id="msg" rows="6" readonly>${esc(text)}</textarea></div>`; $('#msg').select(); sent = true; }
  };
  const out = () => { if (sent || confirm('Leave without sending the link? It won\'t be shown again.')) staff(); };
  $('#done').onclick = out; $('#back').onclick = out;
}

// Owner only: the brands and drops staff can pick from
async function labelList() {
  const at = start('Special labels', `<p class="muted">Brands or drops you mark on a bin. The subcategory stays the same.</p><div id="names"><p class="muted">Loading…</p></div>
    <h2>Add a label</h2><form id="f"><div class="field"><label for="name">Name</label><input id="name" maxlength="30" autocapitalize="words" autocomplete="off" required></div>
      <div id="problem"></div><button class="go">Add label</button></form>`);
  $('#f').onsubmit = ev => {
    ev.preventDefault();
    busy($('.go'), async () => {
      const name = $('#name').value.trim().replace(/\s+/g, ' ');
      if (!name) throw new Error('Please enter a name.');
      if (lists.labels.some(l => l.name.toLowerCase() === name.toLowerCase())) throw new Error(`${name} is already on the list.`);
      await api.addLabel(name); toast('Added'); labelList();
    });
  };
  try {
    lists.labels = await api.read('special_labels', 'order=name');
    if (at !== screenNo) return;
    $('#names').innerHTML = `<ul class="list">${lists.labels.map(l => `<li><span><b>${esc(l.name)}</b><small>${l.active ? 'In use' : 'Switched off'}${l.added_by ? ` · added by ${esc(l.added_by)}` : ''}</small></span>
      <button data-id="${l.id}" data-on="${l.active}">${l.active ? 'Switch off' : 'Switch on'}</button></li>`).join('')}</ul>`;
    document.querySelectorAll('[data-id]').forEach(b => { b.onclick = () => busy(b, async () => { await api.setLabelActive(b.dataset.id, b.dataset.on !== 'true'); labelList(); }); });
  } catch (e) { if (at === screenNo || e.signedOut) showProblem(e, $('#names')); }
}
// Owner only: what the offsite storage sites are called. Bins point to the site's code, so a new name shows everywhere.
function siteNames() {
  const sites = lists.locations.filter(l => l.is_storage);
  const at = start('Storage site names', `<p class="muted">A new name shows on every screen and report. The bins stay where they are.</p>
    <form id="f">${sites.map(l => `<div class="field"><label for="site-${l.code}">Site ${esc(l.code.slice(1))}</label>
      <input id="site-${l.code}" value="${esc(l.name)}" maxlength="20" autocapitalize="words" autocomplete="off"></div>`).join('')}
      <div id="problem"></div><button class="go">Save names</button></form>`);
  const typed = l => $(`#site-${l.code}`).value.trim().replace(/\s+/g, ' ');
  unsaved = () => sites.some(l => typed(l) !== l.name);
  $('#f').onsubmit = ev => {
    ev.preventDefault();
    busy($('.go'), async () => {
      const names = new Map(sites.map(l => [l.code, typed(l)])), all = lists.locations.map(l => (names.get(l.code) ?? l.name).toLowerCase());
      if ([...names.values()].some(n => !n)) throw new Error('A name can\'t be blank.');
      if (new Set(all).size < all.length) throw new Error('Two locations can\'t have the same name.');
      for (const l of sites) if (names.get(l.code) !== l.name) await api.setLocationName(l.code, names.get(l.code));
      lists.locations = await api.read('locations', 'order=sort');
      if (at !== screenNo) return;
      if (lists.locations.some(l => names.has(l.code) && names.get(l.code) !== l.name)) throw new Error('Some names were not saved. Please try again.');
      toast('Names saved'); account();
    });
  };
}
// Owner only, used now and then: how many items fit in a full bin, one number per subcategory. Used for estimates.
async function itemsPerBin() {
  const at = start('Items per bin', '<p class="muted">Loading…</p>');
  try { lists.subcategories = await readSubs(); }
  catch (e) { if (at === screenNo || e.signedOut) showProblem(e, main); return; }
  if (at !== screenNo) return;
  const subs = lists.subcategories.filter(s => s.active && s.season !== 'Storage');
  main.innerHTML = `<p class="muted">About how many items fit in one full bin? A best guess is fine. Leave a box empty if you don't know yet.</p>
    ${[...new Set(subs.map(s => s.season))].map(se => `<h2>${esc(se)}</h2><ul class="list">${subs.filter(s => s.season === se).map(s =>
      `<li><label for="n${s.id}">${esc(s.name)}<small>Code ${esc(s.paper_code)}</small></label><input class="qty" id="n${s.id}" data-sub="${s.id}" inputmode="numeric" pattern="[0-9]*" maxlength="3" autocomplete="off" value="${esc(s.items_per_bin)}"></li>`).join('')}</ul>`).join('')}
    <div class="savebar"><div id="problem"></div><button class="go" id="save" disabled>No changes yet</button></div>`;
  const boxes = [...document.querySelectorAll('[data-sub]')], save = $('#save');
  const saved = new Map(subs.map(s => [String(s.id), s.items_per_bin]));
  const value = i => i.value === '' ? null : Number(i.value);
  const changed = () => boxes.filter(i => value(i) !== saved.get(i.dataset.sub));
  const draw = () => { const n = changed().length; save.disabled = !n; save.textContent = n ? `Save ${n} change${n === 1 ? '' : 's'}` : 'No changes yet'; };
  boxes.forEach(i => { i.oninput = () => { i.value = i.value.replace(/\D/g, ''); draw(); }; });
  unsaved = () => changed().length > 0;
  save.onclick = async () => {
    await busy(save, async () => {
      const zero = changed().find(i => value(i) === 0);
      if (zero) { zero.focus(); throw new Error('Use a number from 1 to 999, or leave the box empty.'); }
      boxes.forEach(i => { i.disabled = true; });
      try {
        for (const i of changed()) { await api.setItemsPerBin(i.dataset.sub, value(i)); saved.set(i.dataset.sub, value(i)); }
        const now = await readSubs();   // check what the database really holds
        lists.subcategories = now;
        now.forEach(s => { if (saved.has(String(s.id))) saved.set(String(s.id), s.items_per_bin); });
        if (changed().length) throw new Error('Some numbers were not saved. Please try again.');
        toast('Numbers saved');
      } finally { boxes.forEach(i => { i.disabled = false; }); }
    });
    if (at === screenNo) draw();
  };
}

// ---------------------------------------------------------------- start
$('#testbar').hidden = cfg.env === 'live';
const practice = location.hostname === '127.0.0.1' && new URLSearchParams(location.search).has('practice');
if (practice) { api = await (await import('../tests/practice-api.js')).practiceApi(); joinCode() !== undefined ? join(joinCode()) : signIn(); }
else if (!cfg.supabaseUrl || !cfg.publishableKey) start('Backstock Manager', problem('This copy of the app is not connected to a database yet.'), false);
else { api = supabaseApi(cfg); joinCode() !== undefined ? join(joinCode()) : enter(); }
// Keeps one complete copy of this version on the phone, so the app can open without a signal (sw.js hands it out)
async function keepCopy() {
  await navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' });
  const name = `bsm-${cfg.env}-app-${VERSION}`, page = new URL('kept-page', document.baseURI).href, c = await caches.open(name);
  if (!await c.match(page)) {
    const html = await fetch(`${location.pathname}?keep=${Date.now()}`, { cache: 'no-store' });
    const copy = html.clone();
    if (!html.ok || !(await html.text()).includes(`js/app.js?v=${VERSION}"`)) return;   // a newer version is already out
    await c.addAll([...['css/app.css', 'js/look.js', 'js/excel.js', 'js/config.js', 'js/app.js', 'js/api.js', 'js/photos.js'].map(f => `${f}?v=${VERSION}`), 'logo.png?v=1', 'mark.png?v=1', 'icon.png?v=2']);
    await c.put(page, copy);   // last: this marks the copy as complete
  }
  // the test and live apps are on the same site, so each only clears its own old copies (names without test or live are from before 0017)
  for (const n of await caches.keys()) if ((n.startsWith(`bsm-${cfg.env}-app-`) || (cfg.env === 'test' && /^bsm-app-\d+$/.test(n))) && n !== name) await caches.delete(n);
}
if (!practice && navigator.serviceWorker && window.caches) keepCopy().catch(() => {});   // no signal: next time
addEventListener('hashchange', () => { if (joinCode() !== undefined) location.reload(); });
