// Light or dark: this phone's own choice (kept on the phone), or else the phone's setting. Runs before the page is drawn, so nothing flashes.
// Same as js/look.js in the SE Operations app.
window.LOOK = (() => {
  const dark = matchMedia('(prefers-color-scheme: dark)'), KEY = 'bsm_look';
  let pick = 'phone'; try { pick = localStorage.getItem(KEY) ?? 'phone'; } catch { /* storage is off: follow the phone */ }
  const show = () => document.documentElement.toggleAttribute('data-dark', pick === 'dark' || (pick !== 'light' && dark.matches));
  show(); dark.addEventListener('change', show);
  return { get: () => pick, set: p => { pick = p; try { p === 'phone' ? localStorage.removeItem(KEY) : localStorage.setItem(KEY, p); } catch { /* lasts until the app is closed */ } show(); } };
})();
