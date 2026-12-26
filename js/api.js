/* Talks to Supabase: sign-in, reading lists and bins, and the bin actions. No outside libraries. */
// Nothing came back. If the app's own website does answer, the signal is fine and it is the database that is silent.
const siteAnswers = () => fetch(`${location.pathname}?check=${Date.now()}`, { method: 'HEAD', cache: 'no-store', signal: AbortSignal.timeout?.(3000) }).then(r => r.ok, () => false);
const PAUSED = 'The database is paused, so nothing can be loaded or saved. An admin needs to open the project in Supabase and press Resume project.';
const SILENT = 'The database isn\'t answering. Wait a minute, then check the bin before trying again. If this keeps happening, an admin should look in Supabase: the project may be paused.';
export function supabaseApi({ supabaseUrl, publishableKey, env }) {
  const KEY = `bsm-session-${env}`;
  let session = null;
  try { session = JSON.parse(localStorage.getItem(KEY)); } catch { /* start signed out */ }
  let refreshing = null;

  function keep(s) {
    session = s;
    try { s ? localStorage.setItem(KEY, JSON.stringify(s)) : localStorage.removeItem(KEY); } catch { /* private mode */ }
  }
  async function send(path, { method = 'GET', body, token, picture, seconds = method === 'GET' && !picture ? 25 : 0 } = {}) {   // seconds: how long to wait before calling it no connection
      // picture: a photo to send, or true to get one back
    let r;
    try {
      r = await fetch(supabaseUrl + path, {
        method,
        headers: { apikey: publishableKey, 'Content-Type': picture instanceof Blob ? 'image/jpeg' : 'application/json', ...(token ? { Authorization: `Bearer ${token}` } : {}) },
        signal: seconds && AbortSignal.timeout ? AbortSignal.timeout(seconds * 1000) : undefined,
        body: picture instanceof Blob ? picture : body === undefined ? undefined : JSON.stringify(body),
      });
    } catch {
      throw Object.assign(new Error(await siteAnswers() ? SILENT : 'No connection. Check your signal, then check the bin before trying again.'), { offline: true });
    }
    if (r.status === 540) throw Object.assign(new Error(PAUSED), { status: 540, paused: true });   // Supabase's own number for a paused project
    if (picture === true && r.ok) return r.blob();
    const text = await r.text();
    let data = null;
    try { data = text ? JSON.parse(text) : null; } catch { /* not JSON */ }
    if (!r.ok) throw Object.assign(new Error(data?.message || data?.msg || data?.error_description || `Something went wrong (${r.status}).`), { status: r.status, code: data?.error });
    return data;
  }
  const fromAuth = d => ({ access_token: d.access_token, refresh_token: d.refresh_token, expires_at: Date.now() + d.expires_in * 1000, user_id: d.user.id });

  // Gets a fresh pass when the old one is about to run out, so people stay signed in
  async function token() {
    if (!session) throw Object.assign(new Error('Please sign in.'), { signedOut: true });
    if (session.expires_at - Date.now() > 60000) return session.access_token;
    refreshing ||= send('/auth/v1/token?grant_type=refresh_token', { method: 'POST', body: { refresh_token: session.refresh_token } })
      .then(d => keep(fromAuth(d)))
      .catch(e => {
        if (e.offline || e.status >= 500 || e.status === 429) throw e;   // a bad signal must not sign anyone out
        keep(null);
        throw Object.assign(new Error('Please sign in again.'), { signedOut: true });
      })
      .finally(() => { refreshing = null; });
    await refreshing;
    return session.access_token;
  }
  const call = async (path, opts) => send(path, { ...opts, token: await token() });

  return {
    signedIn: () => !!session,
    userId: () => session?.user_id,
    async signIn(email, password) {
      try { keep(fromAuth(await send('/auth/v1/token?grant_type=password', { method: 'POST', body: { email, password } }))); }
      catch (e) { throw e.status === 400 ? new Error('That email and password don\'t match.') : e; }
    },
    async signOut() {
      const t = session?.access_token;
      keep(null);
      if (t) await send('/auth/v1/logout?scope=local', { method: 'POST', token: t }).catch(() => {});
    },
    changePassword: password => call('/auth/v1/user', { method: 'PUT', body: { password } }),
    read: (table, query = '') => call(`/rest/v1/${table}${query ? '?' + query : ''}`),
    // Only a storage run may be cut off while saving: it can be sent again without harm
    run: (action, args) => call(`/rest/v1/rpc/${action}`, { method: 'POST', body: args, ...(action === 'save_run' ? { seconds: 40 } : {}) }),
    // Photos of paper sheets, in private storage. Sending one twice is fine: the first copy stays.
    sendPhoto: (folder, name, blob) => call(`/storage/v1/object/sheet-photos/${folder}/${name}.jpg`, { method: 'POST', picture: blob })
      .catch(e => { if (e.status !== 409 && e.code !== 'Duplicate') throw e; }),
    photo: (folder, name) => call(`/storage/v1/object/authenticated/sheet-photos/${folder}/${name}.jpg`, { picture: true }),
    readPage: page => call('/functions/v1/read-sheet', { method: 'POST', body: { page } }),
    setItemsPerBin: (id, n) => call(`/rest/v1/subcategories?id=eq.${id}`, { method: 'PATCH', body: { items_per_bin: n } }),
    setLocationName: (code, name) => call(`/rest/v1/locations?code=eq.${code}`, { method: 'PATCH', body: { name } }),
    addLabel: name => call('/rest/v1/special_labels', { method: 'POST', body: { name } }),
    setLabelActive: (id, active) => call(`/rest/v1/special_labels?id=eq.${id}`, { method: 'PATCH', body: { active } }),
    setStaff: (id, change) => call(`/rest/v1/staff?id=eq.${id}`, { method: 'PATCH', body: change }),   // change: { active } or { role }
    // An invite or password link. Nobody is signed in yet: the link itself is the proof.
    staffLink: (token, password) => send('/functions/v1/staff-link', { method: 'POST', body: { token, password } }),
  };
}
