/* Gets a photo of a paper sheet ready for the reader: turned the right way up, and saved as three pictures (the whole
   page, its top half and its bottom half) so the handwriting stays sharp. Everything here happens on the phone. */

// The largest picture Claude looks at without shrinking it (checked 2026-12-24): 2,576 px on the long side and
// 4,784 squares of 28 x 28 px. Staying inside this also means places on the picture need no converting later.
export const LONG = 2576, SQUARES = 4784;
const squares = (w, h) => Math.ceil(w / 28) * Math.ceil(h / 28);
export function fit(w, h) {
  let k = Math.min(1, LONG / Math.max(w, h));
  const size = () => [Math.max(1, Math.round(w * k)), Math.max(1, Math.round(h * k))];
  while (squares(...size()) > SQUARES) k *= 0.998;
  return size();
}
// Parts of the page as [from, to] of its height. The halves overlap, so a line on the cut is whole in at least one.
export const PARTS = { whole: [0, 1], top: [0, 0.55], bottom: [0.45, 1] };
export const SMALL = 1600;   // narrower than this and handwriting may be hard to read

async function open(file) {
  const url = URL.createObjectURL(file), img = new Image();
  try { img.src = url; await img.decode(); if (!img.naturalWidth) throw new Error('empty'); return img; }
  catch { throw new Error('That photo could not be opened. Please take a new one.'); }
  finally { URL.revokeObjectURL(url); }
}

// Draws one part straight onto a canvas of the final size. A full-size canvas would be over the iPhone's limit.
async function picture(img, turns, [from, to]) {
  const side = turns % 2, W = side ? img.naturalHeight : img.naturalWidth, H = side ? img.naturalWidth : img.naturalHeight;
  const [w, h] = fit(W, H * (to - from)), c = document.createElement('canvas');
  c.width = w; c.height = h;
  const x = c.getContext('2d');
  if (!x) throw new Error('This phone ran out of room for photos. Close other apps and try again.');
  x.fillStyle = '#fff'; x.fillRect(0, 0, w, h);
  x.imageSmoothingQuality = 'high';
  x.scale(w / W, h / (H * (to - from)));
  x.translate(W / 2, H / 2 - H * from);
  x.rotate(turns * Math.PI / 2);
  x.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
  const blob = await new Promise(done => c.toBlob(done, 'image/jpeg', 0.88));
  c.width = c.height = 0;   // gives the memory back right away
  if (!blob) throw new Error('This phone ran out of room for photos. Close other apps and try again.');
  return { blob, width: w, height: h };
}

// turns: quarter turns to the right, on top of the way the phone says the photo was held
export async function preparePage(file, turns = 0) {
  const img = await open(file), side = turns % 2;
  const width = side ? img.naturalHeight : img.naturalWidth, height = side ? img.naturalWidth : img.naturalHeight;
  const page = { file, turns, width, height, small: Math.min(width, height) < SMALL, sideways: width > height };
  for (const [name, part] of Object.entries(PARTS)) page[name] = await picture(img, turns, part);
  img.src = '';
  return page;
}

// ---------------- pages waiting on this phone
// iPhones sometimes close a web page while the camera is open, so each page is kept here until it has been sent.
function store(mode, work) {
  return new Promise((done, fail) => {
    const open = indexedDB.open('bsm-photos', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('pages', { keyPath: 'key' });
    open.onerror = () => fail(open.error);
    open.onsuccess = () => {
      const db = open.result, t = db.transaction('pages', mode), ask = work(t.objectStore('pages'));
      t.oncomplete = () => { db.close(); done(ask?.result); };
      t.onerror = t.onabort = () => { db.close(); fail(t.error); };
    };
  });
}
// A phone that won't keep them (private browsing, or full) still works; the pages are just lost if the app closes
export const keepPage = ({ url, ...page }) => store('readwrite', s => s.put(page)).then(() => true, () => false);
export const forgetPage = key => store('readwrite', s => s.delete(key)).catch(() => {});
export const keptPages = () => store('readonly', s => s.getAll()).then(all => all.sort((a, b) => a.at - b.at), () => []);
