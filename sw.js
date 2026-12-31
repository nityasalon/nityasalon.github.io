/* Pictures and videos: /_blob/<Drive id>, /_blob/t-<id> (small picture), /_blob/b-<id> (large picture). Kept on the phone after the first look. */
self.addEventListener('install', () => self.skipWaiting()); self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => { const u = new URL(e.request.url); if (u.origin === location.origin && u.pathname.startsWith('/_blob/')) e.respondWith(serve(u.pathname.slice(7), e.request)) });
const loading = {};
async function load(id) {
  const c = await caches.open('salon-files'), had = await c.match('/_blob/' + id); if (had) return had.blob();
  const key = await (await caches.open('salon-key')).match('/__key').then(r => r && r.json()); if (!key) throw 0;
  const call = async b => { const r = await (await fetch(key.api, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ t: key.t, ...b }) })).json(); if (!r.ok) throw 0; return r }, bytes = s => Uint8Array.from(atob(s), x => x.charCodeAt(0));
  const m = id.match(/^([tb])-(.+)$/), parts = []; let mime;
  if (m) { const r = await call({ a: 'thumb', id: m[2], big: m[1] === 'b' }); if (!r.b64) throw 0; parts.push(bytes(r.b64)); mime = r.mime }
  else for (let from = 0; ;) { const r = await call({ a: 'file', id, from }); parts.push(bytes(r.b64)); mime = r.mime; if (!r.next) break; from = r.next }
  const b = new Blob(parts, { type: mime }); try { const ks = await c.keys(); for (const k of ks.slice(0, Math.max(0, ks.length - 150))) await c.delete(k); await c.put('/_blob/' + id, new Response(b)) } catch { } return b;
}
async function serve(id, q) {
  let b; try { b = await (loading[id] = loading[id] || load(id).finally(() => delete loading[id])) } catch { return new Response('', { status: 404 }) }
  const r = (q.headers.get('range') || '').match(/^bytes=(\d*)-(\d*)$/), h = { 'Content-Type': b.type, 'Accept-Ranges': 'bytes' }; if (!r || !r[1] && !r[2]) return new Response(b, { headers: { ...h, 'Content-Length': b.size } });
  const from = r[1] ? +r[1] : Math.max(0, b.size - +r[2]), to = r[1] && r[2] ? Math.min(+r[2], b.size - 1) : b.size - 1; if (from >= b.size) return new Response('', { status: 416, headers: { 'Content-Range': `bytes */${b.size}` } });
  return new Response(b.slice(from, to + 1, b.type), { status: 206, headers: { ...h, 'Content-Range': `bytes ${from}-${to}/${b.size}`, 'Content-Length': to - from + 1 } });
}
