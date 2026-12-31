/* Gives the salon app its data, files and sign-in from the salon's own Google account (see config.js). */
(() => {
  const api = window.SALON_API || '', K = 'nityas-salon', LS = { get: k => { try { return JSON.parse(localStorage.getItem(K + k)) } catch { return null } }, set: (k, v) => { try { v == null ? localStorage.removeItem(K + k) : localStorage.setItem(K + k, JSON.stringify(v)) } catch { } } };
  let token = LS.get('.token'), docs = {}, rev = 0, fresh = false, signed, ready;
  const listeners = new Set(), isSigned = new Promise(r => signed = r), firstSync = new Promise(r => ready = r);
  const wait = ms => new Promise(r => setTimeout(r, ms));
  async function call(a, o = {}, tries = 1) {
    let r; try {
      r = await fetch(api, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ a, t: token, ...o }) });
      r = await r.json();
    } catch { if (tries > 1) { await wait(1500); return call(a, o, tries - 1) } throw { code: 'store_unavailable', say: 'No internet, or Google did not answer. Try again.' } }
    if (!r.ok) { if (r.code === 'signed_out') { LS.set('.token', null); LS.set('.docs', null); if (token) { token = null; location.reload() } } throw { code: r.code, say: r.say || undefined, message: r.detail } }
    return r;
  }
  /* ---- records: a copy in memory, kept in step with Google every 20 seconds and after every save ---- */
  function take(r) {
    if (!r.docs) return; if (r.rev < rev) return; const hit = r.docs.length > 0; rev = r.rev;
    for (const [p, d] of r.docs) d === null ? delete docs[p] : docs[p] = d;
    const first = !fresh; fresh = true; if (hit || first) { LS.set('.docs', { rev, docs }); for (const l of [...listeners]) l(r.docs.map(x => x[0]), first) } ready();
  }
  let busy = null; const sync = () => busy || (busy = call('sync', { since: fresh ? rev : 0 }).then(take).finally(() => busy = null));
  let chain = Promise.resolve(), pend = null;
  /* saves made in the same moment travel together, in order; if one of them is refused, each is sent on its own */
  const send = ops => call('write', { ops, since: rev }).then(take);
  function write(op) {
    if (!pend) {
      const l = pend = []; chain = chain.then(() => wait(15)).then(async () => {
        pend = null; try { await send(l.map(x => x.op)); l.forEach(x => x.ok()) }
        catch (e) { if (l.length === 1 || e.code !== 'invalid_argument') return l.forEach(x => x.no(e)); for (const x of l) try { await send([x.op]); x.ok() } catch (y) { x.no(y) } }
      });
    }
    return new Promise((ok, no) => pend.push({ op, ok, no }));
  }
  const clone = x => x === undefined ? undefined : JSON.parse(JSON.stringify(x)), meta = () => ({ fromCache: !fresh }), snap = p => ({ id: p.split('/').pop(), exists: p in docs, data: () => clone(docs[p]), metadata: meta() });
  const under = (c, w) => Object.keys(docs).filter(p => p.startsWith(c + '/') && p.split('/').length === c.split('/').length + 1 && w.every(([f, o, v]) => { const x = docs[p][f]; return o === '==' ? x === v : o === '>=' ? x >= v : o === '<=' ? x <= v : o === '>' ? x > v : x < v })).sort();
  const listen = (test, give) => { const l = (ps, first) => { if (first || ps.some(test)) give() }; listeners.add(l); setTimeout(() => { if (fresh || Object.keys(docs).length) give() }); return () => listeners.delete(l) };
  const doc = p => ({ id: p.split('/').pop(), path: p, get: async () => { await firstSync; return snap(p) }, set: d => write({ op: 'set', path: p, data: clone(d) }), update: d => write({ op: 'update', path: p, data: clone(d) }), delete: () => write({ op: 'delete', path: p }), acquire: o => call('lock', { path: p, ...o }), onSnapshot: n => listen(x => x === p, () => n(snap(p))) });
  const coll = (c, w = []) => { const s = () => ({ docs: under(c, w).map(snap), metadata: meta() }); return { where: (f, o, v) => coll(c, [...w, [f, o, v]]), get: async () => { await firstSync; return s() }, onSnapshot: n => listen(x => x.startsWith(c + '/'), () => n(s())), doc: i => doc(c + '/' + i) } };
  /* ---- files ---- */
  const b64 = b => new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(r.result.split(',')[1]); r.onerror = no; r.readAsDataURL(b) });
  async function upload(blob, o = {}) {
    const mime = o.type || blob.type, s = await call('upStart', { name: o.name || 'picture.jpg', mime, size: blob.size, parent: o.parent || '' }, 3); let r;
    for (let from = 0; from < blob.size; from += s.chunk) {
      o.progress?.(Math.round(from / blob.size * 100)); const part = await b64(blob.slice(from, from + s.chunk)); let n = 0;
      for (; ;) try { r = await call('upPart', { up: s.up, from, b64: part }); break } catch (e) { if (++n > 3) throw e; await wait(2000 * n) }
    }
    return { id: r.file.id, url: '/_blob/' + r.file.id, driveUrl: r.file.viewUrl, up: s.up };
  }
  const pairs = q => ({ title: (q.match(/title = '((?:[^'\\]|\\.)*)'/) || [])[1]?.replace(/\\(.)/g, '$1'), parent: (q.match(/parentId = '([^']+)'/) || [])[1], mime: (q.match(/mimeType = '([^']+)'/) || [])[1] });
  const tools = {
    search_files: a => { const x = pairs(a.query); return x.parent && x.title ? call('find', x) : { files: [] } },
    create_file: async a => (await call('create', { title: a.title, parent: a.parentId, mime: a.contentMimeType, b64: a.base64Content })).file,
    get_values: a => call('sheet', { do: 'get', id: a.spreadsheetId, range: a.range }), update_values: a => call('sheet', { do: 'update', id: a.spreadsheetId, range: a.range, values: a.values }), append_values: a => call('sheet', { do: 'append', id: a.spreadsheetId, range: a.range, values: a.values })
  };
  const caps = {
    db: { doc, collection: c => coll(c) }, user: { id: async () => 'salon', canEdit: async () => true, isOwner: async () => true },
    assets: { upload, list: async () => ({ assets: [] }), delete: async () => { } },
    mcp: { listTools: async () => ({ servers: [{ server: 'Google Drive 6ce6ab3a' }] }), callTool: async (s, t, a) => ({ payload: tools[t] ? await tools[t](a) : {} }) },
    downloads: { save: async ({ filename, data }) => { const a = document.createElement('a'); a.href = URL.createObjectURL(data instanceof Blob ? data : new Blob([data])); a.download = filename; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 6e4) } }
  };
  window.SALON = { upload, signOut: async () => { try { await call('bye') } catch { } LS.set('.token', null); LS.set('.docs', null); try { await caches.delete('salon-files') } catch { } location.reload() }, changePin: async (old, pin) => { const r = await call('pin', { old, pin }); token = r.t; LS.set('.token', token); await tell() } };
  window.claude = { use: async k => { await isSigned; return caps[k] || null } };
  /* the service worker shows pictures and videos from Drive; it needs the address and the sign-in */
  const tell = async () => { try { await (await caches.open('salon-key')).put('/__key', new Response(JSON.stringify({ api, t: token }))) } catch { } };
  async function worker() { try { if (!('serviceWorker' in navigator)) return; await navigator.serviceWorker.register('sw.js'); await Promise.race([new Promise(r => { if (navigator.serviceWorker.controller) r(); else navigator.serviceWorker.addEventListener('controllerchange', r, { once: true }) }), wait(3000)]) } catch { } }
  async function enter() {
    document.getElementById('gate')?.remove(); const old = LS.get('.docs'); if (old?.docs) { docs = old.docs; rev = old.rev } await tell(); await worker(); signed();
    const go = () => { if (!document.hidden) sync().catch(() => { }) }; go(); setInterval(go, 20000); document.addEventListener('visibilitychange', go); addEventListener('online', go);
  }
  /* ---- PIN screen ---- */
  function gate(html) { let g = document.getElementById('gate'); if (!g) { g = document.createElement('div'); g.id = 'gate'; document.body.append(g) } g.innerHTML = `<form novalidate><img alt="" src="icon-192.png"><h1>Nitya’s Salon</h1>${html}<p class="err" role="alert" id="gerr"></p></form>${document.querySelector(".made")?.outerHTML || ""}`; return g.querySelector('form') }
  const box = (id, t) => `<label>${t}<input id="${id}" type="password" inputmode="numeric" maxlength="6" autocomplete="off" pattern="[0-9]*"></label>`, $ = i => document.getElementById(i);
  async function start() {
    if (!api) return gate('<p>This app is not connected yet. Put the web app address in config.js.</p>'); if (token) return enter();
    gate('<p>Opening…</p>'); let h; try { h = await call('hello', {}, 3) } catch { const f = gate('<p>Could not reach Google. Check your internet.</p><button class="go">Try again</button>'); f.onsubmit = e => { e.preventDefault(); start() }; return }
    const f = h.setup ? gate(`<p>${h.code ? 'The PIN was reset.' : 'First time here.'} Choose a 6 digit PIN. Anyone who has this PIN can open the app, so share it only with people you trust.</p>${box('p1', 'New PIN')}${box('p2', 'Same PIN again')}${h.code ? '<label>Reset code<input id="rc" autocomplete="off" autocapitalize="characters" maxlength="12"></label>' : ''}<button class="go">Save PIN</button>`) : gate(`${box('p1', 'Enter your 6 digit PIN')}<button class="go">Open</button>`);
    f.onsubmit = async e => { e.preventDefault(); const p = $('p1').value, b = f.querySelector('.go'); $('gerr').textContent = ''; if (!/^\d{6}$/.test(p)) return $('gerr').textContent = 'Enter 6 digits.'; if (h.setup && $('p2').value !== p) return $('gerr').textContent = 'The two PINs are not the same.'; b.disabled = true; try { const r = await call(h.setup ? 'setpin' : 'login', { pin: p, code: $('rc')?.value }); token = r.t; LS.set('.token', token); enter() } catch (x) { $('gerr').textContent = x.say || 'That did not work. Try again.'; $('p1').value = ''; b.disabled = false } }; $('p1')?.focus();
  }
  document.readyState === 'loading' ? addEventListener('DOMContentLoaded', start) : start();
})();
