/* Облік виробів: сховище на телефоні (IndexedDB), автокопії, PIN і біометрія. Нічого не надсилає в мережу. */
(function (root) {
  'use strict';
  const KEEP = 10;
  let db = null;
  const wrap = q => new Promise((ok, no) => { q.onsuccess = () => ok(q.result); q.onerror = () => no(q.error); });

  function open() {
    return new Promise((ok, no) => {
      const q = indexedDB.open('oblik-vyrobiv', 1);
      q.onupgradeneeded = () => q.result.createObjectStore('kv');
      q.onsuccess = () => { db = q.result; db.onversionchange = () => { db.close(); db = null; }; ok(); };
      q.onerror = () => no(q.error);
      q.onblocked = () => no(new Error('blocked'));
    });
  }
  /* iOS інколи закриває базу у фоні: відкриваємо знову й повторюємо один раз */
  async function run(mode, work) {
    for (let n = 0; ; n++) {
      try {
        if (!db) await open();
        const tx = db.transaction('kv', mode, mode === 'readwrite' ? { durability: 'strict' } : undefined);
        const done = new Promise((ok, no) => { tx.oncomplete = ok; tx.onerror = () => no(tx.error); tx.onabort = () => no(tx.error || new Error('abort')); });
        done.catch(() => {});
        const res = await work(tx.objectStore('kv'), tx);
        await done;
        return res;
      } catch (e) {
        if (n || !(e && (e.name === 'InvalidStateError' || e.name === 'UnknownError'))) throw e;
        db = null;
      }
    }
  }
  const get = k => run('readonly', s => wrap(s.get(k)));
  const put = (k, v) => run('readwrite', s => wrap(s.put(v, k)));
  const del = k => run('readwrite', s => wrap(s.delete(k)));

  /* Запис і перевірка версії в одній транзакції: або збережено все, або нічого */
  function save(next, prevRev, forceSnap) {
    return run('readwrite', async (s, tx) => {
      const old = await wrap(s.get('state'));
      if (old && old.rev !== prevRev) { const e = new Error('conflict'); e.code = 'conflict'; tx.abort(); throw e; }
      if (old) {
        const keys = (await wrap(s.getAllKeys())).filter(k => String(k).startsWith('snap:')).sort();
        const day = root.Core.today();
        const last = keys[keys.length - 1];
        if (Object.keys(old.days).length && (forceSnap || !last || last.slice(5, 15) !== day)) {
          s.put(old, `snap:${day}T${String(Date.now())}`);
          keys.slice(0, Math.max(0, keys.length + 1 - KEEP)).forEach(k => s.delete(k));
        }
      }
      s.put(next, 'state');
    });
  }
  const snaps = () => run('readonly', async s => {
    const keys = (await wrap(s.getAllKeys())).filter(k => String(k).startsWith('snap:')).sort().reverse();
    return Promise.all(keys.map(async k => ({ key: k, state: await wrap(s.get(k)) })));
  });
  const wipe = () => run('readwrite', s => wrap(s.clear()));

  /* PIN: зберігається лише хеш із випадковою сіллю */
  const b64 = b => btoa(String.fromCharCode(...new Uint8Array(b)));
  const un64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
  async function hash(pin, salt, iter) {
    const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(pin), 'PBKDF2', false, ['deriveBits']);
    return b64(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: iter }, k, 256));
  }
  async function setPin(pin) {
    const salt = crypto.getRandomValues(new Uint8Array(16)), iter = 250000;
    const old = await get('lock');
    await put('lock', { salt: b64(salt), iter, len: pin.length, hash: await hash(pin, salt, iter), cred: old ? old.cred : null, fails: 0, until: 0 });
  }
  async function tryPin(pin) {
    const l = await get('lock');
    if (!l) return { ok: true };
    const now = Date.now();
    if (l.until > now) return { ok: false, wait: Math.ceil((l.until - now) / 1000) };
    const ok = await hash(pin, un64(l.salt), l.iter) === l.hash;
    l.fails = ok ? 0 : l.fails + 1;
    l.until = !ok && l.fails >= 5 ? now + Math.min(3600, 30 * 2 ** (l.fails - 5)) * 1000 : 0;
    await put('lock', l);
    return { ok, wait: l.until ? Math.ceil((l.until - now) / 1000) : 0 };
  }
  const canBio = async () => { try { return !!(root.isSecureContext && root.PublicKeyCredential && await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable()); } catch (e) { return false; } };
  const rnd = n => crypto.getRandomValues(new Uint8Array(n));
  async function addBio() {
    const c = await navigator.credentials.create({ publicKey: {
      challenge: rnd(32), rp: { name: 'Облік виробів' }, user: { id: rnd(16), name: 'Облік виробів', displayName: 'Облік виробів' },
      pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
      authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } });
    const l = await get('lock'); l.cred = b64(c.rawId); await put('lock', l);
  }
  async function useBio(cred) {
    const a = await navigator.credentials.get({ publicKey: { challenge: rnd(32), allowCredentials: [{ type: 'public-key', id: un64(cred), transports: ['internal'] }], userVerification: 'required', timeout: 60000 } });
    return !!a && (new Uint8Array(a.response.authenticatorData)[32] & 4) === 4; // особу перевірено телефоном
  }
  root.Store = { get, put, del, save, snaps, wipe, setPin, tryPin, canBio, addBio, useBio };
})(self);
