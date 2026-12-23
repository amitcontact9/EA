// App lock: a PIN, and Face ID / Touch ID / Windows Hello where the device offers it.
// It is set on each device separately and never leaves the device. It keeps out someone who picks up
// your unlocked phone or laptop; it does not encrypt the copy stored in the browser.
const enc = new TextEncoder();
const b64 = (u) => btoa(String.fromCharCode(...new Uint8Array(u)));
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

export async function hashPin(pin, salt) {
  const key = await crypto.subtle.importKey('raw', enc.encode(pin), 'PBKDF2', false, ['deriveBits']);
  return b64(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: 200000 }, key, 256));
}
export const validPin = (pin) => /^\d{4,8}$/.test(pin);

export class AppLock {
  constructor(secrets) { this.s = secrets; } // secrets(key) reads, secrets(key, value) writes, value null deletes
  async settings() { return (await this.s('lock')) || null; }
  async enabled() { return !!(await this.settings()); }
  async setPin(pin) {
    if (!validPin(pin)) throw new Error('Use 4 to 8 digits');
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const old = (await this.settings()) || {};
    await this.s('lock', { ...old, salt: b64(salt), hash: await hashPin(pin, salt), fails: 0, waitUntil: 0 });
  }
  async checkPin(pin) {
    const st = await this.settings(); if (!st) return { ok: true };
    if (Date.now() < (st.waitUntil || 0)) return { ok: false, wait: Math.ceil((st.waitUntil - Date.now()) / 1000) };
    const ok = (await hashPin(pin, unb64(st.salt))) === st.hash;
    const fails = ok ? 0 : (st.fails || 0) + 1;
    // after 5 wrong tries, wait 30 seconds, doubling each further wrong try (up to an hour)
    const waitUntil = fails >= 5 ? Date.now() + Math.min(3600, 30 * 2 ** (fails - 5)) * 1000 : 0;
    await this.s('lock', { ...st, fails, waitUntil });
    return ok ? { ok: true } : { ok: false, fails, wait: waitUntil ? Math.ceil((waitUntil - Date.now()) / 1000) : 0 };
  }
  async turnOff() { await this.s('lock', null); }

  static async bioAvailable() {
    try { return !!(globalThis.PublicKeyCredential && await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable()); } catch { return false; }
  }
  async enrollBio() {
    const cred = await navigator.credentials.create({ publicKey: {
      challenge: crypto.getRandomValues(new Uint8Array(32)), rp: { name: 'Chief of Staff' },
      user: { id: crypto.getRandomValues(new Uint8Array(16)), name: 'Chief of Staff app lock', displayName: 'Chief of Staff app lock' },
      pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
      authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } });
    const st = await this.settings(); if (!st) throw new Error('Set a PIN first');
    await this.s('lock', { ...st, bio: b64(cred.rawId) });
  }
  async removeBio() { const st = await this.settings(); if (st) { delete st.bio; await this.s('lock', st); } }
  async verifyBio() {
    const st = await this.settings(); if (!st?.bio) return false;
    const a = await navigator.credentials.get({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)),
      allowCredentials: [{ type: 'public-key', id: unb64(st.bio) }], userVerification: 'required', timeout: 60000 } });
    const flags = new Uint8Array(a.response.authenticatorData)[32];
    return !!(flags & 0x04); // the device confirmed it was you (face, finger or device PIN)
  }
}
