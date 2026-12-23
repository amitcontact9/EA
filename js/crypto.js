// Fingerprints (SHA-256) and passphrase encryption (PBKDF2 + AES-256-GCM) with the Web Crypto API.
const subtle = globalThis.crypto.subtle;
const MAGIC = new TextEncoder().encode('COSENC1');
export const PBKDF2_ITERATIONS = 310000;

export async function sha256Hex(bytes) {
  const h = new Uint8Array(await subtle.digest('SHA-256', bytes));
  return [...h].map((b) => b.toString(16).padStart(2, '0')).join('');
}

async function keyFrom(passphrase, salt) {
  const base = await subtle.importKey('raw', new TextEncoder().encode(passphrase), 'PBKDF2', false, ['deriveKey']);
  return subtle.deriveKey({ name: 'PBKDF2', salt, iterations: PBKDF2_ITERATIONS, hash: 'SHA-256' },
    base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

/** bytes -> "COSENC1" | salt(16) | iv(12) | AES-GCM ciphertext */
export async function encryptBytes(bytes, passphrase) {
  if (!passphrase || passphrase.length < 10) throw new Error('Backup passphrase must be at least 10 characters');
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await keyFrom(passphrase, salt);
  const ct = new Uint8Array(await subtle.encrypt({ name: 'AES-GCM', iv }, key, bytes));
  const out = new Uint8Array(MAGIC.length + 28 + ct.length);
  out.set(MAGIC, 0); out.set(salt, MAGIC.length); out.set(iv, MAGIC.length + 16); out.set(ct, MAGIC.length + 28);
  return out;
}

export function isEncrypted(bytes) {
  return bytes.length > MAGIC.length && MAGIC.every((b, i) => bytes[i] === b);
}

export async function decryptBytes(bytes, passphrase) {
  if (!isEncrypted(bytes)) throw new Error('This is not an encrypted Chief of Staff backup');
  const salt = bytes.subarray(MAGIC.length, MAGIC.length + 16);
  const iv = bytes.subarray(MAGIC.length + 16, MAGIC.length + 28);
  const key = await keyFrom(passphrase, salt);
  try {
    return new Uint8Array(await subtle.decrypt({ name: 'AES-GCM', iv }, key, bytes.subarray(MAGIC.length + 28)));
  } catch {
    throw new Error('Wrong passphrase, or the backup file is damaged');
  }
}
