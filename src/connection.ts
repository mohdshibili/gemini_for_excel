import { createStore, get, set } from 'idb-keyval';
import { modelIdSchema } from '../shared/contracts';

export type Connection = { key: string; model: string; rememberKey: boolean };
type StoredConnection = {
  model: string;
  rememberKey: boolean;
  secret?: { deviceKey: CryptoKey; iv: Uint8Array<ArrayBuffer>; ciphertext: ArrayBuffer };
};

// Scoped to this add-in's origin and the current Excel or browser storage profile.
const store = createStore('gemini-for-excel', 'settings');
const record = 'connection';

export async function loadConnection(): Promise<Connection | undefined> {
  const saved = await get<StoredConnection>(record, store);
  if (saved === undefined) return undefined;
  const model = modelIdSchema.parse(saved.model);
  let key = '';
  if (saved.rememberKey && saved.secret) {
    const { deviceKey, iv, ciphertext } = saved.secret;
    const plaintext = await crypto.subtle.decrypt({ name: 'AES-GCM', iv }, deviceKey, ciphertext);
    key = new TextDecoder().decode(plaintext);
  }
  return { key, model, rememberKey: saved.rememberKey === true };
}

export async function storeConnection({ key, model, rememberKey }: Connection): Promise<void> {
  const saved: StoredConnection = { model, rememberKey };
  if (rememberKey && key) {
    const deviceKey = await crypto.subtle.generateKey({ name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const ciphertext = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, deviceKey, new TextEncoder().encode(key));
    saved.secret = { deviceKey, iv, ciphertext };
  }
  // Replace the whole record atomically; clearing the key also removes its encryption key.
  await set(record, saved, store);
}
