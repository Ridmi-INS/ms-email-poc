import * as fs from 'fs';
import * as path from 'path';

const STORE_PATH = path.resolve(process.cwd(), 'subscriptions.json');

export interface StoredSubscription {
  id: string;
  folder: string;
  expirationDateTime: string;
}

export interface SubscriptionStore {
  standard: StoredSubscription[];
  rich: StoredSubscription[];
}

function readStore(): SubscriptionStore {
  if (!fs.existsSync(STORE_PATH)) {
    return { standard: [], rich: [] };
  }
  return JSON.parse(fs.readFileSync(STORE_PATH, 'utf8'));
}

function writeStore(store: SubscriptionStore): void {
  fs.writeFileSync(STORE_PATH, JSON.stringify(store, null, 2));
}

export function saveSubscription(type: 'standard' | 'rich', entry: StoredSubscription): void {
  const store = readStore();
  store[type] = store[type].filter(s => s.folder !== entry.folder);
  store[type].push(entry);
  writeStore(store);
}

export function getSubscriptions(type: 'standard' | 'rich'): StoredSubscription[] {
  return readStore()[type];
}

export function updateExpiry(id: string, expirationDateTime: string): void {
  const store = readStore();
  for (const type of ['standard', 'rich'] as const) {
    const sub = store[type].find(s => s.id === id);
    if (sub) {
      sub.expirationDateTime = expirationDateTime;
    }
  }
  writeStore(store);
}

export function getFolderBySubscriptionId(subscriptionId: string): string | undefined {
  const store = readStore();
  const all = [...store.standard, ...store.rich];
  return all.find(s => s.id === subscriptionId)?.folder;
}

export function removeSubscription(id: string): void {
  const store = readStore();
  store.standard = store.standard.filter(s => s.id !== id);
  store.rich = store.rich.filter(s => s.id !== id);
  writeStore(store);
}
