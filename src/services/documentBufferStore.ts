/**
 * Stores binary document buffers (e.g., PDF bytes) and lazy module serializers
 * outside React/Zustand state so large files and heavy libraries stay decoupled
 * from the main startup bundle and can be released immediately on tab close.
 */

export type TabSerializer = () => Promise<Uint8Array>;

const tabBuffers = new Map<string, Uint8Array>();
const tabSerializers = new Map<string, TabSerializer>();
const browserFileBuffers = new Map<string, Uint8Array>();

export function getTabBuffer(tabId: string): Uint8Array | undefined {
  return tabBuffers.get(tabId);
}

export function setTabBuffer(tabId: string, bytes: Uint8Array): void {
  tabBuffers.set(tabId, bytes);
}

export function deleteTabBuffer(tabId: string): void {
  tabBuffers.delete(tabId);
  tabSerializers.delete(tabId);
}

export function registerTabSerializer(tabId: string, fn: TabSerializer): void {
  tabSerializers.set(tabId, fn);
}

export function unregisterTabSerializer(tabId: string): void {
  tabSerializers.delete(tabId);
}

export async function serializeTab(tabId: string): Promise<Uint8Array | null> {
  const fn = tabSerializers.get(tabId);
  if (!fn) return null;
  return fn();
}

export function setBrowserFileBytes(key: string, bytes: Uint8Array): void {
  browserFileBuffers.set(key, bytes);
}

export function getBrowserFileBytes(key: string): Uint8Array | undefined {
  return browserFileBuffers.get(key);
}

export function clearBrowserFileBytes(key: string): void {
  browserFileBuffers.delete(key);
}
