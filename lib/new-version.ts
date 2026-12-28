/**
 * Notices, in a window left open, that another version has been published.
 *
 * Opening the app online always brings the latest one, so only windows that
 * stay open need this. It tells and nothing else: reloading by itself could
 * take a half-written document with it.
 *
 * `version.txt` and the page's own mark come from bin/app-version.mjs. There
 * is no mark in development, and then nothing is ever checked.
 */
export const CHECK_EVERY_MS = 30 * 60 * 1000;

let available = false;
let watching = false;
let checkedAt = 0;
const listeners = new Set<() => void>();

const ownVersion = (): string | undefined =>
  document.querySelector<HTMLMetaElement>('meta[name="app-version"]')?.content;

async function check(): Promise<void> {
  if (available || !navigator.onLine) return;
  checkedAt = Date.now();
  try {
    const response = await fetch('/version.txt', { cache: 'no-store' });
    const latest = response.ok ? (await response.text()).trim() : '';
    if (!/^[0-9a-f]{12}$/.test(latest) || latest === ownVersion() || available) return;
    available = true;
    for (const listener of listeners) listener();
    listeners.clear();
  } catch {
    // No connection: the next check will tell.
  }
}

/** Calls back once, when there is a newer version than the one on screen. */
export function onNewVersion(listener: () => void): void {
  if (available) {
    listener();
    return;
  }
  listeners.add(listener);
  if (watching || !ownVersion()) return;
  watching = true;
  checkedAt = Date.now();
  const checkIfDue = (): void => {
    if (!document.hidden && Date.now() - checkedAt >= CHECK_EVERY_MS) void check();
  };
  document.addEventListener('visibilitychange', checkIfDue);
  window.setInterval(checkIfDue, 60_000);
  // An old window can ask for a part that is no longer published.
  window.addEventListener('vite:preloadError', () => void check());
  // Another window has just brought a newer worker.
  navigator.serviceWorker?.addEventListener('controllerchange', () => void check());
}
