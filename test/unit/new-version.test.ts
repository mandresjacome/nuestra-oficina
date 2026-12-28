import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const OWN = 'aaaaaaaaaaaa';

/** A window that has been open for `minutes`, with `published` on the server. */
async function openWindow(published: () => Promise<Response>, mark: string | null = OWN) {
  vi.resetModules();
  document.head.innerHTML = mark ? `<meta name="app-version" content="${mark}" />` : '';
  const fetch = vi.fn(published);
  vi.stubGlobal('fetch', fetch);
  const { CHECK_EVERY_MS, onNewVersion } = await import('../../lib/new-version');
  const ring = vi.fn();
  onNewVersion(ring);
  return { fetch, ring, onNewVersion, halfAnHour: () => vi.advanceTimersByTimeAsync(CHECK_EVERY_MS + 60_000) };
}

describe('the new version bell', () => {
  beforeEach(() => void vi.useFakeTimers());
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
    document.head.innerHTML = '';
  });

  it('rings once for another version, and stops asking', async () => {
    const { fetch, ring, onNewVersion, halfAnHour } = await openWindow(async () => new Response('bbbbbbbbbbbb\n'));
    expect(fetch).not.toHaveBeenCalled();
    await halfAnHour();
    expect(ring).toHaveBeenCalledTimes(1);
    await halfAnHour();
    expect(fetch).toHaveBeenCalledTimes(1);
    // An editor opened afterwards in the same window hears about it too.
    const late = vi.fn();
    onNewVersion(late);
    expect(late).toHaveBeenCalledTimes(1);
  });

  it.each([
    ['the same version', async () => new Response(`${OWN}\n`)],
    ['a page instead of the file', async () => new Response('<!doctype html>')],
    ['a server error', async () => new Response('bbbbbbbbbbbb', { status: 500 })],
    ['no connection', async () => Promise.reject(new TypeError('offline'))],
  ])('stays quiet with %s, and asks again later', async (_, published) => {
    const { fetch, ring, halfAnHour } = await openWindow(published);
    await halfAnHour();
    await halfAnHour();
    expect(ring).not.toHaveBeenCalled();
    expect(fetch.mock.calls.length).toBeGreaterThan(1);
  });

  it('never asks from a page without a version', async () => {
    const { fetch, halfAnHour } = await openWindow(async () => new Response('bbbbbbbbbbbb'), null);
    await halfAnHour();
    expect(fetch).not.toHaveBeenCalled();
  });
});
