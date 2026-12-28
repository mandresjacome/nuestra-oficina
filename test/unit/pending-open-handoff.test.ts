import 'fake-indexeddb/auto';
import { describe, expect, it } from 'vitest';
import { stashPendingFile, takePendingFile } from '../../lib/pending-open';

/**
 * The handoff from a start page to the editor, both halves at once.
 *
 * The invariant with teeth is that a refusal to store the File is survived.
 * Safari will not structured-clone a File or a Blob into IndexedDB -- the put
 * is accepted and the transaction then fails with a null error -- so the
 * writer falls back to the bytes. fake-indexeddb refuses a File in the same
 * way, so every test below takes that fallback. The by-reference path is the
 * one Chromium and Firefox take: entry-paths.spec.ts drives it for real.
 */
const DB_NAME = 'document-handoff';
const STORE = 'files';
const KEY = 'pending';

/** Whatever is sitting under the handoff key right now, untouched. */
const peek = (): Promise<unknown> =>
  new Promise((done, fail) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onerror = () => fail(req.error);
    req.onsuccess = () => {
      const db = req.result;
      const get = db.transaction(STORE, 'readonly').objectStore(STORE).get(KEY);
      get.onsuccess = () => {
        db.close();
        done(get.result);
      };
      get.onerror = () => {
        db.close();
        fail(get.error);
      };
    };
  });

const sample = () =>
  new File([new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x11])], '落地页交接.docx', {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    lastModified: 1_700_000_000_000,
  });

describe('start page -> editor file handoff', () => {
  it('the start page writes what the editor reads back, name and bytes intact', async () => {
    expect(await stashPendingFile(sample())).toBe(true);

    const taken = await takePendingFile();
    expect(taken).toBeInstanceOf(File);
    expect(taken!.name).toBe('落地页交接.docx');
    expect(taken!.type).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    expect(taken!.lastModified).toBe(1_700_000_000_000);
    expect([...new Uint8Array(await taken!.arrayBuffer())]).toEqual([0x50, 0x4b, 0x03, 0x04, 0x11]);
  });

  it('falls back to plain bytes when the engine will not store a File', async () => {
    expect(await stashPendingFile(sample())).toBe(true);
    const stored = await peek();
    expect(stored).not.toBeInstanceOf(Blob);
    expect(stored).toMatchObject({ name: '落地页交接.docx' });
    await takePendingFile();
  });

  it('is one-shot: a reload of `?open=local` finds nothing left', async () => {
    expect(await stashPendingFile(sample())).toBe(true);
    expect(await takePendingFile()).toBeInstanceOf(File);
    expect(await takePendingFile()).toBeNull();
  });
});
