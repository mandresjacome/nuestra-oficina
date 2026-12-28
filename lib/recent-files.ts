/**
 * The files opened or saved from here, for the recent lists on the start pages
 * and in the editor's File menu.
 *
 * What is kept is the browser's own reference to the file, never its contents,
 * so opening one again reads whatever is on the disk by then. Only Chromium
 * hands those references out; elsewhere the lists show the automatic copies
 * alone.
 *
 * A database of its own: the history one expires what it holds after a week,
 * and is opened at a fixed version by pages that may still be running an older
 * build.
 */
import { APPS } from '../office-home/apps.mjs';
import { extensionOf, listDocs } from './history/store';
import { hasUnsavedWork } from './history/types';

const DB_NAME = 'recent-files';
const STORE = 'files';
/** How many references are kept, all programs together. */
export const MAX_RECENT_FILES = 30;

type RecentHandle = FileSystemFileHandle & {
  requestPermission?: (descriptor: { mode: 'read' }) => Promise<PermissionState>;
};

export interface RecentFile {
  id: number;
  name: string;
  openedAt: number;
  handle: RecentHandle;
}

/** One line of a recent list. */
export interface RecentEntry {
  /** `file`: on the disk. `copy`: an automatic copy only this browser has. */
  kind: 'file' | 'copy';
  id: string;
  name: string;
  /** Folder of the program that opens it, as in office-home/apps.mjs. */
  program: string;
  at: number;
}

export type RecentRead = { file: File; handle: FileSystemFileHandle } | 'missing' | 'denied';

export const programOf = (name: string) => APPS.find(({ opens }) => opens.includes(extensionOf(name)));

function open(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      request.result.createObjectStore(STORE, { keyPath: 'id', autoIncrement: true });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

/** Resolves once committed. Rejects when there is no usable database. */
async function run<T>(mode: IDBTransactionMode, work: (store: IDBObjectStore) => IDBRequest<T> | void): Promise<T> {
  const db = await open();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const request = work(tx.objectStore(STORE));
      tx.oncomplete = () => resolve(request?.result as T);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

/** Newest first. Empty rather than failing: a list is never worth an error. */
export async function listRecentFiles(): Promise<RecentFile[]> {
  try {
    const files = await run<RecentFile[]>('readonly', (store) => store.getAll());
    return files.sort((a, b) => b.openedAt - a.openedAt || b.id - a.id);
  } catch {
    return [];
  }
}

export async function forgetRecentFile(id: number): Promise<void> {
  try {
    await run('readwrite', (store) => void store.delete(id));
  } catch {
    /* nothing to forget */
  }
}

/** Put a file at the top of the list, replacing the line it already had. */
export async function rememberRecentFile(handle: FileSystemFileHandle | undefined): Promise<void> {
  if (!handle) return;
  try {
    if (!programOf(handle.name)) return;
    const known = await listRecentFiles();
    const same = await Promise.all(known.map((entry) => entry.handle.isSameEntry(handle).catch(() => false)));
    const others = known.filter((_, index) => !same[index]);
    const dropped = [...known.filter((_, index) => same[index]), ...others.slice(MAX_RECENT_FILES - 1)];
    await run('readwrite', (store) => {
      for (const { id } of dropped) store.delete(id);
      store.add({ name: handle.name, openedAt: Date.now(), handle });
    });
  } catch {
    // The file still opens; it is only missing from the list.
  }
}

/** The file as it is on the disk now. Has to be called from a click: the browser may ask. */
export async function readRecentFile(id: number): Promise<RecentRead> {
  const entry = (await listRecentFiles()).find((file) => file.id === id);
  if (!entry) return 'missing';
  const { handle } = entry;
  try {
    const permission = (await handle.requestPermission?.({ mode: 'read' })) ?? 'granted';
    if (permission !== 'granted') return 'denied';
    return { file: await handle.getFile(), handle };
  } catch (error) {
    if ((error as { name?: string })?.name !== 'NotFoundError') return 'denied';
    await forgetRecentFile(id);
    return 'missing';
  }
}

/**
 * Files and automatic copies in one list, newest first.
 *
 * A copy that also reached the disk is the same thing as its file, so it only
 * gets a line when the file is not listed. One with work the disk never got
 * always does: it is the only place that work exists.
 */
export async function listRecent(
  options: { program?: string; exceptCopy?: string | null } = {},
): Promise<RecentEntry[]> {
  const [files, { items }] = await Promise.all([listRecentFiles(), listDocs({ pageSize: 200 })]);
  const listed = new Set(files.map(({ name }) => name.toLowerCase()));
  const entries: Omit<RecentEntry, 'program'>[] = [
    ...files.map(({ id, name, openedAt }) => ({ kind: 'file' as const, id: String(id), name, at: openedAt })),
    ...items
      .filter((doc) => doc.id !== options.exceptCopy && (hasUnsavedWork(doc) || !listed.has(doc.titleLower)))
      .map((doc) => ({ kind: 'copy' as const, id: doc.id, name: doc.title, at: doc.updatedAt })),
  ];
  return entries
    .flatMap((entry) => {
      const program = programOf(entry.name)?.path;
      return program && (!options.program || program === options.program) ? [{ ...entry, program }] : [];
    })
    .sort((a, b) => b.at - a.at);
}
