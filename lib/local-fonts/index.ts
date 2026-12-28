/**
 * The fonts installed on this computer, offered to the editor.
 *
 * A document only looks as its author left it with the author's fonts, and the
 * ones that come with Office cannot be published here. Chromium can lend a
 * page the installed ones once the user agrees (Local Font Access). Nothing is
 * uploaded: the bytes go from the disk to the editor in this same page.
 *
 * What the editor needs before it starts is only the list (guard 24), so that
 * is what is kept between visits. A font itself is read when a document first
 * asks for it.
 */
import { DOCUMENT_TYPE_MAP } from '@ranuts/shared/document-utils';
import { getDocmentObj } from '@ranuts/shared/store';
import { describeFace, extractFace, type FaceDescription } from './sfnt';

export interface LocalFace extends FaceDescription {
  postscriptName: string;
}

interface FontData {
  postscriptName: string;
  fullName: string;
  blob(): Promise<Blob>;
}

type FontsHost = Window & {
  queryLocalFonts?: (options?: { postscriptNames?: string[] }) => Promise<FontData[]>;
};

export type LocalFontsState = 'unsupported' | 'ask' | 'on' | 'blocked';

/** Address of a local face inside the editor's font folder: `local-<n>`. */
export const LOCAL_FONT_PREFIX = 'local-';

const DB_NAME = 'local-fonts';
const STORE = 'index';
const XOR_KEY = [160, 102, 214, 32, 20, 150, 71, 250, 149, 105, 184, 80, 176, 65, 73, 72];
/** Symbol fonts are drawn from tables of the editor's own, not by name alone. */
export const KEEP_OURS = /^(?:symbol|webdings|wingdings(?: [23])?|marlett|ascw3)$/i;
const AT_ONCE = 8;

type SavedIndex = { faces: LocalFace[]; seen: string[] };

let faces: LocalFace[] = [];
const urls = new Map<number, Promise<string>>();

const host = (): FontsHost => window as FontsHost;

export async function localFontsState(): Promise<LocalFontsState> {
  if (typeof host().queryLocalFonts !== 'function') return 'unsupported';
  try {
    const { state } = await navigator.permissions.query({ name: 'local-fonts' as PermissionName });
    return state === 'granted' ? 'on' : state === 'denied' ? 'blocked' : 'ask';
  } catch {
    return 'ask';
  }
}

function database(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => void request.result.createObjectStore(STORE);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function savedIndex(write?: SavedIndex): Promise<SavedIndex | undefined> {
  try {
    const db = await database();
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE, write ? 'readwrite' : 'readonly');
        const store = tx.objectStore(STORE);
        const request = write ? store.put(write, 'faces') : store.get('faces');
        tx.oncomplete = () => resolve(write ?? (request.result as SavedIndex | undefined));
        tx.onerror = tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  } catch {
    // Without a database the list is read again on every visit.
    return write;
  }
}

/** List what is installed, reading only the fonts not seen before. */
async function buildIndex(known?: SavedIndex): Promise<SavedIndex> {
  const installed = (await host().queryLocalFonts?.()) ?? [];
  const seen = installed.map(({ postscriptName }) => postscriptName);
  const before = new Set(known?.seen);
  const now = new Set(seen);
  const list = (known?.faces ?? []).filter(({ postscriptName }) => now.has(postscriptName));
  const pending = installed.filter(({ postscriptName }) => !before.has(postscriptName));
  if (known && !pending.length && list.length === known.faces.length) return known;

  const worker = async (): Promise<void> => {
    for (let font = pending.pop(); font; font = pending.pop()) {
      try {
        const { postscriptName } = font;
        const face = await describeFace(await font.blob(), postscriptName);
        if (face && !KEEP_OURS.test(face.family)) list.push({ ...face, postscriptName });
      } catch {
        // A font that cannot be read is one the editor does without.
      }
    }
  };
  await Promise.all(Array.from({ length: AT_ONCE }, worker));
  list.sort((a, b) => a.family.localeCompare(b.family) || a.slot - b.slot);
  const index = { faces: list, seen };
  await savedIndex(index);
  return index;
}

/**
 * Have the list ready for the next editor. Never asks the user anything, and
 * costs nothing until they have turned this on.
 */
export async function prepareLocalFonts(): Promise<void> {
  if ((await localFontsState()) !== 'on') {
    faces = [];
    return;
  }
  if (faces.length) return;
  const known = await savedIndex();
  // An installed or removed font is picked up for the document after this one.
  if (known) {
    faces = known.faces;
    void buildIndex(known).catch(() => undefined);
    return;
  }
  faces = (await buildIndex().catch(() => undefined))?.faces ?? [];
}

/** Ask for the fonts. Has to be called from a click. */
export async function turnOnLocalFonts(): Promise<boolean> {
  try {
    await host().queryLocalFonts?.();
  } catch {
    return false;
  }
  // Turning the request down is reported as an empty list, not as an error.
  if ((await localFontsState()) !== 'on') return false;
  await prepareLocalFonts();
  return faces.length > 0;
}

/** The Office program the document on screen would be compared with. */
export function officeProgram(): string {
  const extension = getDocmentObj().fileName.split('.').pop()?.toLowerCase() ?? '';
  return { cell: 'Excel', slide: 'PowerPoint' }[DOCUMENT_TYPE_MAP[extension] as string] ?? 'Word';
}

export function localFaces(): readonly LocalFace[] {
  return faces;
}

/** The number in `…/fonts/local-12`, or -1 for any other address. */
export function localFaceAt(url: string): number {
  const match = /\/fonts\/local-(\d+)$/.exec(url);
  return match ? Number(match[1]) : -1;
}

/**
 * Address of a face, encoded as the ones in public/fonts are (docs/fonts.md),
 * so the editor and the converter read it like any other.
 */
export function localFaceUrl(index: number): Promise<string> {
  const known = urls.get(index);
  if (known) return known;
  const load = async (): Promise<string> => {
    const face = faces[index];
    const found = face && (await host().queryLocalFonts?.({ postscriptNames: [face.postscriptName] }))?.[0];
    if (!found) throw new Error(`Local font ${index} is gone`);
    const bytes = extractFace(await (await found.blob()).arrayBuffer(), face.offset);
    for (let i = 0; i < 32; i++) bytes[i] ^= XOR_KEY[i % XOR_KEY.length];
    return URL.createObjectURL(new Blob([bytes], { type: 'font/ttf' }));
  };
  const url = load();
  urls.set(index, url);
  url.catch(() => urls.delete(index));
  return url;
}

/**
 * Whether the computer has a font, without asking for the list: text set in
 * it is measured against the same text in two others.
 */
export function isInstalled(family: string): boolean {
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return false;
  const width = (font: string): number => {
    context.font = `72px ${font}`;
    return context.measureText('mmmMWl10iOQ@&áñ').width;
  };
  const quoted = `"${family.replace(/["\\]/g, '')}"`;
  // Either of the two may be the very font asked about.
  return ['monospace', 'serif'].some((other) => width(`${quoted}, ${other}`) !== width(other));
}
