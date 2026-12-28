/**
 * What the editor's font catalog needs to know about a font file, read
 * straight from the file.
 *
 * The record is the one bin/lib/selection-bin.mjs describes; that module
 * writes it at build time for the fonts we ship, this one in the browser for
 * the ones already installed. test/unit/local-fonts.test.ts holds them equal.
 */

/** Position in a catalog row: regular, italic, bold, bold italic. */
export type FaceSlot = 0 | 1 | 2 | 3;

export interface FaceDescription {
  /** The family as Word groups it: at most four faces to a name. */
  family: string;
  slot: FaceSlot;
  /** Where the face starts in a collection; 0 for a file with one font. */
  offset: number;
  /** Its entry in the index the editor's font matcher reads. */
  record: Uint8Array;
}

type Table = { offset: number; length: number };

const COLLECTION = 0x74746366; // 'ttcf'
const TRUETYPE = [0x00010000, 0x74727565]; // 1.0, 'true'

async function read(blob: Blob, offset: number, length: number): Promise<DataView> {
  return new DataView(await blob.slice(offset, offset + length).arrayBuffer());
}

function tag(view: DataView, at: number): string {
  return String.fromCharCode(view.getUint8(at), view.getUint8(at + 1), view.getUint8(at + 2), view.getUint8(at + 3));
}

async function directory(blob: Blob, offset: number): Promise<Map<string, Table> | null> {
  const header = await read(blob, offset, 12);
  // Outlines of the other kind come out blank in an exported PDF, so a
  // document is better off with the substitute it already gets.
  if (!TRUETYPE.includes(header.getUint32(0))) return null;
  const count = header.getUint16(4);
  const entries = await read(blob, offset + 12, count * 16);
  const tables = new Map<string, Table>();
  for (let i = 0; i < count; i++) {
    tables.set(tag(entries, i * 16), {
      offset: entries.getUint32(i * 16 + 8),
      length: entries.getUint32(i * 16 + 12),
    });
  }
  return tables;
}

/** The font engine's own order: Windows English, any Windows, Unicode, Mac. */
function names(view: DataView): Map<number, string> {
  const strings = view.getUint16(4);
  const best = new Map<number, { rank: number; value: string }>();
  for (let i = 0; i < view.getUint16(2); i++) {
    const at = 6 + i * 12;
    const platform = view.getUint16(at);
    const encoding = view.getUint16(at + 2);
    const language = view.getUint16(at + 4);
    const id = view.getUint16(at + 6);
    if (id !== 1 && id !== 6) continue;
    const windows = platform === 3;
    const english = language === 0x409;
    const rank = windows ? (english ? (encoding === 1 ? 0 : 1) : 2) : platform === 0 ? 3 : language === 0 ? 4 : 5;
    if (rank >= (best.get(id)?.rank ?? 6)) continue;
    const start = strings + view.getUint16(at + 10);
    const length = view.getUint16(at + 8);
    if (start + length > view.byteLength) continue;
    let value = '';
    const step = platform === 1 ? 1 : 2;
    for (let p = start; p + step <= start + length; p += step) {
      value += String.fromCharCode(step === 1 ? view.getUint8(p) : view.getUint16(p));
    }
    best.set(id, { rank, value });
  }
  return new Map([...best].map(([id, { value }]) => [id, value]));
}

function buildRecord(family: string, head: DataView, os2: DataView, post: DataView | null): [Uint8Array, FaceSlot] {
  const macStyle = head.getUint16(44);
  const selection = os2.getUint16(62);
  const italic = selection & 1 || macStyle & 2 ? 1 : 0;
  const bold = selection & 32 || macStyle & 1 ? 1 : 0;
  const version = os2.getUint16(0);
  const unitsPerEm = head.getUint16(18);
  // Integer division, as in the records the vendor ships.
  const scale = (value: number) => Math.trunc((value * 1000) / unitsPerEm) & 0xffff;

  const name = new TextEncoder().encode(family);
  const bytes = new Uint8Array(4 + 4 + name.length + 4 + 4 + 16 + 4 + 10 + 24 + 22);
  const out = new DataView(bytes.buffer);
  let at = 0;
  const int32 = (value: number) => {
    out.setInt32(at, value, true);
    at += 4;
  };
  const uint32 = (value: number) => {
    out.setUint32(at, value, true);
    at += 4;
  };
  const uint16 = (value: number) => {
    out.setUint16(at, value & 0xffff, true);
    at += 2;
  };
  int32(bytes.length);
  int32(name.length);
  bytes.set(name, at);
  at += name.length;
  int32(0); // other names
  int32(0); // path on the packaging host
  int32(0); // face index: the editor is always handed a file with one font
  int32(italic);
  int32(bold);
  int32(post && post.getUint32(12) !== 0 ? 1 : 0);
  int32(10);
  for (let i = 0; i < 10; i++) bytes[at++] = os2.getUint8(32 + i);
  for (let i = 0; i < 4; i++) uint32(os2.getUint32(42 + i * 4));
  uint32(version >= 1 ? os2.getUint32(78) : 0);
  uint32(version >= 1 ? os2.getUint32(82) : 0);
  uint16(os2.getUint16(4)); // weight
  uint16(os2.getUint16(6)); // width
  uint16(os2.getUint16(30)); // family class
  uint16(1); // TrueType
  uint16(scale(os2.getInt16(2)));
  uint16(scale(os2.getInt16(68)));
  uint16(scale(os2.getInt16(70)));
  uint16(scale(os2.getInt16(72)));
  uint16(version >= 2 ? scale(os2.getInt16(86)) : 0);
  uint16(version >= 2 ? scale(os2.getInt16(88)) : 0);
  uint16(os2.getUint16(8)); // embedding
  return [bytes, (bold * 2 + italic) as FaceSlot];
}

/** Describe the face called `postscriptName`, or null when the editor cannot use it. */
export async function describeFace(blob: Blob, postscriptName: string): Promise<FaceDescription | null> {
  const header = await read(blob, 0, 12);
  let offsets = [0];
  if (header.getUint32(0) === COLLECTION) {
    const count = header.getUint32(8);
    const list = await read(blob, 12, count * 4);
    offsets = Array.from({ length: count }, (_, i) => list.getUint32(i * 4));
  }
  for (const offset of offsets) {
    const tables = await directory(blob, offset);
    const table = (key: string) => {
      const entry = tables?.get(key);
      return entry ? read(blob, entry.offset, entry.length) : null;
    };
    const [name, head, os2, post] = await Promise.all([table('name'), table('head'), table('OS/2'), table('post')]);
    if (!name || !head || !os2 || os2.byteLength < 78) continue;
    const found = names(name);
    // The instances of a variable font share one file, and only the one the
    // file is named after is what the editor would draw.
    if (found.get(6) !== postscriptName) continue;
    const family = found.get(1);
    if (!family) return null;
    const [record, slot] = buildRecord(family, head, os2, post);
    return { family, slot, offset, record };
  }
  return null;
}

/** One face as a file of its own: what the editor's font engine opens. */
export function extractFace(file: ArrayBuffer, offset: number): Uint8Array<ArrayBuffer> {
  const source = new Uint8Array(file);
  if (new DataView(file).getUint32(0) !== COLLECTION) return source;
  const view = new DataView(file, offset);
  const count = view.getUint16(4);
  const start = 12 + count * 16;
  let size = start;
  for (let i = 0; i < count; i++) size += (view.getUint32(12 + i * 16 + 12) + 3) & ~3;
  const out = new Uint8Array(size);
  out.set(source.subarray(offset, offset + start));
  const target = new DataView(out.buffer);
  let at = start;
  for (let i = 0; i < count; i++) {
    const entry = 12 + i * 16;
    const from = view.getUint32(entry + 8);
    const length = view.getUint32(entry + 12);
    out.set(source.subarray(from, from + length), at);
    target.setUint32(entry + 8, at);
    at += (length + 3) & ~3;
  }
  return out;
}
