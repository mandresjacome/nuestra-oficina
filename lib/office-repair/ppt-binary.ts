import { listCfbEntries, openCfb, readCfbStream } from 'ranuts/utils';

/** Record types of [MS-PPT] / [MS-ODRAW] this reads; everything else is skipped over. */
const DOCUMENT = 0x03e8;
const SLIDE_LIST = 0x0ff0;
const SLIDE_PERSIST = 0x03f3;
const SHAPE_CONTAINER = 0xf004;
const SHAPE = 0xf00a;
const CHILD_ANCHOR = 0xf00f;
const CLIENT_ANCHOR = 0xf010;
const COMMENT = 0x2ee0;
const COMMENT_ATOM = 0x2ee1;
const CSTRING = 0x0fba;

/** PowerPoint 97 measures in 1/576 inch; OOXML in EMU (914400 per inch). */
export const EMU_PER_MASTER_UNIT = 1587.5;

export type Box = { left: number; top: number; right: number; bottom: number };
export type LegacyComment = {
  author: string;
  initials: string;
  text: string;
  index: number;
  date: string;
  x: number;
  y: number;
};
export type LegacySlide = { id: number; anchors: Map<number, Box>; comments: LegacyComment[] };

type Rec = { type: number; instance: number; container: boolean; start: number; end: number };

function* recordsIn(view: DataView, start: number, end: number): Generator<Rec> {
  for (let at = start; at + 8 <= end;) {
    const head = view.getUint16(at, true);
    const from = at + 8;
    const to = from + view.getUint32(at + 4, true);
    if (to > end) return;
    yield {
      type: view.getUint16(at + 2, true),
      instance: head >> 4,
      container: (head & 15) === 15,
      start: from,
      end: to,
    };
    at = to;
  }
}

/** Every record below `parent` of the given type, not looking inside a match. */
function* descendants(view: DataView, parent: Rec, type: number): Generator<Rec> {
  for (const record of recordsIn(view, parent.start, parent.end)) {
    if (record.type === type) yield record;
    // 0x138B (BinaryTagDataBlob) holds records without being flagged as a container.
    else if (record.container || record.type === 0x138b) yield* descendants(view, record, type);
  }
}

const recordAt = (view: DataView, offset: number): Rec | undefined =>
  recordsIn(view, offset, view.byteLength).next().value ?? undefined;

/** Persist id -> offset, following the chain of incremental saves from the newest. */
function persistDirectory(view: DataView, newestEdit: number): { offsets: Map<number, number>; document: number } {
  const offsets = new Map<number, number>();
  const seen = new Set<number>();
  let document = 0;
  for (let edit = newestEdit; edit && !seen.has(edit) && edit + 36 <= view.byteLength;) {
    seen.add(edit);
    document ||= view.getUint32(edit + 8 + 16, true);
    const directory = recordAt(view, view.getUint32(edit + 8 + 12, true));
    for (let at = directory?.start ?? 0; directory && at + 4 <= directory.end;) {
      const head = view.getUint32(at, true);
      const first = head & 0xfffff;
      const count = head >>> 20;
      at += 4;
      for (let i = 0; i < count && at + 4 <= directory.end; i++, at += 4) {
        if (!offsets.has(first + i)) offsets.set(first + i, view.getUint32(at, true));
      }
    }
    edit = view.getUint32(edit + 8 + 8, true);
  }
  return { offsets, document };
}

const utf16 = (view: DataView, record: Rec): string =>
  new TextDecoder('utf-16le').decode(
    new Uint8Array(view.buffer, view.byteOffset + record.start, record.end - record.start),
  );

function readAnchor(view: DataView, shape: Rec): [number, Box] | null {
  let id: number | null = null;
  let box: Box | null = null;
  for (const record of recordsIn(view, shape.start, shape.end)) {
    const size = record.end - record.start;
    if (record.type === SHAPE) id = view.getUint32(record.start, true);
    else if (record.type === CLIENT_ANCHOR && size >= 8) {
      const read = (i: number) =>
        size >= 16 ? view.getInt32(record.start + i * 4, true) : view.getInt16(record.start + i * 2, true);
      box = { top: read(0), left: read(1), right: read(2), bottom: read(3) };
    } else if (record.type === CHILD_ANCHOR && size >= 16) {
      const read = (i: number) => view.getInt32(record.start + i * 4, true);
      box ??= { left: read(0), top: read(1), right: read(2), bottom: read(3) };
    }
  }
  return id !== null && box ? [id, box] : null;
}

function readComment(view: DataView, comment: Rec): LegacyComment | null {
  const text = ['', '', ''];
  let atom: Rec | null = null;
  for (const record of recordsIn(view, comment.start, comment.end)) {
    if (record.type === CSTRING && record.instance < 3) text[record.instance] = utf16(view, record);
    else if (record.type === COMMENT_ATOM && record.end - record.start >= 28) atom = record;
  }
  if (!atom) return null;
  const short = (i: number) => String(view.getUint16(atom.start + 4 + i * 2, true)).padStart(2, '0');
  return {
    author: text[0],
    text: text[1],
    initials: text[2],
    index: view.getInt32(atom.start, true),
    date: `${short(0)}-${short(1)}-${short(3)}T${short(4)}:${short(5)}:${short(6)}.${short(7).padStart(3, '0')}`,
    x: view.getInt32(atom.start + 20, true),
    y: view.getInt32(atom.start + 24, true),
  };
}

/** What x2t leaves behind when it reads a .ppt: the size of straight lines, and comments. */
export function readLegacySlides(bytes: Uint8Array): LegacySlide[] {
  const cfb = openCfb(bytes);
  if (!cfb) return [];
  const stream = (name: string): DataView | null => {
    const entry = listCfbEntries(cfb).find((candidate) => candidate.name === name);
    const data = entry && readCfbStream(cfb, entry.startSector, entry.size)?.bytes;
    return data ? new DataView(data.buffer, data.byteOffset, data.byteLength) : null;
  };
  const view = stream('PowerPoint Document');
  const user = stream('Current User');
  if (!view || !user || user.byteLength < 20) return [];

  const { offsets, document } = persistDirectory(view, user.getUint32(16, true));
  const root = recordAt(view, offsets.get(document) ?? view.byteLength);
  if (root?.type !== DOCUMENT) return [];
  const slides: LegacySlide[] = [];
  for (const list of recordsIn(view, root.start, root.end)) {
    if (list.type !== SLIDE_LIST || list.instance !== 0) continue;
    for (const atom of recordsIn(view, list.start, list.end)) {
      if (atom.type !== SLIDE_PERSIST) continue;
      const slide = recordAt(view, offsets.get(view.getUint32(atom.start, true)) ?? view.byteLength);
      if (!slide) continue;
      const anchors = new Map<number, Box>();
      for (const shape of descendants(view, slide, SHAPE_CONTAINER)) {
        const anchor = readAnchor(view, shape);
        if (anchor) anchors.set(...anchor);
      }
      const comments = [...descendants(view, slide, COMMENT)].flatMap((record) => readComment(view, record) ?? []);
      slides.push({ id: view.getUint32(atom.start + 12, true), anchors, comments });
    }
  }
  return slides;
}
