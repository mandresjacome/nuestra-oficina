/**
 * The editor's font catalog (docs/fonts.md) with this computer's fonts added.
 */
import { LOCAL_FONT_PREFIX, type LocalFace } from './index';

export type CatalogRow = [string, ...number[]];

/**
 * The names an open font answers to here. Only these give way to the real one.
 * The row of the open font itself never moves: the engine looks the font up
 * again by the name inside the file, and that has to lead back to that file.
 */
const SUBSTITUTED = new Set(
  (
    'Andale Mono,Arial,Arial Black,Calibri,Cambria,Century Gothic,Comic Sans MS,Courier New,Georgia,Impact,' +
    'Times New Roman,Trebuchet MS,Verdana,FangSong,KaiTi,Microsoft YaHei,NSimSun,SimHei,SimSun'
  ).split(','),
);

const rowOf = (family: string, slots: (number | undefined)[]): CatalogRow => {
  const [regular, italic, bold, boldItalic] = slots;
  const cells = [regular ?? bold ?? italic ?? boldItalic, italic, bold, boldItalic];
  return [family, ...cells.flatMap((position) => (position === undefined ? [-1, -1] : [position, 0]))];
};
const facesIn = (row: CatalogRow): number => [1, 3, 5, 7].filter((cell) => Number(row[cell]) >= 0).length;

/** File ids to append to `__fonts_files`, one per face and in the same order. */
export const localFiles = (faces: readonly LocalFace[]): string[] =>
  faces.map((_, index) => `${LOCAL_FONT_PREFIX}${index}`);

/**
 * `__fonts_infos` with the local families: in the place of the substitute when
 * the catalog has one, and at the end when it has nothing by that name.
 */
export function localRows(rows: CatalogRow[], faces: readonly LocalFace[], firstPosition: number): CatalogRow[] {
  const families = new Map<string, (number | undefined)[]>();
  faces.forEach(({ family, slot }, index) => {
    const slots = families.get(family) ?? [];
    slots[slot] ??= firstPosition + index;
    families.set(family, slots);
  });
  const merged = rows.map((row): CatalogRow => {
    const slots = families.get(row[0]);
    families.delete(row[0]);
    if (!slots || !SUBSTITUTED.has(row[0])) return row;
    const local = rowOf(row[0], slots);
    return facesIn(local) >= facesIn(row) ? local : row;
  });
  return [...merged, ...[...families].map(([family, slots]) => rowOf(family, slots))];
}

/** `g_fonts_selection_bin` with a record per local face. */
export function localSelection(base64: string, faces: readonly LocalFace[]): string {
  const shipped = Uint8Array.from(atob(base64), (char) => char.charCodeAt(0));
  const view = new DataView(shipped.buffer);
  const count = view.getInt32(0, true);
  let end = 4;
  for (let i = 0; i < count; i++) end += view.getInt32(end, true);

  const parts = [shipped.subarray(0, end), ...faces.map(({ record }) => record), shipped.subarray(end)];
  const out = new Uint8Array(parts.reduce((size, part) => size + part.length, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  new DataView(out.buffer).setInt32(0, count + faces.length, true);
  let binary = '';
  for (let i = 0; i < out.length; i += 0x8000) binary += String.fromCharCode(...out.subarray(i, i + 0x8000));
  return btoa(binary);
}

/** Type metrics of the picker's tiles at ratio 1, as in bin/font-thumbnails.mjs. */
const TILE = { width: 300, left: 18, baseline: 20, size: 18 };
const TILES_AT_ONCE = 20;

/**
 * The picker draws names as tiles of a picture, one per row of the catalog,
 * and stops working when there are fewer tiles than rows (GitHub #218). This
 * adds the missing ones, each name in its own font.
 */
export async function extendSprite(sprite: ArrayBuffer, rows: readonly CatalogRow[]): Promise<Blob> {
  const header = new DataView(sprite.slice(0, 12));
  const width = header.getUint32(0);
  const height = header.getUint32(4);
  const missing = rows.slice(header.getUint32(8));
  const ratio = width / TILE.width;
  const canvas = Object.assign(document.createElement('canvas'), { width, height });
  const context = canvas.getContext('2d', { willReadFrequently: true });

  const tiles: Uint8Array<ArrayBuffer>[] = [];
  for (const [index, [family]] of missing.entries()) {
    // The editor is starting meanwhile: let it work between one lot and the next.
    if (index % TILES_AT_ONCE === 0) await new Promise((resolve) => setTimeout(resolve));
    if (context) {
      context.clearRect(0, 0, width, height);
      context.font = `${TILE.size * ratio}px "${family.replace(/["\\]/g, '')}", sans-serif`;
      context.fillText(family, TILE.left * ratio, TILE.baseline * ratio);
    }
    tiles.push(
      encodeTile(context?.getImageData(0, 0, width, height).data ?? new Uint8ClampedArray(width * height * 4)),
    );
  }
  header.setUint32(8, Math.max(header.getUint32(8), rows.length));
  return new Blob([header, sprite.slice(12), ...tiles]);
}

/** A byte of coverage per pixel, except 0, which carries how many follow. */
function encodeTile(pixels: Uint8ClampedArray): Uint8Array<ArrayBuffer> {
  const out: number[] = [];
  for (let i = 3; i < pixels.length;) {
    const alpha = pixels[i]!;
    if (alpha) {
      out.push(alpha);
      i += 4;
      continue;
    }
    let run = 0;
    for (; i < pixels.length && !pixels[i] && run < 255; i += 4) run++;
    out.push(0, run);
  }
  return Uint8Array.from(out);
}
