import { Blob as NodeBlob } from 'node:buffer';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { buildRecord, decode, encode } from '../../bin/lib/selection-bin.mjs';
import { readNames, xorPrefix } from '../../bin/lib/sfnt.mjs';
import { localFaceAt, type LocalFace } from '../../lib/local-fonts';
import { type CatalogRow, extendSprite, localFiles, localRows, localSelection } from '../../lib/local-fonts/catalog';
import { describeFace, extractFace } from '../../lib/local-fonts/sfnt';

const ROOT = resolve(__dirname, '../..');
const catalog = {} as { __fonts_files: string[]; __fonts_infos: CatalogRow[]; g_fonts_selection_bin: string };
new Function('window', readFileSync(resolve(ROOT, 'public/sdkjs/common/AllFonts.js'), 'utf8'))(catalog);
const { __fonts_files: files, __fonts_infos: rows, g_fonts_selection_bin: selection } = catalog;

const faceFile = (slot: string): Buffer => xorPrefix(readFileSync(resolve(ROOT, 'public/fonts', slot)));
const blobOf = (bytes: Uint8Array) => new NodeBlob([Uint8Array.from(bytes)]) as unknown as Blob;
const rowNamed = (family: string, list = rows) => list.find(([name]) => name === family)!;
const local = (family: string, slot: LocalFace['slot'], record = new Uint8Array()): LocalFace => ({
  family,
  slot,
  record,
  offset: 0,
  postscriptName: `${family}-${slot}`,
});

/** Two fonts in one file, sharing nothing. */
function collection(...fonts: Buffer[]): Buffer {
  const header = Buffer.alloc(12 + fonts.length * 4);
  header.write('ttcf');
  header.writeUInt32BE(0x00010000, 4);
  header.writeUInt32BE(fonts.length, 8);
  let start = header.length;
  const placed = fonts.map((font, i) => {
    const moved = Buffer.from(font);
    for (let t = 0; t < moved.readUInt16BE(4); t++) {
      const at = 12 + t * 16 + 8;
      moved.writeUInt32BE(moved.readUInt32BE(at) + start, at);
    }
    header.writeUInt32BE(start, 12 + i * 4);
    start += moved.length;
    return moved;
  });
  return Buffer.concat([header, ...placed]);
}

describe('reading an installed font', () => {
  // Regular, italic, bold and bold italic of three families, one of them ours.
  it.each(['Carlito', 'Liberation Serif', 'URW Gothic'])('describes %s as the build does', async (family) => {
    const positions = [1, 3, 5, 7].map((cell) => Number(rowNamed(family)[cell]));
    for (const [slot, position] of positions.entries()) {
      const bytes = faceFile(files[position]!);
      const face = await describeFace(blobOf(bytes), readNames(bytes)[6]!);
      expect(face).toMatchObject({ family, slot, offset: 0 });
      const blob = Buffer.concat([Buffer.from([1, 0, 0, 0]), face!.record]).toString('base64');
      const { trailing: _, ...expected } = buildRecord(bytes, { path: '' });
      expect(decode(blob).records[0]).toMatchObject(expected);
    }
  });

  it('finds a font inside a collection and takes it out whole', async () => {
    const [first, second] = ['Carlito', 'Caladea'].map((name) => faceFile(files[Number(rowNamed(name)[1])]!));
    const both = collection(first!, second!);
    const face = await describeFace(blobOf(both), readNames(second!)[6]!);
    expect(face?.family).toBe('Caladea');
    expect(face?.offset).toBeGreaterThan(0);
    const bytes = Uint8Array.from(both).buffer;
    const alone = Buffer.from(extractFace(bytes, face!.offset));
    expect(readNames(alone)[6]).toBe(readNames(second!)[6]);
    expect(buildRecord(alone, { path: '' })).toEqual(buildRecord(second!, { path: '' }));
  });

  it('leaves out what it cannot use', async () => {
    const bytes = faceFile(files[Number(rowNamed('Carlito')[1])]!);
    // An instance of a variable font, which the file does not name.
    expect(await describeFace(blobOf(bytes), 'Carlito-Black')).toBeNull();
    const cff = Buffer.from(bytes);
    cff.write('OTTO');
    expect(await describeFace(blobOf(cff), readNames(bytes)[6]!)).toBeNull();
  });
});

describe('the catalog with local fonts', () => {
  const first = files.length;

  it('puts the real font in the place of its substitute and adds the unknown ones at the end', () => {
    const faces = [local('Arial', 0), local('Arial', 1), local('Arial', 2), local('Arial', 3), local('Bell MT', 2)];
    const merged = localRows(rows, faces, first);
    expect(rowNamed('Arial', merged)).toEqual(['Arial', first, 0, first + 1, 0, first + 2, 0, first + 3, 0]);
    // Bold is all there is of it, so it is also what plain text gets.
    expect(merged.at(-1)).toEqual(['Bell MT', first + 4, 0, -1, -1, first + 4, 0, -1, -1]);
    expect(merged).toHaveLength(rows.length + 1);
    expect(localFiles(faces)).toEqual(['local-0', 'local-1', 'local-2', 'local-3', 'local-4']);
  });

  it('never moves the fonts that stand in for others, or the row would lead to another file', () => {
    const shared = new Map<number, string[]>();
    for (const [name, position] of rows) shared.set(position!, [...(shared.get(position!) ?? []), name]);
    const owners = [...shared]
      .filter(([, names]) => names.length > 1)
      .map(([position]) => readNames(faceFile(files[position]!))[1]!);
    expect(owners.length).toBeGreaterThan(5);
    const faces = owners.flatMap((name) => ([0, 1, 2, 3] as const).map((slot) => local(name, slot)));
    expect(localRows(rows, faces, first)).toEqual(rows);
  });

  it('keeps ours when the computer has fewer faces of it', () => {
    expect(localRows(rows, [local('Calibri', 0)], first)).toEqual(rows);
  });

  it('adds one entry per face to the index and leaves the rest as it was', () => {
    const extra = decode(selection).records[3]!;
    const record = new Uint8Array(Buffer.from(encode({ records: [extra] }), 'base64').subarray(4));
    const before = decode(selection).records;
    const after = decode(localSelection(selection, [local('Bell MT', 0, record)])).records;
    expect(after.slice(0, -1)).toEqual(before);
    expect(after.at(-1)).toEqual(extra);
  });

  it('gives the font list a tile for every added name', async () => {
    const path = resolve(ROOT, 'public/sdkjs/common/Images/fonts_thumbnail.png.bin');
    const sprite = Uint8Array.from(readFileSync(path)).buffer;
    const merged = localRows(rows, [local('Bell MT', 0), local('Candara', 0)], first);
    const parts: BlobPart[] = [];
    class Collected {
      constructor(given: BlobPart[]) {
        parts.push(...given);
      }
    }
    const { Blob: Native } = globalThis;
    globalThis.Blob = Collected as unknown as typeof Blob;
    await extendSprite(sprite, merged).finally(() => (globalThis.Blob = Native));
    const [header, , ...tiles] = parts as [DataView, ArrayBuffer, ...Uint8Array[]];
    expect(header.getUint32(8)).toBe(merged.length);
    expect(tiles).toHaveLength(2);
    for (const tile of tiles) {
      let pixels = 0;
      for (let i = 0; i < tile.length; i++) pixels += tile[i] ? 1 : tile[++i]!;
      expect(pixels).toBe(header.getUint32(0) * header.getUint32(4));
    }
  });

  it('knows its own addresses', () => {
    expect(localFaceAt('../../../../fonts/local-12')).toBe(12);
    expect(localFaceAt('../../../../fonts/012')).toBe(-1);
  });
});
