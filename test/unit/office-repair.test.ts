// @vitest-environment node
import { createZip, readZipEntries, readZipEntry } from 'ranuts/utils';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { prepareOpened, repairConverted, repairSaved } from '../../lib/office-repair';
import { SPANISH_FUNCTION_NAMES } from '../../lib/office-repair/function-names';
import { readLegacySlides } from '../../lib/office-repair/ppt-binary';
import { translateFormula } from '../../lib/office-repair/xlsx';

type Files = Record<string, string | Uint8Array>;
const pack = (files: Files): Uint8Array => createZip(Object.entries(files).map(([name, data]) => ({ name, data })));
const text = async (bytes: Uint8Array, name: string): Promise<string> => {
  const data = await readZipEntry(bytes, name);
  return data ? new TextDecoder().decode(data) : '';
};
const nothing = new Uint8Array();

afterEach(() => vi.restoreAllMocks());

describe('archive', () => {
  it('returns the very same bytes when there is nothing to repair', async () => {
    const docx = pack({ 'word/document.xml': '<w:document/>' });
    expect(await repairSaved(docx, 'docx', {})).toBe(docx);
  });

  it('leaves alone what is not an Office package', async () => {
    const pdf = new TextEncoder().encode('%PDF-1.7');
    expect(await repairSaved(pdf, 'pdf', {})).toBe(pdf);
    expect(await repairSaved(pdf, 'docx', {})).toBe(pdf);
    expect((await prepareOpened(pdf, 'docx')).bytes).toBe(pdf);
  });

  it('compresses the parts it rewrites and keeps the others intact', async () => {
    const filler = '<w:p/>'.repeat(5000);
    const media = new Uint8Array([1, 2, 3, 250]);
    const fixed = await repairSaved(
      pack({ 'word/document.xml': `<a:alpha val="100392"/>${filler}`, 'word/media/ñ.png': media }),
      'docx',
      {},
    );
    const entry = readZipEntries(fixed).find((candidate) => candidate.name === 'word/document.xml')!;
    expect(entry.compressedSize).toBeLessThan(entry.uncompressedSize / 10);
    expect(await text(fixed, 'word/document.xml')).toBe(`<a:alpha val="100000"/>${filler}`);
    expect(await readZipEntry(fixed, 'word/media/ñ.png')).toEqual(media);
  });
});

describe('word', () => {
  const cell = (value: string, properties = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="100"/>${properties}</w:tcPr><w:p><w:r><w:t>${value}</w:t></w:r></w:p></w:tc>`;
  const table = (...rows: string[]) =>
    pack({ 'word/document.xml': `<w:tbl>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>` });
  const HIDE = '<w:hideMark/>';

  it('gives cells back the hideMark the editor drops, also in rows that were edited', async () => {
    const { memory } = await prepareOpened(
      table(cell('a', HIDE) + cell('b'), cell('c', HIDE) + cell('d'), cell('') + cell('', HIDE)),
      'docx',
    );
    const saved = await repairSaved(
      table(cell('a') + cell('b'), cell('changed') + cell('d'), cell('') + cell('')),
      'docx',
      memory,
    );
    expect(await text(saved, 'word/document.xml')).toBe(
      await text(
        table(cell('a', HIDE) + cell('b'), cell('changed', HIDE) + cell('d'), cell('') + cell('', HIDE)),
        'word/document.xml',
      ),
    );
  });

  it('respects the schema order and never marks a cell twice', async () => {
    const change = '<w:tcPrChange w:id="1"><w:tcPr><w:tcW w:w="9"/></w:tcPr></w:tcPrChange>';
    const { memory } = await prepareOpened(table(cell('a', HIDE) + cell('b', HIDE)), 'docx');
    const xml = await text(
      await repairSaved(table(cell('a', change) + cell('b', HIDE)), 'docx', memory),
      'word/document.xml',
    );
    expect(xml).toContain(`<w:tcW w:w="100"/>${HIDE}<w:tcPrChange`);
    expect(xml.split(HIDE)).toHaveLength(3);
  });

  it('drops a note number mark x2t leaves in the body of a .doc', async () => {
    const fixed = await repairConverted(
      pack({
        'word/document.xml': '<w:r><w:endnoteRef/><w:t>Box</w:t></w:r><w:endnoteReference w:id="2"/>',
        'word/endnotes.xml': '<w:endnoteRef/>',
      }),
      'doc',
      nothing,
    );
    expect(await text(fixed, 'word/document.xml')).toBe('<w:r><w:t>Box</w:t></w:r><w:endnoteReference w:id="2"/>');
    expect(await text(fixed, 'word/endnotes.xml')).toBe('<w:endnoteRef/>');
  });
});

describe('excel', () => {
  it('writes add-in functions by their English name, outside strings and sheet names', () => {
    expect(translateFormula('DAY(FIN.MES(A1,0))+DIAS.LAB(A1,B1)')).toBe('DAY(EOMONTH(A1,0))+NETWORKDAYS(A1,B1)');
    expect(translateFormula('FRAC.AÑO(A1,B1)&"FIN.MES(x)"')).toBe('YEARFRAC(A1,B1)&"FIN.MES(x)"');
    expect(translateFormula("'PRECIO(1)'!A1+PRECIO.DESCUENTO(1,2,3,4)")).toBe("'PRECIO(1)'!A1+PRICEDISC(1,2,3,4)");
    expect(translateFormula('MI.PRECIO(1)+PRECIO')).toBe('MI.PRECIO(1)+PRECIO');
    expect(Object.keys(SPANISH_FUNCTION_NAMES).length).toBeGreaterThan(85);
  });

  it('repairs what x2t loses out of a .xls', async () => {
    const fixed = await repairConverted(
      pack({
        'xl/workbook.xml':
          '<definedNames><definedName name="_xlfn.LET" hidden="1">#NAME?</definedName><definedName name="Mine">A!$A$1</definedName></definedNames>',
        'xl/worksheets/sheet1.xml':
          '<row r="9"><c r="B9"><f>SUBTOTAL(109,T[x])</f></c></row><pageSetup paperSize="9" fitToWidth="1"/>',
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationship Id="rId1" Target="../tables/table1.xml"/>',
        'xl/tables/table1.xml': '<table id="1" ref="A4:B9"><autoFilter ref="A4:B9"/></table>',
      }),
      'xls',
      nothing,
    );
    expect(await text(fixed, 'xl/workbook.xml')).toBe(
      '<definedNames><definedName name="Mine">A!$A$1</definedName></definedNames>',
    );
    expect(await text(fixed, 'xl/worksheets/sheet1.xml')).toContain('fitToHeight="0"');
    expect(await text(fixed, 'xl/tables/table1.xml')).toBe(
      '<table totalsRowCount="1" id="1" ref="A4:B9"><autoFilter ref="A4:B8"/></table>',
    );
  });

  it('does not invent a totals row', async () => {
    const files = {
      'xl/worksheets/sheet1.xml': '<row r="9"><c r="B9"><f>SUM(B5:B8)</f></c></row>',
      'xl/worksheets/_rels/sheet1.xml.rels': '<Relationship Id="rId1" Target="../tables/table1.xml"/>',
      'xl/tables/table1.xml': '<table id="1" ref="A4:B9"><autoFilter ref="A4:B9"/></table>',
    };
    const input = pack(files);
    expect(await repairConverted(input, 'xls', nothing)).toBe(input);
  });

  it('restores the prefix of the built-in print names, and only of those', async () => {
    const saved = await repairSaved(
      pack({
        'xl/workbook.xml':
          '<definedName name="Print_Titles" localSheetId="1">V!$4:$4</definedName><definedName name="Print_Area">V!$A$1</definedName>',
      }),
      'xlsx',
      {},
    );
    expect(await text(saved, 'xl/workbook.xml')).toBe(
      '<definedName name="_xlnm.Print_Titles" localSheetId="1">V!$4:$4</definedName><definedName name="Print_Area">V!$A$1</definedName>',
    );
  });
});

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EFFECT = '<a:effectLst><a:outerShdw blurRad="41275"/></a:effectLst>';
const deck = (
  ids: number[],
  opts: { sections?: string; slide?: string; slides?: string[]; extra?: Files } = {},
): Uint8Array =>
  pack({
    '[Content_Types].xml': '<Types></Types>',
    'ppt/presentation.xml': `<p:presentation><p:sldIdLst>${ids.map((id) => `<p:sldId id="${id}" r:id="rId${id}"/>`).join('')}</p:sldIdLst>${opts.sections ?? ''}</p:presentation>`,
    'ppt/_rels/presentation.xml.rels': `<Relationships>${ids.map((id) => `<Relationship Id="rId${id}" Type="${REL}/slide" Target="slides/slide${id}.xml"/>`).join('')}</Relationships>`,
    ...Object.fromEntries(
      ids.map((id, at) => [`ppt/slides/slide${id}.xml`, opts.slides?.[at] ?? opts.slide ?? '<p:sld/>']),
    ),
    ...opts.extra,
  });

describe('powerpoint', () => {
  const section = (name: string, ids: number[]) =>
    `<p14:section name="${name}" id="{${name}}"><p14:sldIdLst>${ids.map((id) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`;
  const sections = `<p:extLst><p:ext uri="x"><p14:sectionLst>${section('A', [256, 257])}${section('B', [258])}${section('C', [259])}</p14:sectionLst></p:ext></p:extLst>`;

  const slide = (words: string) =>
    `<p:sp><p:cNvPr id="2" name="Title 1"/><a:r><a:t>${words}</a:t></a:r></p:sp><a:fld type="slidenum"><a:t>9</a:t></a:fld>`;
  const opened = ['first topic', 'second idea', 'third chapter', 'closing words'];

  // The editor numbers the slides again from 256, whatever happened to them.
  it.each([
    ['untouched', opened, { A: [256, 257], B: [258], C: [259] }],
    ['two added at the front', ['', '', ...opened], { A: [256, 257, 258, 259], B: [260], C: [261] }],
    ['one added in the middle', ['first topic', '', ...opened.slice(1)], { A: [256, 257, 258], B: [259], C: [260] }],
    ['one deleted', opened.slice(1), { A: [256], B: [257], C: [258] }],
    ['a whole section deleted', [...opened.slice(0, 2), 'closing words'], { A: [256, 257], C: [258] }],
    ['the last moved to the front', ['closing words', ...opened.slice(0, 3)], { A: [256, 257, 258], B: [259] }],
    [
      'one rewritten in place',
      ['first topic', 'nothing alike', ...opened.slice(2)],
      { A: [256, 257], B: [258], C: [259] },
    ],
    ['one duplicated', ['first topic', 'first topic', ...opened.slice(1)], { A: [256, 257, 258], B: [259], C: [260] }],
  ])('restores sections: %s', async (_, words, expected) => {
    const { memory } = await prepareOpened(deck([256, 257, 258, 259], { sections, slides: opened.map(slide) }), 'pptx');
    const ids = words.map((_word, at) => 256 + at);
    const saved = await repairSaved(deck(ids, { slides: words.map(slide) }), 'pptx', memory);
    const xml = await text(saved, 'ppt/presentation.xml');
    const found = [...xml.matchAll(/<p14:section name="(\w)".*?<\/p14:section>/g)].map(([part, name]) => [
      name,
      [...part.matchAll(/<p14:sldId id="(\d+)"/g)].map(([, id]) => Number(id)),
    ]);
    expect(Object.fromEntries(found)).toEqual(expected);
    expect(xml.endsWith('</p:extLst></p:presentation>')).toBe(true);
  });

  it('adds nothing to a deck that had no sections', async () => {
    const { memory } = await prepareOpened(deck([256]), 'pptx');
    const saved = deck([256]);
    expect(await repairSaved(saved, 'pptx', memory)).toBe(saved);
  });

  it('puts a text shadow back, also after the words were changed', async () => {
    const shape = (words: string, effect = '') =>
      `<p:sp><p:cNvPr id="4" name="Art"/><a:r><a:rPr sz="4000"><a:solidFill/>${effect}<a:latin typeface="Calibri"/></a:rPr><a:t>${words}</a:t></a:r></p:sp>`;
    const { memory } = await prepareOpened(deck([256], { slide: shape('Hola', EFFECT) }), 'pptx');
    for (const words of ['Hola', 'Adiós']) {
      const saved = await repairSaved(deck([256], { slide: shape(words) }), 'pptx', memory);
      expect(await text(saved, 'ppt/slides/slide256.xml')).toBe(shape(words, EFFECT));
    }
  });

  it('follows the shadow to where its slide went, and to its copies', async () => {
    const shape = (effect = '') =>
      `<p:sp><p:cNvPr id="4" name="Art"/><a:r><a:rPr sz="4000">${effect}</a:rPr><a:t>Shiny</a:t></a:r></p:sp>`;
    const { memory } = await prepareOpened(deck([256, 257], { slides: [slide('plain'), shape(EFFECT)] }), 'pptx');
    const slides = [slide(''), slide('plain'), shape(), shape()];
    const saved = await repairSaved(deck([256, 257, 258, 259], { slides }), 'pptx', memory);
    const parts = await Promise.all([256, 257, 258, 259].map((id) => text(saved, `ppt/slides/slide${id}.xml`)));
    expect(parts).toEqual([slides[0], slides[1], shape(EFFECT), shape(EFFECT)]);
  });

  it('spells out the direction of a push the editor would misread', async () => {
    const { bytes } = await prepareOpened(deck([256], { slide: '<p:push/><p:push dir="u"/>' }), 'pptx');
    expect(await text(bytes, 'ppt/slides/slide256.xml')).toBe('<p:push dir="l"/><p:push dir="u"/>');
  });
});

/** Just enough of a .ppt: one slide with a horizontal line (shape 1027) and a comment. */
function buildPpt(): Uint8Array {
  const join = (...parts: Uint8Array[]) => new Uint8Array(parts.flatMap((part) => [...part]));
  const ints = (...values: number[]) => new Uint8Array(Int32Array.from(values).buffer);
  const shorts = (...values: number[]) => new Uint8Array(Int16Array.from(values).buffer);
  const record = (type: number, body: Uint8Array, container = false, instance = 0) =>
    join(shorts((instance << 4) | (container ? 15 : 0), type), ints(body.length), body);
  const words = (value: string, instance: number) =>
    record(0x0fba, shorts(...[...value].map((char) => char.charCodeAt(0))), false, instance);

  const shape = record(
    0xf004,
    join(record(0xf00a, ints(1027, 0)), record(0xf010, shorts(1200, 1824, 2640, 1200))),
    true,
  );
  const date = shorts(2026, 12, 1, 28, 9, 5, 7, 40);
  const comment = record(
    0x2ee0,
    join(words('Ana', 0), words('Ojo & <esto>', 1), words('A', 2), record(0x2ee1, join(ints(1), date, ints(10, 20)))),
    true,
  );
  const slide = record(0x03ee, join(shape, record(0x138b, comment)), true);
  const root = record(0x03e8, record(0x0ff0, record(0x03f3, ints(2, 0, 0, 256, 0)), true), true);
  const directoryAt = root.length + slide.length;
  const directory = record(0x1772, ints((2 << 20) | 1, 0, root.length));
  const edit = record(0x0ff5, ints(0, 0, 0, directoryAt, 1, 3, 0));
  const document = join(root, slide, directory, edit);
  const user = record(0x0ff6, ints(0x14, -0x1e2b8f3f, directoryAt + directory.length, 0, 0));

  const SECTOR = 512;
  const sectors = (size: number) => Math.ceil(size / SECTOR);
  const out = new Uint8Array(SECTOR * (3 + sectors(document.length) + sectors(user.length)));
  const view = new DataView(out.buffer);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  view.setUint16(0x1a, 3, true);
  view.setUint16(0x1c, 0xfffe, true);
  view.setUint16(0x1e, 9, true);
  view.setUint16(0x20, 6, true);
  view.setUint32(0x2c, 1, true);
  view.setUint32(0x30, 1, true);
  view.setUint32(0x3c, 0xfffffffe, true);
  view.setUint32(0x44, 0xfffffffe, true);
  for (let i = 1; i < 109; i++) view.setUint32(0x4c + i * 4, 0xffffffff, true);
  for (let i = 0; i < 128; i++) view.setUint32(SECTOR + i * 4, 0xffffffff, true);
  view.setUint32(SECTOR, 0xfffffffd, true);
  view.setUint32(SECTOR + 4, 0xfffffffe, true);
  const entry = (
    index: number,
    name: string,
    type: number,
    start: number,
    size: number,
    child: number,
    right: number,
  ) => {
    const at = SECTOR * 2 + index * 128;
    [...name].forEach((char, i) => view.setUint16(at + i * 2, char.charCodeAt(0), true));
    view.setUint16(at + 64, name.length * 2 + 2, true);
    out[at + 66] = type;
    out[at + 67] = 1;
    [0xffffffff, right, child].forEach((id, i) => view.setUint32(at + 68 + i * 4, id, true));
    view.setUint32(at + 116, start, true);
    view.setUint32(at + 120, size, true);
  };
  let next = 2;
  const stream = (data: Uint8Array): number => {
    const start = next;
    out.set(data, SECTOR * (start + 1));
    for (; next < start + sectors(data.length); next++)
      view.setUint32(SECTOR + next * 4, next + 1 < start + sectors(data.length) ? next + 1 : 0xfffffffe, true);
    return start;
  };
  entry(0, 'Root Entry', 5, 0xfffffffe, 0, 1, 0xffffffff);
  entry(1, 'PowerPoint Document', 2, stream(document), document.length, 0xffffffff, 2);
  entry(2, 'Current User', 2, stream(user), user.length, 0xffffffff, 0xffffffff);
  return out;
}

describe('legacy powerpoint', () => {
  it('reads line sizes and comments out of the binary', () => {
    const [slide] = readLegacySlides(buildPpt());
    expect(slide.id).toBe(256);
    expect(slide.anchors.get(1027)).toEqual({ top: 1200, left: 1824, right: 2640, bottom: 1200 });
    expect(slide.comments).toMatchObject([
      { author: 'Ana', initials: 'A', text: 'Ojo & <esto>', date: '2026-12-28T09:05:07.040', x: 10, y: 20 },
    ]);
  });

  const slide =
    '<p:sp><p:cNvPr id="1027" name="Line"></p:cNvPr><a:xfrm><a:off x="1" y="2"/></a:xfrm></p:sp><p:cTn nodeType="clickEffect"/><p:bldP spid="1" build="p" advAuto="0"/>';
  const extra = {
    'ppt/media/audio1.WAV': new Uint8Array([82, 73, 70, 70]),
    'ppt/slides/_rels/slide256.xml.rels':
      '<Relationships><Relationship Id="rId5" Type="audio" Target="../media/audio1.WAV"/></Relationships>',
  };

  it('restores lines, comments, sound and click order', async () => {
    const fixed = await repairConverted(deck([256], { slide, extra }), 'ppt', buildPpt());
    const xml = await text(fixed, 'ppt/slides/slide256.xml');
    expect(xml).toContain('<a:off x="1" y="2"/><a:ext cx="1295400" cy="0"/></a:xfrm>');
    expect(xml).not.toContain('advAuto');
    const names = readZipEntries(fixed).map((entry) => entry.name);
    expect(names).toContain('ppt/media/audio1.wav');
    expect(names).not.toContain('ppt/media/audio1.WAV');
    const rels = await text(fixed, 'ppt/slides/_rels/slide256.xml.rels');
    expect(rels).toContain('../media/audio1.wav');
    expect(rels).toContain('../comments/comment1.xml');
    expect(await text(fixed, 'ppt/comments/comment1.xml')).toContain('<p:text>Ojo &amp; &lt;esto&gt;</p:text>');
    expect(await text(fixed, 'ppt/commentAuthors.xml')).toContain('name="Ana"');
    expect(await text(fixed, '[Content_Types].xml')).toContain('/ppt/comments/comment1.xml');
  });

  it('keeps the other repairs when the binary is damaged', async () => {
    const damaged = buildPpt();
    damaged.fill(0xff, 512 * 3, 512 * 3 + 24);
    const fixed = await repairConverted(deck([256], { slide, extra }), 'ppt', damaged);
    expect(await text(fixed, 'ppt/slides/slide256.xml')).not.toContain('advAuto');
  });
});
