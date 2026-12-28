import { rewriteZip } from 'ranuts/utils';
import { buildDocx, buildPptx, buildXlsx, toBase64, zipEntryText } from './lib/ooxml';
import { expect, test } from './lib/l0';

/**
 * lib/office-repair through the real editor and the real x2t: open, save, and
 * look for what the round trip used to lose. The unit tests cover the repairs
 * themselves; these prove they are wired into both ends of a conversion.
 */
type Page = Parameters<Parameters<typeof test>[2]>[0]['page'];

async function roundTrip(page: Page, fileName: string, bytes: Uint8Array): Promise<Uint8Array> {
  await page.goto('/embed-demo.html');
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  const saved = await page.evaluate(
    async ({ name, b64 }) => {
      const input = Uint8Array.from(atob(b64), (char) => char.charCodeAt(0));
      await post('document:open-buffer', { fileName: name, buffer: input.buffer, readonly: false });
      const { file } = await post('document:save', {});
      const out = new Uint8Array(await file.arrayBuffer());
      let text = '';
      for (let i = 0; i < out.length; i += 0x8000) text += String.fromCharCode(...out.subarray(i, i + 0x8000));
      return btoa(text);
    },
    { name: fileName, b64: toBase64(bytes) },
  );
  return new Uint8Array(Buffer.from(saved, 'base64'));
}

const edit = (bytes: Uint8Array, part: string, change: (xml: string) => string): Promise<Uint8Array> =>
  rewriteZip(bytes, {
    filter: (entry) => entry.name === part,
    transform: (data) => change(new TextDecoder().decode(data)),
  });

test.setTimeout(120_000);

test('a Word table keeps its hideMark cells', async ({ page }) => {
  const cell = (text: string, mark = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${mark}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const body =
    '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    `<w:tr>${cell('one', '<w:hideMark/>')}${cell('two')}</w:tr></w:tbl><w:p/>`;
  const saved = await roundTrip(page, 'table.docx', buildDocx('', body));
  const cells = ((await zipEntryText(saved, 'word/document.xml')) ?? '').match(/<w:tc>.*?<\/w:tc>/gs) ?? [];
  expect(cells.map((xml) => xml.includes('<w:hideMark/>'))).toEqual([true, false]);
});

test('Excel keeps the rows it repeats on every printed page', async ({ page }) => {
  const names =
    '<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$1</definedName></definedNames>';
  const plain = buildXlsx({ rows: [['head'], [1], [2]] });
  const sheet = /<sheet [^>]*name="([^"]*)"/.exec((await zipEntryText(plain, 'xl/workbook.xml')) ?? '')![1];
  const input = await edit(plain, 'xl/workbook.xml', (xml) =>
    xml.replace('</sheets>', `</sheets>${names.replace('Sheet1', sheet)}`),
  );
  const saved = await roundTrip(page, 'titles.xlsx', input);
  expect(await zipEntryText(saved, 'xl/workbook.xml')).toContain('name="_xlnm.Print_Titles"');
});

test('PowerPoint keeps its sections and the direction of a push', async ({ page }) => {
  const plain = buildPptx('Sections');
  const id = /<p:sldId [^>]*?\bid="(\d+)"/.exec((await zipEntryText(plain, 'ppt/presentation.xml')) ?? '')![1];
  const sections =
    '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">' +
    `<p14:section name="Intro" id="{9CC62141-52EE-4AF5-935B-6117F7720EE7}"><p14:sldIdLst><p14:sldId id="${id}"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>`;
  const input = await edit(
    await edit(plain, 'ppt/presentation.xml', (xml) =>
      xml.replace('</p:presentation>', `${sections}</p:presentation>`),
    ),
    'ppt/slides/slide1.xml',
    (xml) => xml.replace('</p:sld>', '<p:transition><p:push/></p:transition></p:sld>'),
  );
  const saved = await roundTrip(page, 'sections.pptx', input);
  expect(await zipEntryText(saved, 'ppt/presentation.xml')).toMatch(
    new RegExp(`<p14:section name="Intro"[^>]*><p14:sldIdLst><p14:sldId id="${id}"/>`),
  );
  expect(await zipEntryText(saved, 'ppt/slides/slide1.xml')).toContain('<p:push dir="l"');
});
