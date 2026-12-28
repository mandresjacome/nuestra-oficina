import { readFileSync } from 'node:fs';
import type { Page } from '@playwright/test';
import { xorPrefix } from '../../bin/lib/sfnt.mjs';
import { expect, test } from './lib/l0';
import { buildDocx } from './lib/ooxml';
import { openLocalFile } from './lib/open-local';

/**
 * The fonts of the computer, from the card beside a document that needs them
 * to the PDF exported with them.
 *
 * No runner has a font we can count on, so one is made up: a shipped font under
 * another name of the same length, served by a stand-in for the browser's API.
 */
test.describe.configure({ timeout: 240_000 });

const FAMILY = 'Oficina';
/** Carlito, renamed in every record of its name table. */
const FONT = ((): Buffer => {
  const bytes = xorPrefix(readFileSync('public/fonts/112'));
  const swap = (from: Buffer, to: Buffer) => {
    for (let at = bytes.indexOf(from); at >= 0; at = bytes.indexOf(from, at + 1)) to.copy(bytes, at);
  };
  swap(Buffer.from('Carlito', 'latin1'), Buffer.from(FAMILY, 'latin1'));
  swap(Buffer.from('Carlito', 'utf16le').swap16(), Buffer.from(FAMILY, 'utf16le').swap16());
  return bytes;
})();

const run = (font: string, text: string) =>
  `<w:p><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const docx = (body: string) => ({ name: 'prueba.docx', mimeType: '', buffer: Buffer.from(buildDocx('', body)) });

test.beforeEach(async ({ context }) => {
  await context.addInitScript(
    ({ base64, family }) => {
      if (window !== window.top) return;
      Object.defineProperty(window, 'showSaveFilePicker', { value: undefined, configurable: true });
      const bytes = Uint8Array.from(atob(base64), (char) => char.charCodeAt(0));
      const font = { postscriptName: family, fullName: family, blob: async () => new Blob([bytes]) };
      const allowed = () => localStorage.getItem('test-fonts') === 'yes';
      Object.defineProperty(window, 'queryLocalFonts', {
        configurable: true,
        value: async () => {
          if (localStorage.getItem('test-answer') === 'yes') localStorage.setItem('test-fonts', 'yes');
          return allowed() ? [font] : [];
        },
      });
      const query = navigator.permissions.query.bind(navigator.permissions);
      navigator.permissions.query = async (descriptor) =>
        (descriptor.name as string) === 'local-fonts'
          ? ({ state: allowed() ? 'granted' : 'prompt' } as PermissionStatus)
          : query(descriptor);
      // Installed: the page can draw with it before it is allowed to read it.
      const face = new FontFace(family, bytes);
      document.fonts.add(face);
      void face.load();
    },
    { base64: FONT.toString('base64'), family: FAMILY },
  );
});

const ready = (page: Page, withFonts: boolean) =>
  page.waitForFunction(
    (withFonts) => {
      const editor = window.__ooFrames.readyEditor() as any;
      return Boolean(editor?.__ooFileMenu) && Boolean(editor.__ooLocalFonts) === withFonts;
    },
    withFonts,
    { timeout: 120_000 },
  );
const allowNext = (page: Page) => page.evaluate(() => localStorage.setItem('test-answer', 'yes'));

test('one click uses them, and the exported PDF carries them', async ({ page }) => {
  await openLocalFile(page, docx(run(FAMILY, 'Una hoja con su letra')));
  await ready(page, false);
  const card = page.locator('.font-offer');
  await expect(card).toContainText(`this computer does: ${FAMILY}.`);
  await allowNext(page);
  await card.locator('.confirm-ok').click();
  await ready(page, true);
  await expect(card).toHaveCount(0);

  const asked = await page.evaluate(() => {
    const frame = window.__ooFrames.readyEditor() as any;
    const { fontFiles, fontInfos } = frame.AscCommon.g_font_loader;
    const row = fontInfos.find(({ Name }: { Name: string }) => Name === 'Oficina');
    const file = fontFiles[row.indexR];
    return { id: file.Id, loaded: file.CheckLoaded() };
  });
  expect(asked).toEqual({ id: 'local-0', loaded: true });

  // The list of fonts draws one tile per font: one too few and it throws.
  const frame = page.frameLocator('iframe[name="frameEditor"]');
  await frame.locator('#slot-field-fontname button').first().click();
  const row = frame.locator('a.font-item', { has: page.locator('canvas') });
  await expect(row.first()).toBeVisible();

  const download = page.waitForEvent('download');
  await page.evaluate(() => {
    const { Asc } = window.__ooFrames.readyEditor() as any;
    Asc.editor.asc_DownloadAs(new Asc.asc_CDownloadOptions(Asc.c_oAscFileType.PDF));
  });
  expect(readFileSync(await (await download).path()).toString('latin1')).toContain(`+${FAMILY}`);
});

test('declined once it is not offered again, and stays in the File menu', async ({ page }) => {
  const file = docx(run(FAMILY, 'Una hoja'));
  await openLocalFile(page, file);
  await ready(page, false);
  await page.locator('.font-offer .confirm-cancel').click();
  await openLocalFile(page, file);
  await ready(page, false);
  await page.waitForTimeout(1500);
  await expect(page.locator('.font-offer')).toHaveCount(0);

  const frame = page.frameLocator('iframe[name="frameEditor"]');
  const fromMenu = async () => {
    await frame.locator('.ribtab a[data-tab="file"]').click();
    await frame.locator('#fm-btn-local-fonts').click();
    await page.locator('.confirm-dialog .confirm-ok').click();
  };
  // The browser says no: the document stays as it was.
  await fromMenu();
  await page.waitForTimeout(1500);
  await ready(page, false);
  await allowNext(page);
  await fromMenu();
  await ready(page, true);
});

test('a document they would not change gets no card', async ({ page }) => {
  await openLocalFile(page, docx(run('Calibri', 'Una hoja') + run('Wingdings', 'x')));
  await ready(page, false);
  await page.waitForTimeout(1500);
  await expect(page.locator('.font-offer')).toHaveCount(0);
});

test('a default tab that does not fit takes the text to the next line, as in Word', async ({ page }) => {
  const line = `<w:p><w:r><w:t>ab</w:t>${'<w:tab/>'.repeat(30)}<w:t>fin</w:t></w:r></w:p>`;
  await openLocalFile(page, docx(line));
  await ready(page, false);
  const lines = await page.evaluate(() => {
    const { Asc } = window.__ooFrames.readyEditor() as any;
    return Asc.editor.WordControl.m_oLogicDocument.Content[0].Lines.length;
  });
  expect(lines).toBe(3);
});
