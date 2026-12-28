import type { Page } from '@playwright/test';
import { APPS } from '../../office-home/apps.mjs';
import { buildDocx, buildPptx, buildXlsx, zipEntryText } from './lib/ooxml';
import { readHistoryDocs } from './lib/history-db';
import { expect, test } from './lib/l0';
import { readFileSync } from 'node:fs';

/**
 * Our own pages over the real editor: what someone does from the start page of
 * each installed program. Every step has to stay inside that program's folder.
 */
test.describe.configure({ timeout: 240_000 });
test.beforeEach(async ({ context }) => {
  await context.addInitScript(() => {
    Object.defineProperty(window, 'showSaveFilePicker', { value: undefined, configurable: true });
    // Its dialog is the system's own: test/e2e/recent-files.spec.ts stands in for it.
    Object.defineProperty(window, 'showOpenFilePicker', { value: undefined, configurable: true });
  });
});

const editorReady = (page: Page) =>
  page.waitForFunction(() => Boolean(window.__ooFrames.readyEditor()), undefined, { timeout: 90_000 });
const titleOf = (page: Page) =>
  page.frameLocator('iframe[name="frameEditor"]').locator('#rib-doc-name:visible, #title-doc-name:visible');
const pathOf = (page: Page) => new URL(page.url()).pathname;
const sample = {
  documentos: () => ({ name: 'Carta.docx', buffer: Buffer.from(buildDocx('hola')) }),
  hojas: () => ({ name: 'Gastos.xlsx', buffer: Buffer.from(buildXlsx({ rows: [['a'], [1]] })) }),
  presentaciones: () => ({ name: 'Clase.pptx', buffer: Buffer.from(buildPptx('hola')) }),
} as const;

async function openFrom(page: Page, start: string, app: keyof typeof sample): Promise<void> {
  await page.goto(start);
  const chooser = page.waitForEvent('filechooser');
  await page.locator('.drop [data-open]').click();
  await (await chooser).setFiles({ mimeType: 'application/octet-stream', ...sample[app]() });
  await editorReady(page);
}

for (const app of APPS) {
  test(`${app.path}: blank document, then home, without leaving the program`, async ({ page }) => {
    await page.goto(`/${app.path}/`);
    await page.locator('.blank').click();
    await editorReady(page);
    expect(pathOf(page)).toBe(`/${app.path}/editor`);
    await page.reload();
    await editorReady(page);
    expect(pathOf(page)).toBe(`/${app.path}/editor`);
    await page.frameLocator('iframe[name="frameEditor"]').locator('#btn-go-back:visible').click();
    await page.waitForURL(`**/${app.path}/`);
  });

  test(`${app.path}: a file chosen on the front page opens in its program`, async ({ page }) => {
    await openFrom(page, '/', app.path as keyof typeof sample);
    expect(pathOf(page)).toBe(`/${app.path}/editor`);
  });
}

test('an unsaved edit is offered again, only by its own program', async ({ page }) => {
  await openFrom(page, '/documentos/', 'documentos');
  await page
    .frameLocator('iframe[name="frameEditor"]')
    .locator('#editor_sdk')
    .click({ position: { x: 300, y: 200 } });
  await page.keyboard.press('End');
  await page.keyboard.type(' amiga', { delay: 60 });
  await page.evaluate(() => {
    Object.defineProperty(document, 'visibilityState', { value: 'hidden', configurable: true });
    document.dispatchEvent(new Event('visibilitychange'));
  });
  await expect.poll(async () => (await readHistoryDocs(page)).length, { timeout: 25_000 }).toBe(1);

  const other = await page.context().newPage();
  await other.goto('/hojas/');
  await expect(other.locator('main h1')).toBeVisible();
  await other.waitForTimeout(500);
  await expect(other.locator('[data-recent]')).toBeHidden();

  await other.goto('/documentos/');
  await expect(other.locator('[data-recent] li')).toHaveCount(1);
  await page.close({ runBeforeUnload: false });
  await other.locator('[data-recent] li a').click();
  await editorReady(other);
  expect(pathOf(other)).toBe('/documentos/editor');

  // The shortcut goes to whatever has focus: after a navigation, the page.
  await other
    .frameLocator('iframe[name="frameEditor"]')
    .locator('#editor_sdk')
    .click({ position: { x: 300, y: 200 } });
  const download = other.waitForEvent('download');
  await other.keyboard.press('Control+s');
  const saved = new Uint8Array(readFileSync((await (await download).path())!));
  expect((await zipEntryText(saved, 'word/document.xml'))?.replace(/<[^>]+>/g, '')).toContain('hola amiga');
});

test('a program opens without a connection once it has been used', async ({ page, context }) => {
  await page.goto('/hojas/');
  await page.locator('.blank').click();
  await editorReady(page);
  await page.goto('/presentaciones/');
  await context.setOffline(true);
  await page.goto('/hojas/');
  await expect(page.locator('h1')).toHaveText('¿Qué cuentas hacemos hoy?');
  expect(await page.evaluate(() => document.fonts.load('400 16px "Source Sans 3"').then((all) => all.length))).toBe(1);
  await page.locator('.blank').click();
  await editorReady(page);
  await expect(page).toHaveTitle(/./);
  await context.setOffline(false);
});

test('a file it cannot open is explained, not navigated to', async ({ page }) => {
  await page.goto('/');
  const chooser = page.waitForEvent('filechooser');
  await page.locator('.drop [data-open]').click();
  await (await chooser).setFiles({ name: 'foto.png', mimeType: 'image/png', buffer: Buffer.from('x') });
  await expect(page.locator('[data-notice]')).toContainText('no se puede abrir aquí');
  expect(pathOf(page)).toBe('/');
});

test('a new document starts like the one in Word, with its own name and centimetres', async ({ page }) => {
  await page.goto('/documentos/editor?locale=es&new=docx');
  await editorReady(page);
  await expect(titleOf(page)).toHaveValue('Documento1.docx');
  const state = await page.evaluate(() => {
    const frame = window.__ooFrames.readyEditor() as any;
    const text = frame.Asc.editor.WordControl.m_oLogicDocument.GetCalculatedTextPr();
    return {
      font: text.FontFamily?.Name ?? text.RFonts?.Ascii?.Name,
      size: text.FontSize,
      language: text.Lang?.Val,
      unit: frame.Common.Utils.Metric.getCurrentMetricName(),
    };
  });
  expect(state).toEqual({ font: 'Calibri', size: 11, language: 9226, unit: 'cm' });
});

test('a new workbook counts in pesos', async ({ page }) => {
  await page.goto('/hojas/editor?locale=es&new=xlsx');
  await editorReady(page);
  expect(await page.evaluate(() => (window.__ooFrames.readyEditor() as any).Asc.editor.asc_getLocale())).toBe(9226);
});

test('a double click on a file opens it in its program', async ({ page }) => {
  // The browser fills launchQueue only for an installed program.
  const { name, buffer } = sample.hojas();
  await page.addInitScript(
    ({ name, b64 }) => {
      const bytes = Uint8Array.from(atob(b64), (char) => char.charCodeAt(0));
      Object.defineProperty(window, 'launchQueue', {
        configurable: true,
        value: {
          setConsumer: (consumer: (launch: unknown) => void) =>
            consumer({ files: [{ getFile: async () => new File([bytes], name) }] }),
        },
      });
    },
    { name, b64: buffer.toString('base64') },
  );
  await page.goto('/hojas/');
  await page.waitForURL('**/hojas/editor**');
  await editorReady(page);
  await expect(titleOf(page)).toHaveValue('Gastos.xlsx');
});

test('the licence opens over the page and closes', async ({ page }) => {
  await page.goto('/documentos/');
  const dialog = page.getByRole('dialog', { name: 'Licencia y código fuente' });
  await expect(dialog).toBeHidden();
  await page.locator('[data-dialog="license"]').click();
  await expect(dialog).toContainText(/Basado en ONLYOFFICE \d/);
  await dialog.getByRole('button', { name: 'Cerrar' }).click();
  await expect(dialog).toBeHidden();
});

test('Windows, and only Windows, is offered the icons for its files', async ({ browser, baseURL }) => {
  const visit = async (userAgent: string) => {
    const page = await browser.newPage({ baseURL, userAgent });
    await page.goto('/');
    await expect(page.locator('[data-dialog="license"]')).toBeVisible();
    return page;
  };
  const mac = await visit('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/143.0.0.0');
  await expect(mac.getByRole('button', { name: 'Íconos en Windows' })).toBeHidden();
  await mac.close();

  const page = await visit('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/143.0.0.0');
  await page.getByRole('button', { name: 'Íconos en Windows' }).click();
  const download = page.waitForEvent('download');
  await page.getByRole('link', { name: 'Descarga este archivo' }).click();
  expect((await download).suggestedFilename()).toBe('iconos-nuestra-oficina.cmd');
  await page.close();
});
