import type { BrowserContext, Page } from '@playwright/test';
import { buildDocx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';

/**
 * Open and the recent files, from the start pages and from the File menu.
 *
 * The system's file dialog cannot be driven, so it is replaced by one that
 * answers with a file of the browser's private storage: a real handle, which
 * the browser stores, compares and reads like any other.
 */
test.describe.configure({ timeout: 240_000 });

const DOCX = Buffer.from(buildDocx('hola')).toString('base64');
const XLSX = Buffer.from(buildXlsx({ rows: [['a'], [1]] })).toString('base64');

test.beforeEach(async ({ context }) => {
  await context.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', {
      configurable: true,
      value: async () => {
        const root = await navigator.storage.getDirectory();
        return [await root.getFileHandle(localStorage.getItem('test-pick')!)];
      },
    });
  });
});

/** Put a file on the "disk" and make it the next one to be picked. */
async function putFile(page: Page, name: string, base64: string): Promise<void> {
  await page.evaluate(
    async ([name, base64]) => {
      const root = await navigator.storage.getDirectory();
      const writable = await (await root.getFileHandle(name, { create: true })).createWritable();
      await writable.write(Uint8Array.from(atob(base64), (character) => character.charCodeAt(0)));
      await writable.close();
      localStorage.setItem('test-pick', name);
    },
    [name, base64],
  );
}

const editorReady = (page: Page) =>
  page.waitForFunction(() => Boolean((window.__ooFrames.readyEditor() as any)?.__ooFileMenu), undefined, {
    timeout: 90_000,
  });
const frameOf = (page: Page) => page.frameLocator('iframe[name="frameEditor"]');
const titleOf = (page: Page) => frameOf(page).locator('#rib-doc-name:visible, #title-doc-name:visible');
const openFileMenu = (page: Page) => frameOf(page).locator('.ribtab a[data-tab="file"]').click();
const recentIn = (page: Page) => frameOf(page).locator('#panel-recentfiles .recent-wrap');

async function pickFrom(page: Page, start: string): Promise<void> {
  await page.goto(start);
  await page.locator('.drop [data-open]').click();
  await editorReady(page);
}

async function newWindow(context: BrowserContext, action: () => Promise<void>): Promise<Page> {
  const opened = context.waitForEvent('page');
  await action();
  const page = await opened;
  await editorReady(page);
  return page;
}

test('a file opened once is offered again, by its own program', async ({ page, context }) => {
  await page.goto('/documentos/');
  await expect(page.locator('[data-recent]')).toBeHidden();
  await putFile(page, 'Carta.docx', DOCX);
  await pickFrom(page, '/documentos/');

  // The list is what the menu opens on, and a click leaves this window alone.
  await openFileMenu(page);
  await expect(recentIn(page)).toHaveCount(1);
  await expect(recentIn(page)).toContainText('Carta.docx');
  await expect(recentIn(page)).toContainText('Archivo de este equipo');
  const second = await newWindow(context, () => recentIn(page).click());
  await expect(titleOf(second)).toHaveValue('Carta.docx');
  expect(new URL(second.url()).pathname).toBe('/documentos/editor');
  await expect(titleOf(page)).toHaveValue('Carta.docx');
  await second.close();

  const home = await context.newPage();
  await home.goto('/hojas/');
  await home.waitForTimeout(500);
  await expect(home.locator('[data-recent]')).toBeHidden();
  await home.goto('/documentos/');
  await expect(home.locator('[data-recent] li')).toHaveCount(1);
  await home.locator('[data-recent] .go').click();
  await editorReady(home);
  await expect(titleOf(home)).toHaveValue('Carta.docx');

  await home.goto('/');
  await home.locator('[data-recent] .round').click();
  await expect(home.locator('[data-recent]')).toBeHidden();
});

test('Open keeps the unsaved document where it is', async ({ page, context }) => {
  await page.goto('/hojas/');
  await putFile(page, 'Gastos.xlsx', XLSX);
  await page.goto('/hojas/editor?locale=es&new=xlsx');
  await editorReady(page);
  await page.evaluate(() => {
    const api = (window.__ooFrames.readyEditor() as any).Asc.editor;
    api.asc_insertInCell('42');
  });
  await openFileMenu(page);
  const opened = await newWindow(context, () => frameOf(page).locator('#fm-btn-local-open').click());
  await expect(titleOf(opened)).toHaveValue('Gastos.xlsx');
  await expect(titleOf(page)).toHaveValue('Libro1.xlsx');
  await expect(frameOf(page).locator('#file-menu-panel')).toBeHidden();
  // Opened from here, so listed here without a reload.
  await openFileMenu(page);
  await expect(recentIn(page)).toContainText(['Gastos.xlsx']);
});

test('a window the browser would block is asked for with a click', async ({ page, context }) => {
  await page.goto('/documentos/');
  await putFile(page, 'Carta.docx', DOCX);
  await page.goto('/documentos/editor?locale=es&new=docx');
  await editorReady(page);
  await page.evaluate(() => {
    let expired = true;
    Object.defineProperty(navigator, 'userActivation', { get: () => ({ isActive: !expired }) });
    document.addEventListener('click', () => (expired = false), { capture: true });
  });
  await openFileMenu(page);
  await frameOf(page).locator('#fm-btn-local-open').click();
  const dialog = page.locator('.confirm-dialog');
  await expect(dialog).toContainText('este documento se queda como está');
  const opened = await newWindow(context, () => dialog.locator('.confirm-ok').click());
  await expect(titleOf(opened)).toHaveValue('Carta.docx');
});

test('a recent file that is gone says so and leaves the list', async ({ page }) => {
  await page.goto('/documentos/');
  await putFile(page, 'Carta.docx', DOCX);
  await pickFrom(page, '/documentos/');
  await page.goto('/documentos/');
  await page.evaluate(async () => (await navigator.storage.getDirectory()).removeEntry('Carta.docx'));
  await page.locator('[data-recent] .go').click();
  await expect(page.locator('[data-notice]')).toContainText('ya no está donde estaba');
  await expect(page.locator('[data-recent]')).toBeHidden();
});

test('the whole Paragraph dialog is one click away', async ({ page }) => {
  await page.goto('/documentos/editor?locale=es&new=docx');
  await editorReady(page);
  const frame = frameOf(page);
  const dialog = frame.locator('.asc-window.modal:visible');

  await frame.locator('.ribtab a[data-tab="layout"]').click();
  await frame.locator('#oo-btn-paragraph-options').click();
  await expect(dialog.locator('> .header')).toContainText('Párrafo');
  await dialog.locator('#paragraphadv-spin-special button').click();
  await dialog.locator('#paragraphadv-spin-special li', { hasText: 'Sangría francesa' }).click();
  await dialog.locator('#paragraphadv-spin-special-by input').fill('1.25 cm');
  await dialog.locator('#paragraphadv-spin-special-by input').press('Tab');
  await dialog.locator('button[result="ok"]').click();
  await expect(dialog).toBeHidden();
  const indent = () =>
    page.evaluate(() => {
      const frame = window.__ooFrames.readyEditor() as any;
      const { FirstLine, Left } = frame.Asc.editor.WordControl.m_oLogicDocument.GetCalculatedParaPr().Ind;
      return [FirstLine, Left].map((value: number) => Math.round(value * 10) / 10);
    });
  await expect.poll(indent).toEqual([-12.5, 12.5]);

  await frame.locator('.ribtab a[data-tab="home"]').click();
  await frame
    .locator('#id-toolbar-btn-linespace button.dropdown-toggle, button#id-toolbar-btn-linespace')
    .first()
    .click();
  await frame.locator('li:visible', { hasText: 'Opciones de interlineado' }).click();
  await expect(dialog.locator('> .header')).toContainText('Párrafo');
});
