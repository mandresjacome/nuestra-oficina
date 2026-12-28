import type { Page } from '@playwright/test';
import { expect, test } from './lib/l0';

/** The bell of a window left open while another version is published. */
test.describe.configure({ timeout: 240_000 });

/** Publish another version, and have the page find out without the half hour. */
async function publish(page: Page): Promise<void> {
  await page.route('**/version.txt', (route) => route.fulfill({ contentType: 'text/plain', body: '0123456789ab\n' }));
  await page.evaluate(() => window.dispatchEvent(new Event('vite:preloadError')));
}
const editorReady = (page: Page) =>
  page.waitForFunction(() => Boolean((window.__ooFrames.readyEditor() as any)?.__ooUpdateBell), undefined, {
    timeout: 90_000,
  });

test('a start page rings only for another version, and updates on request', async ({ page }) => {
  await page.goto('/documentos/');
  const bell = page.locator('[data-update]');
  const checked = page.waitForResponse('**/version.txt');
  await page.evaluate(() => window.dispatchEvent(new Event('vite:preloadError')));
  await checked;
  await page.waitForTimeout(300);
  await expect(bell).toBeHidden();

  await publish(page);
  await bell.click();
  await page.locator('#update').getByRole('button', { name: 'Después' }).click();
  await expect(page.locator('#update')).toBeHidden();
  await bell.click();
  const reloaded = page.waitForEvent('load');
  await page.locator('[data-reload]').click();
  await reloaded;
  await expect(bell).toBeHidden();
});

for (const [path, ext, name] of [
  ['documentos', 'docx', 'Documento1.docx'],
  ['hojas', 'xlsx', 'Libro1.xlsx'],
  ['presentaciones', 'pptx', 'Presentación1.pptx'],
]) {
  test(`${path}: the editor rings, and comes back with the same document`, async ({ page }) => {
    await page.goto(`/${path}/editor?locale=es&new=${ext}`);
    await editorReady(page);
    const frame = page.frameLocator('iframe[name="frameEditor"]');
    await expect(frame.locator('#oo-btn-update')).toHaveCount(0);
    await publish(page);
    await frame.locator('#oo-btn-update').click();
    const dialog = page.locator('.confirm-dialog');
    await expect(dialog).toContainText('con este mismo documento');
    const reloaded = page.waitForEvent('load');
    await dialog.locator('.confirm-ok').click();
    await reloaded;
    await editorReady(page);
    await expect(frame.locator('#rib-doc-name:visible, #title-doc-name:visible')).toHaveValue(name);
  });
}

test('with unsaved work the bell saves instead of reloading', async ({ page, context }) => {
  await context.addInitScript(() => {
    Object.defineProperty(window, 'showSaveFilePicker', { value: undefined, configurable: true });
  });
  await page.goto('/documentos/editor?locale=es&new=docx');
  await editorReady(page);
  const frame = page.frameLocator('iframe[name="frameEditor"]');
  await frame.locator('#editor_sdk').click({ position: { x: 300, y: 200 } });
  await page.keyboard.type('hola', { delay: 60 });
  await publish(page);
  await frame.locator('#oo-btn-update').click();
  const dialog = page.locator('.confirm-dialog');
  await expect(dialog).toContainText('Tienes cambios sin guardar');
  const download = page.waitForEvent('download');
  await dialog.locator('.confirm-ok').click();
  expect((await download).suggestedFilename()).toBe('Documento1.docx');
  await expect(dialog).toHaveCount(0);

  // Saved, so now it is safe to update.
  await frame.locator('#oo-btn-update').click();
  await expect(dialog).toContainText('con este mismo documento');
});
