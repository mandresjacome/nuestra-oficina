import { readFileSync } from 'node:fs';
import { basename } from 'node:path';
import type { Page } from '@playwright/test';

type LocalFile = { name: string; mimeType: string; buffer: Buffer };

/**
 * Leave a file where a start page leaves the one the person picked. The record
 * is the one lib/pending-open.ts writes when the browser cannot store a File.
 */
export async function stashLocalFile(page: Page, file: LocalFile | string): Promise<void> {
  const { name, mimeType, buffer } =
    typeof file === 'string' ? { name: basename(file), mimeType: '', buffer: readFileSync(file) } : file;
  await page.goto('/');
  await page.evaluate(
    ({ name, type, b64 }) =>
      new Promise<void>((resolve, reject) => {
        const bytes = Uint8Array.from(atob(b64), (char) => char.charCodeAt(0));
        const opening = indexedDB.open('document-handoff', 1);
        opening.onupgradeneeded = () => opening.result.createObjectStore('files');
        opening.onerror = () => reject(opening.error);
        opening.onsuccess = () => {
          const db = opening.result;
          const tx = db.transaction('files', 'readwrite');
          tx.objectStore('files').put({ name, type, lastModified: Date.now(), bytes }, 'pending');
          tx.oncomplete = () => {
            db.close();
            resolve();
          };
          tx.onerror = () => reject(tx.error);
        };
      }),
    { name, type: mimeType, b64: buffer.toString('base64') },
  );
}

/**
 * Open a local file in the English editor. office-home.spec.ts covers the
 * buttons of the start pages, which are in Spanish and do not take a PDF.
 */
export async function openLocalFile(page: Page, file: LocalFile | string): Promise<void> {
  await stashLocalFile(page, file);
  await page.goto('/editor?locale=en&open=local');
}
