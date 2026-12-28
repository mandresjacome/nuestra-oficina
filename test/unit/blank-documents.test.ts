import { readFileSync } from 'node:fs';
import { readZipEntries, readZipEntry } from 'ranuts/utils';
import { afterEach, describe, expect, it, vi } from 'vitest';

const language = vi.hoisted(() => ({ current: 'es' }));
vi.mock('@ranuts/shared/i18n', () => ({ getLanguage: () => language.current }));
import { blankDocument } from '../../lib/blank-documents';

const bytesOf = (ext: string) => new Uint8Array(readFileSync(`public/blank/blank${ext}`));
const part = async (ext: string, name: string) => {
  const data = await readZipEntry(bytesOf(ext), name);
  return new TextDecoder().decode(data ?? new Uint8Array());
};

afterEach(() => {
  language.current = 'es';
  vi.unstubAllGlobals();
});

describe('new documents in Spanish', () => {
  it.each([
    ['.docx', 'Documento1.docx'],
    ['.xlsx', 'Libro1.xlsx'],
    ['.pptx', 'Presentación1.pptx'],
  ])('%s starts from our own file', async (ext, name) => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string) => new Response(readFileSync(`public${url}`))),
    );
    const { fileName, file } = await blankDocument(ext);
    expect(fileName).toBe(name);
    expect(file?.name).toBe(name);
    expect(file?.size).toBe(bytesOf(ext).length);
  });

  it('falls back to the engine when the file is missing or is really a page', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response('<!doctype html>')),
    );
    expect(await blankDocument('.docx')).toEqual({ fileName: 'Documento1.docx' });
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => Promise.reject(new TypeError('offline'))),
    );
    expect(await blankDocument('.docx')).toEqual({ fileName: 'Documento1.docx' });
  });

  it('leaves the other languages as they were', async () => {
    language.current = 'en';
    expect(await blankDocument('.docx')).toEqual({ fileName: 'Untitled.docx' });
  });

  it('is Calibri 11, left aligned, in Spanish of Colombia, on Letter paper', async () => {
    const styles = await part('.docx', 'word/styles.xml');
    const defaults = /<w:docDefaults>.*<\/w:docDefaults>/s.exec(styles)?.[0] ?? '';
    expect(defaults).toContain('<w:sz w:val="22"/>');
    expect(defaults).toContain('w:val="es-CO"');
    expect(defaults).not.toContain('<w:jc');
    expect(await part('.docx', 'word/theme/theme1.xml')).toMatch(/<a:minorFont><a:latin typeface="Calibri"/);
    expect(await part('.docx', 'word/document.xml')).toContain('<w:pgSz w:w="12240" w:h="15840"/>');
    expect(await part('.xlsx', 'xl/workbook.xml')).toContain('<sheet name="Hoja1"');
    expect(await part('.pptx', 'ppt/slides/slide1.xml')).toContain('lang="es-CO"');
  });

  it.each(['.docx', '.xlsx', '.pptx'])('%s carries no name', async (ext) => {
    const core = await part(ext, 'docProps/core.xml');
    expect(core).toContain('<dc:creator></dc:creator>');
    expect(core).toContain('<cp:lastModifiedBy></cp:lastModifiedBy>');
    expect(readZipEntries(bytesOf(ext)).map(({ name }) => name)).not.toContain('docProps/thumbnail.jpeg');
  });
});
