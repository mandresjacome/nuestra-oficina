/**
 * What "new" opens in Spanish: the blank files Word, Excel and PowerPoint
 * themselves start from (Calibri 11, Letter, Spanish of Colombia).
 *
 * The engine can start from nothing, but its own blank document is set in a
 * Chinese typeface and marked as English. Other languages still get that one,
 * and so does Spanish if the file cannot be read: a plain page beats none.
 */
import { getLanguage } from '@ranuts/shared/i18n';

const NAMES: Record<string, string> = {
  '.docx': 'Documento1',
  '.xlsx': 'Libro1',
  '.pptx': 'Presentación1',
};

export async function blankDocument(ext: string): Promise<{ fileName: string; file?: File }> {
  const name = getLanguage() === 'es' ? NAMES[ext] : undefined;
  if (!name) return { fileName: `Untitled${ext}` };
  const fileName = name + ext;
  try {
    const response = await fetch(`/blank/blank${ext}`);
    const bytes = new Uint8Array(await response.arrayBuffer());
    // A host with a catch-all page answers 200 with HTML: look for the archive.
    if (response.ok && bytes[0] === 0x50 && bytes[1] === 0x4b) return { fileName, file: new File([bytes], fileName) };
  } catch {
    // Offline and never stored.
  }
  return { fileName };
}
