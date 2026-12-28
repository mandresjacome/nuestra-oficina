import { OfficePackage } from './archive';
import { rememberDocx, repairConvertedDoc, repairSavedDocx } from './docx';
import type { RowMemory } from './docx';
import { rememberPptx, repairConvertedPpt, repairOpenedPptx, repairSavedPptx } from './pptx';
import type { SlideMemory } from './pptx';
import { repairConvertedXls, repairSavedXlsx } from './xlsx';

/** What the open document had that the editor will not hand back. */
export type OfficeMemory = { docx?: RowMemory; pptx?: SlideMemory };

export const LEGACY_FORMATS: Readonly<Record<string, string>> = { doc: 'docx', xls: 'xlsx', ppt: 'pptx' };

type Family = 'docx' | 'xlsx' | 'pptx';

/** Macro-enabled files and templates are the same packages under another extension. */
function familyOf(format: string): Family | null {
  if (/^do[ct][xm]$/.test(format)) return 'docx';
  if (/^xl[st][xm]$/.test(format)) return 'xlsx';
  return /^p(?:p[st]|ot)[xm]$/.test(format) ? 'pptx' : null;
}

/**
 * A repair never stands between the user and the document: anything unexpected
 * leaves the bytes exactly as the converter produced them.
 */
async function repairing(bytes: Uint8Array, repair: (file: OfficePackage) => Promise<void>): Promise<Uint8Array> {
  try {
    const file = OfficePackage.open(bytes);
    if (!file) return bytes;
    await repair(file);
    return await file.save();
  } catch (error) {
    console.warn('Office repair skipped:', error);
    return bytes;
  }
}

/** Fix the OOXML x2t makes out of a .doc / .xls / .ppt. */
export const repairConverted = (bytes: Uint8Array, from: string, original: Uint8Array): Promise<Uint8Array> =>
  repairing(bytes, async (file) => {
    if (from === 'doc') await repairConvertedDoc(file);
    else if (from === 'xls') await repairConvertedXls(file);
    else if (from === 'ppt') await repairConvertedPpt(file, original);
  });

/** Before the editor reads an OOXML file: adjust what it misreads, note what it will drop. */
export async function prepareOpened(
  bytes: Uint8Array,
  format: string,
): Promise<{ bytes: Uint8Array; memory: OfficeMemory }> {
  const memory: OfficeMemory = {};
  const family = familyOf(format);
  if (family !== 'docx' && family !== 'pptx') return { bytes, memory };
  const prepared = await repairing(bytes, async (file) => {
    if (family === 'docx') memory.docx = await rememberDocx(file);
    else {
      memory.pptx = await rememberPptx(file);
      await repairOpenedPptx(file);
    }
  });
  return { bytes: prepared, memory };
}

/** x2t scales VML opacity past 100%, and Office calls the whole file corrupt. */
const clampAlpha = (xml: string): string =>
  xml.replace(/(<(?:a|w14):alpha (?:w14:)?val=")(\d{6,})(?=")/g, (tag, open: string, value: string) =>
    Number(value) > 100000 ? `${open}100000` : tag,
  );

/** After saving: correct what is written wrong and restore what the editor dropped. */
export async function repairSaved(bytes: Uint8Array, format: string, memory: OfficeMemory): Promise<Uint8Array> {
  const family = familyOf(format);
  if (!family) return bytes;
  return repairing(bytes, async (file) => {
    for (const name of file.names()) if (/^(?:word|ppt|xl)\/.*\.xml$/.test(name)) await file.edit(name, clampAlpha);
    if (family === 'xlsx') await repairSavedXlsx(file);
    else if (family === 'docx') await repairSavedDocx(file, memory.docx ?? []);
    else if (memory.pptx) await repairSavedPptx(file, memory.pptx);
  });
}
