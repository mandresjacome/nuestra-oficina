import type { OfficePackage } from './archive';
import { SPANISH_FUNCTION_NAMES } from './function-names';

const SHEET = /^xl\/worksheets\/[^/]+\.xml$/;
const TABLE = /^xl\/tables\/[^/]+\.xml$/;

const NAMES = Object.keys(SPANISH_FUNCTION_NAMES)
  .sort((a, b) => b.length - a.length)
  .map((name) => name.replace(/\./g, '\\.'))
  .join('|');
const SPANISH_CALL = new RegExp(`(?<![\\p{L}\\p{N}_.])(?:${NAMES})(?=\\()`, 'giu');

/** English function names, leaving string literals and quoted sheet names alone. */
export function translateFormula(formula: string): string {
  return formula
    .split(/("(?:[^"]|"")*"|&quot;.*?&quot;|'(?:[^']|'')*')/)
    .map((piece, index) =>
      index % 2 ? piece : piece.replace(SPANISH_CALL, (name) => SPANISH_FUNCTION_NAMES[name.toUpperCase()] ?? name),
    )
    .join('');
}

const translateFormulas = (xml: string): string =>
  xml.replace(
    /(<(f|formula|formula1|formula2|definedName)(?: [^>]*)?>)([^<]+)(<\/\2>)/g,
    (_, open: string, _tag, formula: string, close: string) => open + translateFormula(formula) + close,
  );

/** x2t turns the hidden `_xlfn.*` markers of a .xls into visible-to-nobody `#NAME?` names. */
const dropFutureFunctionNames = (xml: string): string =>
  xml.replace(/<definedName [^>]*name="_xl(?:fn|pm|ws)\.[^>]*>#NAME\?<\/definedName>/g, '');

/**
 * A .xls table with a totals row arrives with that row counted as data, which is
 * what makes a pivot over the table refuse to refresh in Excel.
 */
function restoreTotalsRow(table: string, sheet: string): string {
  if (/<table [^>]*totalsRowCount=/.test(table)) return table;
  const ref = /<table [^>]*?\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(table);
  if (!ref) return table;
  const [, left, top, right, bottom] = ref;
  const row = new RegExp(`<row [^>]*\\br="${bottom}"[^>]*>.*?</row>`, 's').exec(sheet)?.[0] ?? '';
  if (!/<f[^>]*>SUBTOTAL\(1?\d{1,2},/.test(row)) return table;
  return table
    .replace(/<table /, '<table totalsRowCount="1" ')
    .replace(/(<autoFilter [^>]*\bref=")[^"]*"/, `$1${left}${top}:${right}${Number(bottom) - 1}"`);
}

/** "As many pages as needed" is a zero, which x2t leaves out; the default for a missing value is one page. */
const restorePageFit = (xml: string): string =>
  xml
    .replace(/<pageSetup (?![^>]*\bfitToHeight=)(?=[^>]*\bfitToWidth=)/, '<pageSetup fitToHeight="0" ')
    .replace(/<pageSetup (?![^>]*\bfitToWidth=)(?=[^>]*\bfitToHeight=)/, '<pageSetup fitToWidth="0" ');

/** The package x2t made out of a .xls, before the editor reads it. */
export async function repairConvertedXls(file: OfficePackage): Promise<void> {
  const names = file.names();
  for (const name of names.filter((entry) => SHEET.test(entry))) {
    await file.edit(name, (xml) => restorePageFit(translateFormulas(xml)));
    const rels = await file.text(name.replace(/([^/]+)$/, '_rels/$1.rels'));
    const sheet = rels && (await file.text(name));
    if (!sheet) continue;
    for (const [, target] of rels.matchAll(/Target="[^"]*?(tables\/[^"/]+\.xml)"/g)) {
      const table = `xl/${target}`;
      if (TABLE.test(table)) await file.edit(table, (xml) => restoreTotalsRow(xml, sheet));
    }
  }
  await file.edit('xl/workbook.xml', (xml) => translateFormulas(dropFutureFunctionNames(xml)));
}

/**
 * The editor keeps Excel's built-in names without their `_xlnm.` prefix and saves
 * them that way, so Excel sees an ordinary name and stops repeating the title rows.
 */
export async function repairSavedXlsx(file: OfficePackage): Promise<void> {
  await file.edit('xl/workbook.xml', (xml) =>
    xml.replace(/<definedName [^>]*>/g, (tag) =>
      /\blocalSheetId="/.test(tag) ? tag.replace(/\bname="(Print_Titles|Print_Area)"/, 'name="_xlnm.$1"') : tag,
    ),
  );
}
