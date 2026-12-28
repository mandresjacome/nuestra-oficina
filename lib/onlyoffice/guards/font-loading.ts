/**
 * 15. Font-load acceleration.
 *
 * The SDK's CFontLoader works through fonts_loading strictly one family at a
 * time (LoadFontAsync for the faces of fonts_loading[0], poll every 50ms until
 * they land, shift, repeat), so a real CJK deck's 30 families cost 30 serial
 * round trips of multi-MB downloads -- minutes on a cold CDN path.
 *
 * Coordinated patches, all semantics-preserving on the happy path:
 * 15a. IsNeedDefaultFonts -> false: Word/Slide preload Arial/Symbol/Wingdings/
 *    Courier/Times (12 files, 3.2 MB) on every open "just in case"; the runtime
 *    path (LoadDocumentFonts2) already fetches any of them on first actual use.
 * 15b. After the vendor enqueues the document's fonts, kick off LoadFontAsync
 *    for every still-unloaded face of every queued family at once.
 * 15c. Removed: narrowing NeedStyles to the faces Document_CreateFontMap saw.
 *    The vendor's CheckFontLoadStyles indexes faces by FontStyle (Bold 1,
 *    Italic 2) but reads slot 1 as Italic and slot 2 as Bold, so any request
 *    other than 15 loads the wrong file; CreateFontMap also misses bold runs.
 *    Italic text overlapped or the document failed to open. Keep the vendor's
 *    15 (every face). The pure helpers below are only kept for their unit test.
 */

/** NeedStyles face bits used by AscFonts / CFontLoader. */
export const NEED_STYLE_R = 1;
export const NEED_STYLE_I = 2;
export const NEED_STYLE_B = 4;
export const NEED_STYLE_BI = 8;
export const NEED_STYLE_ALL = 15;

/** CreateFontMap Style (Bold?1:0)+(Italic?2:0) → NeedStyles face bit. */
export function styleFlagToNeedStyles(style: number): number {
  switch (style & 3) {
    case 1:
      return NEED_STYLE_B;
    case 2:
      return NEED_STYLE_I;
    case 3:
      return NEED_STYLE_BI;
    default:
      return NEED_STYLE_R;
  }
}

/**
 * Collapse Document_CreateFontMap() output into family → NeedStyles.
 * Always includes Regular so a family never lands with NeedStyles 0 (vendor
 * treats 0 as 15 via `x || 15` in the CFont constructor).
 */
export function needStylesByFamilyFromFontMap(fontMap: Record<string, unknown>): Record<string, number> {
  const out: Record<string, number> = {};
  for (const [key, value] of Object.entries(fontMap)) {
    if (value && typeof value === 'object' && 'Name' in (value as object)) {
      const entry = value as { Name: unknown; Style?: unknown };
      const name = String(entry.Name ?? '');
      if (!name) continue;
      const style = typeof entry.Style === 'number' ? entry.Style : 0;
      out[name] = (out[name] ?? 0) | styleFlagToNeedStyles(style) | NEED_STYLE_R;
      continue;
    }
    // AscFormat.checkThemeFonts replaces +mj-lt placeholders with real family
    // names whose value is the number 1 (not a {Name,Style} entry).
    if (value === 1 || value === true) {
      if (!key || key.startsWith('+')) continue;
      out[key] = (out[key] ?? 0) | NEED_STYLE_R;
    }
  }
  return out;
}

export function clampNeedStylesForFamily(requested: number | undefined, known: number | undefined): number {
  if (known !== undefined) {
    // Always keep Regular. Also keep Italic: the word/slide chrome and some
    // theme placeholders render italic without a body run that CreateFontMap
    // would have seen; dropping it produced tip-level asc_onError -25 on open.
    return known | NEED_STYLE_R | NEED_STYLE_I;
  }
  // Fonts on the open list but absent from CreateFontMap are often style-sheet
  // / theme faces that Get_AllFontNames saw and CreateFontMap has not walked
  // yet. Keep the vendor request (usually 15) so a heading style that is bold
  // in the stylesheet but unused in body text still has its face.
  if (requested === undefined || requested === 0) return NEED_STYLE_ALL;
  return requested;
}

type FontLoader = {
  fonts_loading?: Array<{
    indexR: number;
    indexI: number;
    indexB: number;
    indexBI: number;
    needR?: boolean;
    needI?: boolean;
    needB?: boolean;
    needBI?: boolean;
    NeedStyles?: number;
  }>;
  fontFiles?: Array<{ CheckLoaded: () => boolean; LoadFontAsync: (path: string, cb: unknown) => unknown }>;
  fontFilesPath?: string;
  AddLoadFonts?: (name: string, styles?: number) => unknown;
  LoadDocumentFonts?: (...args: unknown[]) => unknown;
  LoadDocumentFonts2?: (...args: unknown[]) => unknown;
};

type EditorApi = {
  IsNeedDefaultFonts?: () => boolean;
  FontLoader?: FontLoader;
};

type FontWindow = Window & {
  Asc?: { editor?: EditorApi };
  AscCommon?: { g_font_loader?: FontLoader };
  __ooFontLoadAccelerated?: boolean;
};

export function installFontLoadAcceleration(win: Window): boolean {
  const fontWin = win as FontWindow;
  const fontApi = fontWin.Asc?.editor;
  if (!fontApi) return false;

  const loader = fontWin.AscCommon?.g_font_loader ?? fontApi.FontLoader;
  if (loader && typeof loader.LoadDocumentFonts === 'function' && !fontWin.__ooFontLoadAccelerated) {
    fontApi.IsNeedDefaultFonts = () => false;
    if (fontApi.FontLoader !== loader) fontApi.FontLoader = loader;

    const prefetchQueued = () => {
      const files = loader.fontFiles;
      const path = loader.fontFilesPath;
      if (!files || typeof path !== 'string') return;
      let started = 0;
      for (const info of loader.fonts_loading || []) {
        // NeedStyles 15 (all faces) is what the loader itself resolves to when
        // it later inspects the entry; mirror that superset so no face the poll
        // will wait for is left un-requested.
        const wantAll = info.NeedStyles === undefined || (info.NeedStyles & NEED_STYLE_ALL) === NEED_STYLE_ALL;
        const faces: Array<[boolean | undefined, number]> = [
          [wantAll || info.needR, info.indexR],
          [wantAll || info.needI, info.indexI],
          [wantAll || info.needB, info.indexB],
          [wantAll || info.needBI, info.indexBI],
        ];
        for (const [need, idx] of faces) {
          if (!need || idx < 0) continue;
          const file = files[idx];
          if (!file || file.CheckLoaded()) continue;
          try {
            // LoadFontAsync is idempotent per file: it returns early once a
            // fetch is in flight (Status !== -1).
            file.LoadFontAsync(path, null);
            started++;
          } catch {
            // leave that face to the vendor's serial path
          }
        }
      }
      if (started) console.log(`[OO] font prefetch: ${started} face(s) requested in parallel`);
    };

    const origLoad = loader.LoadDocumentFonts.bind(loader);
    loader.LoadDocumentFonts = (...args: unknown[]) => {
      const out = origLoad(...args);
      try {
        prefetchQueued();
      } catch {
        // acceleration is best-effort
      }
      return out;
    };

    if (typeof loader.LoadDocumentFonts2 === 'function') {
      const origLoad2 = loader.LoadDocumentFonts2.bind(loader);
      loader.LoadDocumentFonts2 = (...args: unknown[]) => {
        const out = origLoad2(...args);
        try {
          prefetchQueued();
        } catch {
          // acceleration is best-effort
        }
        return out;
      };
    }

    fontWin.__ooFontLoadAccelerated = true;
    console.log('[OO] font-load acceleration installed (no default-font preload, parallel prefetch)');
  }
  return Boolean(fontWin.__ooFontLoadAccelerated);
}
