/**
 * 24. This computer's fonts in the editor's catalog.
 *
 * The catalog is three globals that a vendor script assigns and the engine
 * reads once, so the local fonts have to be in them from the start: this runs
 * from the pre-vendor bootstrap, with the list lib/local-fonts prepared before
 * the frame existed. Without that list nothing here is installed.
 *
 * The engine then asks for `…/fonts/local-<n>` as for any other font, and the
 * request is answered from the disk instead of from the network.
 */
import { localFaceAt, localFaces, localFaceUrl } from '../../local-fonts';
import { type CatalogRow, extendSprite, localFiles, localRows, localSelection } from '../../local-fonts/catalog';

type FontsWindow = Window & { XMLHttpRequest: typeof XMLHttpRequest; __ooLocalFonts?: boolean };

const SPRITE = /\/fonts_thumbnail[^/]*\.png\.bin$/;
/** Liberation Sans, for a font removed from the computer since it was listed. */
const ANY_FONT = '/fonts/062';

/** Pass every value the vendor assigns to `name` through `change`. */
function rewrite<T>(win: Window, name: string, change: (value: T) => T): void {
  let current: T | undefined;
  Object.defineProperty(win, name, {
    configurable: true,
    enumerable: true,
    get: () => current,
    set: (value: T | undefined) => {
      current = value ? change(value) : value;
    },
  });
}

export function installLocalFonts(win: Window): void {
  const frame = win as FontsWindow;
  const faces = localFaces();
  if (frame.__ooLocalFonts || !faces.length) return;
  frame.__ooLocalFonts = true;

  let firstPosition = 0;
  let rows: CatalogRow[] = [];
  rewrite<string[]>(win, '__fonts_files', (files) => {
    firstPosition = files.length;
    return [...files, ...localFiles(faces)];
  });
  rewrite<CatalogRow[]>(win, '__fonts_infos', (shipped) => (rows = localRows(shipped, faces, firstPosition)));
  rewrite<string>(win, 'g_fonts_selection_bin', (index) => localSelection(index, faces));

  const sprite = async (url: string): Promise<string> => {
    const response = await fetch(new URL(url, win.location.href));
    return URL.createObjectURL(await extendSprite(await response.arrayBuffer(), rows));
  };
  const answers = new WeakMap<XMLHttpRequest, () => Promise<string>>();
  const { prototype } = frame.XMLHttpRequest;
  const { open, send } = prototype;
  prototype.open = function (this: XMLHttpRequest, method: string, url: string | URL, ...rest: unknown[]) {
    const address = String(url);
    const face = localFaceAt(address);
    if (face >= 0) answers.set(this, () => localFaceUrl(face).catch(() => ANY_FONT));
    else if (SPRITE.test(address)) answers.set(this, () => sprite(address).catch(() => address));
    else answers.delete(this);
    return Reflect.apply(open, this, [method, url, ...rest]) as void;
  } as typeof open;
  prototype.send = function (this: XMLHttpRequest, body) {
    const answer = answers.get(this);
    if (!answer) return send.call(this, body);
    void answer().then((address) => {
      const { responseType } = this;
      open.call(this, 'GET', address, true);
      this.responseType = responseType;
      send.call(this);
    });
  };
}
