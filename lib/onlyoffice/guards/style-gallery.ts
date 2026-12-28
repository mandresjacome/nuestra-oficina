/**
 * 20. The Home tab's paragraph styles, laid out the way Word does it.
 *
 * The SDK writes each style's own name in its own formatting, in 104x40 tiles.
 * Here a tile is a sample of the formatting with the name underneath, narrow
 * enough for Title and Subtitle to be on the bar without opening the list.
 *
 * The tile stays one bitmap drawn by the SDK's preview generator: its drawing
 * is confined to the top of the canvas and the name is added below.
 */
const TILE_WIDTH = 72;
const TILE_HEIGHT = 40;
const SAMPLE_HEIGHT = 25;
const SAMPLE = 'AaBbCcDdEe';
/** Where the text starts. The SDK's own 10 are canvas pixels, whatever the screen. */
const SAMPLE_LEFT = 5;
const SDK_SAMPLE_LEFT = 10;
const NAME_FONT = "11px 'Segoe UI', system-ui, Arial, sans-serif";
const NAME_COLOR = '#444444';
/** After every style on offer, for those the document marks as not in use. */
const LAST_PRIORITY = 1000;

const CSS = [
  `#slot-field-styles .style > div { width: ${TILE_WIDTH}px !important; height: ${TILE_HEIGHT}px !important; }`,
  '#slot-field-styles .item { border-color: transparent; }',
].join('\n');

interface DocumentStyle {
  Link?: string | null;
  GetSemiHidden?(): boolean | null | undefined;
}

interface Generator {
  STYLE_THUMBNAIL_WIDTH: number;
  STYLE_THUMBNAIL_HEIGHT: number;
  stylePainter: { STYLE_THUMBNAIL_WIDTH: number; STYLE_THUMBNAIL_HEIGHT: number };
  styleManager?: { Get(id: string): DocumentStyle | null } | null;
  OnBegin(api: unknown): void;
  GeneratePreview(style: DocumentStyle): { uiPriority?: number | null };
  drawStyle(
    api: unknown,
    graphics: { m_oContext: CanvasRenderingContext2D },
    style: { Id: string },
    name: string,
  ): void;
}

type StyleWindow = Window & {
  Asc?: { editor?: { GenerateStyles?(): void } };
  /** The toolbar's copy of the last set of tiles it received. */
  styles?: unknown;
  DE?: { getController?(name: string): { toolbar?: { listStyles?: { itemWidth: number } } } | undefined };
  AscCommon?: { StylePreviewGenerator?: { prototype: Generator } };
  __ooStyleGallery?: boolean;
};

/** The name cut to `width`, ending in an ellipsis when something was lost. */
export function fitName(name: string, width: number, measure: (text: string) => number): string {
  if (measure(name) <= width) return name;
  let end = name.length;
  while (end > 0 && measure(`${name.slice(0, end).trimEnd()}…`) > width) end--;
  return `${name.slice(0, end).trimEnd()}…`;
}

export function installStyleGallery(win: Window): boolean {
  const frame = win as StyleWindow;
  if (frame.__ooStyleGallery) return true;
  // Only the document editor has the gallery; nothing to wait for elsewhere.
  if (!frame.location?.pathname?.includes('/documenteditor/')) return true;
  const generator = frame.AscCommon?.StylePreviewGenerator?.prototype;
  if (typeof generator?.drawStyle !== 'function') return false;

  const { OnBegin, GeneratePreview, drawStyle } = generator;

  generator.OnBegin = function (api) {
    this.stylePainter.STYLE_THUMBNAIL_WIDTH = TILE_WIDTH;
    this.stylePainter.STYLE_THUMBNAIL_HEIGHT = TILE_HEIGHT;
    // How many tiles the bar shows is worked out from this one.
    const strip = frame.DE?.getController?.('Toolbar')?.toolbar?.listStyles;
    if (strip) strip.itemWidth = TILE_WIDTH;
    OnBegin.call(this, api);
  };

  // Word leaves out the styles marked as hidden until used (headings 4 to 9
  // of a new document). There is no other list to reach them from here, so
  // they go to the end instead.
  generator.GeneratePreview = function (style) {
    const image = GeneratePreview.call(this, style);
    if (style.GetSemiHidden?.()) image.uiPriority = LAST_PRIORITY + (image.uiPriority ?? 0);
    return image;
  };

  generator.drawStyle = function (api, graphics, style, name) {
    const context = graphics.m_oContext;
    const width = this.STYLE_THUMBNAIL_WIDTH;
    const height = this.STYLE_THUMBNAIL_HEIGHT;
    const scale = width / TILE_WIDTH;
    const sampleHeight = Math.round(SAMPLE_HEIGHT * scale);

    // The SDK also keeps 5px clear on the right; hand it back that much more,
    // so the sample still reaches the edge once it is moved over.
    const shift = Math.max(0, Math.round(SDK_SAMPLE_LEFT - SAMPLE_LEFT * scale));
    this.STYLE_THUMBNAIL_WIDTH = width + shift;
    this.STYLE_THUMBNAIL_HEIGHT = sampleHeight;
    try {
      drawStyle.call(this, api, graphics, style, SAMPLE);
    } finally {
      this.STYLE_THUMBNAIL_WIDTH = width;
      this.STYLE_THUMBNAIL_HEIGHT = height;
    }

    context.save();
    context.setTransform(1, 0, 0, 1, 0, 0);
    context.drawImage(context.canvas, -shift, 0);
    context.fillStyle = '#FFFFFF';
    context.fillRect(width - shift, 0, shift, height);
    context.scale(scale, scale);
    context.fillRect(0, SAMPLE_HEIGHT, TILE_WIDTH, TILE_HEIGHT - SAMPLE_HEIGHT);
    context.fillStyle = NAME_COLOR;
    context.font = NAME_FONT;
    context.textAlign = 'center';
    context.textBaseline = 'alphabetic';
    // Word's mark for a style that applies to the whole paragraph only.
    const label = this.styleManager?.Get(style.Id)?.Link ? name : `¶ ${name}`;
    const fitted = fitName(label, TILE_WIDTH - 4, (text) => context.measureText(text).width);
    context.fillText(fitted, TILE_WIDTH / 2, TILE_HEIGHT - 4);
    context.restore();
  };

  const css = frame.document.createElement('style');
  css.id = 'oo-style-gallery-css';
  css.textContent = CSS;
  (frame.document.head || frame.document.documentElement).appendChild(css);
  frame.__ooStyleGallery = true;

  // Landed after the first set was drawn: ask for it again.
  if (frame.styles) frame.Asc?.editor?.GenerateStyles?.();
  return true;
}
