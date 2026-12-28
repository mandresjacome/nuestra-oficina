import { describe, expect, it, vi } from 'vitest';
import { fitName, installStyleGallery } from '../../lib/onlyoffice/guards/style-gallery';

const measure = (text: string) => text.length;

function editorWindow(pathname = '/web-apps/apps/documenteditor/main/index.html') {
  class StylePreviewGenerator {
    STYLE_THUMBNAIL_WIDTH = 144;
    STYLE_THUMBNAIL_HEIGHT = 80;
    stylePainter = { STYLE_THUMBNAIL_WIDTH: 104, STYLE_THUMBNAIL_HEIGHT: 40 };
    styleManager = { Get: (id: string) => ({ Link: id === 'Heading1' ? 'Heading1Char' : null }) };
    OnBegin() {}
    GeneratePreview() {
      return { uiPriority: 9 };
    }
  }
  const drawn: Array<{ name: string; height: number }> = [];
  Object.assign(StylePreviewGenerator.prototype, {
    drawStyle(this: StylePreviewGenerator, _api: unknown, _graphics: unknown, _style: unknown, name: string) {
      drawn.push({ name, height: this.STYLE_THUMBNAIL_HEIGHT });
    },
  });
  const GenerateStyles = vi.fn();
  const win = {
    location: { pathname },
    document: document.implementation.createHTMLDocument(),
    AscCommon: { StylePreviewGenerator } as Record<string, unknown>,
    Asc: { editor: { GenerateStyles } },
    styles: undefined as unknown,
  };
  return { win, drawn, GenerateStyles, install: () => installStyleGallery(win as unknown as Window) };
}

describe('style gallery', () => {
  it('waits for the document SDK, and asks nothing of the other editors', () => {
    const waiting = editorWindow();
    waiting.win.AscCommon = {};
    expect(waiting.install()).toBe(false);
    const cells = editorWindow('/web-apps/apps/spreadsheeteditor/main/index.html');
    expect(cells.install()).toBe(true);
    expect(cells.win.document.getElementById('oo-style-gallery-css')).toBeNull();
  });

  it('draws a sample above and the name below', () => {
    const { win, drawn, install } = editorWindow();
    expect(install()).toBe(true);
    expect(install()).toBe(true);
    expect(win.document.querySelectorAll('#oo-style-gallery-css')).toHaveLength(1);

    const fillText = vi.fn();
    const context = {
      canvas: {},
      measureText: (text: string) => ({ width: text.length }),
      fillText,
      ...Object.fromEntries(
        ['save', 'restore', 'setTransform', 'drawImage', 'scale', 'fillRect'].map((name) => [name, vi.fn()]),
      ),
    };
    const Generator = win.AscCommon.StylePreviewGenerator as new () => {
      STYLE_THUMBNAIL_HEIGHT: number;
      drawStyle(api: unknown, graphics: unknown, style: { Id: string }, name: string): void;
    };
    const generator = new Generator();
    generator.drawStyle({}, { m_oContext: context }, { Id: 'Normal' }, 'Normal');
    generator.drawStyle({}, { m_oContext: context }, { Id: 'Heading1' }, 'Título 1');
    // At 2x: the sample gets the top 25 of 40 px, and the size is put back.
    expect(drawn.map(({ height }) => height)).toEqual([50, 50]);
    expect(drawn[0].name).toMatch(/^AaBbCc/);
    expect(generator.STYLE_THUMBNAIL_HEIGHT).toBe(80);
    expect(fillText.mock.calls.map(([text]) => text)).toEqual(['¶ Normal', 'Título 1']);
  });

  it('puts the styles hidden until used after all the others', () => {
    const { win, install } = editorWindow();
    install();
    const Generator = win.AscCommon.StylePreviewGenerator as new () => {
      GeneratePreview(style: { GetSemiHidden(): boolean }): { uiPriority: number };
    };
    const generator = new Generator();
    expect(generator.GeneratePreview({ GetSemiHidden: () => false }).uiPriority).toBe(9);
    expect(generator.GeneratePreview({ GetSemiHidden: () => true }).uiPriority).toBeGreaterThan(99);
  });

  it('redraws a set that was drawn before it landed', () => {
    const early = editorWindow();
    early.install();
    expect(early.GenerateStyles).not.toHaveBeenCalled();
    const late = editorWindow();
    late.win.styles = {};
    late.install();
    expect(late.GenerateStyles).toHaveBeenCalledOnce();
  });

  it('cuts long names with an ellipsis', () => {
    expect(fitName('Normal', 6, measure)).toBe('Normal');
    expect(fitName('Sin espaciado', 9, measure)).toBe('Sin espa…');
    expect(fitName('Cita destacada', 6, measure)).toBe('Cita…');
  });
});
