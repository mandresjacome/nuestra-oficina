/**
 * 21. A way into the full Paragraph dialog.
 *
 * The document editor has the dialog Word opens from the corner of its
 * Paragraph group -- special indents, outline level, line spacing, page
 * breaks, tabs -- but reaches it only through the side panel, which starts
 * closed. This puts a button next to the four fields of the Layout tab, and
 * makes "Line spacing options" in the Home tab open it, as in Word.
 */
import { t } from '@ranuts/shared/i18n';

interface EditorButton {
  setDisabled(disabled: boolean): void;
  isDisabled(): boolean;
  on(event: string, handler: () => void): void;
}
interface ToolbarControl extends EditorButton {
  $el: { closest(selector: string): ArrayLike<HTMLElement> };
}
interface DialogClass {
  (): void;
  prototype: { initialize(...args: unknown[]): unknown } & Record<string, unknown>;
}

type ParagraphWindow = Window & {
  $?: (element: HTMLElement) => unknown;
  DE?: {
    getController?(name: string): {
      toolbar?: {
        btnLineSpace?: ToolbarControl & {
          menu?: { on(event: string, handler: (menu: unknown, item: unknown) => void): void };
        };
        mnuLineSpaceOptions?: { value: string };
        numSpacingAfter?: ToolbarControl;
      };
      rightmenu?: { paragraphSettings?: { openAdvancedSettings?(): void } };
    };
    Views?: { ParagraphSettingsAdvanced?: DialogClass };
  };
  Common?: {
    UI?: { Button?: new (options: Record<string, unknown>) => EditorButton };
    Locale?: { getCurrentLanguage?(): string };
  };
  __ooParagraphOptions?: boolean;
};

/** Word's names in Spanish, where the vendor's translation uses others. */
const SPANISH: Record<string, string> = {
  textTitle: 'Párrafo',
  textHanging: 'Sangría francesa',
  textNoneSpecial: '(ninguna)',
  textBodyText: 'Texto independiente',
  strIndentsLineSpacing: 'Interlineado',
  strOrphan: 'Control de líneas viudas y huérfanas',
  strKeepLines: 'Conservar líneas juntas',
  strBreakBefore: 'Salto de página anterior',
};

/** Lines with the first one indented, between the arrows of the spacing. */
const ICON =
  '<svg xmlns="http://www.w3.org/2000/svg" width="28" height="28" fill="none" stroke="#000">' +
  '<path d="M15 5.5h10M11 10.5h14M11 15.5h14M11 20.5h14M5.5 4v19M3 6.5l2.5-2.5L8 6.5M3 20.5L5.5 23 8 20.5"/></svg>';

const CSS = `#oo-btn-paragraph-options .icon {
  width: 28px; height: 28px; background: currentColor;
  -webkit-mask: url("data:image/svg+xml,${encodeURIComponent(ICON)}") center / 28px 28px no-repeat;
  mask: url("data:image/svg+xml,${encodeURIComponent(ICON)}") center / 28px 28px no-repeat;
}`;

export function installParagraphOptions(win: Window): boolean {
  const frame = win as ParagraphWindow;
  if (frame.__ooParagraphOptions) return true;
  if (!frame.location?.pathname?.includes('/documenteditor/')) return true;
  const toolbar = frame.DE?.getController?.('Toolbar')?.toolbar;
  const Button = frame.Common?.UI?.Button;
  const Dialog = frame.DE?.Views?.ParagraphSettingsAdvanced;
  const model = toolbar?.btnLineSpace;
  const layout = toolbar?.numSpacingAfter?.$el.closest('.group')[0];
  if (!frame.$ || !Button || !model || !layout) return false;
  // Until its code arrives, this name holds the translated texts alone.
  if (typeof Dialog !== 'function') return false;

  const open = (): void =>
    frame.DE?.getController?.('RightMenu')?.rightmenu?.paragraphSettings?.openAdvancedSettings?.();

  const group = frame.document.createElement('div');
  group.className = 'group';
  const slot = frame.document.createElement('span');
  slot.className = 'btn-slot text x-huge';
  slot.id = 'slot-btn-paragraph-options';
  group.append(slot);
  const button = new Button({
    parentEl: frame.$(slot),
    id: 'oo-btn-paragraph-options',
    cls: 'btn-toolbar x-huge icon-top',
    iconCls: 'toolbar__icon oo-icon-paragraph',
    caption: t('paragraphOptions'),
    hint: t('paragraphOptionsHint'),
    disabled: model.isDisabled(),
    dataHint: '1',
    dataHintDirection: 'bottom',
    dataHintOffset: 'small',
  });
  button.on('click', open);
  layout.after(group);

  const options = toolbar.mnuLineSpaceOptions;
  if (options) {
    // Any other value: the vendor's answer to this one is the side panel.
    options.value = 'paragraph-dialog';
    model.menu?.on('item:click', (_menu, item) => {
      if (item === options) open();
    });
  }

  // Available exactly when line spacing is: that button already knows every
  // reason a paragraph cannot be changed.
  const { setDisabled } = model;
  model.setDisabled = function (disabled) {
    setDisabled.call(this, disabled);
    button.setDisabled(disabled);
  };

  if (frame.Common?.Locale?.getCurrentLanguage?.() === 'es') {
    const { initialize } = Dialog.prototype;
    // On opening rather than now: the vendor's own texts may land later.
    Dialog.prototype.initialize = function (...args) {
      Object.assign(Dialog.prototype, SPANISH);
      return initialize.apply(this, args);
    };
  }

  const css = frame.document.createElement('style');
  css.id = 'oo-paragraph-options-css';
  css.textContent = CSS;
  (frame.document.head || frame.document.documentElement).appendChild(css);
  frame.__ooParagraphOptions = true;
  return true;
}
