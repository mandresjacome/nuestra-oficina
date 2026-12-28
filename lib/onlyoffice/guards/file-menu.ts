/**
 * 22. "Open" and the recent files in the File menu of the three editors.
 *
 * Both exist in the vendor build: Open only for its desktop program, and the
 * recent list only for a server that supplies one address per file. Here
 * neither is an address, so what they do is ours (lib/open-from-editor.ts).
 *
 * With something to show, the recent list is also what File opens on.
 */
import { t } from '@ranuts/shared/i18n';
import { isEmbedMode } from '../../embed-mode';
import { openAnotherFile, openRecentEntry, recentMenuItems } from '../../open-from-editor';

interface FileMenu {
  rendered: boolean;
  /** The panel shown last, which is the one the menu opens on again. */
  active?: string;
  items: unknown[];
  panels?: { recent?: { viewRecentPicker?: { emptyText: string } } };
  $el: { find(selector: string): { length: number; [index: number]: HTMLElement } };
  btnFileOpenCaption: string;
  render(): void;
  hide(): void;
  on(event: string, handler: () => void): void;
  fireEvent(event: string, args?: unknown[]): unknown;
}

type EditorNamespace = {
  getController?(name: string): { leftMenu?: { getMenu?(name: string): FileMenu | null }; mode?: unknown } | undefined;
};
type FileMenuWindow = Window & {
  $?: (element: HTMLElement) => unknown;
  DE?: EditorNamespace;
  SSE?: EditorNamespace;
  PE?: EditorNamespace;
  Common?: {
    UI?: { MenuItem?: new (options: Record<string, unknown>) => unknown };
    NotificationCenter?: { trigger(event: string, data: unknown): void };
    Controllers?: { LaunchController?: { isScriptLoaded?(): boolean } };
  };
  __ooFileMenu?: boolean;
};

const EDITORS = /\/(?:documenteditor|spreadsheeteditor|presentationeditor)\//;

function addOpenItem(frame: FileMenuWindow, menu: FileMenu): void {
  if (menu.$el.find('#fm-btn-local-open').length) return;
  const recent = menu.$el.find('#fm-btn-recent')[0];
  const MenuItem = frame.Common?.UI?.MenuItem;
  if (!recent || !MenuItem || !frame.$) return;
  const element = frame.document.createElement('li');
  element.id = 'fm-btn-local-open';
  element.className = 'fm-btn';
  recent.before(element);
  menu.items.push(
    new MenuItem({
      el: frame.$(element),
      action: 'file:open',
      caption: menu.btnFileOpenCaption,
      canFocused: false,
      dataHint: 1,
      dataHintDirection: 'left-top',
      dataHintOffset: [-2, 22],
      iconCls: 'menu__icon btn-open',
    }),
  );
}

export function installFileMenu(win: Window): boolean {
  const frame = win as FileMenuWindow;
  if (frame.__ooFileMenu) return true;
  // The document of an embedded editor belongs to the page around it.
  if (isEmbedMode() || !EDITORS.test(frame.location?.pathname ?? '')) return true;
  const left = (frame.DE ?? frame.SSE ?? frame.PE)?.getController?.('LeftMenu');
  const menu = left?.leftMenu?.getMenu?.('file');
  if (!menu || !left?.mode || !frame.Common?.Controllers?.LaunchController?.isScriptLoaded?.()) return false;
  // Built on first use otherwise, and it has to exist to know what it opens on.
  if (!menu.rendered) menu.render();
  if (!menu.panels) return false;

  addOpenItem(frame, menu);
  const picker = menu.panels.recent?.viewRecentPicker;
  if (picker) picker.emptyText = t('recentEmpty');

  const refresh = async (): Promise<number> => {
    const items = await recentMenuItems();
    frame.Common?.NotificationCenter?.trigger('update:recents', items);
    return items.length;
  };
  const openOnRecent = (count: number): void => {
    menu.active = count && picker ? 'recent' : undefined;
  };

  const { fireEvent } = menu;
  menu.fireEvent = function (event, args) {
    if (event === 'recent:open') {
      menu.hide();
      void openRecentEntry({ url: String(args?.[1]) });
      return true;
    }
    if (event === 'item:click' && args?.[1] === 'file:open') {
      menu.hide();
      void openAnotherFile();
      return true;
    }
    return fireEvent.call(this, event, args);
  };
  menu.on('menu:show', () => void refresh());
  menu.on('menu:hide', () => void refresh().then(openOnRecent));
  void refresh().then(openOnRecent);

  frame.__ooFileMenu = true;
  return true;
}
