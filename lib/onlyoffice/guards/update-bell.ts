/**
 * 23. A bell in the editor's bar when a newer version has been published.
 *
 * The editor is the window people leave open for days. It never reloads by
 * itself (lib/new-version.ts); the bell says there is something to update to
 * and, with unsaved work, offers to save it first.
 */
import { t } from '@ranuts/shared/i18n';
import { isEmbedMode } from '../../embed-mode';
import { onNewVersion } from '../../new-version';
import { hasUnsavedChanges } from '../../unsaved-guard';

type BellWindow = Window & {
  $?: (element: HTMLElement) => unknown;
  Common?: {
    UI?: { Button?: new (options: Record<string, unknown>) => { on(event: string, handler: () => void): void } };
    NotificationCenter?: { trigger(event: string): void };
  };
  __ooUpdateBell?: boolean;
};

const EDITORS = /\/(?:documenteditor|spreadsheeteditor|presentationeditor)\//;

const ICON =
  '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" fill="none" stroke="#000">' +
  '<path d="M4 14.5h12c-1.3-1.2-1.5-2.6-1.5-5.5a4.5 4.5 0 0 0-9 0c0 2.9-.2 4.3-1.5 5.5zM8.5 16.5a1.5 1.5 0 0 0 3 0"/></svg>';

const CSS = `#oo-btn-update { position: relative; }
#oo-btn-update .icon {
  width: 20px; height: 20px; background: #fff;
  -webkit-mask: url("data:image/svg+xml,${encodeURIComponent(ICON)}") center / 20px 20px no-repeat;
  mask: url("data:image/svg+xml,${encodeURIComponent(ICON)}") center / 20px 20px no-repeat;
}
#oo-btn-update::after {
  content: ''; position: absolute; top: 3px; right: 6px; width: 7px; height: 7px;
  border-radius: 50%; background: #ffd54a; pointer-events: none;
}`;

async function offerUpdate(frame: BellWindow): Promise<void> {
  const unsaved = hasUnsavedChanges();
  const { confirmDialog } = await import('../../confirm-dialog');
  const confirmed = await confirmDialog({
    title: t('updateTitle'),
    body: t(unsaved ? 'updateUnsavedBody' : 'updateBody'),
    confirmLabel: t(unsaved ? 'updateSave' : 'updateConfirm'),
    cancelLabel: t('updateLater'),
  });
  if (!confirmed) return;
  if (unsaved) frame.Common?.NotificationCenter?.trigger('leftmenu:save');
  // The address names the document, so the same one comes back.
  else window.location.reload();
}

export function installUpdateBell(win: Window): boolean {
  const frame = win as BellWindow;
  if (frame.__ooUpdateBell) return true;
  // The page around an embedded editor decides when it reloads.
  if (isEmbedMode() || !EDITORS.test(frame.location?.pathname ?? '')) return true;
  if (!frame.$ || !frame.Common?.UI?.Button || !frame.document.getElementById('slot-btn-back')) return false;
  frame.__ooUpdateBell = true;

  onNewVersion(() => {
    const back = frame.document?.getElementById('slot-btn-back');
    const Button = frame.Common?.UI?.Button;
    // The document of this frame may have been replaced by another since.
    if (!back || !Button || !frame.$) return;
    const css = frame.document.createElement('style');
    css.textContent = CSS;
    (frame.document.head || frame.document.documentElement).appendChild(css);
    const slot = frame.document.createElement('div');
    slot.className = 'btn-slot';
    back.before(slot);
    const button = new Button({
      parentEl: frame.$(slot),
      id: 'oo-btn-update',
      cls: 'btn-header',
      iconCls: 'toolbar__icon oo-icon-bell',
      hint: t('updateTitle'),
      dataHint: '0',
      dataHintDirection: 'bottom',
      dataHintOffset: 'big',
    });
    button.on('click', () => void offerUpdate(frame));
  });
  return true;
}
