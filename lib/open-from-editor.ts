/**
 * Opening another file from the editor's File menu.
 *
 * Always in a window of its own, the way Word does it: the document already on
 * screen stays as it is, saved or not.
 */
import { DOCUMENT_TYPE_MAP } from '@ranuts/shared/document-utils';
import { t } from '@ranuts/shared/i18n';
import { getDocmentObj } from '@ranuts/shared/store';
import { APPS } from '../office-home/apps.mjs';
import { getActiveDocumentId } from './history/autosave';
import { formatRelativeTime } from './history/relative-time';
import { extensionOf } from './history/store';
import { stashPendingFile } from './pending-open';
import { pickFile, type PickedFile } from './pick-file';
import { listRecent, programOf, readRecentFile, rememberRecentFile } from './recent-files';

const MAX_IN_MENU = 12;

/** One line of the editor's own recent list. */
export interface RecentMenuItem {
  title: string;
  /** What its click gives back; see openRecentEntry. */
  url: string;
  folder: string;
  format: string;
}

function fail(message: string): void {
  (window as unknown as { message?: { error?: (text: string) => void } }).message?.error?.(message);
}

/** The program whose kind of document is on screen. */
function currentProgram() {
  const type = DOCUMENT_TYPE_MAP[extensionOf(getDocmentObj().fileName)];
  return APPS.find(({ ext }) => DOCUMENT_TYPE_MAP[ext] === type);
}

async function openWindow(url: string, name: string): Promise<void> {
  // Without a link back to this one: the browser then gives the new document
  // its own process, and does not hand it a copy of this session's storage.
  const launch = () => window.open(url, '_blank', 'noopener');
  // A blocked window is indistinguishable from an opened one without that
  // link, so check beforehand whether the click that led here still counts.
  if (navigator.userActivation?.isActive ?? true) {
    launch();
    return;
  }
  const { confirmDialog } = await import('./confirm-dialog');
  const confirmed = await confirmDialog({
    title: name,
    body: t('openInNewWindowBody'),
    confirmLabel: t('openInNewWindowConfirm'),
    cancelLabel: t('historyCancel'),
  });
  if (confirmed) launch();
}

async function openFile({ file, handle }: PickedFile): Promise<void> {
  const program = programOf(file.name);
  if (!program) {
    fail(t('openUnsupported'));
    return;
  }
  await rememberRecentFile(handle);
  if (!(await stashPendingFile(file))) {
    fail(t('openHandoffFailed'));
    return;
  }
  await openWindow(`/${program.path}/editor?locale=${document.documentElement.lang || 'es'}&open=local`, file.name);
}

/** File > Open. */
export async function openAnotherFile(): Promise<void> {
  const program = currentProgram() ?? APPS[0];
  const picked = await pickFile(program.opens, program.accepts);
  if (picked) await openFile(picked);
}

const escapeHtml = (text: string): string => text.replace(/[&<>"']/g, (character) => `&#${character.charCodeAt(0)};`);

export async function recentMenuItems(): Promise<RecentMenuItem[]> {
  const entries = await listRecent({ program: currentProgram()?.path, exceptCopy: getActiveDocumentId() });
  return entries.slice(0, MAX_IN_MENU).map(({ kind, id, name, program, at }) => ({
    // The editor writes both texts into its page as markup.
    title: escapeHtml(name),
    folder: escapeHtml(`${t(kind === 'file' ? 'recentOnDevice' : 'recentCopy')} · ${formatRelativeTime(at)}`),
    url: `${kind}:${program}:${id}`,
    format: extensionOf(name),
  }));
}

/** A click on one of recentMenuItems(). */
export async function openRecentEntry(item: Pick<RecentMenuItem, 'url'>): Promise<void> {
  const [kind, program, ...rest] = item.url.split(':');
  const id = rest.join(':');
  if (kind === 'copy') {
    const name = (await listRecent()).find((entry) => entry.kind === 'copy' && entry.id === id)?.name ?? '';
    await openWindow(
      `/${program}/editor?locale=${document.documentElement.lang || 'es'}&saved=${encodeURIComponent(id)}`,
      name,
    );
    return;
  }
  const read = await readRecentFile(Number(id));
  if (read === 'missing') fail(t('openRecentMissing'));
  else if (read === 'denied') fail(t('openRecentDenied'));
  else await openFile(read);
}
