import { deleteDoc, pruneExpired } from '../lib/history/store';
import { stashPendingFile } from '../lib/pending-open';
import { onNewVersion } from '../lib/new-version';
import { pickFile } from '../lib/pick-file';
import {
  forgetRecentFile,
  listRecent,
  programOf,
  readRecentFile,
  rememberRecentFile,
  type RecentEntry,
} from '../lib/recent-files';
import './home.css';

/** Chromium only: the browser's own offer to install the page. */
type InstallOffer = Event & { prompt: () => Promise<unknown> };
declare global {
  interface Window {
    __installOffer?: InstallOffer;
    __prepareLocalNavigation?: () => Promise<void>;
    /** Chromium only: the file an installed program was opened with. */
    launchQueue?: {
      setConsumer: (consumer: (launch: { files?: readonly FileSystemFileHandle[] }) => void) => void;
    };
  }
}

const RECENT = 8;
const current = document.body.dataset.app;

const notice = document.querySelector<HTMLElement>('[data-notice]');
function say(message: string): void {
  if (!notice) return;
  notice.textContent = message;
  notice.hidden = false;
}

/** `handle`: the browser's reference to the file, for the recent list. */
async function open(file: File, handle?: FileSystemFileHandle): Promise<void> {
  const app = programOf(file.name);
  if (!app) {
    say(
      /\.pdf$/i.test(file.name)
        ? 'Los PDF se abren en Nuestro PDF.'
        : 'Ese archivo no se puede abrir aquí. Sirven los de Word, Excel y PowerPoint.',
    );
    return;
  }
  if (!(await stashPendingFile(file))) {
    say('El navegador no dejó pasar el archivo. Si estás en una ventana de incógnito, prueba en una normal.');
    return;
  }
  await rememberRecentFile(handle);
  // A first visit is still installing the worker the editor relies on.
  await window.__prepareLocalNavigation?.();
  location.href = `/${app.path}/editor?locale=es&open=local`;
}

for (const button of document.querySelectorAll<HTMLElement>('[data-open]')) {
  button.addEventListener('click', async () => {
    const extensions = (button.dataset.open ?? '').split(',').map((ext) => ext.replace('.', ''));
    const picked = await pickFile(extensions, 'Archivos que se pueden abrir');
    if (picked) await open(picked.file, picked.handle);
  });
}

let depth = 0;
const dragging = (step: number): void => {
  depth = Math.max(0, depth + step);
  document.body.classList.toggle('dragging', depth > 0);
};
addEventListener('dragenter', () => dragging(1));
addEventListener('dragleave', () => dragging(-1));
addEventListener('dragover', (event) => event.preventDefault());
addEventListener('drop', (event) => {
  event.preventDefault();
  dragging(-depth);
  const file = event.dataTransfer?.files[0];
  if (!file) return;
  // Asked for before anything else: what was dropped is gone after this event.
  const item = [...(event.dataTransfer?.items ?? [])].find(({ kind }) => kind === 'file') as
    (DataTransferItem & { getAsFileSystemHandle?: () => Promise<FileSystemHandle | null> }) | undefined;
  const dropped = Promise.resolve(item?.getAsFileSystemHandle?.()).catch(() => null);
  void dropped.then((handle) => open(file, handle?.kind === 'file' ? (handle as FileSystemFileHandle) : undefined));
});

window.launchQueue?.setConsumer(({ files }) => {
  const handle = files?.[0];
  if (handle)
    void handle
      .getFile()
      .then((file) => open(file, handle))
      .catch(() => say('No se pudo leer ese archivo. Ábrelo desde aquí con «Abrir archivo».'));
});

for (const button of document.querySelectorAll<HTMLElement>('[data-dialog]')) {
  const dialog = document.querySelector<HTMLDialogElement>(`dialog#${button.dataset.dialog}`);
  button.addEventListener('click', () => dialog?.showModal());
  dialog?.addEventListener('click', (event) => {
    // A click on the backdrop is reported on the dialog, outside its box.
    const box = dialog.getBoundingClientRect();
    const inside =
      event.clientX >= box.left &&
      event.clientX <= box.right &&
      event.clientY >= box.top &&
      event.clientY <= box.bottom;
    if (event.target === dialog && !inside) dialog.close();
  });
}
onNewVersion(() => {
  const bell = document.querySelector<HTMLElement>('[data-update]');
  if (bell) bell.hidden = false;
});
document.querySelector('[data-reload]')?.addEventListener('click', () => location.reload());

// Only Windows leaves the files of an installed page without an icon.
for (const element of document.querySelectorAll<HTMLElement>('[data-windows]'))
  element.hidden = !navigator.userAgent.includes('Windows');

document.querySelector('[data-theme-toggle]')?.addEventListener('click', () => {
  const theme = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
  document.documentElement.dataset.theme = theme;
  try {
    // The editor reads the same key.
    localStorage.setItem('ran-theme', theme);
  } catch {
    // Only this visit, then.
  }
});

async function install(): Promise<void> {
  const offer = window.__installOffer;
  if (offer) {
    // An offer is good for one use.
    window.__installOffer = undefined;
    await offer.prompt();
    return;
  }
  say(
    'Usa el ícono de instalar que sale en la barra de direcciones, o la opción de instalar del menú del navegador (Chrome o Edge). Si no aparece, puede que ya esté instalada.',
  );
}
document.querySelector('[data-install]')?.addEventListener('click', () => void install());
if (location.hash === '#instalar') say('Para tenerla con su propio ícono, toca «Instalar», arriba a la derecha.');

const UNITS: [Intl.RelativeTimeFormatUnit, number][] = [
  ['day', 86_400_000],
  ['hour', 3_600_000],
  ['minute', 60_000],
];
function ago(time: number): string {
  const elapsed = Date.now() - time;
  for (const [unit, size] of UNITS)
    if (elapsed >= size)
      return new Intl.RelativeTimeFormat('es', { numeric: 'auto' }).format(-Math.floor(elapsed / size), unit);
  return 'hace un momento';
}

async function openRecent(id: number): Promise<void> {
  const read = await readRecentFile(id);
  if (read === 'missing') say('Ese archivo ya no está donde estaba. Puede que lo hayan movido, renombrado o borrado.');
  else if (read === 'denied') say('El navegador no pudo leer ese archivo. Ábrelo con «Abrir archivo».');
  else await open(read.file, read.handle);
  await showRecent();
}

function row({ kind, id, name, program, at }: RecentEntry): HTMLLIElement {
  const item = document.createElement('li');
  const isCopy = kind === 'copy';
  const go = document.createElement(isCopy ? 'a' : 'button');
  go.className = 'go';
  if (go instanceof HTMLAnchorElement) {
    go.href = `/${program}/editor?locale=es&saved=${encodeURIComponent(id)}`;
  } else {
    go.type = 'button';
    go.addEventListener('click', () => void openRecent(Number(id)));
  }
  const icon = document.createElement('img');
  icon.src = `/icons/${program}/64.png`;
  icon.alt = '';
  const title = document.createElement('b');
  title.textContent = name;
  const time = document.createElement('time');
  time.dateTime = new Date(at).toISOString();
  time.textContent = isCopy ? `Copia automática · ${ago(at)}` : ago(at);
  go.append(icon, title, time);
  const remove = document.createElement('button');
  remove.type = 'button';
  remove.className = 'round';
  remove.title = isCopy ? 'Borrar esta copia' : 'Quitar de la lista';
  remove.setAttribute('aria-label', isCopy ? `Borrar la copia de ${name}` : `Quitar ${name} de la lista`);
  remove.innerHTML = '<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
  remove.addEventListener('click', async () => {
    if (!isCopy) await forgetRecentFile(Number(id));
    else if (confirm(`¿Borrar la copia automática de «${name}»? El archivo de tu carpeta no se toca.`))
      await deleteDoc(id);
    else return;
    await showRecent();
  });
  item.append(go, remove);
  return item;
}

async function showRecent(): Promise<void> {
  const section = document.querySelector<HTMLElement>('[data-recent]');
  if (!section) return;
  const entries = await listRecent({ program: current });
  section.querySelector('ul')?.replaceChildren(...entries.slice(0, RECENT).map(row));
  section.hidden = !entries.length;
}
void pruneExpired().then(showRecent);
// Coming back from the editor can restore this page as it was left.
addEventListener('pageshow', (event) => {
  if (event.persisted) void showRecent();
});
