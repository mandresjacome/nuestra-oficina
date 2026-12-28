import { deleteDoc, listDocs, pruneExpired } from '../lib/history/store';
import type { HistoryDoc } from '../lib/history/types';
import { stashPendingFile } from '../lib/pending-open';
import { APPS } from './apps.mjs';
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

const RECENT = 6;
const current = document.body.dataset.app;
const appOf = (ext: string) => APPS.find(({ opens }) => opens.includes(ext));

const notice = document.querySelector<HTMLElement>('[data-notice]');
function say(message: string): void {
  if (!notice) return;
  notice.textContent = message;
  notice.hidden = false;
}

async function open(file: File): Promise<void> {
  const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
  const app = appOf(ext);
  if (!app) {
    say(
      ext === 'pdf'
        ? 'Los PDF se abren en Nuestro PDF.'
        : 'Ese archivo no se puede abrir aquí. Sirven los de Word, Excel y PowerPoint.',
    );
    return;
  }
  if (!(await stashPendingFile(file))) {
    say('El navegador no dejó pasar el archivo. Si estás en una ventana de incógnito, prueba en una normal.');
    return;
  }
  // A first visit is still installing the worker the editor relies on.
  await window.__prepareLocalNavigation?.();
  location.href = `/${app.path}/editor?locale=es&open=local`;
}

const input = document.createElement('input');
input.type = 'file';
input.hidden = true;
document.body.append(input);
input.addEventListener('change', () => {
  const file = input.files?.[0];
  if (file) void open(file);
});
for (const button of document.querySelectorAll<HTMLElement>('[data-open]')) {
  button.addEventListener('click', () => {
    input.accept = button.dataset.open ?? '';
    input.value = '';
    input.click();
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
  if (file) void open(file);
});

window.launchQueue?.setConsumer(({ files }) => {
  const handle = files?.[0];
  if (handle)
    void handle
      .getFile()
      .then(open)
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

function row(doc: HistoryDoc, path: string): HTMLLIElement {
  const item = document.createElement('li');
  const link = document.createElement('a');
  link.href = `/${path}/editor?locale=es&saved=${encodeURIComponent(doc.id)}`;
  const icon = document.createElement('img');
  icon.src = `/icons/${path}/64.png`;
  icon.alt = '';
  const title = document.createElement('b');
  title.textContent = doc.title;
  const time = document.createElement('time');
  time.dateTime = new Date(doc.updatedAt).toISOString();
  time.textContent = ago(doc.updatedAt);
  link.append(icon, title, time);
  const remove = document.createElement('button');
  remove.type = 'button';
  remove.className = 'round';
  remove.title = 'Borrar esta copia';
  remove.setAttribute('aria-label', `Borrar la copia de ${doc.title}`);
  remove.innerHTML = '<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
  remove.addEventListener('click', async () => {
    if (!confirm(`¿Borrar la copia automática de «${doc.title}»? El archivo de tu carpeta no se toca.`)) return;
    await deleteDoc(doc.id);
    await showRecent();
  });
  item.append(link, remove);
  return item;
}

async function showRecent(): Promise<void> {
  const section = document.querySelector<HTMLElement>('[data-recent]');
  if (!section) return;
  const { items } = await listDocs({ pageSize: 200 });
  const rows = items
    .flatMap((doc) => {
      const path = appOf(doc.ext)?.path;
      return path && (!current || path === current) ? [row(doc, path)] : [];
    })
    .slice(0, RECENT);
  section.querySelector('ul')?.replaceChildren(...rows);
  section.hidden = !rows.length;
}
void pruneExpired().then(showRecent);
// Coming back from the editor can restore this page as it was left.
addEventListener('pageshow', (event) => {
  if (event.persisted) void showRecent();
});
