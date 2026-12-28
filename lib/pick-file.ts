/**
 * Choosing a file, keeping the browser's reference to it where there is one
 * (see lib/recent-files.ts).
 */
import { getDocumentMimeType } from '@ranuts/shared/document-utils';

export interface PickedFile {
  file: File;
  handle?: FileSystemFileHandle;
}

type OpenPicker = (options: {
  types: { description: string; accept: Record<string, string[]> }[];
}) => Promise<FileSystemFileHandle[]>;

/** Resolves null when the person changes their mind. Has to be called from a click. */
export async function pickFile(extensions: string[], description: string): Promise<PickedFile | null> {
  const picker = (window as { showOpenFilePicker?: OpenPicker }).showOpenFilePicker;
  // Phones and tablets: their own chooser reaches the camera roll and the cloud.
  const touch = window.matchMedia?.('(pointer: coarse)').matches;
  if (!picker || touch) return pickWithInput(extensions);
  const accept: Record<string, string[]> = {};
  for (const ext of extensions) (accept[getDocumentMimeType(ext)] ??= []).push(`.${ext}`);
  try {
    const [handle] = await picker.call(window, { types: [{ description, accept }] });
    return { file: await handle.getFile(), handle };
  } catch (error) {
    if ((error as { name?: string })?.name === 'AbortError') return null;
    return pickWithInput(extensions);
  }
}

function pickWithInput(extensions: string[]): Promise<PickedFile | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.hidden = true;
    input.accept = extensions.map((ext) => `.${ext}`).join(',');
    const finish = (file: File | undefined): void => {
      input.remove();
      resolve(file ? { file } : null);
    };
    input.addEventListener('change', () => finish(input.files?.[0]));
    input.addEventListener('cancel', () => finish(undefined));
    document.body.append(input);
    input.click();
  });
}
