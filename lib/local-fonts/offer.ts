/**
 * "It does not look the way it does in Word", answered where it is noticed.
 *
 * Most of the time the reason is a font: the ones that come with Office cannot
 * be published here, so the document gets a stand-in and its lines break
 * elsewhere. When the computer has the real ones, using them is one click and
 * the browser's own permission away. That is offered beside a document it
 * would help, and stays in the File menu for any other.
 */
import { t } from '@ranuts/shared/i18n';
import { ButtonBuilder, Div } from '@alixex/ranview';
import { confirmDialog } from '../confirm-dialog';
import { reopenCurrentDocument } from '../onlyoffice-editor';
import { isInstalled, KEEP_OURS, localFaces, localFontsState, officeProgram, turnOnLocalFonts } from './index';
import '../../styles/font-offer.css';

const DECLINED = 'local-fonts-offer';
/** Names the catalog answers with a font of other widths. */
const LOOSE = /^(?:Arial Black|Comic Sans MS|Georgia|Impact|Trebuchet MS|Verdana)$/;
const NAMES_SHOWN = 3;

type EditorFrame = Window & {
  Asc?: {
    editor?: {
      WordControl?: { m_oLogicDocument?: { Document_CreateFontMap?(): Record<string, { Name?: string }> } };
      wbModel?: { generateFontMap?(): string[] };
    };
  };
  AscFonts?: { g_font_infos?: { Name: string }[] };
};

let card: HTMLElement | undefined;

function editorFrame(): EditorFrame | undefined {
  for (let i = 0; i < window.frames.length; i++) {
    try {
      const frame = window.frames[i] as EditorFrame;
      if (frame.Asc?.editor && frame.AscFonts?.g_font_infos) return frame;
    } catch {
      // Another origin's frame is not the editor.
    }
  }
  return undefined;
}

/** The fonts the open document names that it is not being drawn with. */
export function substitutedFonts(frame = editorFrame()): string[] {
  const editor = frame?.Asc?.editor;
  // What the text uses, not every font its styles mention.
  const used = editor?.WordControl?.m_oLogicDocument?.Document_CreateFontMap?.();
  const named = used ? Object.values(used).map(({ Name }) => Name ?? '') : (editor?.wbModel?.generateFontMap?.() ?? []);
  const catalog = new Set(frame?.AscFonts?.g_font_infos?.map(({ Name }) => Name));
  const local = new Set(localFaces().map(({ family }) => family));
  return [...new Set(named)]
    .filter(
      (name) =>
        name &&
        !name.startsWith('+') &&
        !KEEP_OURS.test(name) &&
        !local.has(name) &&
        (!catalog.has(name) || LOOSE.test(name)),
    )
    .sort((a, b) => a.localeCompare(b));
}

const listed = (names: string[]): string =>
  names.length > NAMES_SHOWN
    ? t('localFontsMore', { names: names.slice(0, NAMES_SHOWN).join(', '), count: names.length - NAMES_SHOWN })
    : names.join(', ');

function say(kind: 'success' | 'info' | 'warning', text: string): void {
  (window as unknown as { message?: Record<string, ((text: string) => void) | undefined> }).message?.[kind]?.(text);
}

async function turnOn(): Promise<void> {
  if (!(await turnOnLocalFonts())) {
    say('warning', t('localFontsRefused', { app: officeProgram() }));
    return;
  }
  say('success', t((await reopenCurrentDocument()) ? 'localFontsOn' : 'localFontsNextTime'));
}

function closeCard(): void {
  card?.remove();
  card = undefined;
}

/** Offer the computer's fonts beside a document they would change. */
export async function offerLocalFonts(): Promise<void> {
  closeCard();
  if (localStorage.getItem(DECLINED) || (await localFontsState()) !== 'ask') return;
  const names = substitutedFonts().filter(isInstalled);
  if (!names.length) return;

  const button = (className: string, label: string, action: () => void) =>
    ButtonBuilder().class(className).attr('type', 'button').text(label).on('click', action).build();
  card = Div()
    .class('font-offer')
    .attr('role', 'region')
    .attr('aria-label', t('looksDifferent', { app: officeProgram() }))
    .children(
      Div()
        .class('font-offer-title')
        .text(t('looksDifferent', { app: officeProgram() }))
        .build(),
      Div()
        .class('confirm-body')
        .text(t('localFontsOffer', { names: listed(names) }))
        .build(),
      Div()
        .class('confirm-actions')
        .children(
          button('confirm-cancel', t('localFontsLater'), () => {
            localStorage.setItem(DECLINED, 'no');
            closeCard();
            say('info', t('localFontsWhere', { app: officeProgram() }));
          }),
          button('confirm-ok', t('localFontsUse'), () => {
            closeCard();
            void turnOn();
          }),
        )
        .build(),
    )
    .build();
  document.body.appendChild(card);
}

/** The File menu's entry: what can be done, whatever the browser. */
export async function explainDifferences(): Promise<void> {
  closeCard();
  const state = await localFontsState();
  const missing = substitutedFonts();
  const about = {
    ask: t('localFontsAbout'),
    blocked: t('localFontsBlocked'),
    unsupported: t('localFontsUnsupported'),
    on: missing.length
      ? t('localFontsMissing', { names: listed(missing) })
      : t('localFontsActive', { app: officeProgram() }),
  }[state];
  const accepted = await confirmDialog({
    title: t('looksDifferent', { app: officeProgram() }),
    body: `${about}\n\n${t('originalUntouched')}`,
    confirmLabel: t(state === 'ask' ? 'localFontsUse' : 'localFontsUnderstood'),
    cancelLabel: state === 'ask' ? t('historyCancel') : undefined,
  });
  if (accepted && state === 'ask') await turnOn();
}
