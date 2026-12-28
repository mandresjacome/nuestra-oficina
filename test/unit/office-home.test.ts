import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { APPS } from '../../office-home/apps.mjs';
import { editorOf, manifestOf } from '../../office-home/build.mjs';
import { homePath, isEditorRoute } from '../../lib/app-home';
import { PROGRAM_COLORS } from '../../lib/onlyoffice/guards/chrome';

const editor = readFileSync('editor.html', 'utf8').replace(
  '<head>',
  '<head>\n<meta http-equiv="Content-Security-Policy" content="base-uri \'self\'">',
);

describe('the three programs', () => {
  it('are separate for the browser: own id, and scopes that never overlap', () => {
    const manifests = APPS.map(manifestOf);
    expect(new Set(manifests.map(({ id }) => id)).size).toBe(3);
    for (const { scope } of manifests)
      expect(manifests.filter((other) => other.scope.startsWith(scope) || scope.startsWith(other.scope))).toHaveLength(
        1,
      );
    for (const { scope, start_url, icons } of manifests) {
      expect(start_url.startsWith(scope)).toBe(true);
      for (const { src } of icons) expect(readFileSync(`public${src}`).length, src).toBeGreaterThan(0);
    }
  });

  it('offer themselves for the files they open, and never for the same ones', () => {
    const extensions = APPS.map((app) => manifestOf(app).file_handlers.flatMap(({ accept }) => Object.values(accept)));
    expect(extensions.map((list) => list.flat())).toEqual(APPS.map(({ opens }) => opens.map((ext) => `.${ext}`)));
    for (const app of APPS) {
      const { scope, file_handlers } = manifestOf(app);
      expect(file_handlers.map(({ action }) => action)).toEqual([scope]);
      for (const { accept } of file_handlers) expect(Object.keys(accept)).not.toContain('undefined');
    }
  });

  it('have an editor bar in the colour of their icon', () => {
    expect(Object.values(PROGRAM_COLORS)).toEqual(APPS.map(({ color }) => color));
  });

  it('are the ones the Windows icon script looks for, in a file cmd.exe can read', () => {
    const script = readFileSync('public/windows/iconos-nuestra-oficina.cmd', 'utf8');
    expect(script).toContain(`$programas = ${APPS.map(({ name }) => `'${name}'`).join(', ')}\r\n`);
    expect(script).not.toMatch(/[^\r]\n/);
    expect(script.startsWith('@echo off')).toBe(true);
  });

  it('keep the addresses people already installed', () => {
    expect(APPS.map(({ path }) => path)).toEqual(['documentos', 'hojas', 'presentaciones']);
  });

  it.each(APPS)('$path: the editor stays inside its own folder', (app) => {
    for (const route of [`/${app.path}/editor`, `/${app.path}/editor.html`]) {
      expect(isEditorRoute(route)).toBe(true);
      expect(homePath(route)).toBe(`/${app.path}/`);
    }
    const page = editorOf(editor, app);
    expect(page.match(/rel="manifest" href="([^"]*)"/g)).toEqual([`rel="manifest" href="/${app.path}/manifest.json"`]);
    // The first address in the page has to come after the base.
    expect(page.indexOf('<base href="/" />')).toBeLessThan(page.search(/<(?:link|script)\b/));
    expect(page).not.toContain('chaxus');
  });

  it('are the same three in the service worker, which cannot import the list', () => {
    const worker = readFileSync('public/sw.js', 'utf8');
    expect(worker).toContain(`(?:${APPS.map(({ path }) => path).join('|')})`);
  });

  it('leave the shared editor going back to the front page', () => {
    expect(isEditorRoute('/editor')).toBe(true);
    expect(homePath('/editor')).toBe('/');
    expect(isEditorRoute('/otra/editor')).toBe(false);
  });
});
