/**
 * Writes our pages over the finished build: the front page, one start page and
 * one editor per program, and their manifests.
 *
 * bin/build.sh runs it once the editor page has its
 * final bytes and before the service worker gets its stamps.
 */
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { APPS, SUITE } from './apps.mjs';

const ORIGINAL_URL = 'https://github.com/ranuts/document';
const AUTHOR_URL = 'https://github.com/mandresjacome';
/** Where the code of this very version is, as the licence asks. */
const SOURCE_URL = 'https://github.com/mandresjacome/nuestra-oficina';

const PATHS = {
  plus: '<path d="M12 5v14M5 12h14"/>',
  folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
  install: '<path d="M12 4v10M8 10l4 4 4-4M4 18v2h16v-2"/>',
  file: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8zM14 3v5h5M12 18v-6M9.5 14.5L12 12l2.5 2.5"/>',
  moon: '<path d="M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.5 10.5z"/>',
  bell: '<path d="M5 17h14c-1.5-1.5-2-3-2-6.5a5 5 0 0 0-10 0C7 14 6.5 15.5 5 17zM10 20a2 2 0 0 0 4 0"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M2 12h2M20 12h2M5 5l1.4 1.4M17.6 17.6L19 19M5 19l1.4-1.4M17.6 6.4L19 5"/>',
};
const icon = (name, className = '') =>
  `<svg class="i ${className}" viewBox="0 0 24 24" aria-hidden="true">${PATHS[name]}</svg>`;

const LINKS = [
  [SOURCE_URL, 'Código fuente de esta versión'],
  ['https://www.gnu.org/licenses/agpl-3.0.html', 'Texto de la licencia'],
  ['/NOTICE', 'Avisos'],
  [ORIGINAL_URL, 'ranuts/document'],
  ['https://www.onlyoffice.com/', 'ONLYOFFICE'],
]
  .map(([url, text]) => `<a href="${url}" target="_blank" rel="noopener">${text}</a>`)
  .join(' · ');

const accept = (extensions) => extensions.map((ext) => `.${ext}`).join(',');
const blank = (app) => `/${app.path}/editor?locale=es&amp;new=${app.ext}`;

const bar = ({ name, art, home, install }) => `
    <header class="bar">
      <a class="brand" href="${home}"><img src="/icons/${art}/64.png" alt="" />${name}</a>
      ${install ? `<button type="button" class="ghost browser-only" data-install>${icon('install')}Instalar</button>` : ''}
      <button type="button" class="round update" data-dialog="update" data-update title="Hay una versión nueva" aria-label="Hay una versión nueva" hidden>${icon('bell')}</button>
      <button type="button" class="round" data-theme-toggle title="Modo claro u oscuro" aria-label="Modo claro u oscuro">${icon('moon', 'moon')}${icon('sun', 'sun')}</button>
    </header>`;
const foot = (app) => `
    <footer class="foot">
      <p>2027 by <a href="${AUTHOR_URL}" target="_blank" rel="noopener">@MJacome</a></p>
      ${app ? `<a class="browser-only" href="/">Ver las tres</a>` : ''}
      <button type="button" data-dialog="icons" data-windows hidden>Íconos en Windows</button>
      <button type="button" data-dialog="license">Licencia y código</button>
    </footer>
    <dialog class="dialog" id="update" aria-labelledby="update-title">
      <h2 id="update-title">Hay una versión nueva</h2>
      <p>Al actualizar, esta página se vuelve a cargar. Tus archivos y tus recientes se quedan como están.</p>
      <form method="dialog"><button class="ghost">Después</button><button type="button" class="primary" data-reload>Actualizar</button></form>
    </dialog>
    <dialog class="dialog" id="icons" aria-labelledby="icons-title">
      <h2 id="icons-title">Íconos para tus archivos</h2>
      <p>Para que los archivos de Word, Excel y PowerPoint muestren el ícono de estas aplicaciones. Se hace una vez en cada computador con Windows, con las aplicaciones ya instaladas.</p>
      <ol>
        <li><a href="/windows/iconos-nuestra-oficina.cmd" download>Descarga este archivo</a>.</li>
        <li>Ábrelo con doble clic. Si Windows muestra un aviso, pulsa «Más información» y «Ejecutar de todas formas».</li>
        <li>Clic derecho en un archivo de Word, «Abrir con», «Elegir otra aplicación», Nuestros Textos, «Siempre». Haz lo mismo con uno de Excel y uno de PowerPoint.</li>
      </ol>
      <form method="dialog"><button class="primary">Cerrar</button></form>
    </dialog>
    <dialog class="dialog" id="license" aria-labelledby="license-title">
      <h2 id="license-title">Licencia y código fuente</h2>
      <p>${SUITE} es una versión modificada de ranuts/document, © ranuts y sus colaboradores, que usa los editores de ONLYOFFICE, © Ascensio System SIA. Es software libre con licencia AGPL-3.0. Se ofrece sin garantía y no es un producto oficial de ONLYOFFICE.</p>
      <p>${LINKS}</p>
      <p><small>Basado en ONLYOFFICE <!--engine--></small></p>
      <form method="dialog"><button class="primary">Cerrar</button></form>
    </dialog>`;
const drop = (extensions, accepts) => `
      <div class="drop">
        ${icon('file')}
        <strong>Arrastra tu archivo aquí</strong>
        <span>${accepts}</span>
        <button type="button" class="primary" data-open="${accept(extensions)}">Abrir archivo</button>
      </div>`;
const recent = `
      <section class="recent" data-recent hidden>
        <h2>Archivos recientes</h2>
        <p>Lo que abriste o guardaste aquí. Las copias automáticas se borran solas a los 7 días sin usarlas: guarda siempre tu archivo en una carpeta.</p>
        <ul></ul>
      </section>`;
const notice = '<p class="notice" role="status" data-notice hidden></p>';

const frontPage = () => `${bar({ name: SUITE, art: 'oficina', home: '/' })}
    <main>
      <h1>¿Qué hacemos hoy?</h1>
      <p class="lead">Escoge o suelta un archivo. Todo se hace en tu equipo, nada se sube a internet.</p>
      ${notice}
      <div class="panel">${APPS.map(
        (app) => `
        <section data-app="${app.path}">
          <h2><img src="/icons/${app.path}/96.png" alt="" /><a href="/${app.path}/">${app.name}</a></h2>
          <a class="tool" href="${blank(app)}" data-prefetch="${app.ext}">${icon('plus')}${app.create}</a>
          <button type="button" class="tool" data-open="${accept(app.opens)}">${icon('folder')}${app.open}</button>
          <a class="tool" href="/${app.path}/#instalar">${icon('install')}Instalar en este equipo</a>
        </section>`,
      ).join('')}
      </div>${drop(
        APPS.flatMap(({ opens }) => opens),
        'Word, Excel o PowerPoint',
      )}${recent}
    </main>${foot()}`;

const startPage = (app) => `${bar({ name: app.name, art: app.path, home: `/${app.path}/`, install: true })}
    <main>
      <h1>${app.heading}</h1>
      <p class="lead">Todo se hace en tu equipo, nada se sube a internet.</p>
      ${notice}
      <div class="start">
        <a class="blank" href="${blank(app)}" data-prefetch="${app.ext}"><span>${icon('plus')}</span>${app.create}</a>${drop(app.opens, app.accepts)}
      </div>${recent}
    </main>${foot(app)}`;

const missingPage = () => `${bar({ name: SUITE, art: 'oficina', home: '/' })}
    <main class="text">
      <h1>Esta página no existe</h1>
      <p>Puede que la dirección esté mal escrita. <a href="/">Volver al inicio</a></p>
    </main>${foot()}`;

const icons = (art) => `<link rel="icon" type="image/png" sizes="32x32" href="/icons/${art}/32.png" />
    <link rel="icon" type="image/png" sizes="192x192" href="/icons/${art}/192.png" />
    <link rel="apple-touch-icon" sizes="180x180" href="/icons/${art}/apple-180.png" />`;
/** What makes a page belong to one installed program, its editor included. */
const identity = (app) => `${icons(app.path)}
    <link rel="manifest" href="/${app.path}/manifest.json" />
    <meta name="apple-mobile-web-app-title" content="${app.name}" />`;

const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  csv: 'text/csv',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
};

export const manifestOf = (app) => ({
  id: `/${app.path}/`,
  name: app.name,
  short_name: app.name,
  description: app.description,
  lang: 'es',
  start_url: `/${app.path}/`,
  // One folder each: overlapping scopes would make the browser see one program.
  scope: `/${app.path}/`,
  display: 'standalone',
  // Double click on a file of this kind, once the person picks the program for it.
  file_handlers: [
    {
      action: `/${app.path}/`,
      accept: Object.fromEntries(app.opens.map((ext) => [MIME[ext], [`.${ext}`]])),
      launch_type: 'multiple-clients',
    },
  ],
  background_color: '#f5f5f5',
  theme_color: app.color,
  icons: [
    ...[32, 48, 64, 96, 128, 192, 256, 512].map((size) => ({ size, file: size, purpose: 'any' })),
    ...[192, 512].map((size) => ({ size, file: `maskable-${size}`, purpose: 'maskable' })),
  ].map(({ size, file, purpose }) => ({
    src: `/icons/${app.path}/${file}.png`,
    sizes: `${size}x${size}`,
    type: 'image/png',
    purpose,
  })),
});

/**
 * The same editor under the program's own folder. It was written to live at the
 * root and asks for './web-apps/...'; the base keeps those addresses true.
 */
export function editorOf(html, app) {
  const page = html
    .replace(/[ \t]*<link\b[^>]*\brel="(?:icon|apple-touch-icon|manifest)"[^>]*>\n?/g, '')
    .replace(/[ \t]*<meta\b[^>]*\b(?:property="og:|name="twitter:)[^>]*>\n?/g, '')
    .replace(/<title>[^<]*<\/title>/, `<title>${app.name}</title>\n    ${identity(app)}`)
    .replace('<html lang="en"', '<html lang="es"')
    // Ahead of every address in the page, and after the policy that allows it.
    .replace(/(<head\b[^>]*>(?:\s*<meta http-equiv[^>]*>)?)/, '$1\n    <base href="/" />');
  if (!page.includes('<base href="/" />') || !page.includes(`/${app.path}/manifest.json`))
    throw new Error('The editor page changed shape: office-home/build.mjs needs a look');
  return page;
}

export async function buildHome(directory) {
  const template = (await readFile(join(directory, 'office-home/home.html'), 'utf8'))
    .replace(/<!-- Only the Vite entry[\s\S]*?-->\n?/, '')
    .replace(/((?:src|href)=")(?:\.\.\/)+/g, '$1/');
  const sdk = await readFile(join(directory, 'sdkjs/word/sdk-all-min.js'), 'utf8');
  const engine = /Version: (\d+\.\d+\.\d+)/.exec(sdk.slice(0, 1000))?.[1];
  if (!engine) throw new Error('The engine no longer says its version');
  const page = ({ title, description, head, body, app }) => {
    const html = template
      .replace(
        '<!--head-->',
        () => `<title>${title}</title>
    <meta name="description" content="${description}" />
    <meta name="theme-color" content="${app?.color ?? '#ffffff'}" />
    ${head}`,
      )
      .replace('<body>', app ? `<body data-app="${app.path}">` : '<body>')
      .replace('<!--body-->', () => body.trim())
      .replace('<!--engine-->', engine);
    if (/<!--(?:head|body|engine)-->/.test(html) || !html.includes(title))
      throw new Error('The start page template lost a slot');
    return html;
  };
  const write = async (name, content) => {
    await mkdir(dirname(join(directory, name)), { recursive: true });
    await writeFile(join(directory, name), content);
  };

  const suite = { head: icons('oficina'), description: 'Documentos, hojas de cálculo y presentaciones en tu equipo' };
  // Old addresses such as /?new=docx, and pages that embed this one, expect the editor.
  const forward = `<script>
      if (/[?&](file|src|new|open|embed|embedded|readonly|agent)(=|&|$)/.test(location.search) || parent !== window)
        location.replace('/editor' + (location.search || '?embed=1') + location.hash);
    </script>`;
  await write('index.html', page({ ...suite, head: `${forward}\n    ${suite.head}`, title: SUITE, body: frontPage() }));
  await write('404.html', page({ ...suite, title: `Esta página no existe - ${SUITE}`, body: missingPage() }));

  const editor = await readFile(join(directory, 'editor.html'), 'utf8');
  for (const app of APPS) {
    await write(
      `${app.path}/index.html`,
      page({ title: app.name, description: app.description, head: identity(app), body: startPage(app), app }),
    );
    await write(`${app.path}/editor.html`, editorOf(editor, app));
    await write(`${app.path}/manifest.json`, `${JSON.stringify(manifestOf(app), null, 2)}\n`);
  }
  await rm(join(directory, 'office-home'), { recursive: true });

  // All of it has to open without a connection.
  const offline = [
    '/NOTICE',
    ...APPS.map(({ ext }) => `/blank/blank.${ext}`),
    '/icons/oficina/32.png',
    '/icons/oficina/64.png',
    ...APPS.flatMap(({ path }) => [
      `/${path}/`,
      `/${path}/editor.html`,
      `/${path}/manifest.json`,
      ...[32, 64, 96, 192].map((size) => `/icons/${path}/${size}.png`),
    ]),
  ];
  const worker = join(directory, 'sw.js');
  const source = await readFile(worker, 'utf8');
  const stamped = source.replace(
    /(const APP_ASSETS_TO_CACHE = )(\[.*\])(; \/\/ BUILD_APP_ASSETS)/,
    (_, open, list, end) => open + JSON.stringify([...JSON.parse(list), ...offline]) + end,
  );
  if (stamped === source) throw new Error('Missing offline asset build marker');
  await writeFile(worker, stamped);
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url))
  await buildHome(process.argv[2] ?? 'dist');
