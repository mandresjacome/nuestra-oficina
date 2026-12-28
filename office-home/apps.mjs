/**
 * The three programs people install, each from its own address.
 *
 * `path` is what the browser remembers an installed app by: changing it later
 * leaves everyone with an orphaned icon. Names, colours and words are free to
 * change. The paths are repeated in public/sw.js and lib/app-home.ts, which
 * cannot import this file; test/unit/office-home.test.ts keeps them in step.
 */
export const SUITE = 'Nuestra Oficina';

export const APPS = [
  {
    path: 'documentos',
    name: 'Nuestros Textos',
    color: '#0265dc',
    ext: 'docx',
    opens: ['docx', 'doc'],
    description: 'Cartas, trabajos y documentos en tu propio equipo',
    heading: '¿Qué escribimos hoy?',
    create: 'Documento en blanco',
    open: 'Abrir un documento',
    accepts: 'Word (.docx o .doc)',
  },
  {
    path: 'hojas',
    name: 'Nuestras Cuentas',
    color: '#0a7a4b',
    ext: 'xlsx',
    opens: ['xlsx', 'xls', 'csv'],
    description: 'Hojas de cálculo en tu propio equipo',
    heading: '¿Qué cuentas hacemos hoy?',
    create: 'Hoja en blanco',
    open: 'Abrir una hoja de cálculo',
    accepts: 'Excel (.xlsx o .xls) o CSV',
  },
  {
    path: 'presentaciones',
    name: 'Nuestras Láminas',
    color: '#c2410c',
    ext: 'pptx',
    opens: ['pptx', 'ppt'],
    description: 'Presentaciones en tu propio equipo',
    heading: '¿Qué presentamos hoy?',
    create: 'Presentación en blanco',
    open: 'Abrir una presentación',
    accepts: 'PowerPoint (.pptx o .ppt)',
  },
];
