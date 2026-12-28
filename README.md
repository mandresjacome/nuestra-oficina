<p align="center">
  <img src="public/icons/documentos/icon.svg" width="72" alt="">
  <img src="public/icons/hojas/icon.svg" width="72" alt="">
  <img src="public/icons/presentaciones/icon.svg" width="72" alt="">
</p>
<h1 align="center">Nuestra Oficina</h1>
<p align="center">Documentos, hojas de cálculo y presentaciones desde el navegador.<br>Los archivos se abren y se guardan en el propio equipo: no se suben a ningún servidor.</p>

## Qué tiene

| Aplicación           | Abre                    |
| -------------------- | ----------------------- |
| **Nuestros Textos**  | `.docx`, `.doc`         |
| **Nuestras Cuentas** | `.xlsx`, `.xls`, `.csv` |
| **Nuestras Láminas** | `.pptx`, `.ppt`         |

- **Se instalan por separado**, cada una con su ícono y su ventana.
- **Los editores son los de ONLYOFFICE**, en español.
- **Los archivos nuevos** salen con Calibri 11, hoja carta, centímetros y pesos colombianos.
- **Copias automáticas en el equipo**, por si se cierra sin guardar. Se borran solas a los 7 días sin usarlas.
- **Funciona sin internet** después de haber abierto cada editor.
- **Modo claro y oscuro.**

Los formatos viejos (`.doc`, `.xls`, `.ppt`) pueden perder detalles al guardarse. Conviene conservar el original.

## Instalarlo

Se abre [nuestra-oficina.pages.dev](https://nuestra-oficina.pages.dev) y se instala desde el navegador.

- **Windows y Mac:** en Chrome o Edge, entrar a cada aplicación y pulsar «Instalar».
- **Íconos de los archivos en Windows:** en el pie de la página, «Íconos en Windows» descarga un archivo que se abre con doble clic, con las aplicaciones ya instaladas. Después, clic derecho en un archivo, «Abrir con», «Elegir otra aplicación», la aplicación y «Siempre». Para quitarlos: `iconos-nuestra-oficina.cmd -Quitar`.
- **Celular:** en el menú del navegador, «Instalar aplicación» o «Agregar a inicio».

## Trabajar en el código

Se necesitan Node 24 y pnpm. En Windows, los comandos se corren en Git Bash.

```bash
pnpm install --frozen-lockfile
pnpm run build      # versión final, en dist/
pnpm run preview    # para probarla: http://localhost:4173
pnpm run test       # pruebas unitarias
```

## Personalizarlo

| Qué                                          | Dónde                                |
| -------------------------------------------- | ------------------------------------ |
| Nombres, colores y textos de cada aplicación | `office-home/apps.mjs`               |
| Portada y páginas de inicio                  | `office-home/build.mjs` y `home.css` |
| Íconos                                       | `office-home/icons.mjs`              |
| Íconos de los archivos en Windows            | `public/windows/`                    |
| Archivos en blanco                           | `public/blank/`                      |
| Reparaciones al abrir y guardar archivos     | `lib/office-repair/`                 |

Las direcciones `/documentos/`, `/hojas/` y `/presentaciones/` no se deben cambiar: el navegador reconoce por ellas las aplicaciones ya instaladas.

## Traer mejoras del proyecto original

Las versiones nuevas no llegan solas. Para incorporarlas:

```bash
git remote add upstream https://github.com/ranuts/document   # solo la primera vez
git fetch upstream
git switch -c actualizar
git merge upstream/main
```

Si todo compila y las pruebas pasan, se une `actualizar` a `main`.

## Licencia

Versión modificada de [ranuts/document](https://github.com/ranuts/document), © ranuts y sus colaboradores, con los editores de [ONLYOFFICE](https://www.onlyoffice.com/) 9.3.0, © Ascensio System SIA, bajo licencia [AGPL-3.0](LICENSE). Este código también es AGPL-3.0. Los demás avisos están en [NOTICE](NOTICE).

No es un producto oficial de ONLYOFFICE.
