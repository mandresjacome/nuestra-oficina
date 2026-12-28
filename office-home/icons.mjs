/**
 * Draws the icons into public/icons/<name>/. Run by hand after a change:
 *   node office-home/icons.mjs
 * It needs a Chromium that Playwright can launch; the results are committed.
 */
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from '@playwright/test';
import { APPS } from './apps.mjs';
import { LABELS } from './icon-labels.mjs';

const OUT = join(dirname(fileURLToPath(import.meta.url)), '../public/icons');
const SIZES = [32, 48, 64, 96, 128, 192, 256, 512];
/** Below this the label is drawn bigger and the lines on the sheet go. */
const SMALL = 48;

/** Same drawing as the icon of Nuestro PDF: two sheets, and a label on the corner. */
const PALETTE = {
  oficina: { background: '#334155', back: '#a9b8cc', fold: '#cbd5e1' },
  documentos: { background: '#0265dc', back: '#9cc8ff', fold: '#c5dcf7', label: '#0b2f6b' },
  hojas: { background: '#0a7a4b', back: '#8be0b6', fold: '#bfe0d0', label: '#063f28' },
  presentaciones: { background: '#c2410c', back: '#ffc09c', fold: '#f3d3c3', label: '#6b1d08' },
};

/** What is on the front sheet, above the label. */
const GLYPHS = {
  oficina: '<path d="M240 262h126M240 306h126"/>',
  documentos: '<path d="M240 262h126M240 306h126"/>',
  hojas: '<path d="M232 244h142v78H232zM232 283h142M303 244v78" stroke-width="16" stroke-linejoin="round"/>',
  presentaciones: '<path d="M250 318v-34M303 318v-76M356 318v-54" stroke-width="28"/>',
};

const label = (name, small) => {
  if (name === 'oficina') {
    const [x, y, step, size] = small ? [132, 330, 124, 108] : [262, 372, 80, 66];
    const frame = small
      ? '<rect x="108" y="306" width="404" height="156" rx="44" fill="#fff"/>'
      : '<rect x="246" y="356" width="258" height="98" rx="34" fill="#fff"/>';
    const squares = APPS.map(
      ({ path }, index) =>
        `<rect x="${x + step * index}" y="${y}" width="${size}" height="${size}" rx="${size / 4}" fill="${PALETTE[path].background}"/>`,
    );
    return frame + squares.join('');
  }
  const fill = PALETTE[name].label;
  return (
    (small
      ? `<rect x="112" y="268" width="400" height="244" rx="44" fill="#fff"/><rect x="132" y="288" width="380" height="224" rx="34" fill="${fill}"/>`
      : `<rect x="246" y="340" width="266" height="160" rx="40" fill="#fff"/><rect x="260" y="354" width="238" height="132" rx="30" fill="${fill}"/>`) +
    `<path d="${LABELS[name][small ? 'small' : 'large']}" fill="#fff"/>`
  );
};

function svg(name, { small = false, bleed = false } = {}) {
  const { background, back, fold } = PALETTE[name];
  const art =
    `<rect x="118" y="104" width="196" height="256" rx="26" fill="${back}" transform="rotate(-8 216 232)"/>` +
    '<path d="M224 132h108l76 76v186a26 26 0 0 1-26 26H224a26 26 0 0 1-26-26V158a26 26 0 0 1 26-26z" fill="#fff"/>' +
    `<path d="M332 132l76 76h-54a22 22 0 0 1-22-22z" fill="${fold}"/>` +
    (small
      ? ''
      : `<g stroke="${background}" stroke-width="20" stroke-linecap="round" fill="none">${GLYPHS[name]}</g>`) +
    label(name, small);
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512"><rect width="512" height="512" rx="${bleed ? 0 : 112}" fill="${background}"/>` +
    // Android crops a maskable icon to a circle: the label's corner has to fit.
    `${bleed ? `<g transform="translate(82 85) scale(.62)">${art}</g>` : art}</svg>`
  );
}

const browser = await chromium.launch({ channel: 'chrome' });
const page = await browser.newPage();
async function png(source, size, file) {
  await page.setViewportSize({ width: size, height: size });
  await page.setContent(`<style>body{margin:0}svg{display:block;width:${size}px;height:${size}px}</style>${source}`);
  await writeFile(file, await page.screenshot({ omitBackground: true }));
}

for (const name of Object.keys(PALETTE)) {
  const folder = join(OUT, name);
  await mkdir(folder, { recursive: true });
  const bleed = svg(name, { bleed: true });
  await writeFile(join(folder, 'icon.svg'), `${svg(name)}\n`);
  for (const size of SIZES) await png(svg(name, { small: size <= SMALL }), size, join(folder, `${size}.png`));
  for (const size of [192, 512]) await png(bleed, size, join(folder, `maskable-${size}.png`));
  await png(bleed, 180, join(folder, 'apple-180.png'));
}
await browser.close();
