#!/usr/bin/env node
// Name the published version by its content, for the "new version" bell
// (lib/new-version.ts): in version.txt, and in every page so that an open
// window knows which one it is running.
//
// Runs before sw.js gets its stamps. Those change with every build, and a
// commit that changes nothing people use must not ring the bell.
import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { readFile, readdir, writeFile } from 'node:fs/promises';
import { join, relative, resolve } from 'node:path';

const root = resolve(process.argv[2] || 'dist');
const files = (await readdir(root, { recursive: true, withFileTypes: true }))
  .filter((entry) => entry.isFile())
  .map((entry) => relative(root, join(entry.parentPath, entry.name)).replaceAll('\\', '/'))
  .filter((name) => name !== 'version.txt')
  .sort();
const tree = createHash('sha256');
for (const name of files) {
  tree.update(`${name}\0`);
  for await (const chunk of createReadStream(join(root, name))) tree.update(chunk);
}
const version = tree.digest('hex').slice(0, 12);

// The pages of ours that load the bell; not the editor frames inside them.
const pages = files.filter((name) => /^(?:[a-z]+\/)?(?:index|editor|404)\.html$/.test(name));
for (const name of pages) {
  const html = await readFile(join(root, name), 'utf8');
  if (!html.includes('</head>')) throw new Error(`${name} has no head to put the version in`);
  await writeFile(
    join(root, name),
    html.replace('</head>', () => `  <meta name="app-version" content="${version}" />\n  </head>`),
  );
}
if (!pages.includes('editor.html')) throw new Error('The editor page is missing from the build');
await writeFile(join(root, 'version.txt'), `${version}\n`);
console.log(`App version: ${version} (${pages.length} pages)`);
