#!/usr/bin/env node
// Pack one public entry as a package of its own, with everything it needs inside.
//
//   node scripts/pack-entry.mjs word-review <folder>
//
// For an application that wants one entry without this repository as a
// submodule and without the other entries' dependencies. The folder gets
// `<entry>.js` (one file, dependencies bundled), its types, the licences and a
// package.json; `npm pack` there makes the archive. The entry is imported as
// `document-kit/<entry>`, the same as from the whole package.

import { cpSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'vite';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const [entry, target] = process.argv.slice(2);
if (!entry || !target) {
  console.error('Usage: node scripts/pack-entry.mjs <entry> <folder>');
  process.exit(1);
}
const out = resolve(target);
const manifest = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
const published = manifest.exports[`./${entry}`];
if (published === undefined) throw new Error(`document-kit has no entry "${entry}"`);
const typesEntry = published.types.replace('./dist/types/', '');

mkdirSync(out, { recursive: true });
const bundled = new Set();
await build({
  root,
  configFile: false,
  logLevel: 'warn',
  build: {
    target: 'es2022',
    minify: false,
    outDir: out,
    emptyOutDir: false,
    lib: { formats: ['es'], entry: { [entry]: join(root, 'src', typesEntry.replace(/\.d\.ts$/, '.ts')) } },
    rollupOptions: { output: { codeSplitting: false } },
  },
  plugins: [
    {
      name: 'list-bundled',
      generateBundle(_, bundle) {
        for (const chunk of Object.values(bundle)) {
          for (const [id, module] of Object.entries(chunk.modules ?? {})) {
            const name = /node_modules\/((?:@[^/]+\/)?[^/]+)\//.exec(id)?.[1];
            if (name !== undefined && module.renderedLength > 0) bundled.add(name);
          }
        }
      },
    },
  ],
});

// The entry's types and every file they refer to.
const types = join(out, '.types');
execFileSync('npx', ['tsc', '-p', 'tsconfig.build.json', '--outDir', types], { cwd: root, stdio: ['ignore', 'inherit', 'inherit'] });
const typesRoot = readdirSync(types).includes('types') ? join(types, 'types') : types;
const queue = [join(typesRoot, typesEntry)];
const copied = new Set();
while (queue.length > 0) {
  const file = queue.pop();
  if (copied.has(file)) continue;
  copied.add(file);
  const text = readFileSync(file, 'utf8');
  const destination = join(out, 'types', relative(typesRoot, file));
  mkdirSync(dirname(destination), { recursive: true });
  writeFileSync(destination, text);
  for (const [, specifier] of text.matchAll(/(?:from|import)\s*\(?\s*['"](\.[^'"]+)['"]/g)) {
    const base = resolve(dirname(file), specifier);
    const found = [`${base}.d.ts`, join(base, 'index.d.ts')].find((path) => {
      try {
        readFileSync(path);
        return true;
      } catch {
        return false;
      }
    });
    if (found !== undefined) queue.push(found);
  }
}
execFileSync('rm', ['-rf', types]);

for (const name of ['LICENSE', 'NOTICE-REAMKIT.md']) cpSync(join(root, name), join(out, name));
const notices = [...bundled].sort().map((name) => {
  const folder = join(root, 'node_modules', name);
  const { version, license } = JSON.parse(readFileSync(join(folder, 'package.json'), 'utf8'));
  const licenceFile = readdirSync(folder).find((file) => /^licen[cs]e/i.test(file));
  return `## ${name} ${version} (${license})\n\n${licenceFile === undefined ? '' : readFileSync(join(folder, licenceFile), 'utf8').trim()}\n`;
});
writeFileSync(join(out, 'NOTICE-BUNDLED.md'), `# Packages bundled in ${entry}.js\n\n${notices.join('\n')}`);
writeFileSync(
  join(out, 'package.json'),
  `${JSON.stringify(
    {
      name: manifest.name,
      version: manifest.version,
      description: `document-kit, only its "${entry}" entry, with its dependencies inside`,
      type: 'module',
      license: manifest.license,
      sideEffects: false,
      exports: {
        [`./${entry}`]: { types: `./types/${typesEntry}`, import: `./${entry}.js` },
        './package.json': './package.json',
      },
    },
    null,
    2,
  )}\n`,
);
console.log(`Packed ${entry} in ${out}, with ${[...bundled].sort().join(', ')}`);
