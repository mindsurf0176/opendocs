import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const args = process.argv.slice(2);
const outIdx = args.indexOf('--out');
const outDir = resolve(outIdx >= 0 && args[outIdx + 1] ? args[outIdx + 1] : join(ROOT, 'release-npm-cli'));

const RUNTIME_DEPS = [
  'jsdom',
  '@rhwp/core',
  '@silurus/ooxml',
  'exceljs',
  'docx',
  'pptxgenjs',
  'pdf-lib',
  '@pdf-lib/fontkit',
  'pdfjs-dist',
  'jszip',
  'cfb',
  'pako',
  'marked',
];

const rootPkg = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8'));
const distCli = join(ROOT, 'dist-cli');
if (!existsSync(join(distCli, 'opendocs.mjs'))) {
  throw new Error('dist-cli/opendocs.mjs not found. Run `pnpm build:cli` first.');
}

const forbiddenReactImport = /\b(?:import|from)\s+['"]react(?:\/|['"])/;
for (const entry of readdirSync(distCli, { withFileTypes: true })) {
  if (!entry.isFile() || !/\.(?:mjs|js)$/.test(entry.name)) continue;
  const src = readFileSync(join(distCli, entry.name), 'utf8');
  if (forbiddenReactImport.test(src)) {
    throw new Error(`Unexpected React import found in dist-cli/${entry.name}. Keep CLI modules React-free.`);
  }
}

const deps = {};
for (const name of RUNTIME_DEPS) {
  const version = rootPkg.dependencies?.[name];
  if (!version) throw new Error(`Missing runtime dependency version in root package.json: ${name}`);
  deps[name] = version;
}

rmSync(outDir, { recursive: true, force: true });
mkdirSync(join(outDir, 'docs'), { recursive: true });

cpSync(distCli, join(outDir, 'dist-cli'), { recursive: true });
for (const file of ['README.md', 'README.ko.md', 'LICENSE', 'THIRD-PARTY-LICENSES.md', 'CHANGELOG.md']) {
  cpSync(join(ROOT, file), join(outDir, file));
}
cpSync(join(ROOT, 'docs', 'agent-guide.md'), join(outDir, 'docs', 'agent-guide.md'));

const cliPkg = {
  name: 'opendocs',
  version: rootPkg.version,
  description: rootPkg.description,
  license: rootPkg.license,
  type: 'module',
  repository: rootPkg.repository,
  keywords: rootPkg.keywords,
  engines: rootPkg.engines,
  bin: {
    opendocs: './dist-cli/opendocs.mjs',
  },
  files: [
    'dist-cli',
    'docs/agent-guide.md',
    'README.md',
    'README.ko.md',
    'LICENSE',
    'THIRD-PARTY-LICENSES.md',
    'CHANGELOG.md',
  ],
  dependencies: deps,
};

writeFileSync(join(outDir, 'package.json'), `${JSON.stringify(cliPkg, null, 2)}\n`, 'utf8');
console.log(`Staged publish-ready npm package opendocs@${cliPkg.version} at ${outDir}`);
