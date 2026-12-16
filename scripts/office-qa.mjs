// Run the same print checks on exported OpenDocs bundles, offline, on any host.
import { createHash } from 'node:crypto';
import { mkdir, readFile, stat, writeFile } from 'node:fs/promises';
import { dirname, extname, join, resolve } from 'node:path';
import { parseArgs } from 'node:util';
import JSZip from 'jszip';
import { compareOutputs } from './layout-qa.mjs';

const engines = { hwp: 'HWPFrame.HwpObject', hwpx: 'HWPFrame.HwpObject',
  docx: 'Word.Application', xlsx: 'Excel.Application', pptx: 'PowerPoint.Application' };
const digest = data => createHash('sha256').update(data).digest('hex');
const limit = 64 * 1024 * 1024;

async function read(path, max) {
  const info = await stat(path);
  if (!info.isFile() || !info.size || info.size > max) throw Error('Invalid file size');
  return readFile(path);
}

async function entry(zip, name, max) {
  const file = zip.file(name);
  if (!file) throw Error('Missing ' + name);
  const chunks = [];
  let size = 0;
  await new Promise((resolve, reject) => {
    const stream = file.internalStream('nodebuffer');
    stream.on('data', chunk => {
      size += chunk.length;
      if (size > max) {
        stream.pause();
        reject(Error('Entry too large'));
        return;
      }
      chunks.push(chunk);
    }).on('error', reject).on('end', resolve).resume();
  });
  return Buffer.concat(chunks);
}

async function proof(base, pair, provider) {
  const source = resolve(base, pair.source);
  const format = extname(source).slice(1).toLowerCase();
  if (!Object.hasOwn(engines, format) || (provider !== engines[format] &&
      !(provider === 'LibreOffice' && ['docx', 'xlsx', 'pptx'].includes(format)))) throw Error('Invalid provider');
  const sourceSha256 = digest(await read(source, limit));
  const zip = await JSZip.loadAsync(await read(resolve(base, pair.bundle), limit + 65536));
  const meta = JSON.parse((await entry(zip, 'render.json', 4096)).toString('utf8').replace(/^\uFEFF/, ''));
  if (meta.version !== 1 || meta.provider !== provider || meta.format !== format) throw Error('Wrong engine or format');
  if (meta.sourceSha256 !== sourceSha256) throw Error('Source digest mismatch');
  const pdf = await entry(zip, 'output.pdf', limit);
  if (digest(pdf) !== meta.pdfSha256 || pdf.subarray(0, 5).toString() !== '%PDF-') throw Error('PDF digest mismatch');
  return { format, sourceSha256, pdf };
}

async function run() {
  const { positionals, values } = parseArgs({ allowPositionals: true, options: { out: { type: 'string' } } });
  if (positionals.length !== 1 || !values.out) throw Error('Usage: node scripts/office-qa.mjs cases.json --out NEW_DIR');
  const file = resolve(positionals[0]);
  const cases = JSON.parse((await read(file, 1024 * 1024)).toString('utf8').replace(/^\uFEFF/, ''));
  if (!Array.isArray(cases) || !cases.length) throw Error('Expected an array of cases');
  await mkdir(values.out, { mode: 0o700 });
  const results = [];
  for (const [i, item] of cases.entries()) {
    const id = String(i + 1).padStart(3, '0');
    try {
      const { provider, before, after, regions } = item;
      const a = await proof(dirname(file), before, provider);
      const b = await proof(dirname(file), after, provider);
      if (a.format !== b.format) throw Error('Different document formats');
      if (regions?.length && a.sourceSha256 === b.sourceSha256) throw Error('Missing source edit');
      const report = await compareOutputs(a.pdf, b.pdf, regions ?? [], join(values.out, id), {
        before: before.requiredText, after: after.requiredText,
      });
      results.push({ id, provider, format: a.format, before: a.sourceSha256, after: b.sourceSha256,
        ok: report.ok, failures: report.failures });
    } catch (error) {
      results.push({ id, ok: false, failures: [error.message] });
    }
  }
  const ok = results.every(result => result.ok);
  await writeFile(join(values.out, 'summary.json'), JSON.stringify({ ok, results }, null, 2) + '\n', { flag: 'wx' });
  console.log(JSON.stringify({ ok, passed: results.filter(r => r.ok).length, total: results.length }));
  if (!ok) process.exitCode = 1;
}

run().catch(error => { console.error(error.message); process.exitCode = 2; });
