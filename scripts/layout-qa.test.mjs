import { strict as assert } from 'node:assert';
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { degrees, PDFDocument } from 'pdf-lib';
import { compareOutputs } from './layout-qa.mjs';

const command = fileURLToPath(new URL('layout-qa.mjs', import.meta.url));
const office = fileURLToPath(new URL('office-qa.mjs', import.meta.url));
const edit = { page: 2, x: 20, y: 16, width: 38, height: 18 };

test('preserves exact field, count and line breaks on otherwise identical native prints', async t => {
  const root = await mkdtemp(join(process.env.OPENDOCS_QA_DIR || tmpdir(), 'field-check-'));
  if (!process.env.OPENDOCS_QA_DIR) t.after(() => rm(root, { recursive: true, force: true }));
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([220, 120]);
  page.drawText('Name', { x: 22, y: 92, size: 12 });
  page.drawText('Name', { x: 120, y: 92, size: 12 });
  page.drawText('Here', { x: 22, y: 60, size: 12 });
  const bytes = await pdf.save();
  const field = { page: 1, text: 'Name', bounds: { x: 14, y: 10, width: 74, height: 25 } };
  const ok = await compareOutputs(bytes, bytes, [], join(root, 'right'), {
    before: [{ page: 1, text: 'Name', count: 2 }],
    after: [{ ...field, singleLine: true, count: 1 }, { ...field, text: 'Gone', count: 0 }],
  });
  assert.equal(ok.ok, true);
  assert.deepEqual(ok.textChecks.map(c => c.found), [2, 1, 0]);
  const bad = await compareOutputs(bytes, bytes, [], join(root, 'wrong'), { after: [
    { ...field, bounds: { ...field.bounds, y: 40 } },
    { page: 1, text: 'Name', count: 1 },
    { page: 1, text: 'NameHere', singleLine: true },
  ] });
  assert.deepEqual(bad.failures, ['1:after-text-missing', '1:after-text-count', '1:after-text-missing']);
  await assert.rejects(compareOutputs(bytes, bytes, [], join(root, 'oversize'), {
    before: [{ ...field, bounds: { ...field.bounds, height: 130 } }],
  }), /exceed page/);
});

async function fixture(file, { text = 'A', shift = 0, rotate = 0, extra = false } = {}) {
  const pdf = await PDFDocument.create();
  const first = pdf.addPage([160, 100]);
  first.drawText('Header', { x: 16 + shift, y: 64, size: 12 });
  const second = pdf.addPage([160, 100]);
  second.setRotation(degrees(rotate));
  second.drawText(text, { x: 24, y: 70, size: 12 });
  if (extra) pdf.addPage([160, 100]);
  await writeFile(file, await pdf.save());
}

test('rendered layout acceptance', async t => {
  const root = await mkdtemp(join(process.env.OPENDOCS_QA_DIR || tmpdir(), 'layout-qa-'));
  if (!process.env.OPENDOCS_QA_DIR) t.after(() => rm(root, { recursive: true, force: true }));
  else t.diagnostic(root);
  const before = join(root, 'before.pdf');
  await fixture(before);
  async function run(name, changes, regions, expectedCode, failure) {
    const after = join(root, name + '.pdf');
    await fixture(after, changes);
    const out = join(root, name);
    const args = [command, before, after, '--out', out];
    if (regions) {
      const path = join(root, name + '.json');
      await writeFile(path, JSON.stringify(regions));
      args.push('--regions', path);
    }
    const result = await promisify(execFile)(process.execPath, args).catch(error => error);
    assert.equal(result.code ?? 0, expectedCode, name + ': ' + result.stderr);
    if (expectedCode === 2) return;
    const report = JSON.parse(await readFile(join(out, 'report.json'), 'utf8'));
    assert.equal(report.ok, expectedCode === 0, name);
    assert.deepEqual(report.failures, failure ? [failure] : [], name);
    return report;
  }
  await run('same', {}, null, 0);
  const edited = await run('allowed', { text: 'B' }, [edit], 0);
  assert.ok(edited.pages[1].regions[0].changedPixels > 0);
  const overflow = await run('overflow', { text: 'B long text' }, [edit], 1, '2:outside-edit');
  assert.ok(overflow.pages[1].outsideBounds.x >= edit.x + edit.width);
  await run('shifted', { text: 'B', shift: 1 }, [edit], 1, '1:outside-edit');
  await run('missing', {}, [edit], 1, '2:missing-edit');
  await run('extra', { extra: true }, null, 1, 'page-count');
  await run('rotation', { rotate: 180 }, null, 1, '2:page-geometry');
  await run('invalid', {}, [{ ...edit, x: 150 }], 2);
  await run('overlap', {}, [edit, edit], 2);
});

test('batch verification binds both PDF outputs to the requested source and engine', async t => {
  const base = await mkdtemp(join(process.env.OPENDOCS_QA_DIR || tmpdir(), 'office-qa-'));
  if (!process.env.OPENDOCS_QA_DIR) t.after(() => rm(base, { recursive: true, force: true }));
  const sha = data => createHash('sha256').update(data).digest('hex');
  const provider = 'Word.Application';
  async function proof(text) {
    const source = text + '.docx', bundle = text + '.zip';
    await writeFile(join(base, source), text);
    const name = join(base, text + '.pdf');
    await fixture(name, { text });
    const pdf = await readFile(name);
    const zip = new JSZip();
    zip.file('output.pdf', pdf);
    zip.file('render.json', JSON.stringify({ provider, version: 1, format: 'docx',
      sourceSha256: sha(text), pdfSha256: sha(pdf) }));
    await writeFile(join(base, bundle), await zip.generateAsync({ type: 'nodebuffer' }));
    return { source, bundle };
  }
  const before = await proof('A'), after = await proof('B');
  const good = { provider, before,
    after: { ...after, requiredText: [{ page: 2, text: 'B' }, { page: 1, text: 'Header' }] }, regions: [edit] };
  const out = join(base, 'results');
  const manifest = join(base, 'synthetic.json');
  await writeFile(manifest, JSON.stringify([good, { ...good, provider: 'LibreOffice' },
    { ...good, after: { source: before.source, bundle: after.bundle } }, { ...good, regions: [] },
    { ...good, after: { ...after, requiredText: [{ page: 1, text: 'Missing' }] } }]));
  await assert.rejects(promisify(execFile)(process.execPath, [office, manifest, '--out', out]), { code: 1 });
  const summary = JSON.parse(await readFile(join(out, 'summary.json'), 'utf8'));
  assert.deepEqual(summary.results.map(r => r.ok), [true, false, false, false, false]);
  assert.deepEqual(summary.results.slice(1).map(r => r.failures[0]),
    ['Wrong engine or format', 'Source digest mismatch', '2:outside-edit', '1:after-text-missing']);
});
