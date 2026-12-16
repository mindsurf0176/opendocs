// Compare two *rendered* documents. All coordinates use the displayed PDF page,
// with its crop and rotation applied, in points measured from the top left.
import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join, sep } from 'node:path';
import { parseArgs } from 'node:util';
import { pathToFileURL } from 'node:url';
import { getDocument, Util } from 'pdfjs-dist/legacy/build/pdf.mjs';

const scale = 2;
const pdfjs = dirname(createRequire(import.meta.url).resolve('pdfjs-dist/package.json'));

async function openPdf(path) {
  const bytes = typeof path === 'string' ? await readFile(path) : path;
  const sha256 = createHash('sha256').update(bytes).digest('hex');
  const doc = await getDocument({
    data: Uint8Array.from(bytes), isEvalSupported: false, stopAtErrors: true,
    cMapUrl: join(pdfjs, 'cmaps') + sep, cMapPacked: true,
    standardFontDataUrl: join(pdfjs, 'standard_fonts') + sep,
  }).promise;
  return { doc, sha256, pages: doc.numPages };
}

function geometry(page) {
  const { width, height, rotation, viewBox } = page.getViewport({ scale: 1 });
  return { width, height, rotation, viewBox };
}

function checkRegions(regions, pages) {
  if (!Array.isArray(regions)) throw new Error('Expected a JSON array of regions');
  for (const [i, r] of regions.entries()) {
    if (!r || !Number.isInteger(r.page) || r.page < 1 || r.page > pages ||
        ![r.x, r.y, r.width, r.height].every(Number.isFinite) ||
        r.x < 0 || r.y < 0 || r.width <= 0 || r.height <= 0 ||
        Object.keys(r).some(key => !['page', 'x', 'y', 'width', 'height'].includes(key))) {
      throw new Error(`Invalid region at index ${i}`);
    }
    if (regions.slice(0, i).some(other => other.page === r.page &&
      other.x < r.x + r.width && r.x < other.x + other.width &&
      other.y < r.y + r.height && r.y < other.y + other.height)) {
      throw new Error(`Overlapping edit regions at index ${i}`);
    }
  }
}

async function paint(doc, page, width, height, file) {
  const target = doc.canvasFactory.create(width, height);
  try {
    const viewport = page.getViewport({ scale });
    await page.render({ canvasContext: target.context, viewport, background: 'white' }).promise;
    await writeFile(file, target.canvas.toBuffer('image/png'), { flag: 'wx' });
    return target.context.getImageData(0, 0, width, height);
  } finally {
    doc.canvasFactory.destroy(target);
    page.cleanup();
  }
}

function diff(before, after, edits) {
  const { width, height, data } = before;
  const other = after.data;
  const regions = edits.map(edit => ({ ...edit, changedPixels: 0 }));
  let outsidePixels = 0;
  let left = width, top = height, right = -1, bottom = -1;
  for (let y = 0, i = 0; y < height; y++) {
    for (let x = 0; x < width; x++, i += 4) {
      if (data[i] === other[i] && data[i + 1] === other[i + 1] && data[i + 2] === other[i + 2]) {
        const gray = 192 + (data[i] + data[i + 1] + data[i + 2]) / 12;
        data[i] = data[i + 1] = data[i + 2] = gray;
        continue;
      }
      const edit = regions.find(r => x + 0.5 >= r.x * scale && x + 0.5 < (r.x + r.width) * scale &&
        y + 0.5 >= r.y * scale && y + 0.5 < (r.y + r.height) * scale);
      if (edit) {
        edit.changedPixels++;
        data[i] = 0; data[i + 1] = 130; data[i + 2] = 210;
      } else {
        outsidePixels++;
        left = Math.min(left, x); top = Math.min(top, y);
        right = Math.max(right, x); bottom = Math.max(bottom, y);
        data[i] = 230; data[i + 1] = 10; data[i + 2] = 50;
      }
    }
  }
  const outsideBounds = outsidePixels ? {
    x: left / scale, y: top / scale, width: (right - left + 1) / scale, height: (bottom - top + 1) / scale,
  } : null;
  return { regions, outsidePixels, outsideBounds };
}

// Equal pixels outside the edit can still mean both prints lost the same text.
// Check explicit page-local anchors when a corpus supplies them.
function textRows(sheet, items) {
  const viewport = sheet.getViewport({ scale: 1 });
  const rows = [];
  let line = 0;
  let baseline;
  for (const item of items) {
    if (typeof item.str !== 'string') continue;
    const [a, b, , , x, y] = Util.transform(viewport.transform, item.transform);
    const size = Math.hypot(a, b);
    const axis = size ? [a / size, b / size] : [1, 0];
    const position = y * axis[0] - x * axis[1];
    if (baseline !== undefined && Math.abs(position - baseline) > 1) line++;
    baseline = position;
    // Use the full text run's baseline, not the position of a guessed glyph.
    const endX = x + axis[0] * item.width, endY = y + axis[1] * item.width;
    rows.push({ line, text: item.str, x, y, endX, endY });
    if (item.hasEOL) { line++; baseline = undefined; }
  }
  return { width: viewport.width, height: viewport.height, rows };
}

async function checkText(output, anchors, side, failures, evidence) {
  if (anchors === undefined) return;
  if (!Array.isArray(anchors)) throw Error('Invalid ' + side + ' text checks');
  const normalize = value => value.normalize('NFC').replace(/\s+/gu, '');
  const pages = new Map();
  for (const { page, text, bounds, count, singleLine } of anchors) {
    if (!Number.isInteger(page) || page < 1 || page > output.pages ||
        typeof text !== 'string' || !normalize(text) ||
        (count !== undefined && (!Number.isSafeInteger(count) || count < 0)) ||
        (singleLine !== undefined && typeof singleLine !== 'boolean')) throw Error('Invalid ' + side + ' text check');
    if (!pages.has(page)) {
      const sheet = await output.doc.getPage(page);
      const contents = await sheet.getTextContent();
      pages.set(page, textRows(sheet, contents.items));
      sheet.cleanup();
    }
    const sheet = pages.get(page);
    let rows = sheet.rows;
    if (bounds !== undefined) {
      checkRegions([{ ...bounds, page }], output.pages);
      const { x, y, width, height } = bounds;
      if (x + width > sheet.width || y + height > sheet.height) throw Error('Text bounds exceed page ' + page);
      const inside = (a, b) => a >= x && a <= x + width && b >= y && b <= y + height;
      rows = rows.filter(r => inside(r.x, r.y) && inside(r.endX, r.endY));
    }
    const groups = new Map();
    for (const row of rows) {
      const key = singleLine ? row.line : 0;
      groups.set(key, (groups.get(key) ?? '') + row.text);
    }
    const expected = normalize(text);
    const found = [...groups.values()].reduce((n, value) => n + normalize(value).split(expected).length - 1, 0);
    const ok = count === undefined ? found > 0 : found === count;
    evidence.push({ side, page, bounds, singleLine, count, found, ok });
    if (!ok) failures.push(page + ':' + side + (found ? '-text-count' : '-text-missing'));
  }
}

async function compare(before, after, regions, out, checks) {
  checkRegions(regions, before.pages);
  const report = {
    ok: true, dpi: 72 * scale,
    before: { pages: before.pages, sha256: before.sha256 },
    after: { pages: after.pages, sha256: after.sha256 },
    failures: [], pages: [], textChecks: [],
  };
  if (before.pages !== after.pages) report.failures.push('page-count');
  await checkText(before, checks.before, 'before', report.failures, report.textChecks);
  await checkText(after, checks.after, 'after', report.failures, report.textChecks);
  for (let n = 1; n <= Math.min(before.pages, after.pages); n++) {
    const a = await before.doc.getPage(n);
    const b = await after.doc.getPage(n);
    const base = geometry(a);
    const candidate = geometry(b);
    const edits = regions.filter(r => r.page === n);
    if (edits.some(r => r.x + r.width > base.width || r.y + r.height > base.height)) {
      throw new Error(`Region exceeds page ${n}`);
    }
    if (JSON.stringify(base) !== JSON.stringify(candidate)) {
      report.failures.push(`${n}:page-geometry`);
      report.pages.push({ page: n, base, candidate });
      a.cleanup(); b.cleanup();
      continue;
    }
    const width = Math.ceil(base.width * scale);
    const height = Math.ceil(base.height * scale);
    if (width > 32767 || height > 32767 || width * height > 24_000_000) {
      throw new Error(`Page ${n} exceeds the raster size limit`);
    }
    const file = suffix => join(out, `page-${n}-${suffix}.png`);
    const original = await paint(before.doc, a, width, height, file('before'));
    const edited = await paint(after.doc, b, width, height, file('after'));
    const result = diff(original, edited, edits);
    const target = before.doc.canvasFactory.create(width, height);
    try {
      target.context.putImageData(original, 0, 0);
      await writeFile(file('diff'), target.canvas.toBuffer('image/png'), { flag: 'wx' });
    } finally {
      before.doc.canvasFactory.destroy(target);
    }
    if (result.outsidePixels) report.failures.push(`${n}:outside-edit`);
    if (result.regions.some(r => !r.changedPixels)) report.failures.push(`${n}:missing-edit`);
    report.pages.push({ page: n, base, ...result });
  }
  report.ok = report.failures.length === 0;
  await writeFile(join(out, 'report.json'), JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
  return report;
}

async function main() {
  const { values, positionals } = parseArgs({
    allowPositionals: true, options: { out: { type: 'string' }, regions: { type: 'string' }, checks: { type: 'string' } },
  });
  if (positionals.length !== 2 || !values.out) {
    throw new Error('Usage: node scripts/layout-qa.mjs before.pdf after.pdf --out NEW_DIR [--regions edits.json] [--checks text.json]');
  }
  const edits = values.regions ? JSON.parse((await readFile(values.regions, 'utf8')).replace(/^\uFEFF/, '')) : [];
  const checks = values.checks ? JSON.parse((await readFile(values.checks, 'utf8')).replace(/^\uFEFF/, '')) : {};
  if (values.checks && (!checks || !(checks.before?.length || checks.after?.length))) throw Error('Empty text checks');
  const report = await compareOutputs(positionals[0], positionals[1], edits, values.out, checks);
  console.log(JSON.stringify({ ok: report.ok, failures: report.failures, out: values.out }));
  process.exitCode = report.ok ? 0 : 1;
}

export async function compareOutputs(original, edited, regions, out, checks = {}) {
  const before = await openPdf(original);
  let after;
  try {
    after = await openPdf(edited);
    await mkdir(out, { mode: 0o700 });
    return await compare(before, after, regions, out, checks);
  } finally {
    await Promise.all([before.doc.destroy(), after?.doc.destroy()]);
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) main().catch(error => {
  console.error(error.message);
  process.exitCode = 2;
});
