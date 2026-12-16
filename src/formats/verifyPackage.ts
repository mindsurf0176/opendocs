import { boundedEntry } from './zipEntry';
import JSZip from 'jszip';
import { parsePackageXml } from './packageXml';
import { resolveWorksheetList } from './xlsxInPlace';

type Target =
  | { kind: 'sheet'; name: string; cell: string }
  | { kind: 'part'; path: string };

function fail(part: string): never {
  throw Error('지정한 내용 외에 원본 구성 요소가 달라졌습니다. 사본을 만들 수 없습니다. (' + part + ')');
}

function xml(bytes: Uint8Array) {
  const doc = parsePackageXml(new TextDecoder().decode(bytes));
  if (doc.getElementsByTagName('parsererror').length) throw Error('저장된 XML을 검사할 수 없습니다.');
  return doc;
}

function elements(doc: Document, name: string) {
  return Array.from(doc.getElementsByTagNameNS('*', name));
}

const unchanged = new Set([
  'sectPr', 'secPr', 'pagePr', 'pPr', 'rPr', 'tblPr', 'tcPr', 'trPr', 'drawing', 'pict',
  'object', 'pic', 'shape', 'cellSz', 'cellMargin', 'pageMar', 'headerReference', 'footerReference',
  'spPr', 'grpSpPr', 'xfrm', 'blip', 'tblGrid', 'graphicFrameLocks', 'bodyPr', 'defRPr',
  'f', 'mergeCells', 'cols', 'pageSetup', 'pageMargins', 'printOptions', 'headerFooter',
  'conditionalFormatting', 'dataValidations', 'sheetProtection', 'sheetFormatPr', 'hyperlinks',
]);

function protectedParts(doc: Document, cell?: string) {
  const result: string[] = [];
  const serializer = new XMLSerializer();
  for (const node of doc.getElementsByTagName('*')) {
    if (unchanged.has(node.localName)) {
      result.push(serializer.serializeToString(node));
    } else if (node.localName === 'c' && cell) {
      const ref = node.getAttribute('r');
      if (ref === cell) continue;
      // A formula's cached value may be updated by local recalculation.
      if (node.getElementsByTagNameNS('*', 'f').length) {
        for (const value of Array.from(node.getElementsByTagNameNS('*', 'v'))) value.remove();
      }
      result.push(serializer.serializeToString(node));
    }
  }
  if (cell) {
    const targets = elements(doc, 'c').filter(n => n.getAttribute('r') === cell);
    if (targets.length > 1) fail(cell);
    result.push(targets[0]?.getAttribute('s') ?? '0');
  }
  return result;
}

function checkXml(path: string, a: Uint8Array, b: Uint8Array, cell?: string) {
  const before = xml(a);
  const after = xml(b);
  if (path.toLowerCase() === 'xl/workbook.xml') {
    for (const doc of [before, after]) {
      for (const calc of elements(doc, 'calcPr')) {
        calc.removeAttribute('fullCalcOnLoad');
        if (!calc.attributes.length && !calc.children.length) calc.remove();
      }
    }
    if (!before.documentElement.isEqualNode(after.documentElement)) fail(path);
  } else if (path.toLowerCase() === 'xl/sharedstrings.xml') {
    const old = elements(before, 'si'), current = elements(after, 'si');
    if (old.some((n, i) => !n.isEqualNode(current[i] ?? null))) fail(path);
  } else {
    const old = protectedParts(before, cell), current = protectedParts(after, cell);
    if (old.length !== current.length || old.some((v, i) => current[i] !== v)) fail(path);
  }
}

// Compare decompressed parts, not ZIP timestamps, ordering or compression.
// Work through one entry at a time. Refuse excessive expansion in verification.
function readEntry(entry: JSZip.JSZipObject, signal: AbortSignal) {
  return boundedEntry(entry, 64 * 1024 * 1024, signal);
}

export async function verifyPackage(before: Uint8Array, after: Uint8Array, target: Target, signal: AbortSignal) {
  const [left, right] = await Promise.all([JSZip.loadAsync(before), JSZip.loadAsync(after)]);
  const files = (zip: JSZip) => Object.keys(zip.files).filter(k => !zip.files[k].dir).sort();
  const paths = files(left), saved = files(right);
  if (paths.length !== saved.length || paths.some((name, i) => name !== saved[i])) fail('파일 목록');
  let allowed: string;
  if (target.kind === 'sheet') {
    const book = paths.find(k => k.toLowerCase() === 'xl/workbook.xml');
    if (!book) fail(target.name);
    const sheet = (await resolveWorksheetList(left, xml(await readEntry(left.files[book], signal))))
      ?.filter(row => row.name === target.name);
    if (!sheet || sheet.length !== 1) fail(target.name);
    allowed = sheet[0].targetPath;
  } else allowed = target.path;
  if (!paths.includes(allowed)) fail(allowed);
  let total = 0;
  for (const path of paths) {
    signal.throwIfAborted();
    const a = await readEntry(left.files[path], signal);
    const b = await readEntry(right.files[path], signal);
    total += Math.max(a.length, b.length);
    if (total > 256 * 1024 * 1024) throw Error('압축 해제한 문서가 정밀 검사 한도인 256 MB를 넘습니다.');
    if (a.length === b.length && a.every((v, i) => v === b[i])) continue;
    if (path !== allowed && !(target.kind === 'sheet' && /^xl\/(sharedStrings|workbook)\.xml$/i.test(path))) fail(path);
    checkXml(path, a, b, target.kind === 'sheet' && path === allowed ? target.cell : undefined);
  }
}
