import JSZip from 'jszip';
import type { XlsxPrintSettings } from '../formats/xlsxInPlace';

const OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
const STYLE = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0';
const TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
const FO = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';

const nodes = (root: Document | Element, ns: string, localName: string) => Array.from(root.getElementsByTagNameNS(ns, localName));
const attr = (el: Element | undefined, ns: string, key: string) => el?.getAttributeNS(ns, key) ?? undefined;

function asInches(value?: string): string | undefined {
  const length = value?.match(/^(\d+(?:\.\d+)?)\s*(in|cm|mm|pt|pc)$/i);
  if (!length) return undefined;
  const factors: Record<string, number> = { in: 1, cm: 2.54, mm: 25.4, pt: 72, pc: 6 };
  return String(Number(length[1]) / factors[length[2].toLowerCase()]);
}

function odsAreas(value: string) {
  // ODF uses a dot between the sheet and cell and spaces between areas.
  // Strip sheet qualifiers without splitting quoted names containing spaces.
  return (value.match(/(?:'[^']*(?:''[^']*)*'|[^\s'])+/g) ?? []).map((ref) => ref.split(':').map((edge) => {
    const bare = edge.slice(edge.lastIndexOf('.') + 1);
    return /^\$?[A-Z]{1,3}\$?\d+$/i.test(bare) ? bare : '';
  }).join(':')).join(',');
}

export async function readOdsPrintSettings(bytes: Uint8Array, names: readonly string[], signal?: AbortSignal) {
  const zip = await JSZip.loadAsync(bytes);
  const readPart = async (path: string) => {
    signal?.throwIfAborted();
    const xml = await zip.file(path)?.async('string');
    signal?.throwIfAborted();
    if (!xml) return undefined;
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('Invalid ODS print settings');
    return doc;
  };
  const content = await readPart('content.xml');
  if (!content) throw new Error('Missing ODS content');
  const styles = await readPart('styles.xml');
  const documents = styles ? [styles, content] : [content];
  const index = (tag: string) => new Map(documents.flatMap((doc) => nodes(doc, STYLE, tag).map((el) => [attr(el, STYLE, 'name'), el] as const)));
  const tableStyles = index('style');
  const masters = index('master-page');
  const layouts = index('page-layout');
  const workbook = nodes(content, OFFICE, 'spreadsheet')[0];
  const result = new Map<string, XlsxPrintSettings>();
  for (const sheet of Array.from(workbook?.children ?? [])) {
    if (sheet.namespaceURI !== TABLE || sheet.localName !== 'table') continue;
    const name = attr(sheet, TABLE, 'name');
    if (!name || !names.includes(name)) continue;
    const tableStyle = tableStyles.get(attr(sheet, TABLE, 'style-name'));
    const master = masters.get(attr(tableStyle, STYLE, 'master-page-name')) ?? masters.values().next().value;
    const layout = layouts.get(attr(master, STYLE, 'page-layout-name'));
    const page = layout && nodes(layout, STYLE, 'page-layout-properties')[0];
    const setup: XlsxPrintSettings['setup'] = {};
    const margins: XlsxPrintSettings['margins'] = {};
    const options: XlsxPrintSettings['options'] = {};
    const paper: Record<string, string | undefined> = {
      paperWidth: attr(page, FO, 'page-width'),
      paperHeight: attr(page, FO, 'page-height'),
      orientation: attr(page, STYLE, 'print-orientation'),
      scale: attr(page, STYLE, 'scale-to')?.replace(/%$/, ''),
    };
    for (const [key, value] of Object.entries(paper)) {
      if (value) setup[key] = value;
    }
    for (const edge of ['left', 'right', 'top', 'bottom']) {
      const margin = asInches(attr(page, FO, `margin-${edge}`) ?? attr(page, FO, 'margin'));
      if (margin !== undefined) margins[edge] = margin;
    }
    if (attr(page, STYLE, 'print')?.split(/\s+/).includes('grid')) options.gridLines = 'true';
    const centering = attr(page, STYLE, 'table-centering');
    if (centering === 'horizontal' || centering === 'both') options.horizontalCentered = 'true';
    if (centering === 'vertical' || centering === 'both') options.verticalCentered = 'true';
    if (attr(page, STYLE, 'print-page-order') === 'ltr') setup.pageOrder = 'overThenDown';
    const fitWidth = attr(page, STYLE, 'scale-to-X');
    const fitHeight = attr(page, STYLE, 'scale-to-Y');
    const fitOnePage = attr(page, STYLE, 'scale-to-pages') === '1';
    const fitToPage = fitOnePage || Number(fitWidth) > 0 || Number(fitHeight) > 0;
    if (fitToPage) {
      setup.fitToWidth = fitOnePage ? '1' : fitWidth ?? '0';
      setup.fitToHeight = fitOnePage ? '1' : fitHeight ?? '0';
    }
    const area = attr(sheet, TABLE, 'print-ranges');
    result.set(name, {
      area: area ? odsAreas(area) : '', titles: '', setup, margins, options, fitToPage,
      rowBreaks: [], colBreaks: [],
      skip: attr(sheet, TABLE, 'print') === 'false',
    });
  }
  return result;
}
