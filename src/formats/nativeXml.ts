import { parsePackageXml, serializeXmlDoc, writePackagePart } from './packageXml';
import { patchZipPartsNative, type NativeZipPartUpdate } from '../platform/nativeZip';
import JSZip from 'jszip';
import type { RichBaselineSnapshot, RichDocumentModel } from '../types/document';
import { advanceRevision, checkRange, revisionOf, type NativeRich, type RunStyle } from './nativeRich';
import { getDirectParagraphTextNodes, setSingleParagraphText, setParagraphsPlainText } from './inPlaceXml';
import { protectedSource, spliceTextNodes, writeText } from './nativeText';

function child(parent: Element, tag: string) {
  return Array.from(parent.children).find((c) => c.localName === tag);
}

function create(parent: Element, tag: string) {
  const name = (parent.prefix ? parent.prefix + ':' : '') + tag;
  return parent.ownerDocument.createElementNS(parent.namespaceURI, name);
}

function wordStyle(run: Element, style: RunStyle) {
  let props = child(run, 'rPr');
  if (!props) {
    props = create(run, 'rPr');
    run.prepend(props);
  }
  const order =
    'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(
      ' ',
    );
  const set = (name: string, value: string | null) => {
    let tag = child(props!, name);
    if (value === null) {
      tag?.remove();
      return;
    }
    if (!tag) {
      tag = create(props!, name);
      const later = Array.from(props!.children).find(
        (c) => order.indexOf(c.localName) > order.indexOf(name),
      );
      props!.insertBefore(tag, later ?? null);
    }
    if (name === 'color') {
      for (const a of ['themeColor', 'themeTint', 'themeShade']) tag.removeAttributeNS(run.namespaceURI, a);
    }
    tag.setAttributeNS(run.namespaceURI, (run.prefix ?? 'w') + ':val', value);
  };
  const setScript = (name: string, value: string | null) => {
    set(name, value);
    if (child(props!, name + 'Cs')) set(name + 'Cs', value);
  };
  if (style.bold !== undefined) setScript('b', style.bold ? '1' : '0');
  if (style.italic !== undefined) setScript('i', style.italic ? '1' : '0');
  if (style.strike !== undefined) set('strike', style.strike ? '1' : '0');
  if (style.underline !== undefined) set('u', style.underline ? 'single' : 'none');
  if (style.highlight !== undefined) set('highlight', style.highlight ? 'yellow' : 'none');
  if (style.color !== undefined) set('color', style.color?.slice(1) ?? null);
  if (style.letterSpacing !== undefined)
    set('spacing', style.letterSpacing == null ? null : String(Math.round(style.letterSpacing * 20)));
  if (style.fontSize !== undefined)
    setScript('sz', style.fontSize ? String(Math.round(style.fontSize * 2)) : null);
}

/** HWPX styles are shared. Clone on write and reuse the clone for the same operation. */
function hangulStyle(run: Element, style: RunStyle, header: Document, cache: Map<string, string>) {
  const id = run.getAttribute('charPrIDRef') ?? '0';
  const key = id + ':' + JSON.stringify(style);
  const known = cache.get(key);
  if (known) {
    run.setAttribute('charPrIDRef', known);
    return;
  }
  const list = header.getElementsByTagNameNS('*', 'charProperties')[0];
  const chars = list && Array.from(list.children).filter((el) => el.localName === 'charPr');
  const original = chars?.find((el) => el.getAttribute('id') === id);
  if (!original) throw Error('한글 원본 글자 스타일을 찾지 못했습니다.');
  const cp = original.cloneNode(true) as Element;
  const next = String(chars.reduce((m, el) => Math.max(m, Number(el.getAttribute('id')) || 0), 0) + 1);
  cp.setAttribute('id', next);
  function prop(name: string) {
    const el = child(cp, name);
    if (el) return el;
    const created = create(cp, name);
    const order = [
      'fontRef',
      'ratio',
      'spacing',
      'relSz',
      'offset',
      'italic',
      'bold',
      'underline',
      'strikeout',
      'outline',
      'shadow',
      'emboss',
      'engrave',
      'supscript',
      'subscript',
    ];
    cp.insertBefore(
      created,
      Array.from(cp.children).find((c) => order.indexOf(c.localName) > order.indexOf(name)) ?? null,
    );
    return created;
  }
  for (const k of ['bold', 'italic'] as const) {
    if (style[k]) prop(k);
    else if (style[k] === false) child(cp, k)?.remove();
  }
  if (style.underline !== undefined) {
    const u = prop('underline');
    u.setAttribute('type', style.underline ? 'BOTTOM' : 'NONE');
    if (!u.hasAttribute('shape')) u.setAttribute('shape', 'SOLID');
    if (!u.hasAttribute('color')) u.setAttribute('color', '#000000');
  }
  if (style.strike !== undefined) {
    const s = prop('strikeout');
    s.setAttribute('shape', style.strike ? 'CONTINUOUS' : 'NONE');
    if (!s.hasAttribute('color')) s.setAttribute('color', '#000000');
  }
  if (style.fontSize !== undefined)
    cp.setAttribute('height', String(Math.round((style.fontSize ?? 10) * 100)));
  if (style.letterSpacing !== undefined) {
    const size = Number(cp.getAttribute('height') || 1000) / 100;
    const percent = Math.round(100 * (style.letterSpacing ?? 0) / size);
    if (!Number.isFinite(percent) || Math.abs(percent) > 50) throw Error('한글 자간 범위를 벗어났습니다.');
    const spacing = prop('spacing');
    for (const script of ['hangul','latin','hanja','japanese','other','symbol','user']) {
      spacing.setAttribute(script, String(percent));
    }
  }
  if (style.color !== undefined) cp.setAttribute('textColor', style.color ?? '#000000');
  if (style.highlight !== undefined) cp.setAttribute('shadeColor', style.highlight ? '#FFFF00' : 'none');
  list.append(cp);
  list.setAttribute('itemCnt', String(chars.length + 1));
  cache.set(key, next);
  run.setAttribute('charPrIDRef', next);
}

/** Split only text runs. Properties follow the split, original controls are never cloned. */
function isolate(t: Element, start: number, end: number) {
  const run = t.parentElement!;
  const value = t.textContent ?? '';
  if (t.childElementCount) throw Error('제어 문자가 있는 글자 구간입니다.');
  const props = child(run, 'rPr');
  const clone = () => {
    const copy = run.cloneNode(false) as Element;
    if (props) copy.append(props.cloneNode(true));
    return copy;
  };
  // Leave preceding section properties and objects in their original run.
  const siblings = Array.from(run.children).filter((c) => c !== props);
  const i = siblings.indexOf(t);
  let target: Element = run;
  if (i > 0 || start > 0) {
    target = clone();
    run.after(target);
    if (start) {
      const left = t.cloneNode(false) as Element;
      writeText(left, value.slice(0, start));
      t.before(left);
    }
    for (const c of siblings.slice(i)) target.append(c);
  }
  if (i < siblings.length - 1 || end < value.length) {
    const right = clone();
    target.after(right);
    if (end < value.length) {
      const tail = t.cloneNode(false) as Element;
      writeText(tail, value.slice(end));
      right.append(tail);
    }
    for (const c of siblings.slice(i + 1)) right.append(c);
  }
  writeText(t, value.slice(start, end));
  return target;
}

function splitBody(p: Element, offset: number, format: 'docx' | 'hwpx', nextId: () => string) {
  const docx = format === 'docx';
  const next = p.cloneNode(false) as Element;
  if (docx) {
    for (const a of Array.from(next.attributes))
      if (['paraId', 'textId'].includes(a.localName)) next.removeAttributeNode(a);
    const props = child(p, 'pPr');
    if (props) next.append(props.cloneNode(true));
  } else {
    next.setAttribute('id', nextId());
    next.setAttribute('pageBreak', '0');
    next.setAttribute('columnBreak', '0');
    child(p, 'linesegarray')?.remove();
  }
  const nodes = getDirectParagraphTextNodes(p, format);
  let pos = 0;
  for (const t of nodes) {
    const len = t.textContent?.length ?? 0;
    pos += len;
    if (pos <= offset) continue;
    const run = isolate(t, Math.max(0, offset - pos + len), len);
    next.append(run);
  }
  if (!getDirectParagraphTextNodes(next, format).length) {
    const donor = getDirectParagraphTextNodes(p, format).at(-1)?.parentElement;
    if (donor) {
      const run = donor.cloneNode(false) as Element;
      const props = child(donor, 'rPr');
      if (props) run.append(props.cloneNode(true));
      run.append(create(donor, 't'));
      next.append(run);
    } else if (!setSingleParagraphText(next, '', format)) throw Error('빈 문단을 만들 수 없습니다.');
  }
  p.after(next);
  return next;
}

function simpleBody(p: Element, allowSection: boolean) {
  if (
    !['body', 'sec'].includes(p.parentElement?.localName ?? '') ||
    p.getElementsByTagNameNS('*', 'sectPr').length
  )
    return false;
  return Array.from(p.children).every(
    (c) =>
      ['pPr', 'linesegarray'].includes(c.localName) ||
      (['r', 'run'].includes(c.localName) &&
        Array.from(c.children).every(
          (el) => ['rPr', 't'].includes(el.localName) || (allowSection && (el.localName === 'secPr' ||
            (el.localName === 'ctrl' && el.previousElementSibling?.localName === 'secPr' &&
              el.childElementCount === 1 && el.firstElementChild?.localName === 'colPr'))),
        )),
  );
}

export async function serializeNative(
  model: RichDocumentModel,
  baseline: RichBaselineSnapshot,
  native: NativeRich,
  format: 'docx' | 'hwpx',
  minimumLines?: ReadonlyMap<string, number>,
) {
  const bytes = model.originalBytes!;
  if (native.unsupported || native.projection !== model.html) return null;
  const hf = (['header', 'footer'] as const).filter(
    (k) =>
      model[(k + 'Text') as 'headerText' | 'footerText'] !==
      baseline[(k + 'Text') as 'headerText' | 'footerText'],
  );
  if (!hf.length && !native.commands.length) return { bytes, log: ['in-place rich: no changes'] };
  if (native.baseRevision !== revisionOf(bytes)) throw Error('편집 기준 원본이 달라졌습니다.');
  const zip = await JSZip.loadAsync(bytes);
  const documents = new Map<string, Document>();
  const changed = new Set<string>();
  const load = async (part: string) => {
    const open = documents.get(part);
    if (open) return open;
    const src = await zip.file(part)?.async('string');
    if (!src) throw Error('원본 XML 파트가 없습니다: ' + part);
    const doc = parsePackageXml(src);
    if (doc.getElementsByTagName('parsererror').length) throw Error('XML을 읽지 못했습니다: ' + part);
    documents.set(part, doc);
    return doc;
  };
  const targets = new Map<string, Element>();
  const required = new Set(native.commands.map((c) => c.target));
  for (const c of native.commands) if (c.op === 'join_paragraph') required.add(c.right);
  for (const p of native.originalParagraphs ?? native.paragraphs) {
    if (!required.has(p.id)) continue;
    let el: Element = (await load(p.part)).documentElement;
    for (const index of p.path) el = el?.children[index];
    if (!el || el.localName !== 'p' || p.locked || protectedSource(el)) return null;
    targets.set(p.id, el);
    changed.add(p.part);
  }
  const log: string[] = [];
  let nextId = 0;
  if (format === 'hwpx' && native.originalParagraphs) {
    for (const part of Object.keys(zip.files).filter((p) => /^contents\/section\d+\.xml$/i.test(p))) {
      for (const p of (await load(part)).getElementsByTagNameNS('*', 'p')) {
        nextId = Math.max(nextId, Number(p.getAttribute('id')) || 0);
      }
    }
  }
  const charCache = new Map<string, string>();
  let revision = native.baseRevision;
  for (const cmd of native.commands) {
    const p = targets.get(cmd.target);
    if (!p || cmd.revision !== revision) throw Error('편집 명령의 주소 또는 버전이 다릅니다.');
    revision = advanceRevision(revision, cmd);
    const nodes = getDirectParagraphTextNodes(p, format);
    const before = nodes.map((n) => n.textContent ?? '').join('');
    if (cmd.op === 'split_paragraph' || cmd.op === 'join_paragraph') {
      if (!simpleBody(p, true)) return null;
      if (cmd.op === 'split_paragraph') {
        if (before !== cmd.expectedText || targets.has(cmd.right)) return null;
        targets.set(
          cmd.right,
          splitBody(p, cmd.offset, format, () => String(++nextId)),
        );
      } else {
        const next = targets.get(cmd.right);
        if (
          !next ||
          p.nextElementSibling !== next ||
          !simpleBody(next, false) ||
          before.length !== cmd.offset ||
          before +
            getDirectParagraphTextNodes(next, format)
              .map((n) => n.textContent)
              .join('') !==
            cmd.expectedText
        )
          return null;
        child(p, 'linesegarray')?.remove();
        for (const run of Array.from(next.children))
          if (['r', 'run'].includes(run.localName)) p.append(run);
        next.remove();
        targets.delete(cmd.right);
      }
      log.push(cmd.op + ' ' + cmd.target);
      continue;
    }
    if (cmd.op !== 'replace_range' && cmd.op !== 'format_range') return null;
    checkRange(before, cmd);
    if (cmd.op === 'replace_range') {
      if (
        !(nodes.length
          ? spliceTextNodes(nodes, cmd.start, cmd.end, cmd.text)
          : setSingleParagraphText(p, cmd.text, format))
      )
        return null;
    } else {
      let pos = 0;
      for (const node of nodes) {
        const from = pos;
        pos += node.textContent?.length ?? 0;
        if (pos <= cmd.start || from >= cmd.end || pos === from) continue;
        const run = isolate(node, Math.max(0, cmd.start - from), Math.min(pos, cmd.end) - from);
        if (format === 'docx') wordStyle(run, cmd.style);
        else {
          const part = Object.keys(zip.files).find((k) => /^contents\/header\.xml$/i.test(k));
          if (!part) return null;
          hangulStyle(run, cmd.style, await load(part), charCache);
          changed.add(part);
        }
      }
    }
    log.push(cmd.op + ' ' + cmd.target + ' [' + cmd.start + ',' + cmd.end + ')');
  }
  if (revision !== native.revision) throw Error('편집 명령이 누락됐습니다.');
  for (const p of native.paragraphs) {
    const el = targets.get(p.id);
    if (
      el &&
      getDirectParagraphTextNodes(el, format)
        .map((t) => t.textContent ?? '')
        .join('') !== p.text
    ) {
      throw Error('저장 직전 문단 내용 검증에 실패했습니다.');
    }
  }
  for (const k of hf) {
    const parts = Object.keys(zip.files)
      .filter((n) =>
        format === 'docx'
          ? new RegExp('^word/' + k + '[0-9]+\\.xml$', 'i').test(n)
          : /^contents\/section\d+\.xml$/i.test(n),
      )
      .sort();
    const key = k === 'header' ? 'headerText' : 'footerText';
    let updated = false;
    for (const part of parts) {
      const doc = await load(part);
      const roots =
        format === 'docx' ? [doc.documentElement] : Array.from(doc.getElementsByTagNameNS('*', k));
      for (const root of roots) {
        const ps = Array.from(root.getElementsByTagNameNS('*', 'p'));
        const value = ps
          .map((p) =>
            getDirectParagraphTextNodes(p, format)
              .map((t) => t.textContent ?? '')
              .join(format === 'hwpx' ? ' ' : ''),
          )
          .filter((s) => s.trim())
          .join(format === 'hwpx' ? ' ' : '\n')
          .trim();
        if (value !== (baseline[key] ?? '')) continue;
        if (
          root.getElementsByTagNameNS('*', 'fldChar').length ||
          root.getElementsByTagNameNS('*', 'tbl').length
        )
          return null;
        if (!setParagraphsPlainText(ps, model[key] ?? '', format)) return null;
        changed.add(part);
        log.push('set_' + k + ' ' + part);
        updated = true;
        break;
      }
      if (updated) break;
    }
    if (!updated) return null;
  }
  if (minimumLines?.size) {
    if (format !== 'docx') return null;
    for (const [id, twips] of minimumLines) {
      const p = targets.get(id);
      if (!p) return null;
      const cell = p.parentElement?.localName === 'tc' && p.parentElement;
      const singleCellLine = cell && cell.parentElement?.localName === 'tr' &&
        !cell.getElementsByTagNameNS('*', 'vMerge').length &&
        Array.from(cell.children).every(c => c === p || c.localName === 'tcPr') &&
        Array.from(p.children).every(c => c.localName === 'pPr' || (c.localName === 'r' &&
          Array.from(c.children).every(el => ['rPr','t'].includes(el.localName))));
      if ((!singleCellLine && (!simpleBody(p, false) || p.parentElement?.localName !== 'body')) ||
          !Number.isInteger(twips) || twips <= 0 || twips > 2880) return null;
      const props = child(p, 'pPr') ?? create(p, 'pPr');
      // Keep explicit paragraph formatting intact, including existing spacing.
      if (props.children.length) return null;
      if (!props.parentNode) p.prepend(props);
      const spacing = create(p, 'spacing');
      const prefix = p.prefix ?? 'w';
      spacing.setAttributeNS(p.namespaceURI, prefix + ':line', String(twips));
      spacing.setAttributeNS(p.namespaceURI, prefix + ':lineRule', 'atLeast');
      props.append(spacing);
    }
  }
  const nativeUpdates: NativeZipPartUpdate[] = [];
  const encoder = new TextEncoder();
  for (const part of changed) {
    const xml = serializeXmlDoc(documents.get(part)!);
    if (new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('parsererror').length)
      throw Error('저장 XML 오류: ' + part);
    writePackagePart(zip, part, xml);
    nativeUpdates.push({ path: part, data: encoder.encode(xml), store: false });
  }
  if (format === 'hwpx') {
    writePackagePart(zip, 'mimetype', 'application/hwp+zip');
    nativeUpdates.push({ path: 'mimetype', data: encoder.encode('application/hwp+zip'), store: true });
  }
  const nativeBytes = await patchZipPartsNative(bytes, nativeUpdates);
  if (nativeBytes) {
    return { bytes: nativeBytes, log };
  }
  // Preserve STORE for already-compressed media so pure-JS deflate does not recompress multi-MiB images.
  const precompressedMedia = /\.(png|jpe?g|gif|webp|avif|heic|mp4|mov|mp3|m4a|zip|pdf|woff2)$/i;
  for (const [name, entry] of Object.entries(zip.files)) {
    if (!entry.dir && precompressedMedia.test(name)) {
      entry.options.compression = 'STORE';
    }
  }
  return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), log };
}
