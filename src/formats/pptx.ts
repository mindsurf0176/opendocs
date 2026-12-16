import JSZip from 'jszip';
import type { AgentPatchOp } from '../agent/engine';
import {
  applyPptxEdits, drawingText, resolveSlideText, shapeIdOf, slideNotesBody, slidePathsInOrder, slideRelationships,
} from './pptxAnchors';
import PptxGenJS from 'pptxgenjs';
import type { PresentationModel, SlideData, SlideElement } from '../types/document';
import { inspectOfficePreservedFeatures } from './officeFeatures';

function getLocalElements(root: Document | Element, localName: string): Element[] {
  const out: Element[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

function getAttrLocal(el: Element | null, localName: string): string | null {
  if (!el) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === localName || a.name === localName || a.name.endsWith(`:${localName}`)) {
      return a.value;
    }
  }
  return null;
}

function mimeFromExt(path: string): string {
  const ext = path.toLowerCase().split('.').pop() ?? '';
  if (ext === 'png') return 'image/png';
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'gif') return 'image/gif';
  if (ext === 'svg') return 'image/svg+xml';
  return 'image/png';
}

export async function parsePptx(bytes: Uint8Array): Promise<PresentationModel> {
  const zip = await JSZip.loadAsync(bytes);

  // Slide size in EMUs (default 16:9 widescreen 10" x 5.625" -> 9144000 x 5143500)
  let slideCx = 9144000;
  let slideCy = 5143500;
  const presFile = zip.file('ppt/presentation.xml');
  if (presFile) {
    const presXml = await presFile.async('string');
    const presDoc = new DOMParser().parseFromString(presXml, 'application/xml');
    const sldSz = getLocalElements(presDoc, 'sldSz')[0];
    if (sldSz) {
      const cx = Number(sldSz.getAttribute('cx'));
      const cy = Number(sldSz.getAttribute('cy'));
      if (cx > 0 && cy > 0) {
        slideCx = cx;
        slideCy = cy;
      }
    }
  }
  const aspectRatio: '16:9' | '4:3' = slideCx / slideCy > 1.55 ? '16:9' : '4:3';

  const slidePaths = await slidePathsInOrder(zip);

  const slides: SlideData[] = [];

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const slidePath = slidePaths[idx];
    const slideXml = await zip.file(slidePath)!.async('string');
    const doc = new DOMParser().parseFromString(slideXml, 'application/xml');

    const { targets: relMap, notesPath } = await slideRelationships(zip, slidePath);

    // Background color
    let background = '#ffffff';
    const bgEl = getLocalElements(doc, 'bg')[0];
    if (bgEl) {
      const srgb = getLocalElements(bgEl, 'srgbClr')[0];
      const val = srgb?.getAttribute('val');
      if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
        background = `#${val}`;
      }
    }

    const elements: SlideElement[] = [];
    let elCounter = 1;

    // Parse shapes & text boxes (p:sp)
    const shapes = getLocalElements(doc, 'sp');
    for (const sp of shapes) {
      const xfrm = getLocalElements(sp, 'xfrm')[0];
      const off = xfrm ? getLocalElements(xfrm, 'off')[0] : null;
      const ext = xfrm ? getLocalElements(xfrm, 'ext')[0] : null;

      const x = off ? (Number(off.getAttribute('x') ?? 0) / slideCx) * 100 : 8;
      const y = off ? (Number(off.getAttribute('y') ?? 0) / slideCy) * 100 : 12 + elements.length * 14;
      const w = ext ? Math.max(8, (Number(ext.getAttribute('cx') ?? slideCx * 0.7) / slideCx) * 100) : 80;
      const h = ext ? Math.max(6, (Number(ext.getAttribute('cy') ?? slideCy * 0.15) / slideCy) * 100) : 16;

      // Extract text
      const txBody = getLocalElements(sp, 'txBody')[0];
      const text = txBody ? drawingText(txBody) : '';
      let fontSize = 18;
      let bold = false;
      let italic = false;
      let color = '#18181b';
      let align: 'left' | 'center' | 'right' = 'left';

      if (txBody) {
        const paras = getLocalElements(txBody, 'p');
        for (const p of paras) {
          const pPr = getLocalElements(p, 'pPr')[0];
          const algn = pPr?.getAttribute('algn');
          if (algn === 'ctr') align = 'center';
          else if (algn === 'r') align = 'right';

          const runs = getLocalElements(p, 'r');
          for (const r of runs) {
            const rPr = getLocalElements(r, 'rPr')[0];
            if (rPr) {
              const sz = Number(rPr.getAttribute('sz'));
              if (sz > 0) fontSize = Math.round(sz / 100);
              if (rPr.getAttribute('b') === '1') bold = true;
              if (rPr.getAttribute('i') === '1') italic = true;
              const srgb = getLocalElements(rPr, 'srgbClr')[0];
              if (srgb?.getAttribute('val')) color = `#${srgb.getAttribute('val')}`;
            }
          }
        }
      }

      // Shape fill, border & geometry
      const spPr = getLocalElements(sp, 'spPr')[0];
      let fill: string | undefined;
      let borderColor: string | undefined;
      let shapeKind: 'rect' | 'roundRect' | 'ellipse' = 'roundRect';
      if (spPr) {
        const directSolidFill = Array.from(spPr.children).find(
          (c) => c.localName === 'solidFill',
        );
        const srgb = directSolidFill ? getLocalElements(directSolidFill, 'srgbClr')[0] : null;
        if (srgb?.getAttribute('val')) fill = `#${srgb.getAttribute('val')}`;

        const lnEl = Array.from(spPr.children).find((c) => c.localName === 'ln');
        const lnSolid = lnEl ? getLocalElements(lnEl, 'solidFill')[0] : null;
        const lnSrgb = lnSolid ? getLocalElements(lnSolid, 'srgbClr')[0] : null;
        if (lnSrgb?.getAttribute('val')) borderColor = `#${lnSrgb.getAttribute('val')}`;

        const prstGeom = getLocalElements(spPr, 'prstGeom')[0];
        const prst = prstGeom?.getAttribute('prst');
        if (prst === 'ellipse') shapeKind = 'ellipse';
        else if (prst === 'rect') shapeKind = 'rect';
        else if (prst === 'roundRect') shapeKind = 'roundRect';
      }

      if (!txBody && !fill && !borderColor) continue;

      const hasExplicitShapeGeom =
        Boolean(fill) ||
        Boolean(borderColor) ||
        shapeKind === 'ellipse' ||
        shapeKind === 'roundRect';

      elements.push({
        id: `s${idx + 1}-el-${elCounter++}`,
        shapeId: shapeIdOf(sp),
        type: hasExplicitShapeGeom ? 'shape' : text ? 'text' : 'shape',
        x: clamp(x, 0, 95),
        y: clamp(y, 0, 95),
        w: clamp(w, 8, 100 - clamp(x, 0, 90)),
        h: clamp(h, 6, 100 - clamp(y, 0, 90)),
        text,
        fontSize,
        bold,
        italic,
        align,
        color,
        fill,
        borderColor,
        shapeKind,
      });
    }

    // Parse slide tables (p:graphicFrame -> a:tbl)
    const graphicFrames = getLocalElements(doc, 'graphicFrame');
    for (const gf of graphicFrames) {
      const tbl = getLocalElements(gf, 'tbl')[0];
      if (!tbl) continue;
      const xfrm = getLocalElements(gf, 'xfrm')[0];
      const off = xfrm ? getLocalElements(xfrm, 'off')[0] : null;
      const ext = xfrm ? getLocalElements(xfrm, 'ext')[0] : null;
      const x = off ? (Number(off.getAttribute('x') ?? 0) / slideCx) * 100 : 8;
      const y = off ? (Number(off.getAttribute('y') ?? 0) / slideCy) * 100 : 28;
      const w = ext ? (Number(ext.getAttribute('cx') ?? slideCx * 0.8) / slideCx) * 100 : 84;
      const h = ext ? (Number(ext.getAttribute('cy') ?? slideCy * 0.4) / slideCy) * 100 : 40;

      const tableRows: string[][] = getLocalElements(tbl, 'tr').map((tr) =>
        getLocalElements(tr, 'tc').map((tc) =>
          drawingText(getLocalElements(tc, 'txBody')[0] ?? tc),
        ),
      );
      if (tableRows.length > 0) {
        elements.push({
          id: `s${idx + 1}-tbl-${elCounter++}`,
          shapeId: shapeIdOf(gf),
          type: 'table',
          x: clamp(x, 0, 90),
          y: clamp(y, 0, 90),
          w: clamp(w, 16, 100 - clamp(x, 0, 84)),
          h: clamp(h, 12, 100 - clamp(y, 0, 84)),
          tableRows,
        });
      }
    }

    // Parse images (p:pic)
    const pics = getLocalElements(doc, 'pic');
    for (const pic of pics) {
      const blip = getLocalElements(pic, 'blip')[0];
      const embedId = getAttrLocal(blip, 'embed');
      const targetPath = embedId ? relMap.get(embedId) : undefined;
      if (!targetPath) continue;
      const mediaFile = zip.file(targetPath);
      if (!mediaFile) continue;

      const b64 = await mediaFile.async('base64');
      const dataUrl = `data:${mimeFromExt(targetPath)};base64,${b64}`;
      const xfrm = getLocalElements(pic, 'xfrm')[0];
      const off = xfrm ? getLocalElements(xfrm, 'off')[0] : null;
      const ext = xfrm ? getLocalElements(xfrm, 'ext')[0] : null;
      const x = off ? (Number(off.getAttribute('x') ?? 0) / slideCx) * 100 : 15;
      const y = off ? (Number(off.getAttribute('y') ?? 0) / slideCy) * 100 : 20;
      const w = ext ? (Number(ext.getAttribute('cx') ?? slideCx * 0.4) / slideCx) * 100 : 40;
      const h = ext ? (Number(ext.getAttribute('cy') ?? slideCy * 0.4) / slideCy) * 100 : 40;

      elements.push({
        id: `s${idx + 1}-img-${elCounter++}`,
        type: 'image',
        x: clamp(x, 0, 92),
        y: clamp(y, 0, 92),
        w: clamp(w, 10, 95),
        h: clamp(h, 10, 95),
        imageDataUrl: dataUrl,
      });
    }

    // Speaker notes (exclude slide-number fields <a:fld>)
    let notes = '';
    if (notesPath && zip.file(notesPath)) {
      const notesXml = await zip.file(notesPath)!.async('string');
      const notesDoc = new DOMParser().parseFromString(notesXml, 'application/xml');
      const body = slideNotesBody(notesDoc);
      if (body) notes = drawingText(body);
    }

    slides.push({
      id: `slide-${idx + 1}`,
      sourcePath: slidePath,
      background,
      elements,
      notes,
    });
  }

  if (slides.length === 0) {
    slides.push({
      id: 'slide-1',
      background: '#ffffff',
      elements: [
        {
          id: 's1-title',
          type: 'text',
          x: 8,
          y: 28,
          w: 84,
          h: 22,
          text: '새 프레젠테이션',
          fontSize: 36,
          bold: true,
          align: 'center',
          color: '#18181b',
        },
      ],
      notes: '',
    });
  }

  const originalCopy = new Uint8Array(bytes);
  const preservedFeatures = await inspectOfficePreservedFeatures('pptx', originalCopy);

  return {
    aspectRatio,
    slides,
    activeSlideIndex: 0,
    originalBytes: originalCopy,
    originalSlides: structuredClone(slides),
    originalAspectRatio: aspectRatio,
    preservedFeatures,
  };
}

function clamp(v: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, v));
}

function stripHash(hex?: string): string | undefined {
  if (!hex) return undefined;
  return hex.replace('#', '').toUpperCase();
}

/** Compare with the immutable source, including notes and tables. Never mark an unsupported
 * operation as saved merely because a previous async preview finished. */
export function planPresentationEdits(model: PresentationModel): AgentPatchOp[] | null {
  const baseline = model.originalSlides;
  if (!baseline || model.originalAspectRatio !== model.aspectRatio || baseline.length !== model.slides.length) return null;
  const ops: AgentPatchOp[] = [];
  for (const [i, current] of model.slides.entries()) {
    const before = baseline[i];
    const slide = i + 1;
    if (current.id !== before.id || current.sourcePath !== before.sourcePath ||
      current.background !== before.background || current.elements.length !== before.elements.length) return null;
    if (current.notes !== before.notes) ops.push({ op: 'set_slide_notes', slide, notes: current.notes });
    for (const [index, el] of current.elements.entries()) {
      const source = before.elements[index];
      const keys = new Set([...Object.keys(source), ...Object.keys(el)] as (keyof SlideElement)[]);
      for (const key of keys) {
        if (key !== 'text' && key !== 'tableRows' && source[key] !== el[key]) return null;
      }
      const appendEdits = (from: string, to: string, row?: number, col?: number) => {
        const shapeId = el.shapeId;
        const address = row !== undefined && col !== undefined
          ? { op: 'set_slide_table_cell' as const, slide, shapeId, elementIndex: index, row, col }
          : { op: 'set_slide_element' as const, slide, shapeId, elementIndex: index };
        let text = from;
        for (const edit of model.slideTextEdits ?? []) {
          if (edit.sourcePath !== current.sourcePath || edit.shapeId !== shapeId ||
            edit.row !== row || edit.col !== col) continue;
          text = resolveSlideText(text, edit);
          ops.push({ ...address, range: edit.range, expectedText: edit.expectedText, text: edit.text });
        }
        if (text !== to) ops.push({ ...address, expectedText: text, text: to });
      };
      if (el.text !== source.text) {
        if (!el.shapeId || (el.type !== 'shape' && el.type !== 'text')) return null;
        appendEdits(source.text ?? '', el.text ?? '');
      }
      if (source.tableRows?.length !== el.tableRows?.length) return null;
      if (el.tableRows) {
        for (const [row, cells] of el.tableRows.entries()) {
          const previous = source.tableRows?.[row];
          if (!previous || previous.length !== cells.length) return null;
          for (const [col, text] of cells.entries()) {
            if (text === previous[col]) continue;
            if (!el.shapeId || el.type !== 'table') return null;
            appendEdits(previous[col], text, row, col);
          }
        }
      }
    }
  }
  return ops;
}

export async function patchPresentationModel(model: PresentationModel): Promise<Uint8Array | null> {
  const ops = planPresentationEdits(model);
  if (!model.originalBytes || !model.originalSlides || !ops) return null;
  return (await applyPptxEdits(model.originalBytes, model.originalSlides, ops))?.bytes ?? null;
}

export async function serializePptx(model: PresentationModel, options: { allowRebuild?: boolean; onFit?: (note: string) => void } = {}): Promise<Uint8Array> {
  if (model.originalBytes) {
    const patched = await patchPresentationModel(model);
    if (patched) {
      if (model.layoutLocked && !options.allowRebuild && patched !== model.originalBytes) {
        const { fitOfficeLayout } = await import('../platform/sheetSlideLayout');
        const saved = await fitOfficeLayout('pptx', model.originalBytes, patched);
        if (saved.note) options.onFit?.(saved.note);
        return saved.bytes;
      }
      return patched;
    }
    if (!options.allowRebuild) throw new Error('원본 PPTX에 반영할 수 없는 변경입니다. 변환 사본으로 저장해 주세요.');
  }
  const pptx = new PptxGenJS();
  pptx.layout = model.aspectRatio === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
  const slideW = model.aspectRatio === '4:3' ? 10 : 10;
  const slideH = model.aspectRatio === '4:3' ? 7.5 : 5.625;

  for (const slideData of model.slides) {
    const slide = pptx.addSlide();
    if (slideData.background) {
      slide.background = { color: stripHash(slideData.background) ?? 'FFFFFF' };
    }

    for (const el of slideData.elements) {
      const x = (el.x / 100) * slideW;
      const y = (el.y / 100) * slideH;
      const w = (el.w / 100) * slideW;
      const h = (el.h / 100) * slideH;

      if (el.type === 'text') {
        slide.addText(el.text ?? '', {
          x,
          y,
          w,
          h,
          fontSize: el.fontSize ?? 18,
          bold: el.bold,
          italic: el.italic,
          align: el.align ?? 'left',
          color: stripHash(el.color) ?? '18181B',
          fill: el.fill ? { color: stripHash(el.fill) } : undefined,
          valign: 'top',
          wrap: true,
        });
      } else if (el.type === 'shape') {
        const shapeType =
          el.shapeKind === 'ellipse'
            ? pptx.ShapeType.ellipse
            : el.shapeKind === 'rect'
              ? pptx.ShapeType.rect
              : pptx.ShapeType.roundRect;
        if (el.text?.trim()) {
          slide.addText(el.text, {
            shape: shapeType,
            x,
            y,
            w,
            h,
            fill: { color: stripHash(el.fill) ?? 'E2E8F0' },
            line: el.borderColor ? { color: stripHash(el.borderColor), width: 1 } : undefined,
            align: el.align ?? 'center',
            valign: 'middle',
            fontSize: el.fontSize ?? 16,
            bold: el.bold,
            italic: el.italic,
            color: stripHash(el.color) ?? '0F172A',
            wrap: true,
          });
        } else {
          slide.addShape(shapeType, {
            x,
            y,
            w,
            h,
            fill: { color: stripHash(el.fill) ?? 'E2E8F0' },
            line: el.borderColor ? { color: stripHash(el.borderColor), width: 1 } : undefined,
          });
        }
      } else if (el.type === 'image' && el.imageDataUrl) {
        slide.addImage({
          data: el.imageDataUrl,
          x,
          y,
          w,
          h,
        });
      } else if (el.type === 'table' && el.tableRows && el.tableRows.length > 0) {
        const rows = el.tableRows.map((row, rIdx) =>
          row.map((cellText) => ({
            text: cellText,
            options: {
              bold: rIdx === 0,
              fill: rIdx === 0 ? { color: 'F1F5F9' } : { color: 'FFFFFF' },
              color: '18181B',
              fontSize: 12,
              border: { type: 'solid' as const, color: 'CBD5E1', pt: 0.75 },
            },
          })),
        );
        slide.addTable(rows, { x, y, w, h });
      }
    }

    if (slideData.notes?.trim()) {
      slide.addNotes(slideData.notes);
    }
  }

  const out = await pptx.write({ outputType: 'uint8array' });
  return out instanceof Uint8Array ? out : new Uint8Array(out as ArrayBuffer);
}
