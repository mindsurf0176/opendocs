import type { EngineRect, EngineTextStyle, LayoutPageBox } from '../types';

export interface PaintPageOptions {
  paperColor?: string;
  borderColor?: string;
  selectionRects?: readonly EngineRect[];
  selectionColor?: string;
  caret?: EngineRect | null;
  caretVisible?: boolean;
  caretColor?: string;
  composition?: { rect: EngineRect; text: string; style?: EngineTextStyle } | null;
  headerFooterStyle?: EngineTextStyle;
}

/** All drawing uses logical page pixels. The host owns the DPR/zoom transform. */
export function canvasFont(style: EngineTextStyle): string {
  return `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${style.fontSize}px ${style.fontFamily}`;
}

export function computeFitScale(pageWidth: number, containerWidth: number, padding = 16): number {
  if (!Number.isFinite(pageWidth) || pageWidth <= 0 || !Number.isFinite(containerWidth) || containerWidth <= 0) return 0;
  const inset = Number.isFinite(padding) ? Math.max(0, padding) : 0;
  return Math.max(0, Math.min(1, (containerWidth - inset * 2) / pageWidth));
}

export function paintPage(ctx: CanvasRenderingContext2D, page: LayoutPageBox, options: PaintPageOptions = {}): void {
  ctx.save();
  try {
    ctx.clearRect(0, 0, page.width, page.height);
    ctx.fillStyle = options.paperColor ?? '#ffffff';
    ctx.fillRect(0, 0, page.width, page.height);
    ctx.strokeStyle = options.borderColor ?? '#d1d5db';
    ctx.lineWidth = 1;
    ctx.strokeRect(0.5, 0.5, Math.max(0, page.width - 1), Math.max(0, page.height - 1));
    ctx.beginPath();
    ctx.rect(0, 0, page.width, page.height);
    ctx.clip();

    for (const box of page.tableBoxes) {
      if (box.fill) {
        ctx.fillStyle = box.fill;
        ctx.fillRect(box.x, box.y, box.w, box.h);
      }
      ctx.strokeStyle = box.color;
      ctx.strokeRect(box.x, box.y, box.w, box.h);
    }
    // Paint backgrounds before selection so selected highlighted text stays legible.
    for (const line of page.lines) for (const run of line.runs) {
      if (run.style.backgroundColor) {
        ctx.fillStyle = run.style.backgroundColor;
        ctx.fillRect(run.x, run.y, run.w, run.h);
      }
    }
    ctx.fillStyle = options.selectionColor ?? 'rgba(59, 130, 246, 0.28)';
    for (const rect of options.selectionRects ?? []) ctx.fillRect(rect.x, rect.y, rect.w, rect.h);

    ctx.textBaseline = 'alphabetic';
    // Alignment (including expanded justify gaps) lives in layout run coordinates.
    // Applying Canvas textAlign again would offset both text and its caret.
    ctx.textAlign = 'left';
    for (const line of page.lines) for (const run of line.runs) {
      ctx.font = canvasFont(run.style);
      ctx.fillStyle = run.style.color ?? '#111827';
      ctx.fillText(run.text, run.x, run.baselineY);
      if (run.style.underline) {
        ctx.strokeStyle = run.style.color ?? '#111827';
        ctx.lineWidth = Math.max(1, run.style.fontSize / 16);
        ctx.beginPath();
        ctx.moveTo(run.x, run.baselineY + 2);
        ctx.lineTo(run.x + run.w, run.baselineY + 2);
        ctx.stroke();
      }
    }
    const furniture = options.headerFooterStyle ?? { fontFamily: 'sans-serif', fontSize: 12, color: '#6b7280' };
    ctx.font = canvasFont(furniture);
    ctx.fillStyle = furniture.color ?? '#6b7280';
    ctx.textAlign = 'center';
    const paintFurniture = (text: string, baseline: number) => {
      // Keep long furniture inside the paper without changing short-text metrics.
      const width = Math.max(1, page.width - 32);
      if (ctx.measureText(text).width > width) ctx.fillText(text, page.width / 2, baseline, width);
      else ctx.fillText(text, page.width / 2, baseline);
    };
    if (page.headerText) paintFurniture(page.headerText, furniture.fontSize + 16);
    if (page.footerText) paintFurniture(page.footerText, page.height - 16);
    ctx.textAlign = 'left';

    if (options.composition) {
      const { rect, text, style = { fontFamily: 'sans-serif', fontSize: rect.h * 0.75 } } = options.composition;
      ctx.fillStyle = style.backgroundColor ?? '#ffffff';
      ctx.fillRect(rect.x, rect.y, rect.w, rect.h);
      ctx.font = canvasFont(style);
      ctx.fillStyle = style.color ?? '#111827';
      ctx.fillText(text, rect.x, rect.y + Math.min(rect.h, style.fontSize));
      ctx.strokeStyle = style.color ?? '#111827';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(rect.x, rect.y + rect.h);
      ctx.lineTo(rect.x + rect.w, rect.y + rect.h);
      ctx.stroke();
    }
    if (options.caret && options.caretVisible !== false) {
      const caret = options.caret;
      ctx.fillStyle = options.caretColor ?? '#111827';
      ctx.fillRect(caret.x, caret.y, caret.w, caret.h);
    }
  } finally {
    ctx.restore();
  }
}
