import { beforeAll, describe, expect, it } from 'vitest';
import { layoutFont, registerLayoutFont } from '../../platform/__tests__/layoutFont';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { openDocumentFromBytes } from '../index';
import { applyRange } from '../nativeProjection';
import { fitSegments, fitCandidates } from '../fitRich';
import { prepareOriginal } from '../richInPlaceDiff';
import type { RichDocumentModel } from '../../types/document';

async function form() {
  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: 6480, height: 8640 },
            margin: { left: 1440, right: 1440, top: 1440, bottom: 1440 },
          },
        },
        children: [
          new Paragraph({
            children: [
              new TextRun({ text: 'ID ', size: 24, font: layoutFont }),
              new TextRun({ text: '123', size: 24, font: layoutFont }),
            ],
          }),
        ],
      },
    ],
  });
  const opened = await openDocumentFromBytes('form.docx', Uint8Array.from(await Packer.toBuffer(doc)));
  if (opened.payload.kind !== 'rich') throw Error('expected rich text');
  return opened.payload.data;
}
function change(m: RichDocumentModel, start: number, end: number, text: string) {
  const p = m.native!.paragraphs[0];
  return applyRange(m, {
    op: 'replace_range',
    target: p.id,
    revision: m.native!.revision,
    start,
    end,
    expectedText: p.text.slice(start, end),
    text,
  });
}

describe('locked document fitting', () => {
  beforeAll(registerLayoutFont);

  it('tracks only inserted text after additional edits and never modifies the input', async () => {
    const a = await form();
    expect(a.layoutLocked).toBe(true);
    const b = change(a, 4, 5, 'NEW');
    const c = change(b, 4, 4, 'A');
    const d = change(c, 6, 7, '');
    const runs = fitSegments(d);
    expect(runs.map((r) => r.text).join('')).toBe('ANW');
    const attempts = Array.from(fitCandidates(d.native!, runs));
    expect(attempts).toHaveLength(4);
    for (const { native } of attempts) {
      for (const op of native.commands.slice(d.native!.commands.length)) {
        expect(op.op).toBe('format_range');
        if (op.op === 'format_range') {
          expect(op.start).toBeGreaterThanOrEqual(4);
          expect(op.end).toBeLessThanOrEqual(7);
        }
      }
    }
    expect(d.native!.commands).toHaveLength(3);
  });
  it('checks real page breaks, fits a near miss and blocks a large overflow', async () => {
    const m = await form();
    const ok = await prepareOriginal(change(m, 3, 6, 'A'));
    expect(ok?.fitNote).toBeUndefined();
    const fitted = await prepareOriginal(change(m, 3, 6, 'W'.repeat(18)));
    expect(fitted?.fitNote).toMatch(/입력 글자/);
    const again = await openDocumentFromBytes('fit.docx', fitted!.bytes);
    if (again.payload.kind !== 'rich') throw Error('expected rich text');
    expect(again.payload.data.native?.paragraphs[0].text).toBe('ID ' + 'W'.repeat(18));
    expect(again.payload.data.html).toContain('letter-spacing');
    await expect(prepareOriginal(change(m, 3, 6, 'W'.repeat(100)))).rejects.toThrow(/원래 줄|벗어|위치/);
  }, 20000);
});
