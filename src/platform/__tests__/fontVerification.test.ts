import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { describe, expect, it, vi } from 'vitest';

vi.mock('../fileSystem', () => ({ fileSha256: async (data: ArrayBuffer) =>
  createHash('sha256').update(new Uint8Array(data)).digest('hex') }));
vi.mock('../localFonts', async importOriginal => ({
  ...await importOriginal<typeof import('../localFonts')>(), activateFont: vi.fn(async () => ({})),
}));
import { fontProbeTexts, inspectFont } from '../localFonts';
import { compareFontReports, measureFont, parseFontReport, type FontEvidence, type FontReport } from '../fontVerification';

function evidence(overrides: Partial<FontEvidence> = {}): FontEvidence {
  return { names: ['Sample', '샘플'], weight: '400', style: 'normal', sha256: 'a'.repeat(64),
    version: 'Version 1.0', postscriptName: 'Sample-Regular', widths: [123, 234, 345], missingGlyphs: [], ...overrides };
}
function report(...fonts: FontEvidence[]): FontReport {
  return { schema: 'opendocs-fonts-v1', fontSizePx: 32, samples: [...fontProbeTexts], fonts };
}

describe('real font file inspection', () => {
  it('reads actual version, glyph coverage and SHA without changing the input bytes', async () => {
    const bytes = Uint8Array.from(readFileSync('src/assets/fonts/Carlito-Regular.ttf'));
    const original = bytes.slice();
    const info = await inspectFont(bytes.buffer);
    expect(info.id).toBe(createHash('sha256').update(original).digest('hex'));
    expect(info.names).toContain('Carlito');
    expect(info.version).toMatch(/\d/);
    expect(info.postscriptName).toMatch(/Carlito/);
    expect(info.missingProbeGlyphs).toContain('한');
    expect(Buffer.compare(bytes, original)).toBe(0);
    // An unchanged version string does not prove the same file.
    const differentFile = new Uint8Array(bytes.length + 1);
    differentFile.set(bytes);
    const other = await inspectFont(differentFile.buffer);
    expect(other.names).toEqual(info.names);
    expect(other.version).toBe(info.version);
    expect(other.id).not.toBe(info.id);
  });
  it('rejects invalid or non-single-face font input', async () => {
    await expect(inspectFont(new ArrayBuffer(0))).rejects.toThrow('20MB');
    await expect(inspectFont(new Uint8Array([0x74, 0x74, 0x63, 0x66, ...Array(20).fill(0)]).buffer)).rejects.toThrow('단일');
  });
  it('leaves a missing internal version unknown instead of inferring one from the family', async () => {
    // Modify only an in-memory fixture: blank name-table version records.
    const bytes = Uint8Array.from(readFileSync('src/assets/fonts/Carlito-Regular.ttf'));
    const view = new DataView(bytes.buffer);
    let blanked = 0;
    for (let i = 0; i < view.getUint16(4); i++) {
      const table = 12 + i * 16;
      if (view.getUint32(table) !== 0x6e616d65) continue;
      const offset = view.getUint32(table + 8);
      const strings = offset + view.getUint16(offset + 4);
      for (let j = 0; j < view.getUint16(offset + 2); j++) {
        const record = offset + 6 + j * 12;
        if (view.getUint16(record + 6) !== 5) continue;
        const start = strings + view.getUint16(record + 10);
        const end = start + view.getUint16(record + 8);
        const unicode = [0, 3].includes(view.getUint16(record));
        for (let k = start; k < end; k++) bytes[k] = unicode && (k - start) % 2 === 0 ? 0 : 32;
        blanked++;
      }
    }
    expect(blanked).toBeGreaterThan(0);
    const info = await inspectFont(bytes.buffer);
    expect(info.names).toContain('Carlito');
    expect(info.version).toBeUndefined();
  });
});

describe('portable evidence comparison', () => {
  it('matches localized names but requires the same face descriptors', () => {
    const expected = report(evidence());
    expect(compareFontReports(expected, report(evidence({ names: ['샘플'] })))[0].status).toBe('same');
    expect(compareFontReports(expected, report(evidence({ weight: '700' })))[0].details.join()).toContain('없습니다');
    expect(compareFontReports(expected, report(evidence({ style: 'italic' })))[0].status).toBe('warning');
  });
  it('warns for same-name files even when version and widths match', () => {
    expect(compareFontReports(report(evidence()), report(evidence({ sha256: 'b'.repeat(64) })))[0].details.join()).toContain('다른 파일');
  });
  it('does not infer missing versions, coverage or unmeasured widths', () => {
    const result = compareFontReports(report(evidence({ version: null, widths: null })), report(evidence({ missingGlyphs: ['한'] })))[0];
    expect(result.status).toBe('warning');
    expect(result.details.join()).toContain('버전 비교');
    expect(result.details.join()).toContain('대체 글꼴');
    expect(result.details.join()).toContain('측정하지 못해');
  });
  it('reports version and measurable width mismatch, including identical-file renderer drift', () => {
    const result = compareFontReports(report(evidence()), report(evidence({ version: 'Version 2', widths: [123, 235, 345] })))[0];
    expect(result.details.join()).toContain('버전 불일치');
    expect(result.details.join()).toContain('1.000px');
    expect(compareFontReports(report(evidence()), report(evidence({ widths: [123.001, 234, 345] })))[0].status).toBe('same');
  });
  it('validates versioned JSON, sample identity, input size and finite measurements', () => {
    const valid = report(evidence());
    expect(parseFontReport(JSON.stringify(valid))).toEqual(valid);
    const bad: unknown[] = [null, {}, { ...valid, schema: 'future' }, { ...valid, samples: ['different'] },
      report(evidence({ widths: [-1, 2, 3] })), report(evidence({ widths: [1] })),
      report(evidence({ sha256: 'x' })), report(evidence(), evidence()), report(evidence({ version: ' ' })),
      report(evidence({ version: undefined as unknown as null }))];
    for (const value of bad) expect(() => parseFontReport(JSON.stringify(value))).toThrow();
    expect(() => parseFontReport('{')).toThrow();
    expect(() => parseFontReport(' '.repeat(256 * 1024 + 1))).toThrow();
  });
  it('measures a fixed size and explicit isolated face, and marks absent canvas as unmeasured', async () => {
    const ctx = { font: '', direction: '', fontKerning: '', measureText: vi.fn(() => ({ width: 42 })) };
    const spy = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(ctx as unknown as CanvasRenderingContext2D);
    try {
      const font = { id: 'a', family: 'OpenDocs Local 123', weight: '700', style: 'italic', names: ['Sample'], label: 'Sample', size: 5 } as const;
      expect(await measureFont({ ...font, names: [...font.names] })).toEqual([42, 42, 42]);
      expect(ctx.font).toBe('italic 700 32px "OpenDocs Local 123"');
      expect(ctx.measureText.mock.calls).toHaveLength(fontProbeTexts.length);
      spy.mockReturnValue(null);
      expect(await measureFont({ ...font, names: [...font.names] })).toBeNull();
      spy.mockImplementation(() => { throw Error('Canvas unavailable'); });
      expect(await measureFont({ ...font, names: [...font.names] })).toBeNull();
    } finally { spy.mockRestore(); }
  });
});
