import { PDFBool, PDFDocument, PDFName, PDFNumber, PDFRawStream } from 'pdf-lib';

export type PdfCompressionPreset = 'lossless' | 'balanced' | 'compact';

export interface PdfCompressionResult {
  bytes: Uint8Array;
  originalBytes: number;
  finalBytes: number;
  savedBytes: number;
  ratio: number;
  imagesRecompressed: number;
  keptOriginal: boolean;
}

const PRESET_CONFIG: Record<Exclude<PdfCompressionPreset, 'lossless'>, { maxDim: number; quality: number }> = {
  balanced: { maxDim: 1650, quality: 0.78 },
  compact: { maxDim: 1150, quality: 0.58 },
};

function decodeBase64(b64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') return new Uint8Array(Buffer.from(b64, 'base64'));
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function decodeImageElement(jpegBytes: Uint8Array): Promise<CanvasImageSource & { width: number; height: number } | null> {
  if (typeof document !== 'undefined' && typeof Image !== 'undefined' && typeof URL !== 'undefined') {
    const url = URL.createObjectURL(new Blob([Uint8Array.from(jpegBytes)], { type: 'image/jpeg' }));
    try {
      const img = await new Promise<HTMLImageElement>((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => reject(new Error('decode failed'));
        el.src = url;
      });
      return img;
    } finally {
      URL.revokeObjectURL(url);
    }
  }
  return null;
}

async function recompressJpegImage(
  jpegBytes: Uint8Array,
  origWidth: number,
  origHeight: number,
  maxDim: number,
  quality: number,
): Promise<{ bytes: Uint8Array; width: number; height: number } | null> {
  const scale = Math.min(1, maxDim / Math.max(1, origWidth, origHeight));
  const targetW = Math.max(1, Math.round(origWidth * scale));
  const targetH = Math.max(1, Math.round(origHeight * scale));

  if (typeof document !== 'undefined' && typeof HTMLCanvasElement !== 'undefined') {
    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      try {
        const decoded = await decodeImageElement(jpegBytes);
        if (!decoded) return null;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, targetW, targetH);
        ctx.imageSmoothingEnabled = true;
        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(decoded, 0, 0, targetW, targetH);
        const url = canvas.toDataURL('image/jpeg', quality);
        return { bytes: decodeBase64(url.split(',')[1] ?? ''), width: targetW, height: targetH };
      } catch {
        return null;
      } finally {
        canvas.width = canvas.height = 0;
      }
    }
  }

  if (import.meta.env.SSR || import.meta.env.MODE === 'test') {
    try {
      const { loadNodeCanvas } = await import('../platform/formLayout');
      const factory = await loadNodeCanvas();
      const loaded = await factory.loadImage(jpegBytes) as unknown as CanvasImageSource & { width: number; height: number };
      const canvas = factory.createCanvas(targetW, targetH) as unknown as HTMLCanvasElement & {
        toBuffer?: (mime: string, opts?: { quality?: number }) => Buffer;
        toDataURL?: (type?: string, quality?: number) => string;
      };
      try {
        const ctx = canvas.getContext('2d');
        if (!ctx) return null;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, targetW, targetH);
        ctx.drawImage(loaded, 0, 0, targetW, targetH);
        const out = typeof canvas.toBuffer === 'function'
          ? new Uint8Array(canvas.toBuffer('image/jpeg', { quality }))
          : decodeBase64((canvas.toDataURL!('image/jpeg', quality)).split(',')[1] ?? '');
        return { bytes: out, width: targetW, height: targetH };
      } finally {
        canvas.width = canvas.height = 0;
      }
    } catch {
      return null;
    }
  }
  return null;
}

export async function compressPdfBytes(
  sourceBytes: Uint8Array,
  preset: PdfCompressionPreset = 'balanced',
): Promise<PdfCompressionResult> {
  const originalBytes = sourceBytes.byteLength;
  const pdf = await PDFDocument.load(sourceBytes, { ignoreEncryption: true, updateMetadata: false });
  let imagesRecompressed = 0;

  if (preset !== 'lossless') {
    const { maxDim, quality } = PRESET_CONFIG[preset];
    for (const [, obj] of pdf.context.enumerateIndirectObjects()) {
      if (!(obj instanceof PDFRawStream)) continue;
      const dict = obj.dict;
      if (dict.get(PDFName.of('Subtype')) !== PDFName.of('Image')) continue;
      // Preserve alpha/soft masks, explicit stencils, and CMYK separation channels safely
      if (dict.get(PDFName.of('ImageMask')) === PDFBool.True) continue;
      if (dict.has(PDFName.of('SMask')) || dict.has(PDFName.of('Mask'))) continue;

      const colorSpace = dict.get(PDFName.of('ColorSpace'));
      if (colorSpace !== PDFName.of('DeviceRGB') && colorSpace !== PDFName.of('DeviceGray')) continue;
      const filter = dict.get(PDFName.of('Filter'));
      if (filter !== PDFName.of('DCTDecode')) continue;

      const wObj = dict.get(PDFName.of('Width'));
      const hObj = dict.get(PDFName.of('Height'));
      const width = wObj instanceof PDFNumber ? wObj.asNumber() : 0;
      const height = hObj instanceof PDFNumber ? hObj.asNumber() : 0;
      if (width < 64 || height < 64 || width * height > 24_000_000) continue;

      const origContents = obj.getContents();
      if (origContents.byteLength < 8192) continue;

      const compressed = await recompressJpegImage(origContents, width, height, maxDim, quality);
      if (!compressed || compressed.bytes.byteLength >= origContents.byteLength * 0.96) continue;

      const nextStream = PDFRawStream.of(dict.clone(), compressed.bytes);
      nextStream.dict.set(PDFName.of('Filter'), PDFName.of('DCTDecode'));
      nextStream.dict.set(PDFName.of('ColorSpace'), PDFName.of('DeviceRGB'));
      nextStream.dict.set(PDFName.of('BitsPerComponent'), PDFNumber.of(8));
      nextStream.dict.set(PDFName.of('Width'), PDFNumber.of(compressed.width));
      nextStream.dict.set(PDFName.of('Height'), PDFNumber.of(compressed.height));
      nextStream.dict.set(PDFName.of('Length'), PDFNumber.of(compressed.bytes.byteLength));
      nextStream.dict.delete(PDFName.of('DecodeParms'));

      // Mutate contents/dict in place so every indirect reference stays intact
      (obj as unknown as { contents: Uint8Array }).contents = compressed.bytes;
      for (const [k, v] of nextStream.dict.entries()) dict.set(k, v);
      imagesRecompressed++;
    }
  }

  let candidate = await pdf.save({ useObjectStreams: true, objectsPerTick: 100 });
  if (candidate.byteLength >= originalBytes) {
    // Strip unreferenced objects via fresh copy when document has no AcroForm widgets
    if (!pdf.catalog.has(PDFName.of('AcroForm'))) {
      try {
        const clean = await PDFDocument.create();
        const copied = await clean.copyPages(pdf, pdf.getPageIndices());
        for (const p of copied) clean.addPage(p);
        const packed = await clean.save({ useObjectStreams: true, objectsPerTick: 100 });
        if (packed.byteLength < candidate.byteLength) candidate = packed;
      } catch {
        // Keep primary saved candidate
      }
    }
  }

  // Validate readability of output
  await PDFDocument.load(candidate, { ignoreEncryption: true });

  if (candidate.byteLength >= originalBytes) {
    return {
      bytes: Uint8Array.from(sourceBytes),
      originalBytes,
      finalBytes: originalBytes,
      savedBytes: 0,
      ratio: 1,
      imagesRecompressed: 0,
      keptOriginal: true,
    };
  }

  return {
    bytes: candidate,
    originalBytes,
    finalBytes: candidate.byteLength,
    savedBytes: originalBytes - candidate.byteLength,
    ratio: Number((candidate.byteLength / Math.max(1, originalBytes)).toFixed(3)),
    imagesRecompressed,
    keptOriginal: false,
  };
}
