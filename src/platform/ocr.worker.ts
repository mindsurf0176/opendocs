import createCore from 'tesseract.js-core/tesseract-core-lstm.js';
import { ungzip } from 'pako';
import { directionScore } from './ocrDirection';
import { readOcrLines } from './ocrLines';

// Each scan owns this worker and its WASM heap. No model cache, file writes
// to disk, network lookups or shared recognizer state survive termination.
function unpack(data: ArrayBuffer) {
  const bytes = new Uint8Array(data);
  return bytes[0] === 0x1f && bytes[1] === 0x8b ? ungzip(bytes) : bytes;
}

self.onmessage = async ({ data: { wasm, kor, eng, jpeg, images, batchImages, psm, dpi } }) => {
  try {
    const core = await createCore({ wasmBinary: wasm });
    core.FS.mkdir('/data');
    core.FS.writeFile('/data/kor.traineddata', unpack(kor));
    core.FS.writeFile('/data/eng.traineddata', unpack(eng));
    const reader = new core.TessBaseAPI();
    try {
      if (reader.Init('/data', 'kor+eng', 1) !== 0) throw Error('model');
      reader.SetPageSegMode(typeof psm === 'number' ? psm : 3);
      reader.SetVariable?.('user_defined_dpi', String(typeof dpi === 'number' ? dpi : 300));
      reader.SetVariable?.('preserve_interword_spaces', '1');
      // Compare both orientations with the same initialized language models.
      const recognize = (image: string) => {
        core.FS.writeFile('/input', Uint8Array.from(atob(image), c => c.charCodeAt(0)));
        if (reader.SetImageFile() !== 0 || reader.Recognize(null) !== 0) throw Error('image');
        return reader.GetTSVText(0);
      };
      if (images) {
        self.postMessage({ scores: images.map((image: string) => directionScore(recognize(image))) });
      } else if (Array.isArray(batchImages)) {
        self.postMessage({ batchLines: batchImages.map((image: string) => readOcrLines(recognize(image))) });
      } else {
        self.postMessage({ lines: readOcrLines(recognize(jpeg)) });
      }
    } finally {
      reader.End();
      core.destroy(reader);
    }
  } catch (error) {
    self.postMessage({ error: error instanceof Error && error.message === 'limit' ? 'limit' : 'unavailable' });
  }
};
