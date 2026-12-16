import type JSZip from "jszip";

// JSZip exposes this streaming reader at runtime, but its type declaration
// only exposes the accumulating async() method on an entry.
export function boundedEntry(entry: JSZip.JSZipObject, max: number, signal?: AbortSignal): Promise<Uint8Array> {
  const reader = entry as JSZip.JSZipObject & {
    internalStream(type: 'uint8array'): JSZip.JSZipStreamHelper<Uint8Array>;
  };
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = [];
    const stream = reader.internalStream('uint8array');
    let size = 0;
    stream
      .on('data', (chunk) => {
        size += chunk.length;
        if (signal?.aborted || size > max) {
          stream.pause();
          reject(signal?.reason ?? Error('압축을 푼 파일이 허용 크기를 초과합니다.'));
          return;
        }
        chunks.push(chunk);
      })
      .on('error', reject)
      .on('end', () => {
        if (size > max) return;
        const result = new Uint8Array(size);
        let offset = 0;
        for (const chunk of chunks) {
          result.set(chunk, offset);
          offset += chunk.length;
        }
        resolve(result);
      })
      .resume();
  });
}
