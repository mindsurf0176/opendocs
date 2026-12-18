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

// DOMParser returns a parsererror document instead of throwing for broken XML.
export async function requiredXml(zip: JSZip, path: string, root: string): Promise<Document> {
  const entry = zip.file(path);
  if (!entry) throw Error('문서에 필요한 파일이 없습니다. 원본을 다시 받아 주세요. (' + path + ')');
  const bytes = await boundedEntry(entry, 64 * 1024 * 1024);
  const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.documentElement?.localName !== root || doc.getElementsByTagNameNS('*', 'parsererror').length)
    throw Error('문서 구조가 손상되었거나 지원하지 않는 형식입니다. 원본 앱에서 다시 저장해 주세요. (' + path + ')');
  return doc;
}
