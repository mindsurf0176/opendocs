// A DOM round trip drops the XML declaration and can rewrite unrelated
// whitespace, namespace prefixes and attribute quotes in an edited ZIP part.
interface Source {
  start: string;
  end: string;
  body?: string;
}
const sources = new WeakMap<Document, Source>();
const leading = /^\uFEFF?(?:<\?xml\s[^?]*\?>)?[ \r\n\t]*/;
const endOfMarkup = (xml: string) => xml.lastIndexOf('>') + 1;

export function parsePackageXml(xml: string) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const start = xml.match(leading)![0];
  const end = xml.slice(endOfMarkup(xml));
  // Bound extra memory for large sheets. Keep the declaration in either case.
  const body = xml.length <= 2_000_000 ? xml.slice(start.length, xml.length - end.length) : undefined;
  sources.set(doc, { start, end, body });
  return doc;
}

function valueOf(text: string) {
  // Leave existing escapes intact, including numeric character references.
  const entities: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
  return text.replace(/\r\n?/g, '\n').replace(/&(lt|gt|amp|quot|apos|#\d+|#x[\da-fA-F]+);/g, (_, key: string) =>
    entities[key] ?? String.fromCodePoint(key[1] === 'x' ? parseInt(key.slice(2), 16) : Number(key.slice(1))));
}

// Only attempt a spelling-preserving edit on simple, non-empty text slots.
// No slot is trusted to identify an edit. The whole candidate must parse to
// exactly the DOM produced by the format-specific editor, including styles.
function tryTextEdit(original: string, edited: string) {
  if (original.includes('<!') || original.includes('<?')) return;
  const slots = /(<((?:[\w.-]+:)?(?:t|v|f))(?=[\s>])[^<>]*>)([^<]+)(<\/\2\s*>)/g;
  const after = edited.matchAll(slots);
  let valid = true;
  const result = original.replace(slots, (match, open, tag, text, close) => {
    const next = after.next().value;
    if (!next || next[2] !== tag) valid = false;
    if (!valid || !next || next[3] === text || valueOf(text) === valueOf(next[3])) return match;
    return open + next[3] + close;
  });
  if (!valid || !after.next().done) return;
  const parsed = new DOMParser().parseFromString(result, 'application/xml');
  if (!parsed.getElementsByTagName('parsererror').length &&
      new XMLSerializer().serializeToString(parsed) === edited) return result;
}

export function serializeXmlDoc(doc: Document) {
  const raw = new XMLSerializer().serializeToString(doc);
  const src = sources.get(doc);
  if (!src) return raw;
  const edited = raw.slice(raw.match(leading)![0].length, endOfMarkup(raw));
  const body = src.body && src.body !== edited ? tryTextEdit(src.body, edited) : undefined;
  return src.start + (body ?? edited) + src.end;
}

// JSZip otherwise timestamps each replaced part with the clock and may add
// directory entries. Identical edits must keep the same package digest across
// preview, comparison, saving a copy and opening its PDF on another device.
export function writePackagePart(zip: import('jszip'), path: string, value: string) {
  const part = zip.file(path);
  zip.file(path, value, {
    date: part?.date ?? new Date(Date.UTC(1980, 0, 1)),
    comment: part?.comment || undefined,
    createFolders: false,
    ...(path === 'mimetype' ? { compression: 'STORE' as const } : {}),
    ...(part?.dosPermissions != null ? { dosPermissions: part.dosPermissions } : {}),
    ...(part?.unixPermissions != null ? { unixPermissions: part.unixPermissions } : {}),
  });
}
