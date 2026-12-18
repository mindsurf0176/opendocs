import { copyFile, mkdir, readdir, readFile, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { ensureNodeDom } from './domEnv';
import { extractPdfPagesText, loadSystemUnicodeFontBytes } from './pdfNode';
import {
  applyPatchOps,
  diffDocuments,
  inspectDocument,
  readDocumentSlice,
  searchDocument,
  validateDocument,
  type AgentPatchOp,
} from './engine';
import {
  createSampleDocument,
  openDocumentFromBytes,
  serializeDocumentToBytes,
  type SampleTemplateKey,
} from '../formats';
import { detectFormatByExtension, replaceExtension } from '../formats/registry';
import { convertDocumentToTarget, detectConversionTargetByExtension } from '../formats/convert';
import {
  getInPlaceSkipReason,
  inspectOfficePreservedFeatures,

  patchPptxInPlace,
  patchXlsxInPlace,
} from '../formats/inPlaceXml';
import { createBlankPdfBytes, mergePdfBytes, splitPdfBytes } from '../formats/pdf';
import { type PiiCategory } from '../formats/pdfPii';
import { redactPdfBytes, scanPdfPiiBytes } from '../formats/pdfRedaction';
import { findPdfHits } from '../editors/pdf/pdfSearch';
import { prepareOriginal } from '../formats/richInPlaceDiff';
import { serializeDocx } from '../formats/docx';
import { serializeHwpx } from '../formats/hwpx';
import { marked } from 'marked';

export interface JsonRpcRequest {
  jsonrpc?: string;
  id?: string | number | null;
  method: string;
  params?: Record<string, unknown>;
}

export interface JsonRpcResponse {
  jsonrpc: '2.0';
  id: string | number | null;
  result?: unknown;
  error?: { code: number; message: string };
}

export const MCP_TOOLS = [
  {
    name: 'opendocs_inspect',
    description:
      'Inspect any document (DOCX, HWPX, HWP, XLSX, ODS, CSV, PPTX, PDF, Markdown, JSON, YAML, code) and return its compact addressable outline without dumping raw XML.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Absolute or workspace-relative file path.' },
      },
      required: ['path'],
    },
  },
  {
    name: 'opendocs_read',
    description:
      'Read a document or targeted slice (sheet, slide, PDF page, or rich block) in token-efficient Markdown, JSON, or plain text. Supports full PDF body text extraction.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Path to the document.' },
        format: { type: 'string', enum: ['markdown', 'json', 'text'] },
        sheet: { type: 'string', description: 'Spreadsheet sheet name (optional).' },
        slide: { type: 'number', description: '1-based slide number for PPTX (optional).' },
        page: { type: 'number', description: '1-based page number for PDF (optional).' },
        blockIndex: { type: 'number', description: '0-based block index for DOCX/HWPX/HWP (optional).' },
      },
      required: ['path'],
    },
  },
  {
    name: 'opendocs_search',
    description:
      'Search text across any document (including real PDF body text) and return exact addressable locations.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string' },
        query: { type: 'string' },
      },
      required: ['path', 'query'],
    },
  },
  {
    name: 'opendocs_edit',
    description:
      'Apply declarative patch ops to any document. Uses lossless in-place XML patching for DOCX/HWPX/PPTX/XLSX when ops are surgical, embeds Unicode/Korean fonts in PDFs, blocks accidental lossy model-rebuild overwrites on formatted DOCX/HWPX/PPTX/XLSX unless outputPath or allowLossyOverwrite is set, creates an automatic rollback snapshot before overwriting, and returns diff + validation + warnings.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Input file path.' },
        outputPath: { type: 'string', description: 'Optional output file path.' },
        dryRun: { type: 'boolean', description: 'Compute diff & validation without writing.' },
        backup: { type: 'boolean', description: 'Create snapshot backup before overwriting (default: true).' },
        unlockLayout: {type:'boolean',description:'Allow layout reflow. Does not permit format conversion or lossy overwrite.'},
        allowLossyOverwrite: {
          type: 'boolean',
          description:
            'Allow overwriting an existing formatted DOCX/HWPX/PPTX/XLSX when ops require model-rebuild. Prefer outputPath instead.',
        },
        ops: { type: 'array', items: { type: 'object' },
          description: 'DOCX/HWPX/HWP replace_range and format_range require target and revision from inspect.summary, UTF-16 start/end and expectedText. Pass text or style. PPTX shapeId with expectedText, XLSX cell with expectedValue. PDF pdf_edit_original takes revision, target from summary.editable, expectedValue and a new string value.' },
      },
      required: ['path', 'ops'],
    },
  },
  {
    name: 'opendocs_create',
    description:
      'Create a brand-new document (.docx, .hwpx, .xlsx, .csv, .pptx, .pdf, .md, .json, .txt) locally from a template or initial Markdown/text content.',
    inputSchema: {
      type: 'object',
      properties: {
        outputPath: { type: 'string', description: 'Target output file path (extension determines format).' },
        title: { type: 'string', description: 'Optional document title.' },
        markdown: { type: 'string', description: 'Optional initial Markdown content (for docx/hwpx/md/txt).' },
      },
      required: ['outputPath'],
    },
  },
  {
    name: 'opendocs_convert',
    description:
      'Convert a document locally across formats: DOCX/HWPX/HWP/MD/TXT/HTML <-> DOCX/HWPX/PDF/MD/HTML/TXT, XLSX/ODS/CSV -> XLSX/CSV/PDF/MD/HTML/JSON/DOCX/HWPX, PPTX -> PDF/MD/HTML/DOCX/HWPX, PDF -> MD/TXT/DOCX/HWPX, and tabular JSON arrays -> XLSX/CSV.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPath: { type: 'string' },
        outputPath: { type: 'string' },
      },
      required: ['inputPath', 'outputPath'],
    },
  },
  {
    name: 'opendocs_diff',
    description: 'Compute a structured semantic diff between two versions of a document (including PDF text).',
    inputSchema: {
      type: 'object',
      properties: {
        pathA: { type: 'string' },
        pathB: { type: 'string' },
      },
      required: ['pathA', 'pathB'],
    },
  },
  {
    name: 'opendocs_validate',
    description:
      'Validate structural integrity of a document (DOCX/HWPX archive integrity, PDF loadability, XLSX formula errors, JSON syntax).',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string' },
      },
      required: ['path'],
    },
  },
  {
    name: 'opendocs_pdf_merge',
    description: 'Merge multiple PDF files (or mixed documents when allowMixed is true) into a single PDF file.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPaths: { type: 'array', items: { type: 'string' } },
        outputPath: { type: 'string' },
        allowMixed: { type: 'boolean', description: 'When true, converts non-PDF inputs sequentially before merging.' },
      },
      required: ['inputPaths', 'outputPath'],
    },
  },
  {
    name: 'opendocs_pdf_compress',
    description: 'Compress a PDF file using lossless, balanced, or compact presets.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPath: { type: 'string' },
        outputPath: { type: 'string' },
        preset: { type: 'string', enum: ['lossless', 'balanced', 'compact'] },
      },
      required: ['inputPath', 'outputPath'],
    },
  },
  {
    name: 'opendocs_batch_convert',
    description: 'Sequentially convert multiple documents to PDF in a target directory.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPaths: { type: 'array', items: { type: 'string' } },
        outputDir: { type: 'string' },
        format: { type: 'string', enum: ['pdf'] },
      },
      required: ['inputPaths', 'outputDir'],
    },
  },
  {
    name: 'opendocs_pdf_split',
    description: 'Extract specific 1-based pages (e.g. "1-2,4" or [1,2,4]) from a PDF into a new PDF.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPath: { type: 'string' },
        pages: { description: 'Page spec string like "1-3,5" or array of 1-based page numbers.' },
        outputPath: { type: 'string' },
      },
      required: ['inputPath', 'pages', 'outputPath'],
    },
  },
  {
    name: 'opendocs_pdf_redact',
    description: 'Detect PII (Korean RRN, phone, email, card, business number, custom terms) and permanently redact matching pages in a PDF.',
    inputSchema: {
      type: 'object',
      properties: {
        inputPath: { type: 'string' },
        outputPath: { type: 'string' },
        categories: { type: 'array', items: { type: 'string' } },
        customTerms: { type: 'array', items: { type: 'string' } },
        dryRun: { type: 'boolean' },
      },
      required: ['inputPath'],
    },
  },
  {
    name: 'opendocs_rollback',
    description: 'Restore a document from its latest automatic .opendocs-history snapshot backup.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Document path to restore.' },
        backupPath: { type: 'string', description: 'Optional specific snapshot path.' },
      },
      required: ['path'],
    },
  },
] as const;

async function loadDocFromFile(filePath: string) {
  await ensureNodeDom();
  const resolved = path.resolve(filePath);
  const bytes = new Uint8Array(await readFile(resolved));
  const doc = await openDocumentFromBytes(path.basename(resolved), bytes, {
    nativePath: resolved,
  });
  return { doc, resolved, rawBytes: bytes };
}

// Separate names can still be hard links, symlinks or case variants of the same file.
async function requireSeparateFile(source: string, output: string) {
  const input = await stat(source);
  const other = await stat(output).catch((err: NodeJS.ErrnoException) => {
    if (err.code === 'ENOENT') return null;
    throw err;
  });
  if (other && input.dev === other.dev && input.ino === other.ino) {
    throw Error('변환 사본은 원본과 다른 파일에 저장하세요.');
  }
}

async function createBackupSnapshot(targetPath: string): Promise<string | null> {
  try {
    await stat(targetPath);
  } catch {
    return null;
  }
  const dir = path.dirname(targetPath);
  const base = path.basename(targetPath);
  const historyDir = path.join(dir, '.opendocs-history');
  await mkdir(historyDir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const backupPath = path.join(historyDir, `${base}.${stamp}.bak`);
  await copyFile(targetPath, backupPath);
  return backupPath;
}

export function parsePageSpec(spec: unknown): number[] {
  if (Array.isArray(spec)) {
    return spec.map((n) => Number(n)).filter((n) => Number.isFinite(n) && n >= 1);
  }
  const str = String(spec ?? '').trim();
  const pages: number[] = [];
  for (const part of str.split(',')) {
    const p = part.trim();
    if (!p) continue;
    if (p.includes('-')) {
      const [a, b] = p.split('-').map((x) => Number(x.trim()));
      if (Number.isFinite(a) && Number.isFinite(b) && a >= 1 && b >= a) {
        for (let i = a; i <= b; i++) pages.push(i);
      }
    } else {
      const n = Number(p);
      if (Number.isFinite(n) && n >= 1) pages.push(n);
    }
  }
  return pages;
}

export async function executeMcpTool(
  name: string,
  args: Record<string, unknown>,
): Promise<unknown> {
  if (name === 'opendocs_inspect') {
    const { doc, rawBytes } = await loadDocFromFile(String(args.path));
    const inspected = inspectDocument(doc);
    if (doc.format === 'pdf') {
      try {
        const extracted = await extractPdfPagesText(rawBytes);
        inspected.outline = extracted.map((p) => ({
          page: p.page,
          preview: p.text.slice(0, 140),
          charCount: p.text.length,
        }));
      } catch {
        // Keep structural outline if text extraction fails
      }
    }
    return inspected;
  }

  if (name === 'opendocs_read') {
    const { doc, rawBytes } = await loadDocFromFile(String(args.path));
    const outFormat = (args.format as 'markdown' | 'json' | 'text' | undefined) ?? 'markdown';

    if (doc.format === 'pdf') {
      const pages = await extractPdfPagesText(rawBytes);
      const pageNum = typeof args.page === 'number' ? args.page : undefined;
      const filtered = pageNum !== undefined ? pages.filter((p) => p.page === pageNum) : pages;
      const content =
        outFormat === 'json'
          ? JSON.stringify(filtered, null, 2)
          : filtered.map((p) => `## Page ${p.page}\n\n${p.text}`).join('\n\n');
      return {
        path: path.resolve(String(args.path)),
        format: 'pdf',
        pageCount: pages.length,
        content,
      };
    }

    return {
      path: path.resolve(String(args.path)),
      format: doc.format,
      content: readDocumentSlice(doc, {
        format: outFormat,
        sheet: args.sheet as string | number | undefined,
        slide: typeof args.slide === 'number' ? args.slide : undefined,
        blockIndex: typeof args.blockIndex === 'number' ? args.blockIndex : undefined,
      }),
    };
  }

  if (name === 'opendocs_search') {
    const { doc, rawBytes } = await loadDocFromFile(String(args.path));
    const query = String(args.query ?? '');
    const hits = searchDocument(doc, query);

    if (doc.format === 'pdf' && query.trim()) {
      const pages = await extractPdfPagesText(rawBytes);
      for (const p of pages) {
        const pageHits = findPdfHits(p.text, query);
        for (const h of pageHits) {
          const start = Math.max(0, h.start - 40);
          const end = Math.min(p.text.length, h.end + 80);
          hits.push({
            location: `page:${p.page}`,
            snippet: p.text.slice(start, end),
          });
        }
      }
    }

    return { query, count: hits.length, hits };
  }

  if (name === 'opendocs_edit') {
    const { doc, resolved, rawBytes } = await loadDocFromFile(String(args.path));
    const ops = (args.ops as AgentPatchOp[]) ?? [];
    const outArg = args.outputPath ? path.resolve(String(args.outputPath)) : undefined;
    if (outArg && outArg !== resolved) await requireSeparateFile(resolved, outArg);
    const requestedFormat = outArg ? detectFormatByExtension(outArg) ?? undefined : undefined;
    const targetFmt = requestedFormat ?? doc.format;
    if (doc.format === 'hwp' && outArg && !['docx', 'hwpx', 'hwp'].includes(requestedFormat ?? '')) {
      throw Error('HWP 저장 경로에는 .hwp 확장자를 사용하세요.');
    }
    if (targetFmt !== doc.format && !(doc.payload.kind==='rich' && ['docx','hwpx'].includes(targetFmt))) {
      throw Error('다른 형식으로 저장하려면 convert를 사용하세요.');
    }
    const unlock = args.unlockLayout === true || args.allowLossyOverwrite === true;
    if (doc.payload.kind !== 'text' && unlock) doc.payload.data.layoutLocked=false;

    // 1. Try lossless in-place XML patch first for existing HWPX / DOCX / PPTX / XLSX files!
    let finalBytes: Uint8Array | null = null;
    let patchMode: 'in-place-xml' | 'native-hwp' | 'native-pdf' | 'model-rebuild' = 'model-rebuild';
    let inPlaceLog: string[] = [];
    let inPlaceSkipReason: string | undefined;

    if (targetFmt === doc.format) {
      if (doc.payload.kind === 'rich') {
        const applied = applyPatchOps(doc, ops, {planRebuild:doc.format!=='pdf'&&doc.format!=='hwp'});
        const data = applied.document.payload;
        const eligible = ops.every(op => ['replace_text','replace_range','format_range','set_table_cell','set_header','set_footer'].includes(op.op));
        const patched = eligible && data.kind === 'rich' && data.data.originalBaseline ?
          await prepareOriginal(data.data) : null;
        if (patched) {
          finalBytes = patched.bytes;
          inPlaceLog = applied.log;
          if (patched.fitNote) inPlaceLog = [...inPlaceLog,patched.fitNote];
          patchMode = doc.format === 'hwp' ? 'native-hwp' : 'in-place-xml';
        } else {
          if (doc.format === 'hwp') throw Error('원본 HWP에 반영할 수 없는 변경입니다.');
          inPlaceSkipReason = (doc.format==='docx'||doc.format==='hwpx' ? getInPlaceSkipReason(doc.format, ops) : undefined) ?? '원본 위치 또는 서식을 보존할 수 없습니다.';
        }
      } else if (doc.format === 'pptx') {
        const patched = await patchPptxInPlace(rawBytes, ops);
        if (patched) {
          finalBytes = patched.bytes;
          inPlaceLog = patched.log;
          patchMode = 'in-place-xml';
        } else {
          inPlaceSkipReason = getInPlaceSkipReason('pptx', ops);
        }
      } else if (doc.format === 'xlsx') {
        const patched = await patchXlsxInPlace(
          rawBytes,
          ops,
          doc.payload.kind === 'spreadsheet' ? doc.payload.data : undefined,
        );
        if (patched.ok) {
          finalBytes = patched.bytes;
          inPlaceLog = patched.log;
          patchMode = 'in-place-xml';
        } else {
          inPlaceSkipReason = patched.reason;
        }
      }
    }

    if (finalBytes && !unlock && (doc.format==='pptx'||doc.format==='xlsx') && !Buffer.from(finalBytes).equals(Buffer.from(rawBytes))) {
      const guard = await import('../platform/sheetSlideLayout');
      const checked = await guard.fitOfficeLayout(doc.format,rawBytes,finalBytes);
      finalBytes=checked.bytes;
      if(checked.note) inPlaceLog.push(checked.note);
    }
    // 2. Always compute edited model / diff / validation cleanly
    let editedDoc = doc;
    let actualFormat = targetFmt;
    let appliedCount = 0;
    let log: string[] = [];

    if (finalBytes) {
      editedDoc = await openDocumentFromBytes(path.basename(outArg ?? resolved), finalBytes, {
        forceFormat: doc.format,
      });
      appliedCount = ops.length;
      log = inPlaceLog;
    } else {
      const applied = applyPatchOps(doc, ops, {planRebuild:doc.format!=='pdf'&&doc.format!=='hwp'});
      editedDoc = applied.document;
      appliedCount = applied.appliedCount;
      log = applied.log;
      const unicodeFontBytes =
        editedDoc.payload.kind === 'pdf' ? await loadSystemUnicodeFontBytes() : undefined;
      const allowRebuild = Boolean(args.dryRun || args.allowLossyOverwrite || (outArg && outArg !== resolved));
      if (!allowRebuild && ['docx','hwpx','pptx','xlsx'].includes(doc.format)) {
        throw Error(`원본 ${doc.format.toUpperCase()} 서식 손실 방지: ${inPlaceSkipReason ?? '원본 XML에 적용할 수 없습니다.'} --out 으로 변환 사본을 지정하세요.`);
      }
      if (allowRebuild && editedDoc.payload.kind !== 'text' && editedDoc.format!=='pdf') {
        editedDoc.payload.data.layoutLocked=false;
      }
      const serialized = await serializeDocumentToBytes(editedDoc, requestedFormat, {
        unicodeFontBytes, allowRebuild,
      });
      finalBytes = serialized.bytes;
      actualFormat = serialized.actualFormat;
      if (doc.format === 'pdf' && actualFormat === 'pdf' && ops.every(op=>op.op==='pdf_edit_original')) {
        patchMode = 'native-pdf';
      }
    }

    const diff = diffDocuments(doc, editedDoc);
    const unicodeFontForVal =
      editedDoc.payload.kind === 'pdf' ? await loadSystemUnicodeFontBytes() : undefined;
    const validation = await validateDocument(editedDoc, { unicodeFontBytes: unicodeFontForVal });

    let savedPath = outArg ?? resolved;
    if (!outArg && actualFormat !== doc.format) {
      savedPath = replaceExtension(resolved, actualFormat);
    }

    const warnings: string[] = [];
    if (actualFormat!==doc.format) warnings.push('요청한 형식으로 변환한 사본의 쪽 배치를 확인하세요.');
    if (unlock) warnings.push('원본 배치 검사를 해제했습니다.');
    let lostFeatures: string[] = [];
    if (
      (doc.format === 'xlsx' ||
        doc.format === 'docx' ||
        doc.format === 'hwpx' ||
        doc.format === 'pptx') &&
      actualFormat === doc.format &&
      patchMode === 'model-rebuild'
    ) {
      const fmtUpper = doc.format.toUpperCase();
      lostFeatures = await inspectOfficePreservedFeatures(doc.format, rawBytes);
      if (inPlaceSkipReason) {
        warnings.push(`국소 XML 패치 미적용: ${inPlaceSkipReason}`);
      }
      if (lostFeatures.length > 0) {
        warnings.push(
          `재구성 저장(model-rebuild)으로 전환되어 원본 ${fmtUpper}의 [${lostFeatures.join(', ')}] 요소가 유실되거나 레이아웃이 달라질 수 있습니다.`,
        );
      }

      const isOverwritingOriginal = savedPath === resolved;
      if (isOverwritingOriginal && lostFeatures.length > 0) {
        if (args.dryRun) {
          warnings.push(
            `원본 보호를 위해 실제 저장 시 --out <새파일.${doc.format}> 별도 저장이 필요합니다(강제 덮어쓰기는 --allow-lossy-overwrite).`,
          );
        } else if (!args.allowLossyOverwrite) {
          throw new Error(
            `원본 ${fmtUpper} 서식 손실 방지: ${inPlaceSkipReason ?? '국소 XML 패치를 지원하지 않는 연산이 포함되었습니다.'} ` +
              `재구성 저장 시 원본의 [${lostFeatures.join(', ')}] 요소가 유실되거나 달라질 수 있어 원본 덮어쓰기를 중단했습니다. ` +
              `--out <새파일.${doc.format}>로 별도 저장하거나, 서식 손실을 감수하고 덮어쓰려면 --allow-lossy-overwrite (MCP: allowLossyOverwrite: true)를 지정하세요.`,
          );
        }
      }
    }

    let backupPath: string | null = null;
    if (!args.dryRun) {
      if (savedPath !== resolved) await requireSeparateFile(resolved, savedPath);
      if (savedPath === resolved && !Buffer.from(rawBytes).equals(await readFile(resolved))) {
        throw Error('처리 중 원본 파일이 바뀌었습니다. 다시 조회하세요.');
      }
      if (args.backup !== false) {
        backupPath = await createBackupSnapshot(savedPath);
      }
      await writeFile(savedPath, finalBytes);
    }

    return {
      dryRun: Boolean(args.dryRun),
      patchMode,
      savedPath: args.dryRun ? null : savedPath,
      backupPath,
      actualFormat,
      appliedCount,
      log,
      ...(warnings.length > 0 ? { warnings } : {}),
      ...(lostFeatures.length > 0 ? { lostFeatures } : {}),
      diff,
      validation,
    };
  }

  if (name === 'opendocs_create') {
    await ensureNodeDom();
    const outPath = path.resolve(String(args.outputPath));
    const fmt = detectFormatByExtension(outPath);
    if (!fmt) {
      throw new Error(`지원하지 않는 출력 확장자입니다: ${outPath}`);
    }
    const title = args.title ? String(args.title) : path.basename(outPath, path.extname(outPath));
    const md = args.markdown ? String(args.markdown) : undefined;
    let bytes: Uint8Array;

    if (md && (fmt === 'docx' || fmt === 'hwpx')) {
      const html = marked.parse(md, { async: false }) as string;
      bytes = fmt === 'hwpx' ? await serializeHwpx(html) : await serializeDocx(html);
    } else if (md && (fmt === 'markdown' || fmt === 'text' || fmt === 'code')) {
      bytes = new TextEncoder().encode(md);
    } else if (fmt === 'pdf') {
      bytes = await createBlankPdfBytes(title);
    } else {
      const sampleKeyMap: Record<string, SampleTemplateKey> = {
        markdown: 'markdown',
        text: 'text',
        code: 'text',
        json: 'json',
        yaml: 'text',
        docx: 'docx',
        hwpx: 'hwpx',
        xlsx: 'xlsx',
        csv: 'csv',
        pptx: 'pptx',
        pdf: 'pdf',
      };
      const key = sampleKeyMap[fmt] ?? 'text';
      const sample = await createSampleDocument(key);
      const serialized = await serializeDocumentToBytes(sample, fmt);
      bytes = serialized.bytes;
    }

    await mkdir(path.dirname(outPath), { recursive: true });
    await writeFile(outPath, bytes);
    return {
      createdPath: outPath,
      format: fmt,
      bytes: bytes.byteLength,
    };
  }

  if (name === 'opendocs_convert') {
    const { doc, rawBytes } = await loadDocFromFile(String(args.inputPath));
    const outPath = path.resolve(String(args.outputPath));
    await requireSeparateFile(path.resolve(String(args.inputPath)), outPath);
    const target = detectConversionTargetByExtension(outPath);
    if (!target) {
      throw new Error(`출력 파일 확장자를 인식할 수 없습니다: ${outPath}`);
    }
    const unicodeFontBytes =
      target === 'pdf' ? await loadSystemUnicodeFontBytes() : undefined;
    const pdfExtractedPages =
      doc.format === 'pdf' && target !== 'pdf' ? await extractPdfPagesText(rawBytes) : undefined;
    const { bytes, target: actualTarget } = await convertDocumentToTarget(doc, target, {
      unicodeFontBytes,
      pdfExtractedPages,
    });
    await mkdir(path.dirname(outPath), { recursive: true });
    await writeFile(outPath, bytes);
    return {
      inputPath: path.resolve(String(args.inputPath)),
      outputPath: outPath,
      fromFormat: doc.format,
      toFormat: actualTarget,
      bytes: bytes.byteLength,
    };
  }

  if (name === 'opendocs_diff') {
    const [a, b] = await Promise.all([
      loadDocFromFile(String(args.pathA)),
      loadDocFromFile(String(args.pathB)),
    ]);
    if (a.doc.format === 'pdf' && b.doc.format === 'pdf') {
      const [pagesA, pagesB] = await Promise.all([
        extractPdfPagesText(a.rawBytes),
        extractPdfPagesText(b.rawBytes),
      ]);
      const changes: Array<{ location: string; before: string; after: string }> = [];
      const maxP = Math.max(pagesA.length, pagesB.length);
      for (let i = 0; i < maxP; i++) {
        const ta = pagesA[i]?.text ?? '';
        const tb = pagesB[i]?.text ?? '';
        if (ta !== tb) {
          changes.push({ location: `page:${i + 1}`, before: ta, after: tb });
        }
      }
      return { formatA: 'pdf', formatB: 'pdf', changed: changes.length > 0, changes };
    }
    return diffDocuments(a.doc, b.doc);
  }

  if (name === 'opendocs_validate') {
    const { doc } = await loadDocFromFile(String(args.path));
    return validateDocument(doc);
  }

  if (name === 'opendocs_pdf_merge') {
    const inputPaths = (args.inputPaths as string[]) ?? [];
    const outputPath = path.resolve(String(args.outputPath));
    const allowMixed = args.allowMixed === true;
    for (const p of inputPaths) {
      await requireSeparateFile(path.resolve(p), outputPath);
    }
    const unicodeFontBytes = allowMixed ? await loadSystemUnicodeFontBytes() : undefined;
    const byteList: Uint8Array[] = [];
    for (const p of inputPaths) {
      const resolved = path.resolve(p);
      const raw = new Uint8Array(await readFile(resolved));
      if (allowMixed && !/\.pdf$/i.test(resolved)) {
        await ensureNodeDom();
        const doc = await openDocumentFromBytes(path.basename(resolved), raw, { nativePath: resolved });
        const conv = await convertDocumentToTarget(doc, 'pdf', { unicodeFontBytes });
        byteList.push(conv.bytes);
      } else {
        byteList.push(raw);
      }
    }
    const merged = await mergePdfBytes(byteList);
    await writeFile(outputPath, merged);
    const pages = await extractPdfPagesText(merged).catch(() => []);
    return {
      outputPath,
      mergedFiles: inputPaths.length,
      pageCount: pages.length || undefined,
      bytes: merged.byteLength,
    };
  }

  if (name === 'opendocs_pdf_compress') {
    const { compressPdfBytes } = await import('../formats/pdfCompress');
    const inputPath = path.resolve(String(args.inputPath));
    const outputPath = path.resolve(String(args.outputPath));
    await requireSeparateFile(inputPath, outputPath);
    const raw = new Uint8Array(await readFile(inputPath));
    const preset = args.preset === 'lossless' || args.preset === 'compact' ? args.preset : 'balanced';
    const result = await compressPdfBytes(raw, preset);
    await writeFile(outputPath, result.bytes);
    return {
      inputPath,
      outputPath,
      preset,
      originalBytes: result.originalBytes,
      finalBytes: result.finalBytes,
      savedBytes: result.savedBytes,
      keptOriginal: result.keptOriginal,
    };
  }

  if (name === 'opendocs_batch_convert') {
    await ensureNodeDom();
    const inputPaths = (args.inputPaths as string[]) ?? [];
    const outputDir = path.resolve(String(args.outputDir));
    await mkdir(outputDir, { recursive: true });
    const unicodeFontBytes = await loadSystemUnicodeFontBytes();
    const outputs: Array<{ inputPath: string; outputPath?: string; ok: boolean; error?: string }> = [];
    for (const p of inputPaths) {
      const resolved = path.resolve(p);
      const outFile = path.join(outputDir, replaceExtension(path.basename(resolved), 'pdf'));
      try {
        await requireSeparateFile(resolved, outFile);
        const raw = new Uint8Array(await readFile(resolved));
        const pdfBytes = /\.pdf$/i.test(resolved)
          ? raw
          : (await convertDocumentToTarget(await openDocumentFromBytes(path.basename(resolved), raw, { nativePath: resolved }), 'pdf', { unicodeFontBytes })).bytes;
        await writeFile(outFile, pdfBytes);
        outputs.push({ inputPath: resolved, outputPath: outFile, ok: true });
      } catch (err) {
        outputs.push({ inputPath: resolved, ok: false, error: err instanceof Error ? err.message : String(err) });
      }
    }
    return {
      outputDir,
      total: inputPaths.length,
      successCount: outputs.filter((o) => o.ok).length,
      failCount: outputs.filter((o) => !o.ok).length,
      results: outputs,
    };
  }

  if (name === 'opendocs_pdf_split') {
    const inputPath = path.resolve(String(args.inputPath));
    const outputPath = path.resolve(String(args.outputPath));
    await requireSeparateFile(inputPath, outputPath);
    const pageNumbers = parsePageSpec(args.pages);
    const bytes = new Uint8Array(await readFile(inputPath));
    const split = await splitPdfBytes(bytes, pageNumbers);
    await writeFile(outputPath, split);
    return {
      inputPath,
      outputPath,
      extractedPages: pageNumbers,
      bytes: split.byteLength,
    };
  }

  if (name === 'opendocs_pdf_redact') {
    const inputPath = path.resolve(String(args.inputPath));
    const rawBytes = new Uint8Array(await readFile(inputPath));
    const categories = Array.isArray(args.categories) ? args.categories as PiiCategory[] : undefined;
    const customTerms = Array.isArray(args.customTerms) ? args.customTerms.map(String) : undefined;
    const boxes = await scanPdfPiiBytes(rawBytes, { categories, customTerms });
    if (args.dryRun === true) {
      return {
        dryRun: true,
        inputPath,
        matchCount: boxes.length,
        matches: boxes.map(b => ({ page: b.pageIndex + 1, category: b.category, text: b.matchedText })),
      };
    }
    if (!args.outputPath) throw Error('실제 가리기를 적용하려면 outputPath를 지정하세요.');
    const outputPath = path.resolve(String(args.outputPath));
    await requireSeparateFile(inputPath, outputPath);
    const unicodeFontBytes = await loadSystemUnicodeFontBytes();
    const result = await redactPdfBytes(rawBytes, boxes, {
      keepSearchableText: true,
      unicodeFontBytes,
    });
    await writeFile(outputPath, result.bytes);
    return {
      inputPath,
      outputPath,
      removedMatches: result.removedMatches,
      redactedPages: result.redactedPages,
      verified: result.verified,
      remainingLeaks: result.remainingLeaks,
      bytes: result.bytes.byteLength,
    };
  }

  if (name === 'opendocs_rollback') {
    const targetPath = path.resolve(String(args.path));
    let backupPath = args.backupPath ? path.resolve(String(args.backupPath)) : '';
    if (!backupPath) {
      const historyDir = path.join(path.dirname(targetPath), '.opendocs-history');
      const prefix = `${path.basename(targetPath)}.`;
      const entries = (await readdir(historyDir).catch(() => []))
        .filter((f) => f.startsWith(prefix) && f.endsWith('.bak'))
        .sort();
      if (entries.length === 0) {
        throw new Error(`복원할 백업 스냅샷이 없습니다: ${targetPath}`);
      }
      backupPath = path.join(historyDir, entries[entries.length - 1]);
    }
    await copyFile(backupPath, targetPath);
    return {
      restoredPath: targetPath,
      fromBackup: backupPath,
    };
  }

  throw new Error(`알 수 없는 도구입니다: ${name}`);
}

export async function handleMcpRequest(req: JsonRpcRequest): Promise<JsonRpcResponse | null> {
  const id = req.id ?? null;

  if (req.method === 'initialize') {
    return {
      jsonrpc: '2.0',
      id,
      result: {
        protocolVersion: '2024-11-05',
        capabilities: { tools: {} },
        serverInfo: { name: 'opendocs', version: '0.5.0' },
      },
    };
  }

  if (req.method === 'notifications/initialized' || req.method === 'initialized') {
    return null;
  }

  if (req.method === 'ping') {
    return { jsonrpc: '2.0', id, result: {} };
  }

  if (req.method === 'tools/list') {
    return {
      jsonrpc: '2.0',
      id,
      result: { tools: MCP_TOOLS },
    };
  }

  if (req.method === 'tools/call') {
    const params = req.params ?? {};
    const toolName = String(params.name ?? '');
    const toolArgs = (params.arguments as Record<string, unknown>) ?? {};
    try {
      const data = await executeMcpTool(toolName, toolArgs);
      return {
        jsonrpc: '2.0',
        id,
        result: {
          content: [{ type: 'text', text: JSON.stringify(data, null, 2) }],
        },
      };
    } catch (err) {
      return {
        jsonrpc: '2.0',
        id,
        result: {
          isError: true,
          content: [{ type: 'text', text: (err as Error).message || String(err) }],
        },
      };
    }
  }

  return {
    jsonrpc: '2.0',
    id,
    error: { code: -32601, message: `Method not found: ${req.method}` },
  };
}

export function startMcpStdioServer(): void {
  let buffer = '';
  process.stdin.setEncoding('utf8');

  process.stdin.on('data', (chunk: string) => {
    buffer += chunk;
    const lines = buffer.split('\n');
    buffer = lines.pop() ?? '';

    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) continue;
      if (/^Content-Length:/i.test(line)) continue;
      void (async () => {
        try {
          const req = JSON.parse(line) as JsonRpcRequest;
          const res = await handleMcpRequest(req);
          if (res) {
            process.stdout.write(`${JSON.stringify(res)}\n`);
          }
        } catch (err) {
          const errRes: JsonRpcResponse = {
            jsonrpc: '2.0',
            id: null,
            error: { code: -32700, message: `Parse error: ${(err as Error).message}` },
          };
          process.stdout.write(`${JSON.stringify(errRes)}\n`);
        }
      })();
    }
  });

  process.stdin.resume();
}
