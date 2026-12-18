import { readFile } from 'node:fs/promises';
import { executeMcpTool, startMcpStdioServer } from '../agent/mcpServer';

function printHelp(): void {
  console.log(`OpenDocs Agent CLI (v0.5.0)
모든 종류의 문서(DOCX/HWPX/HWP/XLSX/ODS/CSV/PPTX/PDF/MD/JSON/코드)를 AI 에이전트 친화적으로 검사·편집·변환합니다.

Usage:
  opendocs inspect <file>
  opendocs read <file> [--format markdown|json|text] [--sheet <name>] [--slide <n>] [--page <n>] [--block <n>]
  opendocs search <file> <query>
  opendocs edit <file> --ops '<json-array-or-@file.json>' [--out <path>] [--dry-run] [--unlock-layout] [--no-backup] [--allow-lossy-overwrite]
  opendocs create <output> [--title "..."] [--markdown <text-or-@file.md>]
  opendocs convert <input> <output>
  opendocs diff <fileA> <fileB>
  opendocs validate <file>
  opendocs pdf-merge <out.pdf> <in1> <in2> [...] [--mixed]
  opendocs pdf-split <in.pdf> --pages "1-2,4" --out <out.pdf>
  opendocs pdf-compress <in.pdf> --out <out.pdf> [--preset lossless|balanced|compact]
  opendocs batch-convert --out-dir <dir> [--format pdf] <file1> <file2> [...]
  opendocs pdf-redact <in.pdf> [--out <out.pdf>] [--categories rrn,phone,email,card,bizno,account] [--match <text>] [--dry-run]
  opendocs rollback <file> [--backup <snapshot.bak>]
  opendocs mcp
`);
}

function getFlag(args: string[], flag: string): string | undefined {
  const idx = args.indexOf(flag);
  if (idx === -1 || idx + 1 >= args.length) return undefined;
  return args[idx + 1];
}

function hasFlag(args: string[], flag: string): boolean {
  return args.includes(flag);
}

async function main(): Promise<void> {
  const args = process.argv.slice(2);
  const cmd = args[0];

  if (!cmd || cmd === '-h' || cmd === '--help') {
    printHelp();
    return;
  }

  if (cmd === 'mcp') {
    startMcpStdioServer();
    return;
  }

  try {
    if (cmd === 'inspect') {
      const file = args[1];
      if (!file) throw new Error('파일 경로를 입력하세요.');
      const res = await executeMcpTool('opendocs_inspect', { path: file });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'read') {
      const file = args[1];
      if (!file) throw new Error('파일 경로를 입력하세요.');
      const format = getFlag(args, '--format') ?? 'markdown';
      const sheet = getFlag(args, '--sheet');
      const slideRaw = getFlag(args, '--slide');
      const pageRaw = getFlag(args, '--page');
      const blockRaw = getFlag(args, '--block');
      const res = (await executeMcpTool('opendocs_read', {
        path: file,
        format,
        sheet,
        slide: slideRaw ? Number(slideRaw) : undefined,
        page: pageRaw ? Number(pageRaw) : undefined,
        blockIndex: blockRaw ? Number(blockRaw) : undefined,
      })) as { content: string };
      if (format === 'json' || hasFlag(args, '--json')) {
        console.log(
          typeof res.content === 'string' && format === 'json'
            ? res.content
            : JSON.stringify(res, null, 2),
        );
      } else {
        console.log(res.content);
      }
      return;
    }

    if (cmd === 'search') {
      const file = args[1];
      const query = args[2];
      if (!file || !query) throw new Error('사용법: opendocs search <file> <query>');
      const res = await executeMcpTool('opendocs_search', { path: file, query });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'edit') {
      const file = args[1];
      const opsRaw = getFlag(args, '--ops');
      if (!file || !opsRaw) {
        throw new Error("사용법: opendocs edit <file> --ops '[...]' [--out <path>] [--dry-run]");
      }
      const opsJson = opsRaw.startsWith('@')
        ? await readFile(opsRaw.slice(1), 'utf8')
        : opsRaw;
      const ops = JSON.parse(opsJson);
      const res = await executeMcpTool('opendocs_edit', {
        path: file,
        ops,
        outputPath: getFlag(args, '--out'),
        dryRun: hasFlag(args, '--dry-run'),
        unlockLayout: hasFlag(args,'--unlock-layout'),
        backup: !hasFlag(args, '--no-backup'),
        allowLossyOverwrite: hasFlag(args, '--allow-lossy-overwrite'),
      });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'create') {
      const outputPath = args[1];
      if (!outputPath) throw new Error('사용법: opendocs create <output> [--title "..."] [--markdown "..."]');
      const mdRaw = getFlag(args, '--markdown');
      const markdown = mdRaw?.startsWith('@') ? await readFile(mdRaw.slice(1), 'utf8') : mdRaw;
      const res = await executeMcpTool('opendocs_create', {
        outputPath,
        title: getFlag(args, '--title'),
        markdown,
      });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'convert') {
      const inputPath = args[1];
      const outputPath = args[2];
      if (!inputPath || !outputPath) throw new Error('사용법: opendocs convert <input> <output>');
      const res = await executeMcpTool('opendocs_convert', { inputPath, outputPath });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'diff') {
      const pathA = args[1];
      const pathB = args[2];
      if (!pathA || !pathB) throw new Error('사용법: opendocs diff <fileA> <fileB>');
      const res = await executeMcpTool('opendocs_diff', { pathA, pathB });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'validate') {
      const file = args[1];
      if (!file) throw new Error('사용법: opendocs validate <file>');
      const res = (await executeMcpTool('opendocs_validate', { path: file })) as { valid: boolean };
      console.log(JSON.stringify(res, null, 2));
      if (!res.valid) process.exitCode = 1;
      return;
    }

    if (cmd === 'pdf-merge') {
      const mixed = hasFlag(args, '--mixed');
      const positional = args.slice(1).filter((a) => a !== '--mixed');
      const outputPath = positional[0];
      const inputPaths = positional.slice(1);
      if (!outputPath || inputPaths.length < 2) {
        throw new Error('사용법: opendocs pdf-merge <out.pdf> <in1> <in2> [...] [--mixed]');
      }
      const res = await executeMcpTool('opendocs_pdf_merge', { outputPath, inputPaths, allowMixed: mixed });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'pdf-compress') {
      const inputPath = args[1];
      const outputPath = getFlag(args, '--out');
      const preset = getFlag(args, '--preset') ?? 'balanced';
      if (!inputPath || !outputPath) {
        throw new Error('사용법: opendocs pdf-compress <in.pdf> --out <out.pdf> [--preset lossless|balanced|compact]');
      }
      const res = await executeMcpTool('opendocs_pdf_compress', { inputPath, outputPath, preset });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'batch-convert') {
      const outDir = getFlag(args, '--out-dir');
      const format = getFlag(args, '--format') ?? 'pdf';
      const inputPaths: string[] = [];
      for (let i = 1; i < args.length; i++) {
        if (args[i] === '--out-dir' || args[i] === '--format') {
          i++;
          continue;
        }
        if (args[i].startsWith('--')) continue;
        inputPaths.push(args[i]);
      }
      if (!outDir || !inputPaths.length) {
        throw new Error('사용법: opendocs batch-convert --out-dir <dir> [--format pdf] <file1> <file2> [...]');
      }
      const res = await executeMcpTool('opendocs_batch_convert', { inputPaths, outputDir: outDir, format });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'pdf-split') {
      const inputPath = args[1];
      const pages = getFlag(args, '--pages');
      const outputPath = getFlag(args, '--out');
      if (!inputPath || !pages || !outputPath) {
        throw new Error('사용법: opendocs pdf-split <in.pdf> --pages "1-2,4" --out <out.pdf>');
      }
      const res = await executeMcpTool('opendocs_pdf_split', { inputPath, pages, outputPath });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'pdf-redact') {
      const inputPath = args[1];
      const outputPath = getFlag(args, '--out');
      const categoriesRaw = getFlag(args, '--categories');
      const matchRaw = getFlag(args, '--match');
      const dryRun = hasFlag(args, '--dry-run');
      if (!inputPath || (!outputPath && !dryRun)) {
        throw new Error('사용법: opendocs pdf-redact <in.pdf> --out <out.pdf> [--categories rrn,phone,email] [--match <text>] [--dry-run]');
      }
      const res = await executeMcpTool('opendocs_pdf_redact', {
        inputPath,
        outputPath,
        categories: categoriesRaw ? categoriesRaw.split(',').map(s => s.trim()).filter(Boolean) : undefined,
        customTerms: matchRaw ? matchRaw.split(',').map(s => s.trim()).filter(Boolean) : undefined,
        dryRun,
      });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    if (cmd === 'rollback') {
      const file = args[1];
      if (!file) throw new Error('사용법: opendocs rollback <file> [--backup <snapshot.bak>]');
      const res = await executeMcpTool('opendocs_rollback', {
        path: file,
        backupPath: getFlag(args, '--backup'),
      });
      console.log(JSON.stringify(res, null, 2));
      return;
    }

    throw new Error(`알 수 없는 명령입니다: ${cmd}`);
  } catch (err) {
    console.error(JSON.stringify({ error: (err as Error).message || String(err) }));
    process.exitCode = 1;
  }
}

void main();
