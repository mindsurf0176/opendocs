import { ensureNodeDom } from '../src/agent/domEnv';
import { serializeHwpx } from '../src/formats/hwpx';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { HwpDocument, initSync } from '@rhwp/core';
import { expect, test, type Page } from '@playwright/test';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { PDFDocument, PDFName, PDFString, StandardFonts } from 'pdf-lib';

async function word() {
  return Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('Original source')] }] }));
}

async function pages() {
  const doc = await PDFDocument.create();
  doc.addPage([410, 525]).drawText('Page 1', { x: 48, y: 440 });
  doc.addPage([632, 356]).drawText('Page 2', { x: 48, y: 290 });
  return Buffer.from(await doc.save());
}

async function openSource(page: Page, name: string, buffer: Buffer, mobile = false) {
  if (mobile) await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');
  await page.evaluate(() => {
    for (const key of ['showOpenFilePicker', 'showSaveFilePicker'])
      Object.defineProperty(window, key, { value: undefined });
  });
  const chooser = page.waitForEvent('filechooser');
  await (
    mobile
      ? page.getByTestId('mobile-document-home').getByRole('button', { name: '파일 열기' })
      : page.getByTitle(/파일 열기/).first()
  ).click();
  await (await chooser).setFiles({ name, buffer, mimeType: 'application/octet-stream' });
  const button = mobile
    ? page.getByTestId('mobile-bottom-bar').getByRole('button', { name: '원본 앱' })
    : page.getByTestId('original-render-btn');
  await expect(button).toBeVisible();
  return button;
}

async function download(page: Page, name: string) {
  const [file] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name, exact: true }).click(),
  ]);
  return readFile((await file.path())!);
}

async function load(page: Page, name: string, buffer: Buffer) {
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('button', { name: 'PDF 또는 출력 묶음 열기' }).click(),
  ]);
  await chooser.setFiles({
    name,
    buffer,
    mimeType: name.endsWith('.pdf') ? 'application/pdf' : 'application/zip',
  });
}

test('unavailable app never falls back, reference PDF keeps bytes and selected page size', async ({
  page,
}, info) => {
  const source = await word();
  const button = await openSource(page, '양식.docx', source);
  await button.click();
  const modal = page.getByTestId('print-modal');
  const print = page.getByTestId('print-confirm-btn');
  await expect(modal.getByLabel('인쇄 기준')).toHaveValue('application');
  await expect(modal).toContainText('직접 실행할 수 없습니다');
  await expect(modal.locator('iframe')).toHaveCount(0);
  await expect(print).toBeDisabled();
  await page.screenshot({ path: info.outputPath('desktop.png') });
  expect(await download(page, '원본 사본 저장')).toEqual(source);
  const pdf = await pages();
  await load(page, 'selected.pdf', pdf);
  await expect(print).toBeEnabled();
  await expect(modal).toContainText('참고 PDF');
  await expect(modal).toContainText('총 2쪽');
  await expect(modal.getByText('전체 출력 묶음 저장')).toHaveCount(0);
  expect(await download(page, 'PDF 저장')).toEqual(pdf);
  await modal.getByLabel('인쇄 범위').fill('2');
  await expect(modal.frameLocator('iframe').locator('[data-page-number]')).toHaveCount(1);
  await expect(print).toBeEnabled();
  const selected = await PDFDocument.load(await download(page, 'PDF 저장'));
  expect(selected.getPages().map((p) => p.getSize())).toEqual([{ width: 632, height: 356 }]);
  await load(page, 'wrong.zip', Buffer.from('bad'));
  await expect(modal.getByRole('alert')).toContainText('묶음');
  await expect(print).toBeDisabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
  await modal.getByLabel('인쇄 기준').selectOption('original');
  await expect(print).toBeEnabled();
  await modal.getByLabel('인쇄 기준').selectOption('application');
  await expect(print).toBeDisabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
});

const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

test('mobile opens a matching Hangul ZIP, rejects a stale one and clears the view', async ({
  page,
}, info) => {
  initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
  const doc = HwpDocument.createEmpty();
  doc.insertText(0, 0, 0, '한글 서식');
  const source = Buffer.from(doc.exportHwpx());
  doc.free();
  const button = await openSource(page, '신청서.hwpx', source, true);
  await page.screenshot({ path: info.outputPath('mobile-tools.png') });
  await button.click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('한컴 한글');
  await expect(modal).toContainText('직접 실행할 수 없습니다');
  await page.screenshot({ path: info.outputPath('mobile.png') });
  const pdf = await pages();
  const zip = new JSZip();
  zip.file('output.pdf', pdf);
  async function bundle(sourceSha256: string) {
    zip.file(
      'render.json',
      JSON.stringify({
        version: 1,
        format: 'hwpx',
        provider: 'HWPFrame.HwpObject',
        sourceSha256,
        pdfSha256: hash(pdf),
      }),
    );
    return zip.generateAsync({ type: 'nodebuffer' });
  }
  await load(page, 'same.zip', await bundle(hash(source)));
  await expect(modal).toContainText('해시가 일치');
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  await page.screenshot({ path: info.outputPath('mobile-loaded.png') });
  await page.getByTestId('compare-layout').click();
  const comparison = page.getByTestId('layout-comparison');
  await expect(comparison).toContainText('쪽 수가 다릅니다');
  await expect(comparison).toContainText('픽셀이 다릅니다');
  expect(await comparison.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
  await comparison.getByRole('button', { name: '전체 쪽 검사' }).click();
  await expect(comparison.getByTestId('compare-progress')).toContainText('전체 2쪽 검사 완료 · 차이 2쪽');
  await expect(comparison.getByLabel('차이가 있는 쪽')).toContainText('2쪽 · 누락');
  await page.screenshot({ path: info.outputPath('mobile-comparison.png') });
  await comparison.getByRole('button', { name: '다음 차이 찾기' }).click();
  await expect(comparison).toContainText('OpenDocs 해당 쪽 없음');
  await expect(comparison.getByRole('button', { name: '다음 쪽' })).toBeDisabled();
  await comparison.getByRole('button', { name: '이전 쪽' }).click();
  await expect(comparison).toContainText('픽셀이 다릅니다');
  await comparison.getByRole('button', { name: '비교 닫기' }).click();
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  await load(page, 'different.zip', await bundle(hash(source.subarray(1))));
  await expect(modal.getByRole('alert')).toContainText('다른 파일');
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
});

test('native bridge requires explicit activation, passes exact source, and ignores late output', async ({
  page,
}) => {
  const source = await word();
  const button = await openSource(page, 'word.docx', source);
  const pdf = await pages();
  await page.evaluate((data) => {
    const state = { calls: [] as number[][], header: '', complete: () => {} };
    Object.defineProperty(window, 'renderTest', { value: state });
    Object.defineProperty(window, '__TAURI_INTERNALS__', {
      value: {
        invoke: async (
          command: string,
          payload: Uint8Array,
          options?: { headers?: Record<string, string> },
        ) => {
          if (command === 'original_renderer_available') return true;
          if (command === 'render_original_pdf') {
            state.header = options?.headers?.['x-opendocs-format'] ?? '';
            state.calls.push(Array.from(payload));
            if (state.calls.length === 2) throw '출력 거부';
            if (state.calls.length === 3)
              await new Promise<void>((resolve) => {
                state.complete = resolve;
              });
            return Uint8Array.from(data).buffer;
          }
        },
      },
    });
  }, Array.from(pdf));
  await button.click();
  const run = page.getByTestId('render-in-app');
  await expect(run).toBeVisible();
  const getCalls = () => page.evaluate(() => Reflect.get(window, 'renderTest').calls);
  expect(await getCalls()).toHaveLength(0);
  await run.click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('Microsoft Word에서 만든');
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  await expect(modal.getByText('전체 출력 묶음 저장')).toBeVisible();
  expect(await page.evaluate(() => Reflect.get(window, 'renderTest').header)).toBe('docx');
  expect(await getCalls()).toEqual([Array.from(source)]);
  await modal.getByLabel('인쇄 범위').fill('2');
  await expect(modal.frameLocator('iframe').locator('[data-page-number]')).toHaveCount(1);
  expect(await getCalls()).toHaveLength(1);
  await run.click();
  await expect(modal.getByRole('alert')).toContainText('출력 거부');
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
  await run.click();
  await expect.poll(getCalls).toHaveLength(3);
  await modal.getByLabel('인쇄 기준').selectOption('original');
  await page.evaluate(() => Reflect.get(window, 'renderTest').complete());
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  await modal.getByLabel('인쇄 기준').selectOption('application');
  await expect(run).toBeEnabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
  await expect(page.getByTestId('print-confirm-btn')).toBeDisabled();
});

test('iPhone uses the document picker, saves the exact PDF and never calls desktop automation', async ({
  page,
}) => {
  const button = await openSource(page, 'form.docx', await word(), true);
  const pdf = await pages();
  await page.evaluate((data) => {
    Object.defineProperty(navigator, 'userAgent', {
      value: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X)',
    });
    const calls: [string, unknown][] = [];
    Object.defineProperty(window, 'outputCalls', { value: calls });
    Object.defineProperty(window, '__TAURI_INTERNALS__', {
      value: {
        invoke: async (command: string, payload: unknown) => {
          calls.push([command, payload]);
          if (command === 'plugin:dialog|open') return 'file:///private/Inbox/reference.pdf';
          if (command === 'read_local_file') return Uint8Array.from(data).buffer;
          if (command === 'export_ios_file') return 'reference.pdf';
          return null;
        },
      },
    });
  }, Array.from(pdf));
  await button.click();
  await page.getByRole('button', { name: 'PDF 또는 출력 묶음 열기' }).click();
  await expect(page.getByTestId('print-modal')).toContainText('참고 PDF');
  await page.getByTestId('print-save-pdf-btn').click();
  const readCalls = () => page.evaluate(() => Reflect.get(window, 'outputCalls'));
  await expect
    .poll(readCalls)
    .toContainEqual(['export_ios_file', { name: 'form-참고.pdf', bytes: Array.from(pdf) }]);
  const calls = await readCalls();
  expect(calls).toContainEqual([
    'plugin:dialog|open',
    { options: { multiple: false, directory: false, pickerMode: 'document', fileAccessMode: 'copy' } },
  ]);
  expect(calls).toContainEqual([
    'read_local_file',
    { path: 'file:///private/Inbox/reference.pdf', maxBytes: 64 * 1024 * 1024 + 65536 },
  ]);
  expect(
    calls.some(([cmd]: [string]) => ['render_original_pdf', 'original_renderer_available'].includes(cmd)),
  ).toBe(false);
});

test('Korean DOCX fonts, editing and comparison stay on device without an Office provider', async ({ page }, info) => {
  const external: string[] = [];
  const fonts: string[] = [];
  page.on('request', request => {
    if (!/^https?:/.test(request.url())) return;
    const { hostname, pathname } = new URL(request.url());
    if (hostname !== '127.0.0.1') external.push(hostname);
    if (/\.(woff|ttf)$/.test(pathname)) fonts.push(pathname);
  });
  const source = await Packer.toBuffer(new Document({
    sections: [{ children: ['함초롬바탕', '함초롬돋움'].map(font => new Paragraph({
      children: [new TextRun({ font, text: font + ' 문서' })],
    })) }],
  }));
  await openSource(page, '양식.docx', source);
  await expect(page.getByTestId('docx-layout-canvas')).toBeVisible();
  const editor = page.getByTestId('layout-live-editor');
  await page.getByRole('textbox', { name: /문단 1/ }).first().click();
  await expect(editor).toBeVisible();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' 변경');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  await page.setViewportSize({ width: 390, height: 844 });
  await page.getByTestId('mobile-bottom-bar').getByRole('button', { name: '양식 비교' }).click();
  const comparison = page.getByTestId('layout-comparison');
  await expect(comparison).toContainText('픽셀이 다릅니다');
  await expect(comparison.getByRole('button', { name: '편집본' })).toBeEnabled();
  await page.screenshot({ path: info.outputPath('local-korean.png') });
  await comparison.getByRole('button', { name: '비교 확대' }).click();
  await expect(comparison.getByRole('button', { name: '쪽 맞춤' })).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(comparison).toHaveCount(0);
  await expect(page.getByTestId('mobile-bottom-bar').getByRole('button', { name: '양식 비교' })).toBeVisible();
  expect(external).toEqual([]);
  expect(fonts.every(path => /NanumMyeongjo|NotoSansKR|Carlito|Caladea/.test(path))).toBe(true);
});

async function testFont() {
  // Give the in-memory fixture an unavailable name on every host. macOS may
  // already have the original family installed, which must take precedence.
  const buffer = await readFile('src/assets/fonts/NanumMyeongjo-Regular.ttf');
  for (const [name, replacement] of [['NanumMyeongjo', 'TestOpenSerif'], ['나눔명조', '시험명조']]) {
    const from = Buffer.from(name, 'utf16le').swap16();
    const to = Buffer.from(replacement, 'utf16le').swap16();
    expect(from.length).toEqual(to.length);
    for (let i = buffer.indexOf(from); i >= 0; i = buffer.indexOf(from, i + from.length)) to.copy(buffer, i);
  }
  return { name: 'renamed.ttf', mimeType: 'font/ttf', buffer };
}

async function library(page: Page) {
  await page.getByRole('button', { name: '문서 목록 열기' }).click();
  await page.getByRole('button', { name: '문서 글꼴', exact: true }).click();
  const dialog = page.getByTestId('document-fonts');
  await expect(dialog).toBeVisible();
  return dialog;
}

test('device fonts use internal family names, survive restart and refresh the open document without changing it', async ({ page }, info) => {
  const external: string[] = [];
  page.on('request', request => {
    if (/^https?:/.test(request.url()) && new URL(request.url()).hostname !== '127.0.0.1') external.push(request.url());
  });
  const source = await Packer.toBuffer(new Document({
    sections: [{ children: [new Paragraph({children: [new TextRun({ font: 'TestOpenSerif', text: '문서와 글꼴 테스트' })]})] }],
  }));
  const original = await openSource(page, '작업 양식.docx', source);
  const canvas = page.getByTestId('docx-layout-canvas');
  await expect(canvas).toBeVisible();
  const capture = () => canvas.evaluate(node => (node as HTMLCanvasElement).toDataURL());
  const baseline = await capture();
  const dialog = await library(page);
  const picker = dialog.locator('input[accept*=".ttf"]');
  await picker.setInputFiles({ name: 'bad.ttf', mimeType: 'font/ttf', buffer: Buffer.from('not a font') });
  await expect(dialog.getByRole('alert')).toBeVisible();
  const file = await testFont();
  await picker.setInputFiles(file);
  await expect(dialog.getByRole('status')).toContainText('시험명조');
  await expect(dialog).toContainText('TestOpenSerif');
  await dialog.getByRole('button', { name: '파일 검증·폭 측정' }).click();
  await expect(dialog.getByRole('status')).toContainText('32px');
  const [fontDownload] = await Promise.all([page.waitForEvent('download'), dialog.getByRole('button', { name: '검증 JSON 내보내기' }).click()]);
  const report = JSON.parse(await readFile((await fontDownload.path())!, 'utf8'));
  expect(report.fonts[0].sha256).toBe(createHash('sha256').update(file.buffer).digest('hex'));
  expect(report.fonts[0].widths.every((width: number) => width > 0)).toBe(true);
  report.fonts[0].sha256 = '0'.repeat(64);
  await dialog.locator('input[accept*=".json"]').setInputFiles({
    name: 'font-reference.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(report)),
  });
  await expect(dialog).toContainText('SHA-256 지문이 다릅니다.');
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(canvas).toBeVisible();
  await page.screenshot({ path: info.outputPath('fonts.png') });
  await page.setViewportSize({ width: 1280, height: 800 });
  await picker.setInputFiles(file);
  await expect(dialog.getByRole('alert')).toContainText('SHA-256 지문이 같습니다.');
  await picker.setInputFiles({ ...file, buffer: Buffer.concat([file.buffer, Buffer.alloc(4)]) });
  await expect(dialog.getByRole('alert')).toContainText('같은 이름·굵기의 다른 파일');
  await dialog.getByLabel('글꼴 창 닫기').click();
  const loaded = () => page.evaluate(() => Array.from(document.fonts).some(f => f.family.includes('OpenDocs Local') && f.status === 'loaded'));
  await expect.poll(loaded).toBe(true);
  await expect.poll(async () => (await capture()) !== baseline).toBe(true);
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  await original.click();
  expect(await download(page, '원본 사본 저장')).toEqual(source);
  await openSource(page, '작업 양식.docx', source);
  await expect(canvas).toBeVisible();
  await expect.poll(loaded).toBe(true);
  await page.getByRole('textbox', { name: /문단 1/ }).first().click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' 변경');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  await library(page);
  await dialog.getByLabel('시험명조 삭제', {exact:true}).click();
  await dialog.getByLabel('시험명조 삭제 확인').click();
  await expect(dialog.getByRole('status')).toContainText('삭제했습니다');
  await dialog.getByLabel('글꼴 창 닫기').click();
  await expect.poll(loaded).toBe(false);
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(1);
  expect(external).toEqual([]);
});

test('HWPX can resolve the original face in the mobile picker and the separate print frame', async ({ page }, info) => {
  await ensureNodeDom();
  const zip = await JSZip.loadAsync(await serializeHwpx('<p>결재 문서의 한글 글꼴</p>'));
  const header = 'Contents/header.xml';
  const xml = await zip.file(header)!.async('string');
  zip.file(header, xml.replace(/ face="[^"]*"/g, ' face="시험명조"'));
  const source = await zip.generateAsync({type:'nodebuffer'});
  await openSource(page, '영문과 한글.hwpx', source, true);
  const notice = page.getByTestId('hangul-font-notice');
  await notice.locator('summary').click();
  await expect(notice).toContainText('시험명조');
  await notice.getByRole('button', {name: '원본 글꼴 추가'}).click();
  const dialog = page.getByTestId('document-fonts');
  await dialog.locator('input[accept*=".ttf"]').setInputFiles(await testFont());
  await expect(dialog.getByRole('status')).toContainText('시험명조');
  await dialog.getByLabel('글꼴 창 닫기').click();
  await expect(page.getByTestId('hangul-layout-page').locator('text[font-family*="OpenDocs Local"]').first()).toBeVisible();
  await expect(notice).toHaveCount(0);
  await page.keyboard.press('Control+p');
  await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
  const svg = page.frameLocator('iframe').locator('svg text[font-family*="OpenDocs Local"]').first();
  await expect(svg).toBeVisible();
  expect(await svg.evaluate(el => Array.from(el.ownerDocument.fonts).some(f => f.family.includes('OpenDocs Local') && f.status === 'loaded'))).toBe(true);
  await page.screenshot({path: info.outputPath('hangul-user-font.png')});
});

test('iOS font picker uses native hashing if the WebView lacks Web Crypto', async ({page}) => {
  await openSource(page, 'form.docx', await word(), true);
  const dialog = await library(page);
  const font = await readFile('src/assets/fonts/Caladea-Regular.ttf');
  await page.evaluate((encoded) => {
    const subtle = crypto.subtle;
    Object.defineProperty(crypto, 'subtle', { value: undefined });
    Object.defineProperty(navigator, 'userAgent', { value: 'Mozilla/5.0 (iPhone)' });
    const sizes: number[] = [];
    Object.defineProperty(window, 'digestSizes', { value: sizes });
    Object.defineProperty(window, '__TAURI_INTERNALS__', { value: {
      invoke: async (command: string, data: unknown) => {
        if (command === 'plugin:dialog|open') {
          const { options } = data as { options: { pickerMode: string, fileAccessMode: string } };
          if (options.pickerMode === 'document' && options.fileAccessMode === 'copy')
            return 'file:///private/Inbox/regular.ttf';
        }
        if (command === 'read_local_file') {
          const { maxBytes, path } = data as { maxBytes: number, path: string };
          if (maxBytes === 20 * 1024 * 1024 && path.endsWith('/regular.ttf'))
            return Uint8Array.from(atob(encoded), ch => ch.charCodeAt(0)).buffer;
        }
        if (command === 'render_sha256' && data instanceof Uint8Array) {
          sizes.push(data.byteLength);
          const hash = await subtle.digest('SHA-256', Uint8Array.from(data));
          return Array.from(new Uint8Array(hash), b => b.toString(16).padStart(2, '0')).join('');
        }
        throw Error('Unexpected command ' + command);
      },
    }});
  }, font.toString('base64'));
  await dialog.getByRole('button',{ name: '글꼴 추가', exact: true }).click();
  await expect(dialog.getByRole('status')).toContainText('Caladea');
  expect(await page.evaluate(() => Reflect.get(window, 'digestSizes'))).toEqual(['caladea'.length, font.byteLength]);
});

async function linkedOutput(source: Buffer, pdf: Buffer, provider = 'LibreOffice') {
  const zip = new JSZip();
  zip.file('render.json', JSON.stringify({
    version: 1, format: 'docx', provider, sourceSha256: hash(source), pdfSha256: hash(pdf),
  }));
  zip.file('output.pdf', pdf);
  return zip.generateAsync({type:'nodebuffer'});
}

test('a pinned PDF survives navigation and print, but never follows an edit without new proof', async ({page}, info) => {
  const source = await word();
  const pdf = await pages();
  await (await openSource(page, 'source.docx', source)).click();
  await load(page, 'output.zip', await linkedOutput(source, pdf));
  const modal = page.getByTestId('print-modal');
  await expect(modal).toContainText('LibreOffice');
  await page.getByTestId('pin-output').click();
  const pane = page.getByTestId('output-pane');
  await expect(pane.locator('canvas')).toBeVisible();
  await expect(pane).toContainText('해시 일치');
  await pane.getByLabel('출력 다음 쪽').click();
  await expect(pane).toContainText('2 / 2');
  await pane.getByLabel('출력 확대').click();
  await expect(pane).toContainText('150%');
  await page.screenshot({path:info.outputPath('linked-output.png')});
  await page.getByTestId('print-modal-btn').click();
  await expect(modal.getByLabel('인쇄 기준')).toHaveValue('application');
  expect(await download(page,'PDF 저장')).toEqual(pdf);
  // The independent comparison still renders the actual DOCX. It has only one page.
  await page.getByTestId('compare-layout').click();
  await expect(page.getByTestId('layout-comparison')).toContainText('쪽 수가 다릅니다');
  await page.getByRole('button',{name:'비교 닫기'}).click();
  await modal.getByRole('button',{name:'인쇄 창 닫기'}).click();
  if (info.project.use.browserName !== 'webkit') {
    await page.getByTestId('convert-menu-btn').click();
    const [file] = await Promise.all([page.waitForEvent('download'),
      page.getByRole('menuitem',{name:/pdf/i}).click()]);
    expect(await readFile((await file.path())!)).toEqual(pdf);
  }
  await page.getByRole('textbox', { name: /문단 1/ }).first().click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' 2');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  await expect(pane).toContainText('이전 출력');
  await page.getByTestId('print-modal-btn').click();
  await expect(modal).toContainText('이전 출력을 제외');
  await expect(modal.getByTestId('print-confirm-btn')).toBeDisabled();
  await expect(modal.locator('iframe')).toHaveCount(0);
  await load(page, 'wrong.zip', await linkedOutput(source, pdf));
  await expect(modal.getByRole('alert')).toContainText('다른 파일');
  const changed = await download(page, '편집본 사본 저장');
  const part = await (await JSZip.loadAsync(changed)).file('word/document.xml')!.async('text');
  expect(part).toContain('Original source 2');
  const next = await PDFDocument.load(pdf);
  next.getPage(0).drawText('Update', {x:20,y:20});
  next.getPage(0).drawRectangle({ x: 370, y: 470, width: 5, height: 5 });
  const edited = Buffer.from(await next.save());
  await load(page, 'edited.zip', await linkedOutput(changed, edited));
  await page.getByTestId('compare-outputs').click();
  const comparison = page.getByTestId('layout-comparison');
  await expect(comparison).toContainText('픽셀이 다릅니다');
  await expect(comparison).not.toContainText('쪽 수가 다릅니다');
  await comparison.getByRole('button',{ name:'전체 쪽 검사' }).click();
  await expect(comparison).toContainText('전체 2쪽 검사 완료 · 차이 1쪽');
  const mark = async (left: number, top: number, right: number, bottom: number) => {
    await comparison.getByRole('button', { name: '수정 범위 지정' }).click();
    const { x, y, scale } = await comparison.locator('canvas').evaluate(el => {
      const box = el.getBoundingClientRect();
      const scale = Math.min(box.width / 410, box.height / 525);
      return { x: box.left + (box.width - scale * 410) / 2,
        y: box.top + (box.height - scale * 525) / 2, scale };
    });
    await page.mouse.move(x + left * scale, y + top * scale);
    await page.mouse.down();
    await page.mouse.move(x + right * scale, y + bottom * scale);
    await page.mouse.up();
  };
  await mark(8, 469, 140, 521);
  await expect(comparison).toContainText(/1쪽 수정 범위 밖 차이 [1-9]/);
  await expect(comparison).toContainText('수정 범위 밖 차이 또는 용지 변경 1쪽');
  await mark(391, 70, 350, 34);
  await expect(comparison).toContainText('1쪽 수정 범위 밖 차이 0픽셀');
  await expect(comparison).toContainText('수정 범위 밖 차이 또는 용지 변경 0쪽');
  await page.screenshot({ path: info.outputPath('review-output.png') });
  await comparison.getByLabel('다음 쪽', { exact: true }).click();
  await expect(comparison).toContainText('픽셀 차이가 없습니다');
  await comparison.getByLabel('이전 쪽', { exact: true }).click();
  await expect(comparison).toContainText('1쪽 수정 범위 밖 차이 0픽셀');
  await comparison.getByRole('button', { name: '마지막 범위 취소' }).click();
  await expect(comparison).toContainText(/1쪽 수정 범위 밖 차이 [1-9]/);
  await comparison.getByRole('button',{name:'비교 닫기'}).click();
  await page.getByTestId('pin-output').click();
  await expect(pane).toContainText('해시 일치');
  await pane.getByRole('button',{name:'출력 전후 비교'}).click();
  await expect(comparison).toContainText('픽셀이 다릅니다');
  await comparison.getByRole('button',{name:'비교 닫기'}).click();
  await page.getByTestId('print-modal-btn').click();
  expect(await download(page,'PDF 저장')).toEqual(edited);
});

test('a mobile pin switches views without losing the source and never certifies an unlinked PDF', async ({ page }, info) => {
  const source = await word();
  const pdf = await pages();
  await (await openSource(page,'mobile.docx', source, true)).click();
  await load(page,'reference.pdf',pdf);
  await page.getByTestId('pin-output').click();
  const pane = page.getByTestId('output-pane');
  await expect(pane.locator('canvas')).toBeVisible();
  await expect(pane).toContainText('문서 일치 미확인');
  await pane.getByLabel('출력 고정 해제').click();
  await page.getByTestId('mobile-bottom-bar').getByRole('button',{name:'원본 앱'}).click();
  await load(page,'mobile.zip',await linkedOutput(source,pdf));
  await page.getByTestId('pin-output').click();
  await expect(pane.locator('canvas')).toBeVisible();
  await expect(pane).toContainText('해시 일치');
  await expect(pane.getByRole('checkbox')).toHaveCount(0);
  await page.screenshot({path:info.outputPath('mobile-pin.png')});
  expect(await page.evaluate(()=>document.documentElement.scrollWidth)).toBeLessThanOrEqual(390);
  const nav = page.getByTestId('mobile-bottom-bar');
  await nav.getByRole('button',{ name:'편집으로' }).click();
  await expect(page.getByTestId('docx-layout-canvas')).toBeVisible();
  await nav.getByRole('button',{ name:'출력 보기' }).click();
  await expect(pane.locator('canvas')).toBeVisible();
  await pane.getByRole('button',{name:'인쇄 / PDF'}).click();
  expect(await download(page,'PDF 저장')).toEqual(pdf);
});

test('LibreOffice refresh discards an outdated job and shares the last input with the exported bundle', async ({ page }) => {
  const button = await openSource(page, 'draft.docx', await word());
  const pdf = await pages();
  const edit = await PDFDocument.load(pdf);
  edit.getPage(1).drawText('Latest');
  const last = Buffer.from(await edit.save());
  type Job = { engine: string; bytes: number[] };
  type Host = { jobs: Job[]; writes: number[][]; resume?: () => void };
  const state = await page.evaluateHandle(([first, latest]) => {
    const host: Host = { jobs: [], writes: [] };
    Object.defineProperty(window, '__TAURI_INTERNALS__', { configurable: true, value: {
      async invoke(cmd: string, bytes: Uint8Array, opts: { headers: Record<string, string> }) {
        if (cmd === 'libreoffice_renderer_available') return true;
        if (cmd === 'plugin:dialog|save') return '/mock/export-' + host.writes.length;
        if (cmd === 'write_local_file') {
          host.writes.push(Reflect.get(bytes, 'bytes'));
          return;
        }
        if (cmd !== 'render_original_pdf') return false;
        const index = host.jobs.push({ engine: opts.headers['x-opendocs-engine'], bytes: Array.from(bytes) });
        if (index === 2) await new Promise<void>(resolve => { host.resume = resolve; });
        return new Uint8Array(index === 3 ? latest : first).buffer;
      },
    } });
    return host;
  }, [Array.from(pdf), Array.from(last)]);
  await button.click();
  const jobs = () => state.evaluate(host => host.jobs.length);
  const modal = page.getByTestId('print-modal');
  const pane = page.getByTestId('output-pane');
  await page.getByTestId('render-in-libreoffice').click();
  await expect(modal).toContainText('LibreOffice에서 만든 원본 출력');
  await page.getByTestId('pin-output').click();
  const live = pane.getByRole('checkbox', { name: '자동 갱신' });
  await expect(live).not.toBeChecked();
  await live.check();
  const text = page.getByRole('textbox', { name: /문단 1/ }).first();
  await text.click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' 1');
  await expect.poll(jobs).toBe(2);
  await page.keyboard.insertText('2');
  await expect(pane).toContainText('이전 출력');
  await page.getByTestId('print-modal-btn').click();
  await expect(modal.getByTestId('print-confirm-btn')).toBeDisabled();
  await state.evaluate(host => host.resume?.());
  await expect.poll(jobs).toBe(3);
  await expect(modal).toContainText('LibreOffice에서 만든 편집본 출력');
  const calls = await state.evaluate(host => host.jobs);
  expect(calls.map(call => call.engine)).toEqual(['libreoffice', 'libreoffice', 'libreoffice']);
  const changed = Buffer.from(calls[2].bytes);
  const xml = await (await JSZip.loadAsync(changed)).file('word/document.xml')!.async('text');
  expect(xml).toContain('Original source 12');
  // Keep the native host throughout. Changing transport mid-dialog used to
  // depend on a later autosave rerender before the browser-only button existed.
  const saveFromHost = async (name: RegExp) => {
    const index = await state.evaluate(host => host.writes.length);
    await modal.getByRole('button', { name }).click();
    await expect.poll(() => state.evaluate(host => host.writes.length)).toBe(index + 1);
    return Buffer.from(await state.evaluate((host, i) => host.writes[i], index));
  };
  expect(await saveFromHost(/^PDF 저장(?: 후 열기)?$/)).toEqual(last);
  expect(await saveFromHost(/^편집본 사본 저장$/)).toEqual(changed);
  const bundle = await JSZip.loadAsync(await saveFromHost(/^전체 출력 묶음 저장$/));
  expect(JSON.parse(await bundle.file('render.json')!.async('text'))).toEqual({
    version: 1, format: 'docx', provider: 'LibreOffice',
    sourceSha256: createHash('sha256').update(changed).digest('hex'),
    pdfSha256: createHash('sha256').update(last).digest('hex'),
  });
});

test('a PDF with Korean CID text and symbols loads bundled maps and glyphs locally', async ({ page }) => {
  const doc = await PDFDocument.create();
  const sheet = doc.addPage([330, 210]);
  const symbols = await doc.embedFont(StandardFonts.ZapfDingbats);
  sheet.drawText('✓', { x: 35, y: 84, font: symbols, size: 28 });
  const context = doc.context;
  const cid = context.register(context.obj({
    Type: 'Font', Subtype: 'CIDFontType0', BaseFont: 'HYSMyeongJo-Medium',
    FontDescriptor: context.register(context.obj({
      Type: 'FontDescriptor', FontName: 'HYSMyeongJo-Medium', Flags: 6,
      FontBBox: [0, -200, 1000, 900], Ascent: 900, Descent: -200, CapHeight: 700, ItalicAngle: 0, StemV: 80,
    })),
    CIDSystemInfo: { Registry: PDFString.of('Adobe'), Ordering: PDFString.of('Korea1'), Supplement: 2 },
  }));
  const font = context.register(context.obj({
    Type: 'Font', Subtype: 'Type0', BaseFont: 'HYSMyeongJo-Medium',
    Encoding: 'UniKS-UCS2-H', DescendantFonts: [cid],
  }));
  sheet.node.setFontDictionary(PDFName.of('FKR'), font);
  // Deliberately omit ToUnicode. Reading "한글" requires the Korean CMaps.
  sheet.node.addContentStream(context.register(context.flateStream('BT /FKR 30 Tf 98 84 Td <D55CAE00> Tj ET')));
  const requests = new Set<string>();
  page.context().on('response', response => {
    const url = new URL(response.url());
    if (url.origin === new URL(page.url()).origin && response.ok()) requests.add(url.pathname);
  });
  await (await openSource(page, 'linked.docx', await word())).click();
  const bytes = Buffer.from(await doc.save());
  await load(page, 'external.pdf', bytes);
  await page.getByTestId('pin-output').click();
  const proof = page.getByTestId('output-pane').locator('canvas');
  await expect(proof).toBeVisible();
  await proof.screenshot({ path: test.info().outputPath('cid.png') });
  expect(requests.has('/pdfjs/cmaps/UniKS-UCS2-H.bcmap')).toBe(true);
  expect(requests.has('/pdfjs/cmaps/Adobe-Korea1-UCS2.bcmap')).toBe(true);
  expect(requests.has('/pdfjs/standard_fonts/FoxitDingbats.pfb')).toBe(true);
  expect(await proof.evaluate(canvas => {
    const { width, height } = canvas;
    const pixels = canvas.getContext('2d')!.getImageData(0, 0, width, height).data;
    const ink = [0, 0];
    for (let i = 0; i < pixels.length; i += 4)
      if (pixels[i] < 80) ink[Number((i / 4) % width > width * .25)]++;
    return ink.every(n => n > 25);
  })).toBe(true);
});

async function printedCopy(edited = false, shifted = false) {
  const doc = await PDFDocument.create();
  doc.addPage([410, 525]).drawText(edited ? 'Changed source' : 'Original source', { x: 48, y: 440, size: 16 });
  doc.addPage([632, 356]).drawText('Keep', { x: shifted ? 49 : 48, y: 290 });
  return Buffer.from(await doc.save());
}

async function editPinnedName(page: Page) {
  await page.getByTestId('pin-output').click();
  await page.getByTestId('output-pane').getByRole('button', {name:'출력 위 편집'}).click();
  const modal = page.getByTestId('precise-editor');
  const canvas = modal.getByTestId('precise-page');
  await expect(canvas).toBeVisible();
  const rect = (await canvas.boundingBox())!;
  await page.mouse.click(rect.x + rect.width * 54 / 410, rect.y + rect.height * 79 / 525);
  // The PDF can supply a search hint, never a source address.
  await expect(modal.getByLabel('원본 주소 검색')).toHaveValue(/Original/);
  await expect(modal.getByLabel('수정할 내용')).toHaveCount(0);
  await modal.getByRole('button', {name: /문단 1.*Original source/}).click();
  await modal.getByRole('button', {name:'범위 지정'}).click();
  await page.mouse.move(rect.x + rect.width * 39 / 410, rect.y + rect.height * 50 / 525);
  await page.mouse.down();
  await page.mouse.move(rect.x + rect.width * 196 / 410, rect.y + rect.height * 99 / 525, {steps: 5});
  await page.mouse.up();
  await modal.getByLabel('수정할 내용').fill('Changed source');
  await modal.getByTestId('precise-apply').click();
  return modal;
}

test('precise bundle verification requires the edited bytes, same app and unchanged other pages', async ({page}, info) => {
  const source = await word();
  await (await openSource(page, 'source.docx', source, true)).click();
  const initial = await linkedOutput(source, await printedCopy());
  await load(page, 'initial.zip', initial);
  const modal = await editPinnedName(page);
  const draft = await download(page, '검사용 사본 저장');
  const xml = await (await JSZip.loadAsync(draft)).file('word/document.xml')!.async('text');
  expect(xml).toContain('Changed source');
  const save = modal.getByRole('button',{name:'사본 저장', exact:true});
  await expect(save).toBeDisabled();
  await load(page, 'old.zip', initial);
  await expect(modal.getByRole('alert')).toContainText('다른 파일');
  const changed = await printedCopy(true);
  await load(page, 'unlinked.pdf', changed);
  await expect(modal.getByRole('alert')).toContainText('연결된 전체 출력');
  await load(page, 'wrong-app.zip', await linkedOutput(draft, changed, 'Word.Application'));
  await expect(modal.getByRole('alert')).toContainText('같은 앱');
  await load(page, 'moved.zip', await linkedOutput(draft, await printedCopy(true, true)));
  await expect(modal.getByRole('alert')).toContainText('2쪽도 달라졌습니다');
  await expect(save).toBeDisabled();
  await load(page, 'edited.zip', await linkedOutput(draft, changed));
  await expect(modal.getByTestId('precise-checked')).toContainText('전체 2쪽 검사');
  await page.screenshot({path: info.outputPath('precise-mobile-proof.png')});
  expect(await download(page,'사본 저장')).toEqual(draft);
  await modal.getByRole('button', {name:'편집본을 새 탭에서 열기'}).click();
  await expect(modal).toHaveCount(0);
  await expect(page.getByTestId('output-pane')).toContainText('해시 일치');
  await page.getByTestId('precise-edit').click();
  await expect(modal).toContainText('LibreOffice 출력 기준');
  await expect(modal.getByRole('button', {name: /문단 1.*Changed source/})).toBeVisible();
});

test('precise direct rendering checks the exact saved file with the chosen Mac engine', async ({page}, info) => {
  const source = await word();
  const button = await openSource(page, 'source.docx', source);
  const jobs = await page.evaluateHandle(([first, last]) => {
    const results: {engine:string; bytes:number[]}[] = [];
    Object.defineProperty(window, '__TAURI_INTERNALS__', { configurable: true, value: {
      async invoke(cmd: string, bytes: Uint8Array, opts: { headers: Record<string, string> }) {
        if (cmd === 'libreoffice_renderer_available') return true;
        if (cmd !== 'render_original_pdf') return false;
        results.push({ engine: opts.headers['x-opendocs-engine'], bytes: Array.from(bytes) });
        return new Uint8Array(results.length === 1 ? first : last).buffer;
      },
    }});
    return results;
  }, [Array.from(await printedCopy()), Array.from(await printedCopy(true))]);
  await button.click();
  await page.getByTestId('render-in-libreoffice').click();
  await expect(page.getByTestId('print-modal')).toContainText('LibreOffice에서 만든 원본 출력');
  const modal = await editPinnedName(page);
  await expect(modal.getByTestId('precise-checked')).toContainText('범위 밖 차이 0픽셀');
  await page.screenshot({path:info.outputPath('precise-direct.png')});
  const results = await jobs.jsonValue();
  expect(results.map(job => job.engine)).toEqual(['libreoffice', 'libreoffice']);
  expect(Buffer.from(results[0].bytes)).toEqual(source);
  await page.evaluate(() => Reflect.deleteProperty(window,'__TAURI_INTERNALS__'));
  expect(await download(page, '사본 저장')).toEqual(Buffer.from(results[1].bytes));
});
