import { expect, test, type Page } from '@playwright/test';
import { HwpDocument, initSync } from '@rhwp/core';
import { readFile } from 'node:fs/promises';
import { ensureNodeDom } from '../src/agent/domEnv';
import { serializeHwpx } from '../src/formats/hwpx';
import JSZip from 'jszip';
import {
  Document,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';

async function fixture(format: string) {
  if (format === 'docx') {
    const label = () =>
      new Paragraph({
        children: [
          new TextRun('성명 '),
          new TextRun({ text: '홍길동', bold: true }),
          new TextRun(' (서명)'),
        ],
      });
    const width = { size: 3000, type: WidthType.DXA };
    return Packer.toBuffer(
      new Document({
        sections: [
          {
            children: [
              label(),
              label(),
              new Table({
                layout: TableLayoutType.FIXED,
                columnWidths: [3000, 3000],
                rows: [
                  new TableRow({
                    children: ['소속', ''].map(
                      (t) => new TableCell({ width, children: [new Paragraph(t)] }),
                    ),
                  }),
                ],
              }),
              new Paragraph('이 문단은 움직이면 안 됩니다.'),
            ],
          },
        ],
      }),
    );
  }
  initSync({ module: await readFile(new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm'))) });
  await ensureNodeDom();
  const xml = await serializeHwpx(
    '<table><tr><td colspan="2">신청서</td></tr><tr><td>소속</td><td></td></tr></table>',
  );
  if (format === 'hwpx') return Buffer.from(xml);
  const doc = new HwpDocument(xml);
  try {
    return Buffer.from(doc.exportHwp());
  } finally {
    doc.free();
  }
}

async function open(page: Page, format: string) {
  const buffer = await fixture(format);
  await page.goto('/');
  await page.evaluate(() => {
    for (const api of ['showOpenFilePicker', 'showSaveFilePicker'])
      Object.defineProperty(window, api, { value: undefined });
  });
  const pending = page.waitForEvent('filechooser').then(chooser => chooser.setFiles({
    name: '신청서.' + format,
    mimeType: 'application/octet-stream',
    buffer,
  }));
  await page
    .getByTitle(/파일 열기/)
    .first()
    .click();
  await pending;
  await expect(page.getByTestId('form-mode')).toBeVisible();
}
async function save(page: Page) {
  const pending = page.waitForEvent('download', { timeout: 8000 });
  await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
  const file = await pending;
  const bytes = await readFile((await file.path())!);
  return {
    name: file.suggestedFilename(),
    bytes,
    zip: file.suggestedFilename().endsWith('.hwp') ? undefined : await JSZip.loadAsync(bytes),
  };
}

function checkHwpTable(bytes: Buffer, value: string, fontSize = 1000) {
  expect(bytes.subarray(0, 8).toString('hex')).toBe('d0cf11e0a1b11ae1');
  const reopened = new HwpDocument(bytes);
  try {
    // The two leading controls are section and column definitions. The merged
    // first row is one physical cell, so the editable cell is index 2.
    const tables = JSON.parse(reopened.getControlCodes('["표"]'));
    expect(tables).toHaveLength(1);
    const { section, para, control } = tables[0];
    expect(JSON.parse(reopened.getTableDimensions(section, para, control)))
      .toMatchObject({ cellCount: 3, rowCount: 2, colCount: 2 });
    expect([0, 1, 2].map(i => reopened.getTextInCell(section, para, control, i, 0, 0, 100)))
      .toEqual(['신청서', '소속', value]);
    const sizeAt = (cell: number, index: number) =>
      JSON.parse(reopened.getCellCharPropertiesAt(section, para, control, cell, 0, index)).fontSize;
    expect([sizeAt(1, 0), sizeAt(2, 0), sizeAt(2, value.length - 1)]).toEqual([1000, fontSize, fontSize]);
    expect(reopened.pageCount()).toBe(1);
  } finally {
    reopened.free();
  }
}

test('HWP layout types directly into the native empty cell and saves binary twice', async ({ page }, info) => {
  await open(page, 'hwp');
  await expect(page.getByTestId('layout-lock')).toHaveAttribute('aria-pressed', 'true');
  await page.getByTestId('form-mode').click();
  const target = page.locator('[data-source-id="BodyText/Section0#0.2.2.0"]');
  await target.click();
  const live = page.getByTestId('layout-live-editor');
  await expect(live).toBeFocused();
  await page.keyboard.insertText('개발팀');
  await page.keyboard.press('Enter');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  await expect(page.getByLabel('칸 내용', { exact: true })).toHaveValue('개발팀');
  const first = await save(page);
  expect(first.name).toMatch(/\.hwp$/);
  checkHwpTable(first.bytes, '개발팀');
  await live.click();
  await page.keyboard.press('End');
  await page.keyboard.type('A');
  await expect(live).toHaveText('개발팀A');
  await page.getByRole('button', { name: '글자 줄이기', exact: true }).click();
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({ path: info.outputPath('hwp-direct.png') });
  checkHwpTable((await save(page)).bytes, '개발팀A', 900);
});

test('DOCX original lock blocks a paragraph split at a rendered source address', async ({ page }) => {
  await open(page, 'docx');
  await expect(page.getByTestId('layout-lock')).toHaveAttribute('aria-pressed', 'true');
  await page.locator('[data-source-id]').nth(1).click();
  const editor = page.getByTestId('layout-live-editor');
  await expect(editor).toBeFocused();
  await page.keyboard.press('Home');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('alert').first()).toContainText('원본 고정');
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  await expect(page.locator('.ProseMirror p')).toHaveCount(5);
});

for (const format of ['docx', 'hwpx', 'hwp'])
  test(format + ' addresses blank fields and prevents overflow', async ({ page }, info) => {
    await open(page, format);
    await page.getByTestId('form-mode').click();
    const field = page.getByLabel('칸 내용', { exact: true });
    await expect(field).toHaveValue('');
    await field.fill('새소속');
    await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
    await page.getByRole('button', { name: '실행 취소', exact: true }).first().click();
    await expect(field).toHaveValue('');
    await page.getByRole('button', { name: '다시 실행', exact: true }).first().click();
    await expect(field).toHaveValue('새소속');
    await page.getByTestId('compare-edits').click();
    const comparison = page.getByTestId('layout-comparison');
    await expect(comparison).toContainText('픽셀이 다릅니다.');
    const raster = comparison.locator('canvas');
    await expect(raster).toBeVisible();
    const pixels = () => raster.evaluate((el: HTMLCanvasElement) => el.toDataURL());
    await comparison.getByRole('button', { name: '마지막 저장본' }).click();
    const before = await pixels();
    await comparison.getByRole('button', { name: '편집본' }).click();
    expect((await pixels()) === before).toBe(false);
    await comparison.getByRole('button', { name: '비교 닫기' }).click();
    await expect(field).toHaveValue('새소속');
    await page.getByTestId('print-modal-btn').click();
    const modal = page.getByTestId('print-modal');
    await expect(modal.getByLabel('인쇄 기준')).toHaveValue('layout');
    await expect(page.getByTestId('print-confirm-btn')).toBeEnabled();
    if (format === 'hwpx' && await page.getByTestId('hangul-font-notice').getByText(/함초롬바탕/).count()) {
      const rendered = modal.frameLocator('iframe').locator('svg text[font-family*="OpenDocs Myeongjo"]').first();
      await expect(rendered).toBeVisible();
      expect(await rendered.evaluate(el => Array.from(el.ownerDocument.fonts)
        .some(face => face.family.includes('OpenDocs Myeongjo') && face.status === 'loaded'))).toBe(true);
    }
    await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
    const { name, zip, bytes } = await save(page);
    expect(name.endsWith('.' + format)).toBe(true);
    if (format === 'hwpx') {
      const header = await zip!.file('Contents/header.xml')!.async('string');
      expect(header).toContain('함초롬바탕');
      expect(header).not.toContain('OpenDocs Myeongjo');
    }
    if (format === 'hwp') {
      checkHwpTable(bytes, '새소속');
    } else {
      expect(await zip!.file(format === 'docx' ? 'word/document.xml' : 'Contents/section0.xml')!.async('string')).toContain('새소속');
    }
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
    await expect(field).toHaveValue('새소속');
    await field.fill('길어지는소속'.repeat(30));
    await expect(page.getByRole('alert').first()).toContainText(/벗어|달라|내용을 줄|확인할 수 없/);
    const downloads: string[] = [];
    page.on('download', (d) => downloads.push(d.suggestedFilename()));
    await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
    await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(1);
    await expect(page.getByRole('alertdialog')).toHaveCount(0);
    await field.fill('새소속');
    await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과');
    await expect(page.getByTestId('toast')).toHaveCount(0, { timeout: 850 });
    await expect(page.getByRole('alert')).toHaveCount(0);
    expect(downloads).toHaveLength(0);
    await page.setViewportSize({ width: 390, height: 844 });
    await expect(field).toBeInViewport();
    if (process.env.OPENDOCS_QA_CAPTURES)
      await page.screenshot({ path: info.outputPath(format + '-form.png') });
  });

test('DOCX bridge changes only the second styled name and rejects stale commands', async ({ page }) => {
  await open(page, 'docx');
  const change = await page.evaluate(() => {
    const api = (window as any).__OPENDOCS_AGENT__;
    const { revision, anchors } = api.inspect().summary;
    const cmd = {
      op: 'replace_range',
      target: anchors[1].target,
      revision,
      start: 3,
      end: 6,
      expectedText: '홍길동',
      text: '김민수',
    };
    api.applyOps([cmd]);
    if (api.inspect().summary.revision === revision) throw Error('Bridge revision was stale');
    let stale = false;
    try {
      api.applyOps([cmd]);
    } catch (err) {
      stale = String(err).includes('버전');
    }
    if (!stale) throw Error('Bridge applied an outdated command in the same event');
    return cmd;
  });
  await expect(page.locator('.ProseMirror')).toContainText('김민수');
  const error = await page.evaluate((cmd) => {
    try {
      (window as any).__OPENDOCS_AGENT__.applyOps([cmd]);
    } catch (err) {
      return String(err);
    }
  }, change);
  expect(error).toContain('버전');
  const { zip } = await save(page);
  const xml = await zip!.file('word/document.xml')!.async('string');
  expect(xml.match(/홍길동/g)).toHaveLength(1);
  const run = xml.match(/<w:r>.*?<\/w:r>/g)?.find((r) => r.includes('김민수'));
  expect(run).toContain('<w:b/>');
});

test('DOCX original layout keeps formatting through a direct edit, split, immediate save and second edit', async ({
  page,
}) => {
  await open(page, 'docx');
  await expect(page.getByTestId('layout-lock')).toHaveAttribute('aria-pressed','true');
  await page.getByTestId('layout-lock').click();
  const hit = page.locator('[data-source-id]').nth(1);
  await hit.click();
  const editor = page.getByTestId('layout-live-editor');
  await expect(editor).toBeVisible();
  await page.keyboard.press('Home');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('Enter');
  await page.keyboard.type('NEW');
  await expect(page.getByTestId('docx-layout-view')).toBeVisible();
  await expect(page.locator('.ProseMirror')).toContainText('NEW');
  await expect(page.locator('.ProseMirror p').nth(1)).toHaveText('성');
  await expect(page.locator('.ProseMirror p').nth(2)).toHaveText('NEW명 홍길동 (서명)');
  const { zip } = await save(page);
  const xml = await zip!.file('word/document.xml')!.async('string');
  expect(xml.match(/<w:p>/g)).toHaveLength(6);
  expect(xml).toContain('NEW');
  expect(xml.match(/<w:b\/>/g)).toHaveLength(2);
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(0);
  await page.locator('[data-source-id]').nth(2).click();
  await expect(editor).toBeFocused();
  await page.keyboard.press('End');
  await page.keyboard.type('more');
  await expect(editor).toContainText('more');
  const again = await save(page);
  expect(await again.zip!.file('word/document.xml')!.async('string')).toContain('more');
});

test('unsupported table operations never trigger a silent download', async ({ page }) => {
  await open(page, 'docx');
  await page.getByTestId('layout-lock').click();
  await page.evaluate(() =>
    (window as any).__OPENDOCS_AGENT__.applyOps([
      { op: 'add_table_row', tableIndex: 0, cells: ['A', 'B'] },
    ]),
  );
  const files: string[] = [];
  page.on('download', (file) => files.push(file.suggestedFilename()));
  await page.getByRole('button', { name: '저장', exact: true }).first().click();
  const dialog = page.getByRole('alertdialog');
  await expect(dialog).toBeVisible();
  await dialog.getByText('취소').click();
  expect(files).toHaveLength(0);
  await page.getByRole('button', { name: '저장', exact: true }).first().click();
  const pending = page.waitForEvent('download');
  await dialog.getByText('변환 사본 저장').click();
  const file = await pending;
  expect(file.suggestedFilename()).toContain('-edited.docx');
  const zip = await JSZip.loadAsync(await readFile((await file.path())!));
  expect((await zip.file('word/document.xml')!.async('string')).match(/<w:tr>/g)).toHaveLength(2);
  await expect(page.getByTitle('저장되지 않은 변경사항')).toHaveCount(1);
});

test('legacy recent HWP snapshots use their actual bytes without rewriting the stored copy', async ({page}) => {
  // Seed the v1 store before the app opens it and migrates the catalog.
  await page.route('**/legacy-seed', route => route.fulfill({ contentType: 'text/html', body: '<html></html>' }));
  await page.goto('/legacy-seed');
  await page.evaluate(async ([hwp,hwpx]) => {
    await new Promise<void>((resolve,reject)=>{
      const req=indexedDB.open('opendocs_workspace_v1',1);
      req.onupgradeneeded=()=>req.result.createObjectStore('documents',{keyPath:'id'});
      req.onerror=()=>reject(req.error);
      req.onsuccess=()=>{
        const db=req.result;
        const tx=db.transaction('documents','readwrite');
        for (const [name,data] of [['original.hwp',hwp],['converted.hwp',hwpx]] as const) {
          tx.objectStore('documents').put({id:name,name,format:'hwpx',bytes:new Uint8Array(data),
            updatedAt:Date.now(),fileSize:data.length});
        }
        tx.oncomplete=()=>{db.close();resolve();};
        tx.onerror=()=>reject(tx.error);
      };
    });
  }, [Array.from(await fixture('hwp')),Array.from(await fixture('hwpx'))]);
  for (const [name,format] of [['original.hwp','hwp'],['converted.hwpx','hwpx']]) {
    await page.goto('/');
    await page.evaluate(()=>Object.defineProperty(window,'showSaveFilePicker',{value:undefined}));
    await page.getByText(name,{exact:true}).filter({visible:true}).first().click();
    await expect(page.getByTestId('layout-lock')).toHaveAttribute('aria-pressed','true');
    const file=await save(page);
    expect(file.name).toBe(name);
    expect(Array.from(file.bytes.slice(0,4))).toEqual(format==='hwp'?[208,207,17,224]:[80,75,3,4]);
  }
});
