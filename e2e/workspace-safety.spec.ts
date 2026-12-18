import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { Document, Packer, Paragraph, Table, TableCell, TableRow, WidthType } from 'docx';

test('same-size external edit is blocked and a merged tab leaves both sources intact', async ({page}) => {
  await page.addInitScript(() => {
    const state = { value: 'alpha\nbravo\ncharl', writes: 0 };
    Object.assign(window, {
      original: state,
      showOpenFilePicker: async () => [{
        name: 'example.txt',
        getFile: async () => new File([state.value], 'example.txt', { type: 'text/plain' }),
        createWritable: async () => { state.writes++; throw Error('unexpected write'); },
      }],
    });
  });
  await page.goto('/');
  await page.getByTitle(/파일 열기/).first().click();
  await expect(page.locator('.cm-content')).toContainText('alpha');
  await page.evaluate(async () => {
    await Reflect.get(window, '__OPENDOCS_AGENT__').applyOps([{op:'replace_text', find:'alpha', replace:'first'}]);
    Reflect.get(window, 'original').value = 'alpha\nbravo\nthird';
  });
  await expect(page.locator('.cm-content')).toContainText('first');
  await page.getByTitle('저장 (Cmd/Ctrl+S)', { exact: true }).click();
  await page.getByRole('button', { name: '변경 비교·병합' }).click();
  const dialog = page.getByRole('dialog', { name:'외부 변경 비교' });
  await expect(dialog).toContainText('third');
  await dialog.getByRole('button', { name:'병합본 열기' }).click();
  await expect(page.locator('.cm-content')).toContainText('first');
  await expect(page.locator('.cm-content')).toContainText('third');
  await expect(page.getByText('병합본-example.txt',{exact:true}).first()).toBeVisible();
  expect(await page.evaluate(() => Reflect.get(window, 'original'))).toEqual({value:'alpha\nbravo\nthird', writes:0});
});

test('iPhone reselects the external file for comparison instead of reusing an imported copy', async ({browser}) => {
  const page = await browser.newPage({locale:'ko-KR', viewport:{width:390,height:844}, hasTouch:true,
    userAgent:'Mozilla/5.0 (iPhone; CPU iPhone OS 26_1 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148'});
  try {
    await page.addInitScript(() => {
      const ops = { picks: 0, writes: 0 };
      Object.assign(window, { ops, __OPENDOCS_OS__: 'ios', __TAURI_INTERNALS__: {
        transformCallback: () => 1,
        invoke: async (cmd: string) => {
          if (cmd === 'plugin:dialog|open') return ['file:///Inbox/' + (++ops.picks) + '/draft.txt'];
          if (cmd === 'read_local_file') return new TextEncoder().encode(ops.picks === 1 ? 'one\ntwo' : 'one\nnew').buffer;
          if (cmd === 'update_ios_original') { ops.writes++; throw Error('열었을 때와 내용이 다릅니다.'); }
          if (cmd === 'take_pending_open_files') return [];
          return 1;
        },
      } });
    });
    await page.goto('/');
    await page.getByTestId('mobile-document-home').getByRole('button',{name:'파일 열기'}).tap();
    await expect(page.locator('.cm-content')).toContainText('one');
    await page.evaluate(() => Reflect.get(window,'__OPENDOCS_AGENT__').applyOps([{op:'replace_text',find:'one',replace:'our'}]));
    await expect(page.locator('.cm-content')).toContainText('our');
    await page.getByTitle('저장 (Cmd/Ctrl+S)',{exact:true}).tap();
    await page.getByRole('button',{name:'원본 선택 후 저장'}).tap();
    await page.getByRole('button',{name:'원본 선택 후 비교·병합'}).tap();
    await page.getByRole('button',{name:'병합본 열기'}).tap();
    await expect(page.locator('.cm-content')).toContainText('our');
    await expect(page.locator('.cm-content')).toContainText('new');
    expect(await page.evaluate(() => Reflect.get(window,'ops'))).toEqual({picks:2,writes:1});
  } finally { await page.close(); }
});

test('repeated form fill skips signature, undo is atomic and a submission issue has an address', async ({page}, info) => {
  const width = { size: 3600, type: WidthType.DXA };
  const buffer = await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph('신청서'),
    new Table({ width: { size:7200, type:WidthType.DXA }, columnWidths:[3600,3600],
      rows:['성명','성명','서명'].map(label => new TableRow({
        children:[label,''].map(value => new TableCell({ width, children:[new Paragraph(value)] })),
      })),
    }),
  ] }] }));
  await page.goto('/');
  await page.evaluate(() => Object.defineProperty(window, 'showOpenFilePicker', { value: undefined }));
  const picker = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await picker).setFiles({ name: '신청서.docx', buffer, mimeType:'application/octet-stream' });
  const canvas = page.getByTestId('docx-layout-canvas');
  await expect(canvas).toBeVisible();
  await page.getByTestId('form-mode').click();
  const review = page.getByTestId('form-review');
  await expect(review).toContainText('3/3');
  await review.click();
  const dialog = page.locator('dialog[open]').filter({hasText:'서명 확인'});
  await expect(dialog.getByRole('checkbox',{ name: /성명/ })).toHaveCount(2);
  await expect(dialog.getByRole('checkbox',{ name: /서명/ })).toHaveCount(0);
  await dialog.getByRole('checkbox',{ name: /성명/ }).first().check();
  await dialog.getByText('같은 항목의 빈칸 모두 선택').click();
  await dialog.getByLabel('함께 입력할 내용').fill('가나');
  await dialog.getByRole('button',{name:'2칸 입력'}).click();
  await expect(review).toContainText('1/3');
  await page.keyboard.press('Escape');
  await page.getByRole('button',{name:'실행 취소',exact:true}).first().click();
  await expect(review).toContainText('3/3');
  await page.getByRole('button',{name:'다시 실행',exact:true}).first().click();
  await expect(review).toContainText('1/3');
  await expect(page.getByTestId('rich-status-bar')).toContainText('배치 검사 통과', { timeout: 20000 });
  await page.getByTestId('submission-check').click();
  const report = page.getByRole('dialog').filter({hasText:'입력·서명 확인'});
  await expect(report).toContainText('서명', { timeout:30000 });
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({path: info.outputPath('submission.png')});
  await report.getByRole('button',{name:/이동/}).first().click();
  await expect(page.locator('.review-highlight').first()).toBeAttached();
  await expect(canvas).toBeVisible();
  const pixels = () => canvas.evaluate(el => (el as HTMLCanvasElement).toDataURL());
  const before = await pixels();
  await page.getByTitle('다크 모드', {exact:true}).click();
  await expect.poll(() => canvas.evaluate(el => getComputedStyle(el.closest('[data-paper-preview]')!).filter)).toContain('invert');
  expect(await pixels()).toBe(before);
  if (process.env.OPENDOCS_QA_CAPTURES) await page.screenshot({path: info.outputPath('dark.png')});
  await page.emulateMedia({ media:'print' });
  expect(await canvas.evaluate(el => getComputedStyle(el.closest('[data-paper-preview]')!).filter)).toBe('none');
  await page.emulateMedia({ media:'screen' });
  const download = page.waitForEvent('download');
  await page.getByTitle('저장 (Cmd/Ctrl+S)', { exact: true }).click();
  const bytes = await readFile(await (await download).path());
  const saved = await JSZip.loadAsync(bytes);
  expect((await saved.file('word/document.xml')!.async('string')).match(/가나/g)).toHaveLength(2);
  await page.reload();
  await page.evaluate(() => Object.defineProperty(window, 'showOpenFilePicker', { value: undefined }));
  const next = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await next).setFiles({ name:'결과.docx', buffer:bytes, mimeType:'application/octet-stream' });
  await expect(canvas).toBeVisible();
  await page.getByTestId('form-mode').click();
  await expect(review).toContainText('1/1');
});

test('original Word paragraph resumes at the last caret without auto-focusing on reload', async ({page}) => {
  const buffer = await Packer.toBuffer(new Document({ sections: [{children:[new Paragraph('First'),new Paragraph('Second')]}] }));
  await page.goto('/');
  await page.evaluate(() => Object.defineProperty(window, 'showOpenFilePicker', { value: undefined }));
  const picker = page.waitForEvent('filechooser');
  await page.getByTitle(/파일 열기/).first().click();
  await (await picker).setFiles({ name:'resume.docx', buffer, mimeType:'application/octet-stream' });
  const hit = page.locator('[data-layout-input-target]').nth(1);
  await hit.click();
  const input = page.getByTestId('layout-live-editor');
  await expect(input).toHaveText('Second');
  await input.press('Home');
  await input.press('ArrowRight');
  await input.press('ArrowRight');
  const cursor = () => input.evaluate(node => {
    const range = document.createRange();
    const selection = window.getSelection()!;
    range.selectNodeContents(node);
    range.setEnd(selection.focusNode!, selection.focusOffset);
    return range.toString().length;
  });
  const expected = await cursor();
  expect(expected).toBe(2);
  await expect.poll(() => page.evaluate(() => {
    const data = JSON.parse(localStorage.getItem('opendocs.tabs.v1')!);
    return data.positions[data.active]?.rich;
  })).toBeGreaterThan(7);
  await page.reload();
  await page.getByRole('button', {name:/이전 작업 이어서 열기/}).first().click();
  await expect(hit).toBeVisible();
  expect(await page.evaluate(() => document.activeElement?.matches('[contenteditable="true"]'))).toBe(false);
  await page.getByText('마지막 위치에서 입력', {exact:true}).click();
  await expect(input).toHaveText('Second');
  await expect(input).toBeFocused();
  await expect.poll(cursor).toBe(expected);
});
