import { expect, test, type Page } from '@playwright/test';

async function waitForOpenDocsReady(page: Page): Promise<string[]> {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));
  await page.goto('/');
  await page.waitForFunction(
    () => Boolean((window as unknown as { __OPENDOCS_AGENT__?: unknown }).__OPENDOCS_AGENT__),
  );
  return errors;
}

test('opens DOCX sample, toggles heading outline, and opens unified Convert menu', async ({
  page,
}) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('docx');
  });

  await page.getByTestId('rich-outline-toggle').click();
  const outline = page.getByTestId('rich-outline-panel');
  await expect(outline).toBeVisible();
  await expect(outline).toContainText('2026년 4분기 프로젝트 보고서');
  await expect(outline).toContainText('주요 추진 현황');

  await page.getByTestId('convert-menu-btn').click();
  const menu = page.getByTestId('convert-menu-popover');
  await expect(menu).toBeVisible();
  await expect(menu).toContainText('한글 (.hwpx)');
  await expect(menu).toContainText('PDF (.pdf)');
  await expect(menu).toContainText('Markdown (.md)');
  await expect(menu).toContainText('HTML (.html)');
  await expect(menu).toContainText('텍스트 (.txt)');
  expect(errors).toEqual([]);
});

test('opens Print Preview modal, updates orientation, keeps single-line CTA, and closes cleanly', async ({
  page,
}) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('docx');
  });

  await page.getByTestId('print-modal-btn').click();
  const modal = page.getByTestId('print-modal');
  await expect(modal).toBeVisible();

  const iframe = modal.locator('iframe[title="인쇄 미리보기"]');
  await modal.getByLabel('인쇄 기준').selectOption('editor');
  await expect(iframe).toHaveAttribute('srcdoc', /2026년 4분기 프로젝트 보고서/);

  await modal.getByRole('button', { name: '가로', exact: true }).click();
  await expect(iframe).toHaveAttribute('srcdoc', /size:\s*A4 landscape/);

  const ctaBox = await page.getByTestId('print-confirm-btn').boundingBox();
  expect(ctaBox).not.toBeNull();
  expect(ctaBox!.height).toBeLessThanOrEqual(42);

  await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
  await expect(modal).toBeHidden();
  expect(errors).toEqual([]);
});

test('applies KRW number formatting, lossy warning banner, and top-row freeze in SpreadsheetEditor', async ({
  page,
}) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('xlsx');
  });
  await page.getByTestId('xlsx-mode-edit').click();

  await expect(page.getByTestId('sheet-numfmt-select')).toBeVisible();
  await page.locator('tbody td', { hasText: '120000' }).first().click();
  await page.getByTestId('sheet-numfmt-select').selectOption('currency_krw');

  await expect(page.locator('tbody td', { hasText: '₩120,000' })).toBeVisible();

  await page.getByTestId('sheet-freeze-toggle').click();
  const frozenCell = page.locator('tbody tr').first().locator('td').nth(1);
  await expect(frozenCell).toHaveCSS('position', 'sticky');
  expect(errors).toEqual([]);
});

test('duplicates a slide element in PresentationEditor via toolbar control', async ({ page }) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('pptx');
  });
  await page.getByTestId('pptx-mode-edit').click();

  const beforeCount = await page.evaluate(() => {
    const info = (window as unknown as { __OPENDOCS_AGENT__: { inspect: () => { outline: Array<{ elements: unknown[] }> } } }).__OPENDOCS_AGENT__.inspect();
    return info.outline[0].elements.length;
  });

  await page.locator('textarea').first().click();
  await page.getByRole('button', { name: '요소 복제' }).click();

  const afterCount = await page.evaluate(() => {
    const info = (window as unknown as { __OPENDOCS_AGENT__: { inspect: () => { outline: Array<{ elements: unknown[] }> } } }).__OPENDOCS_AGENT__.inspect();
    return info.outline[0].elements.length;
  });
  expect(afterCount).toBe(beforeCount + 1);
  expect(errors).toEqual([]);
});

test('draws and inserts a signature image and opens page-extract modal in PdfEditor', async ({
  page,
}) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('pdf');
  });

  await page.getByTestId('pdf-signature-btn').click();
  const sigDialog = page.getByRole('dialog', { name: '서명 및 도장 삽입' });
  await expect(sigDialog).toBeVisible();

  const sigCanvas = sigDialog.locator('canvas');
  const box = await sigCanvas.boundingBox();
  expect(box).not.toBeNull();
  await page.mouse.move(box!.x + 40, box!.y + 40);
  await page.mouse.down();
  await page.mouse.move(box!.x + 160, box!.y + 90);
  await page.mouse.up();

  await sigDialog.getByRole('button', { name: '서명 삽입' }).click();
  await expect(sigDialog).toBeHidden();
  await expect(page.locator('img[alt="서명"]')).toBeVisible();

  await page.getByTestId('pdf-extract-btn').click();
  const extractDialog = page.getByRole('dialog', { name: '페이지 추출' });
  await expect(extractDialog).toBeVisible();
  await expect(extractDialog).toContainText('전체 2쪽');
  await extractDialog.getByRole('button', { name: '취소' }).click();
  await expect(extractDialog).toBeHidden();
  expect(errors).toEqual([]);
});

test('supports RichDoc status bar stats, header/footer editing, and hyperlink popover in original layout', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/');
  await page.getByRole('button', { name: /Word 문서/i }).click();

  await expect(page.getByTestId('rich-status-bar')).toContainText('공백 포함');
  await expect(page.getByTestId('rich-status-bar')).toContainText('공백 제외');
  await expect(page.getByTestId('rich-status-bar')).toContainText('원본 양식');

  await page.getByTestId('rich-hf-toggle').click();
  const hfPopover = page.getByTestId('rich-hf-popover');
  await expect(hfPopover).toBeVisible();
  await hfPopover.getByLabel('문서 머리글').fill('테스트 머리글');
  await expect(hfPopover.getByLabel('문서 머리글')).toHaveValue('테스트 머리글');

  await page.getByTestId('rich-link-btn').click();
  const popover = page.getByTestId('rich-link-popover');
  await expect(popover).toBeVisible();
  await popover.locator('input').fill('example.com/guide');
  await popover.getByRole('button', { name: '적용' }).click();
  await expect(popover).toBeHidden();
  await expect(page.locator('.rich-editor-content a[href="https://example.com/guide"]')).toBeAttached();

  expect(errors).toEqual([]);
});

test('supports Spreadsheet full-column selection and drag fill handle', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/');
  await page.getByRole('button', { name: /스프레드시트/i }).click();
  await page.getByTestId('xlsx-mode-edit').click();

  await page.locator('thead th', { hasText: /^B$/ }).click();
  await expect(page.getByText(/^B1:B\d+$/)).toBeVisible();

  await page.locator('td[data-row="0"][data-col="1"]').click();
  await expect(page.getByTestId('sheet-fill-handle')).toBeVisible();

  expect(errors).toEqual([]);
});

test('supports Presentation table row editing and arrow-key element nudge', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/');
  await page.getByRole('button', { name: /프레젠테이션/i }).click();
  await page.getByTestId('pptx-mode-edit').click();

  await page.getByTitle('표 추가').click();
  const tableEl = page.getByTestId('slide-element').last();
  await expect(tableEl.locator('tr')).toHaveCount(3);

  await page.getByTestId('pptx-table-add-row').click();
  await expect(tableEl.locator('tr')).toHaveCount(4);

  const leftBefore = await tableEl.evaluate((el) => parseFloat((el as HTMLElement).style.left));
  await page.keyboard.press('ArrowRight');
  const leftAfter = await tableEl.evaluate((el) => parseFloat((el as HTMLElement).style.left));
  expect(leftAfter).toBeGreaterThan(leftBefore);

  expect(errors).toEqual([]);
});

test('renders PdfEditor sidebar page thumbnails and annotation resize handle', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/');
  await page.getByRole('button', { name: /PDF 문서/i }).click();

  await expect(page.getByTestId('pdf-thumb-canvas').first()).toBeVisible();

  await page.getByTestId('pdf-signature-btn').click();
  const sigDialog = page.getByRole('dialog', { name: '서명 및 도장 삽입' });
  const sigCanvas = sigDialog.locator('canvas');
  const box = await sigCanvas.boundingBox();
  if (!box) throw new Error('Signature canvas bounding box missing');
  await page.mouse.move(box.x + 20, box.y + 20);
  await page.mouse.down();
  await page.mouse.move(box.x + 120, box.y + 60);
  await page.mouse.up();
  await sigDialog.getByRole('button', { name: '서명 삽입' }).click();

  await expect(page.getByTestId('pdf-annot-resize-handle')).toBeVisible();

  expect(errors).toEqual([]);
});

test('supports mobile viewport quick-action bar without horizontal overflow', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');

  const hasOverflow = await page.evaluate(
    () => document.documentElement.scrollWidth > document.documentElement.clientWidth,
  );
  expect(hasOverflow).toBe(false);

  const home = page.getByTestId('mobile-document-home');
  await expect(home.getByRole('heading', { name: '최근 문서' })).toBeVisible();
  await expect(home.getByRole('button', { name: 'Word 문서' })).not.toBeVisible();
  await home.getByText('샘플 문서 열기').click();
  await home.getByRole('button', { name: 'Word 문서' }).click();

  const bottomBar = page.getByTestId('mobile-bottom-bar');
  await expect(bottomBar).toBeVisible();

  for (const trigger of [
    page.getByRole('button', { name: '문서 목록 열기' }),
    bottomBar.getByRole('button', { name: '더 보기' }),
  ]) {
    await trigger.click();
    const drawer = page.locator('aside').filter({ has: page.getByTestId('convert-menu-btn') });
    await drawer.getByRole('button', { name: '변환', exact: true }).click();
    const menu = drawer.getByTestId('convert-menu-popover');
    await expect(menu).toBeInViewport({ ratio: 1 });
    await page.keyboard.press('Escape');
    await expect(menu).toBeHidden();
    await drawer.getByRole('button', { name: '사이드바 닫기' }).click();
  }

  await bottomBar.getByRole('button', { name: '인쇄/PDF' }).click();
  const printDialog = page.getByRole('dialog', { name: '인쇄 미리보기 및 설정' });
  await expect(printDialog).toBeVisible();
  await printDialog.getByRole('button', { name: '닫기' }).first().click();
  await expect(printDialog).toBeHidden();

  await bottomBar.getByRole('button', { name: '검색' }).click();
  const findDialog = page.getByRole('dialog', { name: '문서 내 찾기' });
  await expect(findDialog).toBeVisible();
  await findDialog.getByRole('button', { name: '검색 닫기' }).click();
  await expect(findDialog).toBeHidden();

  expect(errors).toEqual([]);
});

test('renders Hangul HWPX original layout via @rhwp/core, edits live on original layout, prints SVG, and fits mobile viewport', async ({
  page,
}) => {
  const errors = await waitForOpenDocsReady(page);
  await page.evaluate(async () => {
    await (window as unknown as { __OPENDOCS_AGENT__: { openSample: (k: string) => Promise<void> } }).__OPENDOCS_AGENT__.openSample('hwpx');
  });

  const layoutPage = page.getByTestId('hangul-layout-page').first();
  await expect(layoutPage).toBeVisible();
  const svgText = layoutPage.locator('svg text').first();
  await expect(svgText).toBeVisible();
  const box = await layoutPage.boundingBox();
  expect(box).not.toBeNull();
  expect(box!.width).toBeGreaterThan(200);
  expect(box!.height).toBeGreaterThan(200);

  // Edit directly on the Hangul original layout overlay without switching modes
  const paraHit = layoutPage.locator('[role="textbox"][aria-label*="문단"]').first();
  await expect(paraHit).toBeVisible({ timeout: 10_000 });
  await paraHit.click();
  const liveEditor = layoutPage.getByTestId('layout-live-editor');
  await expect(liveEditor).toBeVisible();
  await page.keyboard.press('End');
  await page.keyboard.type(' 레이아웃 확인');

  await expect(page.getByTestId('hangul-engine-badge')).toContainText('편집 미리보기');
  await expect(page.getByTestId('hangul-layout-page').first().locator('svg text').first()).toBeVisible();

  // Print preview should embed rendered @rhwp/core SVG pages
  await page.getByTestId('print-modal-btn').click();
  const printModal = page.getByTestId('print-modal');
  await expect(printModal).toBeVisible();
  const printIframe = printModal.locator('iframe[title="인쇄 미리보기"]');
  await expect(printIframe).toHaveAttribute('srcdoc', /<svg\b/);
  await printModal.getByRole('button', { name: '인쇄 창 닫기' }).click();
  await expect(printModal).toBeHidden();

  // Check mobile viewport (390x844) fit without horizontal overflow
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(layoutPage).toBeVisible();
  const hasOverflow = await page.evaluate(
    () => document.documentElement.scrollWidth > document.documentElement.clientWidth,
  );
  expect(hasOverflow).toBe(false);

  expect(errors).toEqual([]);
});
