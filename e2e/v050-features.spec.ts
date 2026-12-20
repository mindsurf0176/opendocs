import { expect, test } from '@playwright/test';
import { PDFDocument, StandardFonts } from 'pdf-lib';

async function buildPiiPdf(): Promise<Buffer> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([595, 842]);
  page.drawText('OpenDocs Safe Header', { x: 60, y: 760, size: 16, font });
  page.drawText('RRN: 900101-1234567', { x: 60, y: 710, size: 14, font });
  page.drawText('Tel: 010-1234-5678', { x: 60, y: 670, size: 14, font });
  return Buffer.from(await doc.save());
}

test('0.5.0 workflows: Batch modal, Submission Helper non-blocking drawer, PDF PII redaction, and ViewState persistence', async ({ page }) => {
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));

  // 1. Batch Processing modal
  await page.getByTestId('welcome-batch-btn').click();
  const batchModal = page.getByTestId('batch-modal');
  await expect(batchModal).toBeVisible();
  await batchModal.getByRole('button', { name: 'PDF 일괄 압축' }).click();
  await expect(batchModal.getByRole('button', { name: /균형/ })).toBeVisible();
  await batchModal.getByRole('button', { name: '닫기', exact: true }).first().click();
  await expect(batchModal).toBeHidden();

  // 2. Non-blocking Submission Helper drawer stays open while clicking document
  await page.evaluate(() => Reflect.get(window, '__OPENDOCS_AGENT__').openSample('docx'));
  await expect(page.getByTestId('submission-check')).toBeVisible();
  await page.getByTestId('submission-check').click();
  const panel = page.getByTestId('submission-check-panel');
  await expect(panel).toBeVisible({ timeout: 15_000 });
  await panel.getByRole('button', { name: /빈칸/ }).click();
  // Panel remains non-blocking and open
  await expect(panel).toBeVisible();
  await panel.getByRole('button', { name: '닫기' }).click();
  await expect(panel).toBeHidden();

  // 3. View state persisted for Markdown editor
  await page.evaluate(() => Reflect.get(window, '__OPENDOCS_AGENT__').openSample('markdown'));
  await page.getByRole('button', { name: '편집', exact: true }).click();
  const storedStates = await page.evaluate(() => localStorage.getItem('opendocs.docViewState.v1') ?? '');
  expect(storedStates).toContain('"viewMode":"edit"');

  // 4. PDF PII detection & permanent redaction in UI
  const pdfBuf = await buildPiiPdf();
  const input = page.locator('input[type="file"]').first();
  if (await input.count()) {
    await input.setInputFiles({ name: 'pii-sample.pdf', mimeType: 'application/pdf', buffer: pdfBuf });
  } else {
    // Open via Drop event when file input is dynamically created by picker
    await page.evaluate((b64) => {
      const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      const file = new File([bin], 'pii-sample.pdf', { type: 'application/pdf' });
      const dt = new DataTransfer();
      dt.items.add(file);
      document.querySelector('div[class*="h-full"]')?.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true }));
    }, pdfBuf.toString('base64'));
  }

  await expect(page.getByTestId('pdf-redact-toggle')).toBeVisible({ timeout: 10_000 });
  await page.getByTestId('pdf-redact-toggle').click();
  const redactPanel = page.getByTestId('pdf-redaction-panel');
  await expect(redactPanel).toBeVisible();
  await redactPanel.getByTestId('pdf-redact-scan').click();
  await expect(redactPanel).toContainText('900101-1234567', { timeout: 10_000 });
  await page.getByRole('button', { name: '원본 고정' }).click();
  await redactPanel.getByTestId('pdf-redact-apply').click();
  await expect(redactPanel.getByTestId('pdf-redact-result')).toContainText('남은 개인정보 0건', { timeout: 15_000 });
});

test('phone header at 390x844 and 402x874 hides desktop batch button and keeps all visible controls inside viewport', async ({ page }) => {
  for (const viewport of [
    { width: 390, height: 844 },
    { width: 402, height: 874 },
  ]) {
    await page.setViewportSize(viewport);
    await page.goto('/');
    await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
    await page.evaluate(() => Reflect.get(window, '__OPENDOCS_AGENT__').openSample('xlsx'));
    await expect(page.getByRole('button', { name: /저장/ })).toBeVisible({ timeout: 10_000 });
    await expect(page.getByTestId('header-batch-btn')).not.toBeVisible();
    const metrics = await page.evaluate(() => {
      const header = document.querySelector('header');
      if (!header) return null;
      const hRect = header.getBoundingClientRect();
      const overflowing = Array.from(header.querySelectorAll('button'))
        .filter((btn) => {
          const s = getComputedStyle(btn);
          const r = btn.getBoundingClientRect();
          return s.display !== 'none' && s.visibility !== 'hidden' && r.width > 0 && r.height > 0;
        })
        .map((btn) => ({
          label: btn.getAttribute('aria-label') || btn.textContent?.trim() || '',
          right: Math.round(btn.getBoundingClientRect().right),
          left: Math.round(btn.getBoundingClientRect().left),
        }))
        .filter((b) => b.right > Math.ceil(window.innerWidth) || b.left < 0);
      return {
        scrollWidth: header.scrollWidth,
        clientWidth: header.clientWidth,
        headerRight: Math.round(hRect.right),
        viewportWidth: window.innerWidth,
        overflowing,
      };
    });
    expect(metrics).not.toBeNull();
    expect(metrics!.scrollWidth).toBeLessThanOrEqual(metrics!.clientWidth);
    expect(metrics!.overflowing).toEqual([]);
  }
});
