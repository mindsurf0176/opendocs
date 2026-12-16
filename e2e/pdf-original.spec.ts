import { test, expect } from '@playwright/test';
import { PDFDocument, rgb } from 'pdf-lib';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

for (const width of [1280, 390]) {
  test(
    'PDF edits the original content and checks the boundary at width ' + width,
    async ({ page }, info) => {
      await page.setViewportSize({ width, height: 820 });
      const doc = await PDFDocument.create();
      const sheet = doc.addPage([370, 460]);
      sheet.drawText('Old name', { size: 16, x: 25, y: 412 });
      sheet.drawText('Keep', { size: 16, x: 190, y: 412 });
      sheet.drawRectangle({ x: 20, y: 365, width: 90, height: 22, color: rgb(1, 0, 0) });
      const form = doc.getForm();
      form.createCheckBox('check').addToPage(sheet, { x: 25, y: 290, width: 14, height: 14 });
      form.createTextField('name').addToPage(sheet, { x: 24, y: 187, width: 151, height: 30 });
      await page.goto('/');
      await page.evaluate(() => {
        for (const method of ['showOpenFilePicker', 'showSaveFilePicker'])
          Object.defineProperty(window, method, { value: undefined });
      });
      const chooser = page.waitForEvent('filechooser');
      if (width < 640)
        await page.getByTestId('mobile-document-home').getByRole('button', { name: '파일 열기' }).click();
      else
        await page
          .getByTitle(/파일 열기/)
          .first()
          .click();
      await (
        await chooser
      ).setFiles({ name: 'form.pdf', mimeType: 'application/pdf', buffer: Buffer.from(await doc.save()) });
      await expect(page.getByTestId('layout-lock')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.getByTitle('빈 페이지 삽입')).toBeDisabled();
      await page.getByTestId('pdf-original-edit').click();
      const box = page.getByLabel('PDF 원본 값');
      const apply = page.getByRole('button', { name: '적용', exact: true });
      await expect(box).toHaveValue('Old name');
      await box.fill('A long line that will not fit');
      await apply.click();
      await expect(page.getByRole('alert').filter({ hasText: '벗어' })).toBeVisible();
      await box.fill('New name');
      await apply.click();
      await expect(apply).toBeDisabled();
      await expect(page.getByRole('alert')).toHaveCount(0);
      await page.getByLabel('PDF 원본 항목').selectOption({ index: 3 });
      await page.getByRole('checkbox', { name: '선택', exact: true }).check();
      await apply.click();
      await expect(apply).toBeDisabled();
      // Wait for the new PDF bytes to reach the canvas, including the check mark inside its border.
      await expect
        .poll(() =>
          page
            .locator('[data-pdf-page-id] canvas')
            .first()
            .evaluate((node) => {
              const c = node as HTMLCanvasElement;
              if (c.width !== 370) return 0;
              const data = c.getContext('2d')!.getImageData(28, 159, 9, 9).data;
              return Array.from(data).filter((v, i) => i % 4 === 0 && v < 130).length;
            }),
        )
        .toBeGreaterThan(0);
      await page.getByLabel('PDF 원본 항목').selectOption({ index: 4 });
      await expect(box).toHaveValue('');
      await box.fill('홍길동');
      await apply.click();
      await expect(apply).toBeDisabled();
      await expect(page.getByRole('alert')).toHaveCount(0);
      // Verify that the embedded appearance is actually painted inside the field.
      await expect.poll(() => page.locator('[data-pdf-page-id] canvas').first().evaluate(node => {
        const canvas = node as HTMLCanvasElement;
        const data = canvas.getContext('2d')!.getImageData(29, 247, 128, 22).data;
        return Array.from(data).filter((v, i) => i % 4 === 0 && v < 160).length;
      })).toBeGreaterThan(18);
      expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(width);
      if (process.env.OPENDOCS_QA_CAPTURES)
        await page.screenshot({ path: info.outputPath('pdf-original.png') });
      await page.getByRole('button', { name: '양식 비교', exact: true }).click();
      const comparison = page.getByTestId('layout-comparison');
      await expect(comparison).toContainText('픽셀이 다릅니다');
      await page.screenshot({path: info.outputPath('pdf-changes.png')});
      await comparison.getByRole('button', { name: '다음 차이 영역' }).click();
      await expect(comparison).toContainText('차이 영역 2 /');
      await expect(comparison.getByRole('button', { name: '쪽 맞춤' })).toBeVisible();
      await comparison.getByRole('button', {name:'이전 차이 영역'}).click();
      await expect(comparison).toContainText('차이 영역 1 /');
      await comparison.getByRole('button', { name: '비교 닫기' }).click();
      // The default print path must retain both the editable form and its non-A4 page.
      await page.keyboard.press('Control+p');
      const modal = page.getByTestId('print-modal');
      await expect(modal.getByLabel('인쇄 기준')).toHaveValue('layout');
      const printed = page.waitForEvent('download');
      await modal.getByTestId('print-save-pdf-btn').click();
      const preview = await PDFDocument.load(await readFile((await (await printed).path())!));
      expect(preview.getPage(0).getSize()).toEqual({ width: 370, height: 460 });
      expect(preview.getForm().getCheckBox('check').isChecked()).toBe(true);
      expect(preview.getForm().getTextField('name').getText()).toBe('홍길동');
      await modal.getByRole('button', { name: '인쇄 창 닫기' }).click();
      const download = page.waitForEvent('download');
      if (width < 640) await page.getByTestId('mobile-bottom-bar').getByTitle('다른 이름으로 저장').click();
      else await page.getByRole('button', { name: '다른 이름으로 저장', exact: true }).first().click();
      const bytes = await readFile((await (await download).path())!);
      const output = await PDFDocument.load(bytes);
      expect(output.getForm().getCheckBox('check').isChecked()).toBe(true);
      expect(output.getForm().getTextField('name').getText()).toBe('홍길동');
      const standardFontDataUrl = createRequire(import.meta.url).resolve('pdfjs-dist/package.json')
        .replace(/package\.json$/, 'standard_fonts/');
      const pdf = await getDocument({ data: Uint8Array.from(bytes), standardFontDataUrl }).promise;
      try {
        const { items } = await (await pdf.getPage(1)).getTextContent();
        const words = items.map((i) => ('str' in i ? i.str : '')).join('');
        expect(words).toContain('New name');
        expect(words).toContain('Keep');
        expect(words).not.toContain('Old name');
      } finally {
        await pdf.destroy();
      }
    },
  );
}
