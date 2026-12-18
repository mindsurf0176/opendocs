import { expect, test } from '@playwright/test';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';

async function buildLargeMultiPagePdf(pageCount: number): Promise<Buffer> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  for (let i = 1; i <= pageCount; i++) {
    const p = doc.addPage([595, 842]);
    p.drawRectangle({ x: 40, y: 740, width: 515, height: 60 });
    p.drawText(`OpenDocs Memory Cycle Benchmark Page ${i} of ${pageCount}`, { x: 56, y: 765, size: 16, font });
    for (let row = 0; row < 12; row++) {
      p.drawText(`Row ${row + 1}: Sample dense PDF content on page ${i}`, { x: 56, y: 700 - row * 36, size: 11, font });
    }
    if (i === pageCount) {
      p.drawText('FINAL_MEMORY_MARKER_99', { x: 56, y: 120, size: 18, font });
    }
  }
  return Buffer.from(await doc.save());
}

test('5 consecutive open-search-close cycles recover memory without unbounded leak (Chromium)', async ({ page }, testInfo) => {
  test.skip(testInfo.project.name === 'webkit', 'CDP HeapProfiler is Chromium-only');
  test.setTimeout(90_000);

  const pdfBuffer = await buildLargeMultiPagePdf(40);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('HeapProfiler.enable');
  await cdp.send('Performance.enable');

  const measureHeap = async () => {
    await cdp.send('HeapProfiler.collectGarbage');
    await page.waitForTimeout(250);
    await cdp.send('HeapProfiler.collectGarbage');
    const { metrics } = await cdp.send('Performance.getMetrics');
    const byName = Object.fromEntries(metrics.map((m) => [m.name, m.value]));
    return {
      jsHeapUsedMiB: Number(((byName.JSHeapUsedSize ?? 0) / (1024 * 1024)).toFixed(2)),
      jsHeapTotalMiB: Number(((byName.JSHeapTotalSize ?? 0) / (1024 * 1024)).toFixed(2)),
      nodes: byName.Nodes ?? 0,
      listeners: byName.JSEventListeners ?? 0,
    };
  };

  await page.addInitScript(() => {
    localStorage.setItem('opendocs.recentPreferences', JSON.stringify({ hidden: true, days: 0 }));
  });
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
  const baseline = await measureHeap();

  const cycleMetrics: Array<{
    cycle: number;
    afterSearch: Awaited<ReturnType<typeof measureHeap>>;
    afterClose: Awaited<ReturnType<typeof measureHeap>>;
  }> = [];

  for (let cycle = 1; cycle <= 5; cycle++) {
    await page.evaluate((b64) => {
      const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      const file = new File([bin], 'cycle-bench.pdf', { type: 'application/pdf' });
      const dt = new DataTransfer();
      dt.items.add(file);
      document.querySelector('div[class*="h-full"]')?.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true }));
    }, pdfBuffer.toString('base64'));

    const findBtn = page.getByRole('button', { name: '본문 검색' });
    await expect(findBtn).toBeVisible({ timeout: 10_000 });
    await findBtn.click();
    await page.getByPlaceholder('문서 내 검색…').fill('FINAL_MEMORY_MARKER_99');
    await expect(page.getByRole('navigation', { name: '검색 결과' })).toContainText('40쪽', { timeout: 15_000 });

    const afterSearch = await measureHeap();
    await page.getByRole('button', { name: /cycle-bench\.pdf 닫기/ }).click();
    await expect(page.getByRole('button', { name: /cycle-bench\.pdf 닫기/ })).toHaveCount(0);
    await page.waitForTimeout(800);
    const afterClose = await measureHeap();

    cycleMetrics.push({ cycle, afterSearch, afterClose });
  }

  const outPath = process.env.OPENDOCS_MEMORY_OUT;
  if (outPath) {
    mkdirSync(dirname(outPath), { recursive: true });
    writeFileSync(
      outPath,
      JSON.stringify({ generatedAt: new Date().toISOString(), baseline, cycles: cycleMetrics }, null, 2),
    );
  }

  // Post-close heap, DOM nodes, and listeners from cycle 2 -> cycle 5 should stay bounded without monotonic growth
  const c2Close = cycleMetrics[1].afterClose.jsHeapUsedMiB;
  const c5Close = cycleMetrics[4].afterClose.jsHeapUsedMiB;
  expect(c5Close - c2Close).toBeLessThan(24);
  expect(cycleMetrics[4].afterClose.nodes - cycleMetrics[1].afterClose.nodes).toBeLessThan(60);
  expect(cycleMetrics[4].afterClose.listeners - cycleMetrics[1].afterClose.listeners).toBeLessThanOrEqual(4);
});
