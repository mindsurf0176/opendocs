import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';

test('a window leaving the foreground checkpoints the active edit before the timer', async ({ page }) => {
  await openWord(page);
  await page.locator('[data-source-id]').first().click();
  const editor = page.getByTestId('layout-live-editor');
  await expect(editor).toHaveText('2026년 4분기 프로젝트 보고서');
  await page.clock.install();
  await page.clock.pauseAt(new Date(Date.now() + 2000));
  await editor.fill('전환 직전 입력');
  await page.evaluate(() => window.dispatchEvent(new Event('blur')));
  await expect.poll(() => title(page)).toContain('전환 직전 입력');
  await expect(page.getByText('임시 저장됨')).toBeVisible();
});

test('typing continuously checkpoints before input stops', async ({ page }) => {
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
  await page.evaluate(() => Reflect.get(window, '__OPENDOCS_AGENT__').openSample('markdown'));
  await page.clock.install();
  await page.clock.pauseAt(new Date(Date.now() + 2000));
  for (let i = 1; i <= 6; i++) {
    await page.evaluate(i => Reflect.get(window, '__OPENDOCS_AGENT__').applyOps([
      { op: 'replace_text', find: i === 1 ? 'OpenDocs 제품 기획안' : 'edit-' + (i - 1), replace: 'edit-' + i },
    ]), i);
    await expect(page.locator('.cm-content')).toContainText('edit-' + i);
    await page.clock.runFor(250);
  }
  await expect(page.getByText('임시 저장됨')).toBeVisible();
});

async function openWord(page: Page) {
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
  for (const kind of ['text', 'docx']) {
    await page.evaluate(k => Reflect.get(window, '__OPENDOCS_AGENT__').openSample(k), kind);
  }
  await page.locator('[data-source-id]').first().waitFor();
}

async function editTitle(page: Page) {
  await page.locator('[data-source-id]').first().click();
  const editor = page.getByTestId('layout-live-editor');
  await expect(editor).toHaveText('2026년 4분기 프로젝트 보고서');
  await editor.fill('2026년 3분기 프로젝트 보고서');
  await page.getByRole('img', { name: /원본 1쪽/ }).click({ position: { x: 30, y: 255 }, force: true });
  await expect(page.getByTitle('저장되지 않은 변경사항').first()).toBeAttached();
}

async function title(page: Page) {
  const bytes = await page.evaluate(() => new Promise<number[]>((resolve, reject) => {
    const request = indexedDB.open('opendocs_workspace_v1');
    request.onerror = () => reject(request.error);
    request.onsuccess = () => {
      const db = request.result;
      const rows = db.transaction('documents').objectStore('documents').getAll();
      rows.onsuccess = () => resolve([...rows.result.find(r => r.format === 'docx').bytes]);
      rows.onerror = () => reject(rows.error);
      db.close();
    };
  }));
  return (await JSZip.loadAsync(Uint8Array.from(bytes))).file('word/document.xml')!.async('string');
}

for (const failure of ['quota', 'abort']) {
  test('an unsuccessful ' + failure + ' never claims a saved draft or destroys the previous file', async ({ page }) => {
    await openWord(page);
    await page.evaluate(mode => {
      const put = IDBObjectStore.prototype.put;
      IDBObjectStore.prototype.put = function (data, ...rest) {
        if (this.name === 'documents' && data.draft) {
          if (mode === 'quota') throw new DOMException('quota', 'QuotaExceededError');
          const req = put.call(this, data, ...rest);
          req.onsuccess = () => this.transaction.abort();
          return req;
        }
        return put.call(this, data, ...rest);
      };
      Object.assign(window, { restoreStorage: () => { IDBObjectStore.prototype.put = put; } });
    }, failure);
    await editTitle(page);
    await expect(page.getByTestId('draft-error')).toBeVisible();
    await expect(page.getByText('임시 저장됨')).toHaveCount(0);
    expect(await title(page)).toContain('4분기');
    await page.getByRole('navigation', { name: '열린 문서' }).getByRole('button', { name: /docx 닫기/ }).click();
    await expect(page.getByTestId('draft-error')).toBeVisible();
    await expect(page.getByTestId('rich-status-bar')).toBeAttached();
    await page.evaluate(() => Reflect.get(window, 'restoreStorage')());
    await page.getByRole('button', { name: '재시도' }).click();
    await expect(page.getByText('임시 저장됨')).toBeVisible();
    await expect(page.getByTestId('draft-error')).toHaveCount(0);
    expect(await title(page)).toContain('3분기');
  });
}

test('switching tabs flushes the right DOCX, reopening and restoring do not overwrite it', async ({ page }) => {
  await openWord(page);
  await editTitle(page);
  await page.evaluate(() => {
    const api = Reflect.get(window, '__OPENDOCS_AGENT__');
    api.selectTab(api.listTabs()[0].id);
  });
  await expect.poll(() => title(page)).toContain('3분기');
  await page.reload();
  const rec = page.getByRole('region', { name: '이 기기에 저장된 최근 문서' });
  await rec.getByRole('button', { name: /프로젝트-보고서.docx 복구/ }).click();
  const firstTarget = page.locator('[data-source-id]').first();
  await expect(firstTarget).toBeVisible();
  // The first actionable paragraph must already belong to the restored draft.
  expect(await firstTarget.getAttribute('data-source-id')).toBe('word/document.xml#0.0');
  await firstTarget.click();
  await expect(page.getByTestId('layout-live-editor')).toHaveText('2026년 3분기 프로젝트 보고서');
  await page.getByRole('button', { name: '홈 화면' }).click();
  await rec.getByRole('button', { name: /docx 이전 버전/ }).click();
  await page.getByRole('dialog').getByText('사본 열기').first().click();
  await page.locator('[data-source-id]').first().click();
  await expect(page.getByTestId('layout-live-editor')).toHaveText('2026년 4분기 프로젝트 보고서');
  await expect(page.getByRole('navigation').getByText('복원본-프로젝트-보고서.docx')).toBeVisible();
  expect(await title(page)).toContain('3분기');
});

test('switching UI language preserves the open Word edit and its recovered draft', async ({ page }) => {
  await openWord(page);
  const edited = '검토용 제목 OpenDocs';
  // Paragraphs can finish mapping in a different order while Word repaints.
  const heading = page.locator('[data-source-id="word/document.xml#0.0"]');
  const editor = page.getByTestId('layout-live-editor');
  await heading.click();
  await expect(editor).toHaveText('2026년 4분기 프로젝트 보고서');
  await editor.fill(edited);
  await page.getByRole('button', { name: '홈 화면' }).click();
  await page.getByRole('combobox', { name: '언어' }).selectOption('en');
  const recent = page.getByRole('region', { name: 'Recent documents on this device' });
  const recover = recent.getByRole('button', { name: /프로젝트-보고서\.docx Recover/ });
  await expect(recover).toBeVisible();
  await page.getByRole('navigation', { name: 'Open documents' }).getByText('프로젝트-보고서.docx').click();
  await heading.click();
  await expect(editor).toHaveText(edited);
  await page.reload();
  await expect(page.getByRole('combobox', { name: 'Language' })).toHaveValue('en');
  await recover.click();
  await heading.click();
  await expect(editor).toHaveText(edited);
});

test('recent list reads only catalog metadata and hiding names survives a restart', async ({ page }) => {
  await page.addInitScript(() => {
    const getAll = IDBObjectStore.prototype.getAll;
    IDBObjectStore.prototype.getAll = function (...args) {
      if (this.name === 'documents') throw new Error('bulk byte read');
      return getAll.apply(this, args);
    };
  });
  await openWord(page);
  await page.getByRole('button', { name: '홈 화면' }).click();
  await expect(page.getByRole('region').getByText('프로젝트-보고서.docx')).toBeVisible();
  await page.getByRole('button', { name: '최근 문서 설정' }).click();
  await page.getByRole('checkbox', { name: /최근 문서 숨기기/ }).check();
  await page.reload();
  await expect(page.getByText(/최근 문서 이름을 숨겼습니다/).filter({ visible: true })).toBeVisible();
  await expect(page.getByText('프로젝트-보고서.docx')).toHaveCount(0);
  await page.getByRole('button', { name: '최근 문서 설정' }).click();
  await page.getByRole('checkbox', { name: /최근 문서 숨기기/ }).uncheck();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('region').getByText('프로젝트-보고서.docx')).toBeVisible();
});

test('background checkpoints keep the original, bound history and protect drafts from expiration', async ({ page }) => {
  await page.goto('/');
  await page.waitForFunction(() => !!Reflect.get(window, '__OPENDOCS_AGENT__'));
  await page.evaluate(async () => {
    const api = Reflect.get(window, '__OPENDOCS_AGENT__');
    await api.openSample('text');
    await api.openSample('markdown');
  });
  const start = Date.now();
  for (let i = 1; i <= 7; i++) {
    await page.clock.setFixedTime(new Date(start + i * 65_000));
    await page.evaluate(n => {
      const api = Reflect.get(window, '__OPENDOCS_AGENT__');
      api.applyOps([{ op: 'replace_text', find: n === 1 ? 'OpenDocs 제품 기획안' : 'revision-' + (n - 1),
        replace: 'revision-' + n }]);
    }, i);
    await page.waitForFunction(n => Reflect.get(window, '__OPENDOCS_AGENT__').search('revision-' + n).length > 0, i);
    await page.evaluate(() => window.dispatchEvent(new Event('pagehide')));
    await expect(page.getByText('임시 저장됨')).toBeVisible();
  }
  await page.clock.setFixedTime(new Date(start + 10 * 86400000));
  await page.reload();
  const recent = page.getByRole('region', { name: '이 기기에 저장된 최근 문서' });
  await recent.getByRole('button', { name: /md 이전 버전/ }).click();
  await expect(page.getByRole('dialog').getByText('사본 열기')).toHaveCount(5);
  await expect(page.getByRole('dialog').getByText(/^저장본 ·/)).toHaveCount(1);
  await page.keyboard.press('Escape');
  await expect(recent.getByText(/\.txt$/)).toBeVisible();
  await recent.getByRole('button', { name: '최근 문서 설정' }).click();
  await page.getByRole('combobox', { name: /저장한 기록 보관 기간/ }).selectOption('7');
  await page.keyboard.press('Escape');
  await expect(recent.getByText(/\.txt$/)).toHaveCount(0);
  await expect(recent.getByText('복구')).toBeVisible();
  await recent.getByRole('button', { name: /md 최근 기록 삭제/ }).click();
  await page.getByRole('dialog').getByRole('button', { name: '기록 삭제' }).click();
  await expect(recent.getByText('복구')).toHaveCount(0);
  const counts = await page.evaluate(async () => {
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      const req = indexedDB.open('opendocs_workspace_v1');
      req.onerror = () => reject(req.error);
      req.onsuccess = () => resolve(req.result);
    });
    const stores = Array.from(db.objectStoreNames);
    const result = await Promise.all(stores.map(name => new Promise<number>((resolve, reject) => {
      const req = db.transaction(name).objectStore(name).count();
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    })));
    db.close();
    return result;
  });
  expect(counts).toEqual([0, 0, 0]);
});
