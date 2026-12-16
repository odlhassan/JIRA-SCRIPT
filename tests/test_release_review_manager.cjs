const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const { once } = require('node:events');
const { copyFile, mkdir, mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const path = require('node:path');
const { createInterface } = require('node:readline');
const { chromium, devices } = require('playwright');
const { expect } = require('@playwright/test');

async function testManager(browser, {url, sid, video}) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 1000 } });
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', error => errors.push(error.message));
  await context.addCookies([{ name: 'epr_jira_session', value: sid, url }]);
  await page.goto(url + '/release-review/manage');
  const editor = page.locator('#editor');
  const title = editor.getByRole('heading', { level: 2 });
  const row = name => page.locator('#feature-list').getByRole('button', { name });
  const search = page.getByRole('searchbox', { name: 'Search features' });

  await expect(title).toHaveText('Edge Device Status');
  await expect(row(/Edge Device Status/)).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#result-count')).toHaveText('4 of 4 features');
  assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  if (process.env.RELEASE_MANAGER_SCREENSHOTS) {
    await page.screenshot({ path: path.join(process.env.RELEASE_MANAGER_SCREENSHOTS, 'release-manager-desktop.png'), fullPage: true });
  }

  await search.fill('connection edge');
  await expect(page.locator('#result-count')).toHaveText('1 of 4 features');
  await page.locator('#product-filter').selectOption('OmniChat');
  await expect(page.locator('#catalog-empty')).toHaveText('No features match these filters.');
  await expect(title).toHaveText('Edge Device Status');
  await page.getByRole('button', { name: 'Clear filters' }).click();
  await expect(page.locator('#result-count')).toHaveText('4 of 4 features');

  await editor.getByLabel('Brief', { exact: true }).fill('An unsigned draft edit');
  page.once('dialog', dialog => dialog.dismiss());
  await row(/Conversation History/).click();
  await expect(title).toHaveText('Edge Device Status');
  await expect(editor.getByText('Unsaved changes')).toBeVisible();
  page.once('dialog', dialog => dialog.accept());
  await row(/Conversation History/).click();
  await expect(title).toHaveText('Conversation History');
  await expect(title).toBeFocused();

  await page.getByRole('button', { name: 'Add feature' }).click();
  await expect(editor.getByRole('combobox', { name: /Publication/ })).toHaveValue('draft');
  await expect(editor.getByRole('button', { name: 'Video', exact: true })).toBeHidden();
  await editor.getByLabel('Title', { exact: true }).fill('Mobile release draft');
  await editor.getByLabel('Brief', { exact: true }).fill('Check if the demo can be published.');
  await editor.getByLabel('IPP meeting date').fill('2027-01-05');
  await editor.getByLabel('Release date', { exact: true }).fill('2026-12-10');
  await editor.locator('select[name="product"]').selectOption('OmniChat');
  await editor.getByLabel('Reported dates').fill('2026-10-09 to 2026-10-07');
  const save = editor.getByRole('button', { name: 'Save feature' });
  await save.click();
  await expect(editor.locator('#edit-status')).toHaveAttribute('data-error', '');
  await expect(editor.getByLabel('Title', { exact: true })).toHaveValue('Mobile release draft');
  await editor.getByLabel('Reported dates').fill('2026-10-07 to 2026-10-09');
  await save.click();
  await expect(title).toHaveText('Mobile release draft');
  await expect(editor.getByLabel('Release date', { exact: true })).toHaveValue('2026-12-10');
  await expect(editor.getByText('Feature saved.')).toBeVisible();
  await expect(page.locator('#total-count')).toHaveText('5');
  await page.locator('#visibility-filter').selectOption('draft');
  await expect(row(/Mobile release draft/)).toBeVisible();
  await editor.getByRole('combobox', { name: /Publication/ }).selectOption('published');
  await save.click();
  await expect(page.locator('#published-count')).toHaveText('5');
  await expect(page.locator('#catalog-empty')).toBeVisible();
  await page.getByRole('button', { name: 'Clear filters' }).click();

  await editor.getByRole('button', { name: 'Video', exact: true }).click();
  await expect(editor.getByText('No recording attached')).toBeVisible();
  await editor.getByLabel('Choose an MP4').setInputFiles(video);
  const attach = editor.getByRole('button', { name: 'Attach video' });
  await expect(attach).toBeEnabled();
  await editor.getByRole('button', { name: 'Clear selected file' }).click();
  await expect(attach).toBeDisabled();
  await editor.getByLabel('Choose an MP4').setInputFiles(video);
  await expect(attach).toBeEnabled();
  await attach.click();
  await expect(editor.getByText('Video attached.', { exact: true })).toBeVisible();
  await expect(editor.locator('#active-video')).toBeVisible();
  assert.ok(await editor.locator('#active-video').evaluate(async video => {
    video.muted = true;
    await video.play();
    video.pause();
    return video.duration > 0;
  }));
  const datedViewer = await context.newPage();
  try {
    await datedViewer.addInitScript(() => {
      Object.defineProperty(navigator, 'clipboard', {
        value: {writeText: async value => {
          if (window.rejectVideoCopy) throw new Error('Clipboard blocked');
          window.copiedVideoUrl = value;
        }},
      });
    });
    await datedViewer.goto(url + '/product-releases/omnichat/2026-12-10');
    const datedVideo = datedViewer.getByLabel('Mobile release draft video');
    await expect(datedVideo).toBeVisible();
    const directVideoUrl = await datedVideo.evaluate(video => video.src);
    const copyVideo = datedViewer.getByRole('button', {name: 'Copy video link', exact: true});
    await copyVideo.click();
    await expect(datedViewer.getByText('Video link copied.')).toBeVisible();
    assert.equal(await datedViewer.evaluate(() => window.copiedVideoUrl), directVideoUrl);
    await datedViewer.evaluate(() => { window.rejectVideoCopy = true; });
    await copyVideo.click();
    const manualCopy = datedViewer.getByLabel('Video link');
    await expect(manualCopy).toBeFocused();
    await expect(manualCopy).toHaveValue(directVideoUrl);
    assert.ok(await manualCopy.evaluate(input => input.selectionStart === 0 && input.selectionEnd === input.value.length));
    assert.ok(await datedVideo.evaluate(async video => {
      video.muted = true;
      await video.play();
      video.pause();
      return video.duration > 0;
    }));
  } finally {
    await datedViewer.close();
  }
  await page.locator('#ipp-filter').selectOption('2027-01-05');
  await expect(page.locator('.catalog-row')).toHaveCount(1);
  await page.locator('#ipp-filter').selectOption('');
  const guest = await browser.newPage();
  await guest.goto(url + '/release-review');
  await expect(guest.locator('#meeting-title')).toHaveText('5 January 2027');
  await expect(guest.locator('#total')).toHaveText('1');
  await expect(guest.locator('#film')).toContainText('Watch the first demo');
  await guest.locator('#film').click();
  await expect(guest.locator('video')).toHaveJSProperty('paused', false);
  await guest.locator('#close').click();
  await guest.locator('#all').click();
  await expect(guest.locator('.history-group')).toHaveCount(2);
  await guest.close();
  await page.locator('#video-filter').selectOption('with');
  await expect(page.locator('#result-count')).toHaveText('1 of 5 features');
  await expect(page.locator('#attached-count')).toHaveText('1');
  page.once('dialog', dialog => dialog.accept());
  await editor.getByRole('button', { name: 'Remove video' }).click();
  await expect(editor.getByText('Video removed.')).toBeVisible();
  await expect(page.locator('#attached-count')).toHaveText('0');
  await expect(page.locator('#catalog-empty')).toBeVisible();
  await page.getByRole('button', { name: 'Achievements film' }).click();
  await expect(title).toHaveText('Achievements film');
  await expect(editor.getByRole('heading', { name: 'Overview recording' })).toBeVisible();
  await editor.getByLabel('Choose an MP4').setInputFiles(video);
  await attach.click();
  await expect(editor.getByText('Video attached.', { exact: true })).toBeVisible();
  const overview = await browser.newPage();
  await overview.goto(url + '/release-review');
  await expect(overview.locator('#film')).toContainText('Watch the highlights');
  await expect(overview.locator('#film small')).toContainText('0:01');
  await expect(overview.locator('#present')).toBeHidden();
  await overview.locator('#film').click();
  await expect(overview.locator('video')).toHaveAttribute('src', /media\/overview\//);
  await expect(overview.locator('video')).toHaveJSProperty('paused', false);
  await overview.close();
  await page.getByText('Upload managed recordings', { exact: true }).click();
  const folder = path.join(path.dirname(video), 'managed_folder');
  await mkdir(path.join(folder, 'OmniConnect'), { recursive: true });
  await copyFile(video, path.join(folder, 'OmniConnect', 'f2 - Change Data Capture.mp4'));
  await page.getByLabel('Managed folder', { exact: true }).setInputFiles(folder);
  await page.getByRole('button', { name: 'Upload recordings', exact: true }).click();
  await expect(page.locator('#batch-status')).toHaveText('1 of 1 recordings attached.');
  await expect(title).toHaveText('Achievements film');
  await expect(row(/Change Data Capture.*Video attached/)).toBeVisible();
  assert.deepEqual(errors, []);

  const mobile = await browser.newContext(devices['iPhone 13']);
  await mobile.addCookies([{ name: 'epr_jira_session', value: sid, url }]);
  const mobilePage = await mobile.newPage();
  await mobilePage.goto(url + '/release-review/manage');
  const mobileEditor = mobilePage.locator('#editor');
  const mobileCatalog = mobilePage.locator('#catalog');
  await expect(mobileCatalog).toBeVisible();
  await expect(mobileEditor).toBeHidden();
  await mobilePage.getByRole('searchbox').fill('Mobile release');
  const selected = mobileCatalog.getByRole('button', { name: /Mobile release draft/ });
  await selected.click();
  await expect(mobileEditor.getByRole('heading', { name: 'Mobile release draft' })).toBeFocused();
  await expect(mobileCatalog).toBeHidden();
  assert.ok(await mobilePage.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  if (process.env.RELEASE_MANAGER_SCREENSHOTS) {
    await mobilePage.screenshot({ path: path.join(process.env.RELEASE_MANAGER_SCREENSHOTS, 'release-manager-mobile.png'), fullPage: true });
  }
  await mobileEditor.getByRole('button', { name: 'Feature catalog' }).click();
  await expect(selected).toBeFocused();
  await expect(mobilePage.getByRole('searchbox')).toHaveValue('Mobile release');
  await expect(mobileEditor).toBeHidden();
  await mobile.close();
  await context.close();
}

async function testProductReleases(browser, {url, sid}) {
  const page = await browser.newPage();
  try {
    await page.context().addCookies([{ name: 'epr_jira_session', value: sid, url }]);
    await page.goto(url + '/product-releases/omniconnect');
    await expect(page).toHaveTitle('Product Releases');
    await expect(page.locator('#inventory-title')).toHaveText('OmniConnect');
    await expect(page.locator('#results article')).toHaveCount(2);
    const datedLinks = page.locator('#results').getByRole('link');
    await expect(datedLinks).toHaveText(['10 December 2026', '15 November 2026']);
    await datedLinks.first().click();
    await expect(page).toHaveURL(url + '/product-releases/omniconnect/2026-12-10');
    await expect(page.locator('#results article')).toHaveCount(1);
    await expect(page.locator('#results article')).toContainText('Edge Device Status');
    await page.getByRole('link', { name: 'All OmniConnect releases' }).click();
    await expect(page.locator('#results article')).toHaveCount(2);
    await page.getByRole('link', { name: /OmniDocs/ }).click();
    await expect(page).toHaveURL(url + '/product-releases/omnidocs');
    await expect(page.locator('#results article')).toHaveCount(1);
    await page.reload();
    await expect(page.locator('#inventory-title')).toHaveText('OmniDocs');
    await page.getByRole('button', { name: 'Clear filters' }).click();
    await expect(page).toHaveURL(url + '/product-releases/omnidocs');
    await expect(page.locator('#results article')).toHaveCount(1);
  } finally {
    await page.close();
  }
}

async function main() {
  const root = await mkdtemp(path.join(tmpdir(), 'epr-release-manager-'));
  const server = spawn(process.env.EPR_TEST_PYTHON || 'python', [
    '-u', path.join(__dirname, 'release_review_manager_fixture.py'), root,
  ], { stdio: ['ignore', 'pipe', 'inherit'] });
  const closed = new Promise(resolve => server.on('close', resolve));
  const lines = createInterface({ input: server.stdout });
  let browser;
  try {
    const [line] = await Promise.race([
      once(lines, 'line'),
      closed.then(code => { throw new Error('Release Review fixture exited with code ' + code); }),
    ]);
    browser = await chromium.launch({ channel: 'msedge' });
    const fixture = JSON.parse(line);
    const review = await browser.newPage();
    await review.goto(fixture.url + '/release-review');
    await expect(review.locator('#total')).toHaveText('4');
    await expect(review.locator('#products')).toHaveText('3');
    await expect(review.locator('#manage-review')).toBeHidden();
    const connect = review.locator('#bars .bar[data-product="OmniConnect"]');
    await expect(connect.locator('.current-count')).toHaveText('2');
    await expect(connect.locator('.earlier-count')).toHaveText('0');
    await connect.click();
    await expect(connect).toHaveAttribute('aria-pressed', 'true');
    await expect(review.locator('#highlights .row')).toHaveCount(2);
    await review.locator('#see').click();
    await expect(connect).toHaveAttribute('aria-pressed', 'false');
    await review.locator('#see').click();
    await expect(review.locator('#highlights .row')).toHaveCount(4);
    const management = await review.request.get(fixture.url + '/release-review/manage', { maxRedirects: 0 });
    expect(management.status()).toBe(302);
    await review.goto(fixture.url + '/release-review#history');
    await review.reload();
    await expect(review.getByRole('heading', { name: 'History and all features' })).toBeVisible();
    await expect(review.locator('#history-features')).toHaveText('4');
    await expect(review.locator('#history-demos')).toHaveText('0');
    await expect(review.locator('#history-products')).toHaveText('3');
    await expect(review.locator('[data-meeting="older"] .row')).toHaveCount(4);
    await review.close();
    await testProductReleases(browser, fixture);
    await testManager(browser, fixture);
    const deepLink = await browser.newPage({ viewport: { width: 390, height: 844 } });
    const showcase = await (await deepLink.request.get(fixture.url + '/api/release-review/showcase')).json();
    const item = showcase.features.find(feature => feature.video_url);
    assert.ok(item);
    await deepLink.goto(fixture.url + '/release-review#feature-' + item.id);
    const card = deepLink.getByRole('button', { name: new RegExp(item.title) });
    await expect(card).toBeVisible();
    await expect(deepLink.locator('#modal')).toBeHidden();
    assert.ok(await deepLink.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
    await card.click();
    await expect(deepLink.locator('#modal')).toBeVisible();
    await expect(deepLink).toHaveURL(new RegExp("#modal-" + item.id + "$"));
    await expect(deepLink.getByRole('button', {name: 'Copy modal link'})).toBeVisible();
    await deepLink.reload();
    await expect(deepLink.locator('#modal')).toBeVisible();
    await deepLink.keyboard.press('Escape');
    await expect(deepLink.locator('#modal')).toBeHidden();
    await expect(deepLink).toHaveURL(/release-review$/);
    await deepLink.close();
    console.log('Product Releases deep links and desktop and mobile Release Review manager workflows passed.');
  } finally {
    try {
      await browser?.close();
    } finally {
      server.kill();
      await closed;
      await rm(root, { recursive: true, force: true });
    }
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
