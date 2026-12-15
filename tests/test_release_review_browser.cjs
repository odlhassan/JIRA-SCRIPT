const assert = require('node:assert/strict');
const { chromium } = require('playwright');
const url = process.env.EPR_RELEASE_REVIEW_URL || 'http://127.0.0.1:3127/release-review';

async function play(page, button) {
  const range = page.waitForResponse(response =>
    response.url().includes('/media/') && response.status() === 206);
  await page.click(button);
  assert.match((await range).headers()['content-type'], /^video\/mp4/);
  await page.waitForFunction(() => document.querySelector('video').currentTime > 0);
  await page.locator('video').evaluate(video => { video.currentTime = Math.min(5, video.duration / 2); });
  await page.waitForFunction(() => !document.querySelector('video').seeking);
  await page.click('#close');
}

async function verify(browser, width) {
  const page = await browser.newPage({viewport: {width, height: 900}});
  const errors = [];
  page.on('pageerror', error => errors.push(error.message));
  const inventory = page.waitForResponse(response => response.url().endsWith('/api/release-review/showcase'));
  await page.goto(url);
  const data = await (await inventory).json();
  await page.waitForSelector('#bars .bar');
  const latest = data.features.map(row => row.ipp_meeting_date).filter(Boolean).sort().pop();
  const current = data.features.filter(row => !latest || row.ipp_meeting_date === latest);
  assert.equal(await page.innerText('#total'), String(current.length));
  assert.equal(await page.innerText('#demos'), String(current.filter(row => row.video_url).length));
  assert.equal(await page.isVisible('#manage-review'), false);
  assert.ok(await page.evaluate(() => document.body.scrollWidth <= innerWidth));
  if (current.some(row => row.video_url)) await play(page, '#present');
  await page.click('#all');
  assert.equal(await page.locator('#list .row').count(), data.features.length);
  if (data.overview_url) await play(page, '#history-film');
  for (const key of new Set(data.features.map(row => row.ipp_meeting_date || 'older'))) {
    await page.selectOption('#meeting', key);
    const group = data.features.filter(row => (row.ipp_meeting_date || 'older') === key);
    assert.equal(await page.locator('#list .row').count(), group.length);
    console.log(width, key, group.length, 'features', group.filter(row => row.video_url).length, 'demos');
  }
  await page.click('#reset');
  assert.equal(await page.locator('#list .row').count(), data.features.length);
  assert.deepEqual(errors, []);
  await page.close();
}

(async () => {
  const browser = await chromium.launch({channel: 'msedge'});
  try {
    await verify(browser, 1440);
    await verify(browser, 390);
  } finally {
    await browser.close();
  }
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
