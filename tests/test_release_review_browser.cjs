const assert = require('node:assert/strict');
const { chromium } = require('playwright');

const feature = process.env.EPR_RELEASE_REVIEW_FILTER_FEATURE;
const url = process.env.EPR_RELEASE_REVIEW_URL || 'http://127.0.0.1:3127/release-review';

async function openReview(page) {
  await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 10000 });
  await page.locator('#summary').filter({ hasText: '79 of 79 features' }).waitFor({ timeout: 10000 });
}

async function playAndSeek(page, time) {
  const response = page.waitForResponse(reply =>
    reply.url().includes('/api/release-review/media/') && reply.status() === 206,
  { timeout: 15000 });
  const player = page.locator('#overview-video');
  await player.evaluate((video, target) => new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('Overview playback timed out')), 12000);
    video.muted = true;
    video.play().then(() => {
      video.addEventListener('seeked', () => {
        clearTimeout(timer);
        video.pause();
        resolve();
      }, { once: true });
      video.currentTime = target;
    }, reject);
  }), time);
  const headers = (await response).headers();
  assert.match(headers['content-type'], /^video\/mp4/);
  assert.match(headers['content-range'], /^bytes \d+-\d+\/\d+$/);
  const state = await player.evaluate(video => [video.duration, video.currentTime, video.playsInline]);
  assert.ok(state[0] > 115 && state[0] < 117);
  assert.ok(state[1] >= time);
  assert.equal(state[2], true);
}

(async () => {
  const browser = await chromium.launch({ channel: 'msedge' });
  try {
    const desktop = await browser.newPage();
    const errors = [];
    desktop.on('pageerror', error => errors.push(error.message));
    await playAndSeekAfterLoad(desktop, 70);
    assert.equal(await desktop.locator('#results article').count(), 79);
    if (feature) {
      await desktop.locator('#search').fill(feature);
      for (const month of ['Oct 2026', 'Nov 2026']) {
        await desktop.getByRole('button', { name: month }).click();
        assert.equal(await desktop.getByRole('heading', { name: feature, exact: true }).count(), 1);
      }
    }
    await desktop.getByRole('button', { name: 'Clear filters' }).click();
    assert.equal(await desktop.locator('#results article').count(), 79);
    assert.deepEqual(errors, []);

    const mobile = await browser.newPage({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
    await playAndSeekAfterLoad(mobile, 30);
    assert.ok(await mobile.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
    assert.ok(await mobile.getByRole('heading', { name: 'More features' }).isVisible());
    console.log('Desktop and mobile review passed with overview playback, seeking, 79 cards, and timeline filters.');
  } finally {
    await browser.close();
  }
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});

async function playAndSeekAfterLoad(page, time) {
  // Register the media observer before the metadata request can begin.
  await Promise.all([openReview(page), playAndSeek(page, time)]);
}
