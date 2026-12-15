const assert = require('node:assert/strict');
const { chromium } = require('playwright');

const feature = process.env.EPR_RELEASE_REVIEW_FILTER_FEATURE;
const demoCount = Number(process.env.EPR_RELEASE_REVIEW_EXPECTED_DEMOS || 0);
const seekTitles = (process.env.EPR_RELEASE_REVIEW_SEEK_TITLES || '').split('|').filter(Boolean);
const url = process.env.EPR_RELEASE_REVIEW_URL || 'http://127.0.0.1:3127/release-review';

async function openReview(page) {
  await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 10000 });
  await page.locator('#summary').filter({ hasText: '79 of 79 features' }).waitFor({ timeout: 10000 });
}

async function playAndSeek(page, time) {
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
    const demos = desktop.locator('article.demo-card');
    assert.equal(await demos.count(), demoCount);
    assert.ok(await demos.evaluateAll(cards => cards.every(card => card.firstElementChild.tagName === 'VIDEO')));
    const sources = await demos.locator('video').evaluateAll(videos => videos.map(video => video.src));
    for (let offset = 0; offset < sources.length; offset += 6) {
      const playable = await desktop.evaluate(batch => Promise.all(batch.map(src => new Promise(resolve => {
        const video = document.createElement('video');
        const complete = ok => {
          clearTimeout(timer);
          video.removeAttribute('src');
          video.load();
          resolve(ok);
        };
        const timer = setTimeout(() => complete(false), 10000);
        video.addEventListener('loadedmetadata', () => complete(video.duration > 0), { once: true });
        video.addEventListener('error', () => complete(false), { once: true });
        video.preload = 'metadata';
        video.src = src;
      }))), sources.slice(offset, offset + 6));
      assert.ok(playable.every(Boolean), 'Each listed demo should open as an MP4 in the browser');
    }
    for (const title of seekTitles) {
      const player = demos.filter({ has: desktop.getByRole('heading', { name: title, exact: true }) }).locator('video');
      const position = await player.evaluate(video => new Promise((resolve, reject) => {
        const timeout = setTimeout(() => reject(new Error('Feature video seek timed out')), 12000);
        video.muted = true;
        video.play().then(() => {
          video.addEventListener('seeked', () => {
            clearTimeout(timeout);
            video.pause();
            resolve(video.currentTime);
          }, { once: true });
          video.currentTime = Math.min(75, video.duration / 2);
        }, reject);
      }));
      assert.ok(position > 0);
    }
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
    console.log(`Desktop and mobile review passed with overview playback, 79 cards, ${demoCount} feature videos, and timeline filters.`);
  } finally {
    await browser.close();
  }
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});

async function playAndSeekAfterLoad(page, time) {
  const response = page.waitForResponse(reply =>
    /\/api\/release-review\/(?:showcase\/)?media\//.test(reply.url()) && reply.status() === 206,
  { timeout: 15000 });
  await Promise.all([
    openReview(page).then(() => playAndSeek(page, time)),
    response.then(response => {
      const headers = response.headers();
      assert.match(headers['content-type'], /^video\/mp4/);
      assert.match(headers['content-range'], /^bytes \d+-\d+\/\d+$/);
    }),
  ]);
}
