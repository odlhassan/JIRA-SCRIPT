const { chromium } = require(process.env.EPR_PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const { mkdir } = require('node:fs/promises');
const path = require('node:path');

const base = process.env.SURVEY_TEST_URL;
const artifactDirectory = process.env.SURVEY_TEST_ARTIFACTS;
const surveyPath = '/developer-workflow-survey.html';
const ownerPath = '/settings/developer-workflow-survey-results';
const api = '/api/admin/developer-workflow-survey/';

async function main() {
  const browser = await chromium.launch({ headless: true });
  const ctx = await browser.newContext({ viewport: { width: 1366, height: 900 } });
  const page = await ctx.newPage();
  const outbound = [];
  const errors = [];
  page.on('request', request => {
    if (!request.url().startsWith(base)) outbound.push(request.url());
  });
  page.on('pageerror', error => errors.push(error.message));

  const session = async letter => ctx.addCookies([{
    name: 'epr_jira_session', value: letter.repeat(64), url: base
  }]);
  const narrow = async () => {
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth > innerWidth), false);
  };
  async function screenshot(name) {
    if (!artifactDirectory) return;
    await mkdir(artifactDirectory, { recursive: true });
    await page.screenshot({ path: path.join(artifactDirectory, name + '.png'), animations: 'disabled' });
  }
  async function exportFile(name, extension) {
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('link', { name }).click()
    ]);
    assert.match(download.suggestedFilename(), new RegExp('\.' + extension + '$'));
    assert.equal(await download.failure(), null);
    if (artifactDirectory) {
      await download.saveAs(path.join(artifactDirectory, download.suggestedFilename()));
    }
  }

  try {
    await page.goto(base + surveyPath);
    assert(page.url().includes('/login'));
    await session('b');
    await page.goto(base + surveyPath);
    await page.waitForSelector('.question');
    assert.equal(await page.locator('.question').count(), 11);
    assert.equal(await page.locator('.survey-section').count(), 4);
    const hero = await page.locator('.hero').boundingBox();
    assert(hero && Math.abs(hero.x) < 1 && Math.abs(hero.width - 1366) < 2);
    assert.equal(await page.locator('#share-new-response').isChecked(), false);
    const submit = page.getByRole('button', { name: 'Submit response' });
    await submit.click();
    assert.match(await page.locator('#result').innerText(), /Please answer question 1/);
    for (const question of await page.locator('.question').all()) {
      await question.locator('input[type=checkbox]').first().check();
    }
    await submit.click();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('aggregate results only'));
    assert(await submit.isDisabled());
    await page.reload();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('already been recorded'));
    assert(await submit.isDisabled());

    await page.getByRole('button', { name: 'Review response sharing' }).click();
    const share = page.getByRole('button', { name: 'Share with survey owner' });
    await share.waitFor();
    assert(await share.isDisabled());
    assert.equal(await page.locator('#share-saved-response').isChecked(), false);
    await page.locator('#share-saved-response').check();
    await share.click();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('You shared your EPR display name'));
    await page.reload();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('You shared it'));

    const denied = await page.goto(base + ownerPath);
    assert.equal(denied.status(), 403);
    assert.match(await page.locator('body').innerText(), /Access restricted/);
    assert.equal((await page.request.get(base + api + 'dashboard')).status(), 403);

    await session('a');
    await page.goto(base + ownerPath);
    const summary = page.getByRole('tab', { name: 'Summary' });
    const individual = page.getByRole('tab', { name: 'Individual' });
    const experience = page.getByRole('tab', { name: 'Experience' });
    await summary.waitFor();
    assert.equal(await page.locator('#metric-total').innerText(), '12');
    assert.equal(await page.locator('#metric-shared').innerText(), '10');
    assert.equal(await page.locator('#metric-private').innerText(), '2');
    assert.equal(await page.locator('#metric-unknown').innerText(), '2');
    assert.equal(await page.locator('.chart-card').count(), 11);
    assert.match(await page.locator('#chart-note').innerText(), /includes 2 aggregate-only/);
    const firstOption = page.locator('.chart-option').first();
    assert.equal(await firstOption.locator('.bar-value strong').innerText(), '66.7%');
    await screenshot('summary');

    await page.getByText('Compare experience', { exact: true }).click();
    assert.match(await page.locator('#cohort-legend').innerText(), /Junior · 3[\s\S]*Senior · 3[\s\S]*Team lead · 2/);
    assert.equal(await firstOption.locator('.cohort').count(), 3);
    assert.deepEqual(await firstOption.locator('.cohort .bar-value strong').allInnerTexts(), ['33.3%', '100%', '50%']);
    assert.match(await page.locator('#chart-note').innerText(), /2 unclassified shared responses and 2 aggregate-only responses/);
    await screenshot('compare');

    await summary.focus();
    await summary.press('ArrowRight');
    assert.equal(await individual.getAttribute('aria-selected'), 'true');
    const search = page.getByRole('searchbox', { name: 'Find a respondent' });
    await search.fill('avery');
    assert.equal(await page.locator('.answer-card').count(), 11);
    assert.match(await page.locator('#answers').innerText(), /<workflow notes>/);
    assert.equal(await page.locator('workflow-notes, workflow').count(), 0);
    assert(await page.getByRole('button', { name: /Next/ }).isDisabled());
    await search.fill('Synthetic Private One');
    assert.match(await page.locator('#individual-empty').innerText(), /No respondents match/);
    await search.clear();
    await page.getByRole('combobox', { name: 'Respondent' }).selectOption({ label: 'Avery Quinn' });
    await screenshot('individual');
    await page.getByRole('button', { name: /Next/ }).click();
    assert.equal(await page.getByRole('combobox', { name: 'Respondent' }).locator('option:checked').innerText(), 'Cameron Ellis');
    await page.getByRole('button', { name: /Previous/ }).click();
    assert.equal(await page.getByRole('combobox', { name: 'Respondent' }).locator('option:checked').innerText(), 'Avery Quinn');

    await experience.click();
    await screenshot('experience');
    const avery = page.getByRole('row', { name: /Avery Quinn/ });
    const taylor = page.getByRole('row', { name: /Taylor Lane/ });
    await avery.getByRole('spinbutton').fill('8.5');
    await taylor.getByRole('spinbutton').fill('0');
    await taylor.getByRole('checkbox').check();
    await page.getByRole('button', { name: 'Save changes (2)' }).click();
    await page.waitForFunction(() => document.querySelector('#roster-status').textContent.includes('Saved changes for 2 respondents'));
    assert.match(await avery.innerText(), /Senior/);
    assert.match(await taylor.innerText(), /Team lead/);
    assert.equal(await page.locator('#metric-unknown').innerText(), '1');

    await page.getByRole('spinbutton', { name: 'Minimum years' }).fill('10');
    await page.getByRole('button', { name: 'Apply', exact: true }).click();
    await page.waitForFunction(() => document.querySelector('#threshold-status').textContent.includes('groups and export links updated'));
    assert.match(await avery.innerText(), /Junior/);
    assert.match(await taylor.innerText(), /Team lead/);
    assert.equal(await taylor.getByRole('spinbutton').inputValue(), '0');
    assert.match(await page.locator('#pdf-export').getAttribute('href'), /senior_years=10$/);
    assert.match(await page.locator('#excel-export').getAttribute('href'), /senior_years=10$/);
    await page.getByRole('spinbutton', { name: 'Minimum years' }).fill('5');
    await page.getByRole('button', { name: 'Apply', exact: true }).click();
    await page.waitForURL(url => url.searchParams.get('senior_years') === '5');
    await exportFile('Download respondent details in Excel', 'xlsx');
    await exportFile('Download summary charts in PDF', 'pdf');

    await page.reload();
    await experience.waitFor();
    await experience.click();
    assert.equal(await avery.getByRole('spinbutton').inputValue(), '8.5');
    assert(await taylor.getByRole('checkbox').isChecked());

    await page.setViewportSize({ width: 390, height: 844 });
    await narrow();
    await summary.click();
    await page.getByText('Compare experience', { exact: true }).click();
    await narrow();
    await page.setViewportSize({ width: 390, height: 1160 });
    await screenshot('mobile-comparison');
    await page.setViewportSize({ width: 390, height: 844 });
    await individual.click();
    await narrow();
    await page.goto(base + surveyPath);
    await narrow();
    assert.deepEqual(errors, []);
    assert.deepEqual(outbound, []);
    console.log('Browser PASS: survey auth and consent, mixed results, all 11 answer charts, comparison, searchable individual answers, roster updates, cutoff recalculation, both downloads, and mobile layout.');
  } finally {
    await browser.close();
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
