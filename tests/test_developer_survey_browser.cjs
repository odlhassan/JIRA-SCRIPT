const { chromium } = require(process.env.EPR_PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const { mkdir } = require('node:fs/promises');
const path = require('node:path');

const base = process.env.SURVEY_TEST_URL;
const artifactDirectory = process.env.SURVEY_TEST_ARTIFACTS;
const surveyPath = '/developer-workflow-survey.html';
const ownerPath = '/settings/developer-workflow-survey-results';
const api = '/api/admin/developer-workflow-survey/';

async function verifySurveyStatus(page) {
  let releaseRequest;
  const pending = new Promise(resolve => { releaseRequest = resolve; });
  await page.route('**/api/developer-workflow-survey/status', async route => {
    await pending;
    await route.fulfill({ status: 503, json: { error: 'Survey storage unavailable.' } });
  }, { times: 1 });
  const loading = page.locator('#survey-loading');
  try {
    await page.goto(base + surveyPath);
    await loading.waitFor();
    assert.match(await loading.innerText(), /Checking your EPR account/);
  } finally {
    releaseRequest();
  }

  const error = page.locator('#result.error');
  await error.waitFor();
  assert.match(await error.innerText(), /Survey storage unavailable/);
  assert.equal(await loading.isVisible(), false);
  assert.equal(await page.locator('.actions').isVisible(), false);
  assert.equal(await page.locator('.question:visible input:enabled').count(), 0);
}

async function verifyDashboardStates(page, fixture) {
  const emptyQuestions = fixture.questions.map(question => ({
    ...question,
    options: question.options.map(option => ({ ...option, count: 0 }))
  }));
  const emptyResults = {
    ...fixture,
    response_count: 0,
    private_count: 0,
    questions: emptyQuestions,
    responses: []
  };
  let results = emptyResults;
  let failNextRequest = true;
  let releaseRequest;
  const pending = new Promise(resolve => { releaseRequest = resolve; });
  await page.route('**' + api + 'dashboard?*', async route => {
    if (failNextRequest) {
      failNextRequest = false;
      await pending;
      await route.fulfill({ status: 503, json: { error: 'Survey storage unavailable.' } });
      return;
    }
    await route.fulfill({ json: results });
  });

  const loading = page.locator('#loading');
  const dashboard = page.locator('#dashboard');
  const retry = page.getByRole('button', { name: 'Try again' });
  const summary = page.getByRole('tab', { name: 'Summary' });
  const individual = page.getByRole('tab', { name: 'Individual' });
  const experience = page.getByRole('tab', { name: 'Experience' });
  const compare = page.getByText('Compare experience', { exact: true });
  const emptyText = 'No survey submissions yet.';
  try {
    await page.goto(base + ownerPath);
    await loading.waitFor();
    assert.match(await loading.innerText(), /Loading survey results/);
    assert.equal(await dashboard.isVisible(), false);
    assert.equal(await retry.isVisible(), false);
  } finally {
    releaseRequest();
  }

  await retry.waitFor();
  assert.match(await page.getByRole('alert').innerText(), /The survey service could not complete the request/);
  assert.equal(await loading.isVisible(), false);
  assert.equal(await dashboard.isVisible(), false);
  await retry.click();
  await summary.waitFor();
  assert.equal(await retry.isVisible(), false);
  assert(await page.getByRole('heading', { level: 1 }).evaluate(heading => heading === document.activeElement));
  assert.equal(await page.locator('#metric-total').innerText(), '0');
  assert.equal(await page.locator('#metric-shared').innerText(), '0');
  assert.equal(await page.locator('#metric-private').innerText(), '0');
  assert.equal(await page.locator('#metric-unknown').innerText(), '0');
  const summaryEmpty = page.locator('#summary-empty');
  await summaryEmpty.waitFor();
  assert.equal(await summaryEmpty.innerText(), emptyText);
  assert.equal(await page.locator('.chart-card:visible').count(), 0);
  await individual.click();
  assert.equal(await page.locator('#individual-empty').innerText(), emptyText);
  await experience.click();
  assert.equal(await page.locator('#roster-empty').innerText(), emptyText);

  results = { ...emptyResults, response_count: 1, private_count: 1 };
  await page.reload();
  await summary.waitFor();
  await compare.click();
  await page.getByText(/No named responses yet\. Experience comparisons use named responses/).waitFor();

  const unknown = fixture.responses.find(response => response.group === 'unknown');
  assert(unknown);
  results = { ...emptyResults, response_count: 1, responses: [unknown] };
  await page.reload();
  await summary.waitFor();
  await compare.click();
  await page.getByText(/No named responses have been classified/).waitFor();
}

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
  async function screenshot(name, options = {}) {
    if (!artifactDirectory) return;
    await mkdir(artifactDirectory, { recursive: true });
    await page.screenshot({ path: path.join(artifactDirectory, name + '.png'), animations: 'disabled', ...options });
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
    await verifySurveyStatus(page);
    await page.goto(base + surveyPath);
    const question = page.locator('.question:visible');
    const category = page.locator('.survey-section h2:visible');
    const step = page.locator('#step-progress');
    const answered = page.locator('#progress');
    const next = page.getByRole('button', { name: 'Next', exact: true });
    const back = page.getByRole('button', { name: 'Back', exact: true });
    const submit = page.getByRole('button', { name: 'Submit named response' });
    const choices = question.locator('.option input');
    const categories = [
      'New Feature Development', 'New Feature Development', 'Existing Feature Work',
      'Existing Feature Work', 'Existing Feature Work', 'Existing Feature Work',
      'Existing Feature Work', 'Production Hotfixes', 'Production Hotfixes',
      'Production Hotfixes', 'Bug Fixes'
    ];
    async function expectStep(number) {
      assert.equal(await question.count(), 1);
      assert.equal(await step.innerText(), `Question ${number} of 11`);
      assert.equal(await category.innerText(), categories[number - 1]);
    }

    await question.waitFor();
    await expectStep(1);
    assert.equal(await answered.innerText(), '0 of 11 answered');
    const surveyHeading = page.getByRole('heading', { name: 'Developer Workflow Survey', level: 1 });
    const surveyIntro = page.locator('.survey-intro');
    assert(await surveyHeading.isVisible());
    const introBox = await surveyIntro.boundingBox();
    assert(introBox && introBox.x > 0 && introBox.x + introBox.width < 1366);
    const example = surveyIntro.locator('details');
    assert.equal(await example.evaluate(details => details.open), false);
    await example.locator('summary').click();
    assert.equal(await example.evaluate(details => details.open), true);
    await example.locator('summary').click();
    assert.match(await page.locator('#survey-guidance').innerText(), /Select an option to continue/);
    assert.doesNotMatch(await page.locator('main').innerText(), /New submissions are named|EPR owner-superadmin can view and export your EPR display name/i);
    assert.equal(await page.locator('#share-new-response').count(), 0);
    assert.equal(await submit.isVisible(), false);
    assert(await next.isDisabled());
    assert.equal(await back.isVisible() && await back.isEnabled(), false);
    await page.evaluate(() => window.scrollTo(0, 0));
    await screenshot('survey-desktop', { fullPage: true });
    await page.setViewportSize({ width: 390, height: 844 });
    await narrow();
    assert(await surveyHeading.isVisible());
    await screenshot('survey-mobile', { fullPage: true });
    await page.setViewportSize({ width: 320, height: 740 });
    await narrow();
    const navigationBox = await page.locator('.actions').boundingBox();
    assert(navigationBox && navigationBox.x >= 0 && navigationBox.x + navigationBox.width <= 320);
    await page.setViewportSize({ width: 1366, height: 900 });
    await choices.first().check();
    assert(await next.isEnabled());
    await page.getByRole('button', { name: 'Clear selections' }).click();
    await page.waitForFunction(() => document.querySelector('#progress').textContent === '0 of 11 answered');
    assert.equal(await choices.first().isChecked(), false);
    assert(await next.isDisabled());
    await choices.first().check();
    await next.click();
    await expectStep(2);
    assert(await question.locator('legend').evaluate(legend => legend === document.activeElement));
    assert(await next.isDisabled());

    await page.setViewportSize({ width: 390, height: 844 });
    await narrow();
    await choices.first().check();
    assert(await next.isEnabled());
    await choices.first().uncheck();
    assert(await next.isDisabled());
    assert.equal(await answered.innerText(), '1 of 11 answered');
    await choices.first().press('Enter');
    await expectStep(2);
    await choices.first().check();
    const other = question.getByRole('checkbox', { name: 'Other', exact: true });
    const otherText = question.getByRole('textbox', { name: /Other option/ });
    const namingDetail = 'Synthetic release checklist';
    await other.check();
    await otherText.fill(namingDetail);
    await next.click();
    await expectStep(3);
    await back.click();
    await expectStep(2);
    assert(await choices.first().isChecked());
    assert(await other.isChecked());
    assert.equal(await otherText.inputValue(), namingDetail);
    await back.click();
    await expectStep(1);
    assert(await choices.first().isChecked());
    assert.equal(await answered.innerText(), '2 of 11 answered');
    await next.click();
    await expectStep(2);
    await next.click();
    await page.setViewportSize({ width: 1366, height: 900 });

    for (let number = 3; number < 11; number += 1) {
      await expectStep(number);
      assert.equal(await submit.isVisible(), false);
      assert(await next.isDisabled());
      await choices.first().check();
      await next.click();
    }
    await expectStep(11);
    assert.equal(await next.isVisible(), false);
    assert(await submit.isVisible());
    assert(await submit.isDisabled());
    const disclosure = page.locator('#submit-privacy');
    assert(await disclosure.isVisible());
    assert.match(await disclosure.innerText(), /display name/i);
    assert.equal(await page.locator('#submit-name').innerText(), 'Fictional test identity');
    await page.setViewportSize({ width: 320, height: 600 });
    await question.locator('legend').scrollIntoViewIfNeeded();
    await narrow();
    for (const control of [disclosure, submit]) {
      const bounds = await control.boundingBox();
      assert(bounds && bounds.x >= 0 && bounds.x + bounds.width <= 320 &&
        bounds.y >= 0 && bounds.y + bounds.height <= 600);
    }
    await choices.first().check();
    await screenshot('survey-mobile-submit');
    await submit.click();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('named response has been recorded'));
    assert.equal(await submit.isVisible(), false);
    await page.reload();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('already been recorded'));
    assert.equal(await submit.isVisible(), false);
    assert.equal(await page.getByRole('button', { name: 'Review response sharing' }).isVisible(), false);
    await page.setViewportSize({ width: 1366, height: 900 });

    await session('a');
    const beforeConfirmation = await (await page.request.get(base + api + 'dashboard')).json();
    assert.equal(beforeConfirmation.response_count, 12);
    assert.equal(beforeConfirmation.private_count, 2);
    const newResponse = beforeConfirmation.responses.find(response => response.name === 'Fictional test identity');
    assert(newResponse);
    assert.equal(newResponse.answers.length, 11);
    assert.deepEqual(newResponse.answers.find(answer => answer.id === 'naming'), {
      id: 'naming', options: ['Feature name', 'Other'], other: namingDetail
    });

    await session('c');
    await page.goto(base + surveyPath);
    await page.getByRole('button', { name: 'Review response sharing' }).click();
    const share = page.getByRole('button', { name: 'Share named response with survey owner' });
    await share.waitFor();
    assert(await share.isEnabled());
    assert.equal(await page.locator('#share-saved-response').count(), 0);
    assert.match(await page.locator('#saved-review').innerText(), /Creating a new GitHub branch for the feature/);
    await share.click();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('You shared your EPR display name'));
    await page.reload();
    await page.waitForFunction(() => document.querySelector('#result').textContent.includes('already been recorded'));
    assert.equal(await page.getByRole('button', { name: 'Review response sharing' }).isVisible(), false);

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
    assert.equal(await page.locator('#metric-shared').innerText(), '11');
    assert.equal(await page.locator('#metric-private').innerText(), '1');
    assert.equal(await page.locator('#metric-unknown').innerText(), '3');
    assert.match(await page.locator('.metrics').innerText(), /Named responses[\s\S]*Earlier unnamed[\s\S]*Experience missing/);
    await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: base });
    await page.getByRole('button', { name: 'Copy survey link' }).click();
    await page.getByText('Survey link copied.', { exact: true }).waitFor();
    assert.equal(await page.evaluate(() => navigator.clipboard.readText()), base + surveyPath);
    await page.evaluate(() => {
      navigator.clipboard.writeText = () => Promise.reject(new DOMException('Clipboard unavailable', 'NotAllowedError'));
    });
    await page.getByRole('button', { name: 'Copy survey link' }).click();
    const fallbackUrl = page.getByRole('textbox', { name: 'Copy this link and send it to employees' });
    await fallbackUrl.waitFor();
    assert.equal(await fallbackUrl.inputValue(), base + surveyPath);
    assert.equal(await fallbackUrl.evaluate(input => input === document.activeElement), true);
    await page.reload();
    await summary.waitFor();
    assert.equal(await page.locator('.chart-card').count(), 11);
    assert.match(await page.locator('#chart-note').innerText(), /includes 1 earlier unnamed response/);
    const firstOption = page.locator('.chart-option').first();
    assert.equal(await firstOption.locator('.bar-value strong').innerText(), '66.7%');
    assert.match(await firstOption.innerText(), /8\s+of\s+12/);
    await screenshot('summary');

    await page.getByText('Compare experience', { exact: true }).click();
    assert.match(await page.locator('#cohort-legend').innerText(), /Junior · 3[\s\S]*Senior · 3[\s\S]*Team lead · 2/);
    assert.equal(await firstOption.locator('.cohort').count(), 3);
    assert.deepEqual(await firstOption.locator('.cohort .bar-value strong').allInnerTexts(), ['33.3%', '100%', '50%']);
    assert.match(await page.locator('#chart-note').innerText(), /3 responses with experience missing and 1 earlier unnamed response/);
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
    await search.fill('Synthetic Earlier One');
    assert.match(await page.locator('#answers').innerText(), /Creating a new GitHub branch for the feature/);
    await search.fill('Synthetic Earlier Two');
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
    assert.equal(await page.locator('#metric-unknown').innerText(), '2');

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
    await page.evaluate(() => window.scrollTo(0, 0));
    await screenshot('summary-mobile');
    await page.getByText('Compare experience', { exact: true }).click();
    await narrow();
    await firstOption.scrollIntoViewIfNeeded();
    await screenshot('mobile-comparison');
    await individual.click();
    await narrow();
    await page.evaluate(() => window.scrollTo(0, 0));
    await screenshot('individual-mobile');
    await experience.click();
    await narrow();
    assert(await avery.getByRole('spinbutton').isVisible());
    assert(await avery.getByText('Team lead', { exact: true }).isVisible());
    await avery.scrollIntoViewIfNeeded();
    await screenshot('experience-mobile');
    await page.setViewportSize({ width: 320, height: 740 });
    await narrow();
    await summary.click();
    await narrow();
    await page.goto(base + surveyPath);
    await narrow();
    await verifyDashboardStates(page, beforeConfirmation);
    assert.deepEqual(errors, []);
    assert.deepEqual(outbound, []);
    console.log('Browser PASS: survey auth, one-question navigation and answer retention, named submission, earlier confirmation, copy link, all 11 answer charts, comparison, searchable individual answers, roster updates, cutoff recalculation, both downloads, responsive layouts, loading, empty states, and retry.');
  } finally {
    await browser.close();
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
