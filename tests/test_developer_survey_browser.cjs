const { chromium } = require(process.env.EPR_PLAYWRIGHT_MODULE || 'playwright');
const assert=require('node:assert/strict');
(async()=>{const browser=await chromium.launch({headless:true});const ctx=await browser.newContext({viewport:{width:1366,height:900}});const page=await ctx.newPage();const base=process.env.SURVEY_TEST_URL;let outbound=[],errors=[];page.on('request',r=>{if(!r.url().startsWith(base))outbound.push(r.url())});page.on('pageerror',e=>errors.push(e.message));
await page.goto(base+'/developer-workflow-survey.html');assert(page.url().includes('/login'));
await ctx.addCookies([{name:'epr_jira_session',value:'b'.repeat(64),url:base}]);
await page.goto(base+'/developer-workflow-survey.html');
await page.waitForSelector('.question');assert.equal(await page.locator('.question').count(),11);assert.equal(await page.locator('.survey-section').count(),4);
const hero=await page.locator('.hero').boundingBox();assert(hero&&Math.abs(hero.x)<1&&Math.abs(hero.width-1366)<2);
await page.getByRole('button',{name:'Submit response'}).click();assert.match(await page.locator('#result').innerText(),/Please answer question 1/);
for(const question of await page.locator('.question').all()){await question.locator('input[type=checkbox]').first().check()}
await page.getByRole('button',{name:'Submit response'}).click();await page.waitForFunction(()=>document.querySelector('#result').textContent.includes('response has been recorded'));assert(await page.getByRole('button',{name:'Submit response'}).isDisabled());
await page.reload();await page.waitForFunction(()=>document.querySelector('#result').textContent.includes('already been recorded'));assert(await page.getByRole('button',{name:'Submit response'}).isDisabled());
await page.goto(base+'/settings/developer-workflow-survey-results');assert.equal((await page.locator('body').innerText()).includes('Access restricted'),true);
await ctx.addCookies([{name:'epr_jira_session',value:'a'.repeat(64),url:base}]);await page.goto(base+'/settings/developer-workflow-survey-results');assert.match(await page.locator('body').innerText(),/1 total responses/);assert.equal(await page.locator('section').count(),11);
await page.goto(base+'/developer-workflow-survey.html');await page.setViewportSize({width:390,height:844});assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth),false);
assert.equal(errors.length,0);assert.equal(outbound.length,0);
await browser.close();console.log('Browser PASS: actual EPR auth routes, sign-in redirect, 11 questions, four sections, hero full-width, submit required answers, one-response reload lock, member result denial, owner aggregate, mobile layout, no external calls.');})().catch(e=>{console.error(e);process.exit(1)});
