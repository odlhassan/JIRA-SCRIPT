# Developer workflow survey

The standalone survey is intentionally separate from EPR's existing reports and databases. The question config contains the 11 approved statements and hypothetical examples. All paths are protected by existing Atlassian EPR authorization; no new users, public access or account/role changes are created.

## Routes and access

- `/developer-workflow-survey.html` — signed-in active, approved EPR users only.
- `/developer-workflow-survey/hero-illustration.svg` — same access.
- `GET /api/developer-workflow-survey/status` — current account’s submission and sharing status. A respondent can review their own unshared answers with `?review=own` before choosing to share.
- `POST /api/developer-workflow-survey/submit` — exact member POST allowlist, existing same-origin/CSRF gate, all 11 questions required and server-validated.
- `/settings/developer-workflow-survey-results` — existing owner-superadmin only. The original `GET /api/admin/developer-workflow-survey/results` remains aggregate-only.

## Reviewing results

**Summary** shows all 11 questions. Overall percentages use every submission. Each group percentage uses the number of shared respondents in that group. A person counts once for each selected option on a multi-select question, so percentages can exceed 100% in total. Interpret small groups cautiously.

**Individual** shows named responses that employees explicitly shared with the owner. Use search or move between respondents to review the full set of answers, including Other text. For an earlier submission, the employee can reopen the survey under the original EPR account, review their answers and choose to share them. Sharing does not submit a second response or change the overall counts.

**Experience** lets the owner enter years of experience after checking Zoho manually. Leave years blank when unknown. Zero is a valid value. Mark team leads separately. A team lead belongs only to the lead group regardless of experience. Other respondents with recorded experience count as senior at or above the chosen cutoff and junior below it. The default cutoff is five years and the supported range is 1–50 whole years. Changing the cutoff recalculates groups without changing stored years. Unclassified and aggregate-only responses still contribute to overall results.

**Excel** contains one row per shared respondent, with years, lead status, group, selections and separate Other fields. **PDF** contains summarized charts, sample sizes and the grouping rule. Treat both files as confidential.

## Owner API and privacy

Under `/api/admin/developer-workflow-survey/`, the owner can fetch `dashboard`, `responses.xlsx` and `summary.pdf` with the same `senior_years` query parameter. A same-origin POST to `profile` updates a shared response by its random ID, with nullable numeric `years` from 0 to 70 and boolean `lead`. Members and ordinary admins do not have access.

The EPR OAuth session identifies the account. A private keyed identifier enforces one response per account. Earlier answers remain aggregate-only unless the respondent explicitly opts in. The submit route requires a current session token for named sharing and stores the display name and a random response ID only on opted-in records. No account directory lookup or historical identity matching is needed. Access and mutation logs may still identify activity. Other text is limited to 200 characters. Keep personal names, customer information and credentials out of Other fields.

## Storage

A newly created private directory `worklog_requests/developer_workflow_survey` alongside the capacity DB on the existing persistent volume. On Azure the service fails closed unless this resolves under `/home/data`. New private files contain an HMAC key, a locked atomic JSON store, and a lock file. The existing worklog_requests gitignore exclusion applies. No existing report DB, schema, migration or data is modified. The service disables only survey routes if source/configuration is missing; unrelated reports remain available.

## Deploy and verify

Deploy through the existing Azure App Service workflow after review. This workflow activates temporary maintenance across EPR. Verify maintenance reopens the app, `/healthz` returns 200, anonymous requests are denied, an authorized account can load the questions and the owner can open the results and both exports. Do not submit test answers on production. If deployment does not reopen as expected, use the existing workflow reopen/rollback procedures. Preserve stored answers and keys.

## Test

Run the existing `tests/test_epr_auth.py` suite, the new `tests/test_developer_survey.py`, and `tests/run_developer_survey_browser.py` with the local Playwright browser. Tests use temporary storage and synthetic account identities. No network requests to Jira are needed.

From the repository root, use the project's Python environment to run the browser check or start a synthetic preview.

```powershell
$env:PYTHONPATH = (Get-Location).Path
python tests/run_developer_survey_browser.py
python tests/run_developer_survey_browser.py --preview 5189
```

Open [the survey results preview](http://127.0.0.1:5189/settings/developer-workflow-survey-results). Use **Summary** to switch from overall counts to experience groups, **Individual** to search for a respondent, and **Experience** to change the threshold or save roster edits. The preview provides synthetic owner access on loopback and stores edits in a temporary directory. Press Ctrl+C to stop it.

Set `SURVEY_TEST_ARTIFACTS` to an output directory before running the browser check to save synthetic screenshots and both downloads.
