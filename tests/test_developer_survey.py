import json,os,tempfile,time,unittest
from pathlib import Path
from unittest.mock import patch
from flask import Flask,jsonify
from epr_auth import register_epr_auth,OWNER_ACCOUNT_ID
from jira_oauth import register_jira_oauth, save_private
from developer_survey_service import (ADMIN_PAGE, ASSET, DASHBOARD, LEGACY_REVIEW_VERSION,
                                      NAMED_FORM_VERSION, OWNER_SHARING, PAGE, PROFILE, RESPONSES_XLSX,
                                      RESULTS, STATUS, SUBMIT, SUMMARY_PDF, _account_key,
                                      register_developer_survey, store_lock)
ASSETS=Path(__file__).resolve().parents[1]/'developer_survey'
class SurveyTest(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(ignore_cleanup_errors=True); self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name); self.oauth=self.root/'oauth'; self.oauth.mkdir()
        self.data=self.root/'private_survey'
        env=patch.dict(os.environ,{'EPR_AUTH_ENABLED':'1','JIRA_OAUTH_CLIENT_ID':'','JIRA_OAUTH_CLIENT_SECRET':'','JIRA_OAUTH_REDIRECT_URI':''})
        env.start();self.addCleanup(env.stop)
        self.app=Flask(__name__);self.app.testing=True
        register_jira_oauth(self.app,self.oauth);register_epr_auth(self.app,self.oauth,{'report.html'})
        register_developer_survey(self.app,self.data,ASSETS)
        self.app.add_url_rule('/report.html','testreport',lambda:jsonify(ok=True))
        self.client=self.app.test_client()
        self.headers={'Origin':'http://localhost'}
        self.questions=json.loads((ASSETS/'questions.json').read_text(encoding='utf-8'))
    def login(self,account=OWNER_ACCOUNT_ID,sid='a'*64,display_name='Fictional test identity'):
        (self.oauth/(sid+'.json')).write_text(json.dumps({'account_id':account,'session_expires_at':time.time()+86400,'epr_signed_at':time.time(),'epr_csrf':'test-csrf-'+sid,'epr_identity':{'account_id':account,'display_name':display_name,'avatar_url':''}}))
        self.client.set_cookie('epr_jira_session',sid)
        return sid
    def approve(self,account='synthetic-member',sid='b'*64,role='member',display_name='Fictional test identity'):
        sid=self.login(account,sid,display_name);self.client.get('/api/auth/me')
        self.login();self.client.get('/api/auth/me')
        self.assertEqual(self.client.put('/api/auth/users/'+account,json={'role':role,'approved':True,'active':True},headers=self.headers).status_code,200)
        self.client.set_cookie('epr_jira_session',sid)
        return sid
    def payload(self):
        return {'answers':[{'id':q['id'],'options':[q['options'][0]['label'] if isinstance(q['options'][0],dict) else q['options'][0]],'other':''} for q in self.questions]}

    def seed_legacy_response(self, payload=None):
        """Write an aggregate-only response from the old form for the current synthetic account."""
        sid = self.client.get_cookie('epr_jira_session').value
        session = json.loads((self.oauth/(sid+'.json')).read_text(encoding='utf-8'))
        answers = (payload if payload is not None else self.payload())['answers']
        path = self.data/'responses.json'
        with store_lock(self.data):
            key = _account_key(self.data, session['account_id'])
            rows = json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
            rows[key] = {'version': 1, 'answers': answers}
            save_private(path, rows)

    def named_submission(self, payload=None):
        status = self.client.get(STATUS).json
        body = {**(payload if payload is not None else self.payload()),
                'submission_version': NAMED_FORM_VERSION, 'display_name': status['display_name']}
        return body, {**self.headers, 'X-EPR-CSRF': status['sharing_token']}

    def submit_named(self, payload=None):
        body, headers = self.named_submission(payload)
        return self.client.post(SUBMIT, json=body, headers=headers)
    def test_anonymous_denied_and_pending_denied(self):
        self.assertEqual(self.client.get(PAGE).status_code,302)
        self.assertEqual(self.client.get(ASSET).status_code,302)
        self.assertEqual(self.client.get(STATUS).status_code,401)
        self.assertEqual(self.client.post(SUBMIT,json=self.payload(),headers=self.headers).status_code,401)
        self.login('synthetic-pending','b'*64)
        self.assertEqual(self.client.get(PAGE).status_code,302)
        self.assertEqual(self.client.post(SUBMIT,json=self.payload(),headers=self.headers).status_code,403)
        self.assertFalse(self.data.exists())
    def test_member_form_csrf_duplicate_admin_aggregate(self):
        sid=self.approve()
        self.assertEqual(self.client.get(PAGE).status_code,200)
        with self.client.get(ASSET) as response: self.assertEqual(response.status_code,200)
        self.assertIn('no-store',self.client.get(PAGE).headers['Cache-Control'])
        self.assertFalse(self.client.get(STATUS).json['submitted'])
        self.assertEqual(self.client.get(RESULTS).status_code,403)
        self.assertEqual(self.client.get(ADMIN_PAGE).status_code,403)
        body, _ = self.named_submission()
        self.assertEqual(self.client.post(SUBMIT,json=body,headers={'Origin':'https://evil.test'}).status_code,403)
        self.assertEqual(self.submit_named().status_code,201)
        self.assertTrue(self.client.get(STATUS).json['submitted'])
        duplicate = self.submit_named()
        self.assertEqual(duplicate.status_code,409)
        self.assertEqual(duplicate.json['code'], 'already_submitted')
        raw=(self.data/'responses.json').read_text()
        self.assertNotIn('synthetic-member',raw)
        self.assertIn('Fictional test identity',raw)
        self.login()
        r=self.client.get(RESULTS)
        self.assertEqual(r.status_code,200);self.assertEqual(r.json['response_count'],1)
        self.assertNotIn('synthetic-member',r.get_data(as_text=True))
        self.assertNotIn('Fictional test identity',r.get_data(as_text=True))
        self.assertEqual(self.client.get(ADMIN_PAGE).status_code,200)
        self.assertEqual(self.client.put('/api/auth/users/synthetic-member',json={'role':'member','approved':True,'active':False},headers=self.headers).status_code,200)
        self.client.set_cookie('epr_jira_session',sid)
        self.assertEqual(self.client.get(STATUS).status_code,403)
    def test_validation_and_other(self):
        self.approve()
        invalid=self.payload();invalid['answers'].pop()
        self.assertEqual(self.submit_named(invalid).status_code,400)
        invalid=self.payload();invalid['answers'][0]['options']=['forged']
        self.assertEqual(self.submit_named(invalid).status_code,400)
        invalid=self.payload();q=next(a for a in invalid['answers'] if a['id']=='revisit_use_cases');q['options']+=['I do not normally need to revisit previous work']
        self.assertEqual(self.submit_named(invalid).status_code,400)
        invalid=self.payload();invalid['answers'][0]['other']='not selected'
        self.assertEqual(self.submit_named(invalid).status_code,400)
        valid=self.payload();valid['answers'][0]['options']=['Other'];valid['answers'][0]['other']='Synthetic alternative'
        self.assertEqual(self.submit_named(valid).status_code,201)
        self.login();self.assertNotIn('Synthetic alternative',self.client.get(RESULTS).get_data(as_text=True))

    def test_legacy_sharing_is_private_until_owner_of_response_consents(self):
        original_sid = self.approve(display_name='Legacy responder')
        original_answers = self.payload()
        original_answers['answers'][0].update(options=['Other'], other='Previously private answer')
        self.seed_legacy_response(original_answers)
        self.assertNotIn('answers', self.client.get(STATUS).json)
        self.assertNotIn('review_token', self.client.get(STATUS).json)
        review = self.client.get(STATUS + '?review=own')
        self.assertEqual(review.json['answers'], original_answers['answers'])
        self.assertIn('no-store', review.headers['Cache-Control'])
        original_headers = {**self.headers, 'X-EPR-CSRF': review.json['sharing_token']}
        confirmation = {'review_version': LEGACY_REVIEW_VERSION, 'review_token': review.json['review_token'],
                        'display_name': review.json['display_name']}
        raw = json.loads((self.data/'responses.json').read_text())
        dedupe_key = next(iter(raw))
        self.assertNotIn('owner_sharing', raw[dedupe_key])

        other_sid = self.approve('other-member', 'c'*64, display_name='Private responder')
        self.assertNotIn('answers', self.client.get(STATUS + '?review=own').json)
        self.assertEqual(self.client.post(SUBMIT, json=confirmation, headers=original_headers).status_code, 403)
        other_answers = self.payload()
        other_answers['answers'][0].update(options=['Other'], other='Always private answer')
        self.seed_legacy_response(other_answers)
        other_status = self.client.get(STATUS).json
        other_headers = {**self.headers, 'X-EPR-CSRF': other_status['sharing_token']}
        self.assertEqual(self.client.post(SUBMIT, json=confirmation, headers=original_headers).status_code, 403)
        self.assertEqual(self.client.post(SUBMIT, json={**confirmation, 'display_name': other_status['display_name']},
                                          headers=other_headers).status_code, 403)

        self.login()
        dashboard = self.client.get(DASHBOARD)
        self.assertEqual(dashboard.json['response_count'], 2)
        self.assertEqual(dashboard.json['private_count'], 2)
        self.assertEqual(dashboard.json['responses'], [])
        self.assertIn('no-store', dashboard.headers['Cache-Control'])
        self.assertNotIn('Previously private answer', dashboard.get_data(as_text=True))
        self.assertEqual(self.client.post(PROFILE, json={'id': dedupe_key, 'years': 2, 'lead': False}, headers=self.headers).status_code, 400)

        self.client.set_cookie('epr_jira_session', original_sid)
        self.assertEqual(self.client.post(SUBMIT, json=confirmation, headers=self.headers).status_code, 403)
        self.assertEqual(self.client.post(SUBMIT, json={**confirmation, 'review_token': ''}, headers=original_headers).status_code, 403)
        self.assertEqual(self.client.post(SUBMIT, json={'sharing': OWNER_SHARING}, headers=original_headers).status_code, 428)
        for _ in range(2):
            self.assertEqual(self.client.post(SUBMIT, json=confirmation, headers=original_headers).json,
                             {'ok': True, 'shared': True})
        self.assertNotIn('answers', self.client.get(STATUS + '?review=own').json)
        self.client.set_cookie('epr_jira_session', other_sid)
        self.assertEqual(self.client.get(STATUS + '?review=own').json['answers'], other_answers['answers'])

        self.login()
        dashboard = self.client.get(DASHBOARD)
        self.assertEqual(dashboard.json['response_count'], 2)
        self.assertEqual(dashboard.json['private_count'], 1)
        self.assertEqual(len(dashboard.json['responses']), 1)
        shared = dashboard.json['responses'][0]
        self.assertEqual(shared['name'], 'Legacy responder')
        self.assertEqual(shared['answers'], original_answers['answers'])
        self.assertEqual(shared['group'], 'unknown')
        self.assertNotIn(dedupe_key, dashboard.get_data(as_text=True))
        self.assertNotIn('Always private answer', dashboard.get_data(as_text=True))
        self.assertNotIn('Private responder', dashboard.get_data(as_text=True))
        self.assertNotIn('Previously private answer', self.client.get(RESULTS).get_data(as_text=True))
        audit = (self.oauth.parent/'epr_access'/'audit.jsonl').read_text()
        self.assertNotIn('Previously private answer', audit)
        self.assertNotIn('Always private answer', audit)

    def test_new_form_requires_named_version_current_session_and_display_name(self):
        self.approve(display_name='First responder')
        body, headers = self.named_submission()
        for stale in (self.payload(), {**self.payload(), 'sharing': OWNER_SHARING},
                      {**body, 'submission_version': 'old-optional'}):
            response = self.client.post(SUBMIT, json=stale, headers=headers)
            self.assertEqual(response.status_code, 428)
            self.assertEqual(response.json['code'], 'form_version_required')
        self.assertFalse(self.client.get(STATUS).json['submitted'])

        self.approve('second-responder', 'c'*64, display_name='Second responder')
        self.assertEqual(self.client.post(SUBMIT, json=body, headers=headers).status_code, 403)
        self.assertFalse(self.client.get(STATUS).json['submitted'])
        _, current_headers = self.named_submission()
        mismatched = self.client.post(SUBMIT, json=body, headers=current_headers)
        self.assertEqual(mismatched.status_code, 409)
        self.assertNotIn('code', mismatched.json)
        self.assertFalse(self.client.get(STATUS).json['submitted'])

        self.approve('missing-name', 'd'*64, display_name=' ')
        self.assertEqual(self.submit_named().status_code, 403)
        self.assertFalse(self.client.get(STATUS).json['submitted'])

    def test_current_form_sharing_and_owner_profile_validation(self):
        self.approve(display_name='Shared responder')
        payload, headers = self.named_submission()
        self.assertEqual(self.client.post(SUBMIT, json=payload, headers=self.headers).status_code, 403)
        self.assertEqual(self.client.post(SUBMIT, json=payload, headers=headers).status_code, 201)
        self.assertTrue(self.client.get(STATUS).json['shared'])
        self.login()
        dashboard = self.client.get(DASHBOARD).json
        self.assertEqual(dashboard['senior_years'], 5)
        profile = {'id': dashboard['responses'][0]['id'], 'years': 4.5, 'lead': False}
        self.assertRegex(profile['id'], r'^[a-f0-9]{32}$')
        self.assertEqual(self.client.post(PROFILE, json=profile, headers={'Origin':'https://evil.test'}).status_code, 403)
        for invalid in ({'years': True}, {'years': 71}, {'years': -1}, {'years': '4.5'}, {'years': float('nan')},
                        {'lead': 1}, {'account_id': 'synthetic-member'}, {'id': 'malformed'}):
            with self.subTest(invalid=invalid):
                self.assertEqual(self.client.post(PROFILE, json={**profile, **invalid}, headers=self.headers).status_code, 400)
        self.assertEqual(self.client.post(PROFILE, json={**profile, 'id': 'f'*32}, headers=self.headers).status_code, 404)
        self.assertEqual(self.client.get(DASHBOARD).json['responses'][0]['group'], 'unknown')
        self.assertEqual(self.client.post(PROFILE, json=profile, headers=self.headers).json, {'ok': True})
        self.assertEqual(self.client.get(DASHBOARD).json['responses'][0]['group'], 'junior')
        senior = self.client.get(DASHBOARD + '?senior_years=4').json
        self.assertEqual(senior['responses'][0]['years'], 4.5)
        self.assertEqual(senior['responses'][0]['group'], 'senior')
        self.assertEqual(self.client.post(PROFILE, json={**profile, 'lead': True}, headers=self.headers).status_code, 200)
        self.assertEqual(self.client.get(DASHBOARD + '?senior_years=50').json['responses'][0]['group'], 'lead')
        self.assertEqual(self.client.post(PROFILE, json={**profile, 'years': None}, headers=self.headers).status_code, 200)
        self.assertIsNone(self.client.get(DASHBOARD).json['responses'][0]['years'])
        for invalid in ('0', '51', '4.5', '', 'NaN', '4&senior_years=5'):
            with self.subTest(threshold=invalid):
                self.assertEqual(self.client.get(DASHBOARD + '?senior_years=' + invalid).status_code, 400)

    def test_dashboard_exports_and_updates_require_owner_superadmin(self):
        api_paths = [RESULTS, DASHBOARD, RESPONSES_XLSX, SUMMARY_PDF]
        for path in api_paths:
            self.assertEqual(self.client.get(path).status_code, 401)
        self.assertEqual(self.client.post(PROFILE, json={}, headers=self.headers).status_code, 401)
        for role, account, sid in (('member','synthetic-member','b'*64), ('admin','unrelated-admin','d'*64)):
            self.approve(account, sid, role=role)
            for path in api_paths:
                response = self.client.get(path)
                self.assertEqual(response.status_code, 403)
                self.assertIn('no-store', response.headers['Cache-Control'])
            self.assertEqual(self.client.get(ADMIN_PAGE).status_code, 403)
            self.assertEqual(self.client.post(PROFILE, json={}, headers=self.headers).status_code, 403)

    def test_exports_receive_filtered_dashboard_and_threshold(self):
        self.approve()
        self.seed_legacy_response()
        self.login()
        for path, extension, builder in ((RESPONSES_XLSX,'xlsx','build_xlsx'), (SUMMARY_PDF,'pdf','build_pdf')):
            with self.subTest(path=path), patch('developer_survey_exports.' + builder, return_value=b'export') as build:
                result = self.client.get(path + '?senior_years=7')
                self.assertEqual(result.status_code, 200)
                self.assertEqual(result.data, b'export')
                self.assertIn('.' + extension, result.headers['Content-Disposition'])
                self.assertIn('no-store', result.headers['Cache-Control'])
                data = build.call_args.args[0]
                self.assertEqual(data['response_count'], 1)
                self.assertEqual(data['private_count'], 1)
                self.assertEqual(data['senior_years'], 7)
                self.assertEqual(data['responses'], [])
                self.assertEqual(self.client.get(path + '?senior_years=0').status_code, 400)
                build.assert_called_once()
    def test_actual_report_server_registration(self):
        import shutil
        from report_server import create_report_server_app
        root=self.root/'isolated-server';root.mkdir()
        (root/'report_html').mkdir()
        shutil.copytree(ASSETS,root/'developer_survey')
        app=create_report_server_app(root,'report_html')
        client=app.test_client()
        self.assertEqual(client.get(PAGE).status_code,302)
        self.assertEqual(client.get(STATUS).status_code,401)
        epr_auth=Path(app.config['EPR_AUTH_DIRECTORY'])
        oauth=epr_auth.parent/'oauth';oauth.mkdir(parents=True,exist_ok=True)
        (oauth/('c'*64+'.json')).write_text(json.dumps({'account_id':OWNER_ACCOUNT_ID,'session_expires_at':time.time()+86400,'epr_signed_at':time.time(),'epr_csrf':'test-only','epr_identity':{'account_id':OWNER_ACCOUNT_ID,'display_name':'Synthetic Owner','avatar_url':''}}))
        client.set_cookie('epr_jira_session','c'*64)
        self.assertEqual(client.get(PAGE).status_code,200)
        self.assertFalse(client.get(STATUS).json['submitted'])
        self.assertEqual(client.get(RESULTS).json['response_count'],0)
    def test_disabled_auth_still_denied(self):
        self.app.config['EPR_AUTH_ENABLED']=False
        self.assertEqual(self.client.get(PAGE).status_code,302) # registered EPR auth is still active
        self.login();self.assertEqual(self.client.get(PAGE).status_code,401)
if __name__=='__main__':unittest.main()
