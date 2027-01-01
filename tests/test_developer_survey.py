import json,os,tempfile,time,unittest
from pathlib import Path
from unittest.mock import patch
from flask import Flask,jsonify
from epr_auth import register_epr_auth,OWNER_ACCOUNT_ID
from jira_oauth import register_jira_oauth
from developer_survey_service import register_developer_survey,PAGE,ASSET,STATUS,SUBMIT,RESULTS,ADMIN_PAGE,validate_answers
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
        self.questions=json.loads((ASSETS/'questions.json').read_text())
    def login(self,account=OWNER_ACCOUNT_ID,sid='a'*64):
        (self.oauth/(sid+'.json')).write_text(json.dumps({'account_id':account,'session_expires_at':time.time()+86400,'epr_signed_at':time.time(),'epr_csrf':'test-csrf','epr_identity':{'account_id':account,'display_name':'Fictional test identity','avatar_url':''}}))
        self.client.set_cookie('epr_jira_session',sid)
        return sid
    def approve(self,account='synthetic-member'):
        sid=self.login(account,'b'*64);self.client.get('/api/auth/me')
        self.login();self.client.get('/api/auth/me')
        self.assertEqual(self.client.put('/api/auth/users/'+account,json={'role':'member','approved':True,'active':True},headers=self.headers).status_code,200)
        self.client.set_cookie('epr_jira_session',sid)
        return sid
    def payload(self):
        return {'answers':[{'id':q['id'],'options':[q['options'][0]['label'] if isinstance(q['options'][0],dict) else q['options'][0]],'other':''} for q in self.questions]}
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
        self.assertEqual(self.client.post(SUBMIT,json=self.payload(),headers={'Origin':'https://evil.test'}).status_code,403)
        self.assertEqual(self.client.post(SUBMIT,json=self.payload(),headers=self.headers).status_code,201)
        self.assertTrue(self.client.get(STATUS).json['submitted'])
        self.assertEqual(self.client.post(SUBMIT,json=self.payload(),headers=self.headers).status_code,409)
        raw=(self.data/'responses.json').read_text()
        self.assertNotIn('synthetic-member',raw);self.assertNotIn('Fictional test identity',raw)
        self.login()
        r=self.client.get(RESULTS)
        self.assertEqual(r.status_code,200);self.assertEqual(r.json['response_count'],1)
        self.assertNotIn('synthetic-member',r.get_data(as_text=True))
        self.assertEqual(self.client.get(ADMIN_PAGE).status_code,200)
        self.assertEqual(self.client.put('/api/auth/users/synthetic-member',json={'role':'member','approved':True,'active':False},headers=self.headers).status_code,200)
        self.client.set_cookie('epr_jira_session',sid)
        self.assertEqual(self.client.get(STATUS).status_code,403)
    def test_validation_and_other(self):
        self.approve()
        invalid=self.payload();invalid['answers'].pop()
        self.assertEqual(self.client.post(SUBMIT,json=invalid,headers=self.headers).status_code,400)
        invalid=self.payload();invalid['answers'][0]['options']=['forged']
        self.assertEqual(self.client.post(SUBMIT,json=invalid,headers=self.headers).status_code,400)
        invalid=self.payload();q=next(a for a in invalid['answers'] if a['id']=='revisit_use_cases');q['options']+=['I do not normally need to revisit previous work']
        self.assertEqual(self.client.post(SUBMIT,json=invalid,headers=self.headers).status_code,400)
        invalid=self.payload();invalid['answers'][0]['other']='not selected'
        self.assertEqual(self.client.post(SUBMIT,json=invalid,headers=self.headers).status_code,400)
        valid=self.payload();valid['answers'][0]['options']=['Other'];valid['answers'][0]['other']='Synthetic alternative'
        self.assertEqual(self.client.post(SUBMIT,json=valid,headers=self.headers).status_code,201)
        self.login();self.assertNotIn('Synthetic alternative',self.client.get(RESULTS).get_data(as_text=True))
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
