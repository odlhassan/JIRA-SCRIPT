"""Isolated authenticated developer workflow survey. No existing EPR reports are changed."""
from contextlib import contextmanager
from collections import Counter
from datetime import datetime, timezone
from functools import wraps
import hashlib
import hmac
from html import escape
import json
import os
from pathlib import Path
import secrets
from threading import RLock

from flask import Response, g, jsonify, request, send_file
from jira_oauth import save_private

PAGE = '/developer-workflow-survey.html'
ASSET = '/developer-workflow-survey/hero-illustration.svg'
STATUS = '/api/developer-workflow-survey/status'
SUBMIT = '/api/developer-workflow-survey/submit'
RESULTS = '/api/admin/developer-workflow-survey/results'
ADMIN_PAGE = '/settings/developer-workflow-survey-results'
MAX_BODY = 16_384
_lock = RLock()

@contextmanager
def store_lock(directory):
    """Serialize writes even across processes; private lock persists only in the data directory."""
    directory.mkdir(parents=True, exist_ok=True, mode=0o700)
    with _lock:
        fd = os.open(directory / '.lock', os.O_RDWR | os.O_CREAT, 0o600)
        with os.fdopen(fd, 'r+b', buffering=0) as f:
            if os.fstat(f.fileno()).st_size == 0:
                f.write(b'0'); f.flush()
            f.seek(0)
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(f.fileno(), msvcrt.LK_LOCK, 1)
            else:
                import fcntl
                fcntl.flock(f.fileno(), fcntl.LOCK_EX)
            try:
                yield
            finally:
                f.seek(0)
                if os.name == 'nt':
                    msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    fcntl.flock(f.fileno(), fcntl.LOCK_UN)

def _read_json(path, default):
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding='utf-8'))

def _account_key(directory, account_id):
    key_path = directory / 'dedupe-key.json'
    key = _read_json(key_path, None)
    if key is None:
        key = secrets.token_hex(32)
        save_private(key_path, key)
    if not isinstance(key, str) or len(key) != 64:
        raise ValueError('Survey key is invalid.')
    return hmac.new(bytes.fromhex(key), str(account_id).encode(), hashlib.sha256).hexdigest()

def _allowed_options(q):
    return [o['label'] if isinstance(o, dict) else o for o in q['options']]

def validate_answers(questions, body):
    if not isinstance(body, dict) or set(body) != {'answers'} or not isinstance(body['answers'], list):
        raise ValueError('Invalid survey response.')
    answers = body['answers']
    if len(answers) != len(questions):
        raise ValueError('Please answer every question.')
    normalized = []
    for q, item in zip(questions, answers):
        if not isinstance(item, dict) or set(item) != {'id', 'options', 'other'} or item['id'] != q['id']:
            raise ValueError('Invalid question selection.')
        opts = item['options']
        if not isinstance(opts,list) or not opts or any(not isinstance(o,str) for o in opts):
            raise ValueError('Please answer every question.')
        if len(opts)!=len(set(opts)) or any(o not in _allowed_options(q) for o in opts):
            raise ValueError('Invalid answer option.')
        if not q.get('multi') and len(opts)!=1:
            raise ValueError('Choose one option for this question.')
        exclusive=q.get('exclusive') or ('No difficulties' if q['id']=='friction' else None)
        if exclusive in opts and len(opts)!=1:
            raise ValueError('Exclusive selection cannot be combined.')
        other=item['other']
        if not isinstance(other,str) or len(other)>200 or any(ord(c)<32 for c in other):
            raise ValueError('Other text must be no more than 200 characters.')
        if other.strip() and 'Other' not in opts:
            raise ValueError('Select Other before supplying other text.')
        normalized.append({'id':q['id'],'options':opts,'other':other.strip()})
    return normalized

def register_developer_survey(app, directory, assets):
    directory=Path(directory)
    assets=Path(assets)
    try:
        questions=json.loads((assets/'questions.json').read_text(encoding='utf-8'))
        if len(questions)!=11 or len({q['id'] for q in questions})!=11:
            raise ValueError('Unexpected survey configuration.')
        if not (assets/'index.html').is_file() or not (assets/'hero-illustration.svg').is_file():
            raise ValueError('Missing survey assets.')
        # Production writes must stay on documented persistent /home/data, not the deployed ZIP or its webroot.
        if os.getenv('WEBSITE_SITE_NAME') and not directory.resolve().is_relative_to(Path('/home/data').resolve()):
            raise ValueError('Survey storage is not on persistent Azure data volume.')
    except (OSError,ValueError,TypeError,KeyError):
        questions=None
        app.logger.warning('Developer survey disabled: configuration or persistent storage path is unavailable.')
    # Fail closed if EPR auth is disabled: never offer a public form.
    def active_user(admin=False):
        def decorate(fn):
            @wraps(fn)
            def wrapped(*a,**kw):
                user=getattr(g,'epr_user',None)
                if not app.config.get('EPR_AUTH_ENABLED') or not user:
                    return jsonify(error='Sign in with your approved EPR account.'),401
                if not user.get('approved') or not user.get('active') or not user.get('account_id'):
                    return jsonify(error='Approved active EPR access is required.'),403
                if admin and (user.get('role')!='admin' or not user.get('is_superadmin')):
                    return jsonify(error='Survey owner access is required.'),403
                if questions is None:
                    return jsonify(error='Survey is not available yet.'),503
                return fn(user,*a,**kw)
            return wrapped
        return decorate

    def read_responses():
        value=_read_json(directory/'responses.json',{})
        if not isinstance(value,dict):
            raise ValueError('Invalid private survey store.')
        return value

    @app.get(PAGE)
    @active_user()
    def developer_survey_page(user):
        template=(assets/'index.html').read_text(encoding='utf-8-sig')
        safe_config=json.dumps(questions,ensure_ascii=True).replace('<','\\u003c')
        return Response(template.replace('__SURVEY_QUESTIONS__',safe_config),mimetype='text/html')

    @app.get(ASSET)
    @active_user()
    def developer_survey_asset(user):
        return send_file(assets/'hero-illustration.svg',mimetype='image/svg+xml',conditional=False)

    @app.get(STATUS)
    @active_user()
    def developer_survey_status(user):
        try:
            with store_lock(directory):
                key=_account_key(directory,user['account_id'])
                return jsonify(submitted=key in read_responses())
        except (OSError,ValueError):
            return jsonify(error='Survey storage unavailable.'),503

    @app.post(SUBMIT)
    @active_user()
    def developer_survey_submit(user):
        # EPR auth's before_request already validates active/approved user and same-origin/CSRF.
        if not request.is_json:
            return jsonify(error='Expected JSON response.'),400
        if request.content_length is not None and request.content_length>MAX_BODY:
            return jsonify(error='Response is too large.'),413
        try:
            raw=request.stream.read(MAX_BODY+1)
            if len(raw)>MAX_BODY:
                return jsonify(error='Response is too large.'),413
            answers=validate_answers(questions,json.loads(raw))
        except (ValueError,UnicodeError):
            return jsonify(error='Invalid response. Answer every question using the offered options.'),400
        try:
            with store_lock(directory):
                key=_account_key(directory,user['account_id'])
                responses=read_responses()
                if key in responses:
                    return jsonify(error='A response is already recorded.'),409
                responses[key]={'answers':answers,'version':1}
                save_private(directory/'responses.json',responses)
                return jsonify(ok=True),201
        except (OSError,ValueError):
            return jsonify(error='Survey storage unavailable.'),503

    def aggregate():
        with store_lock(directory):
            responses=read_responses()
        counts={q['id']:Counter() for q in questions}
        for row in responses.values():
            for a in row['answers']:
                counts[a['id']].update(a['options'])
        return {'response_count':len(responses),'questions':[
            {'id':q['id'],'question':q['question'],'multi':bool(q.get('multi')),
             'options':[{'label':opt,'count':counts[q['id']][opt]} for opt in _allowed_options(q)]}
            for q in questions],
            'privacy':'Aggregate counts only. Other free-text is not shown; one response per account.'}

    @app.get(RESULTS)
    @active_user(admin=True)
    def developer_survey_results(user):
        try:
            return jsonify(aggregate())
        except (OSError,ValueError,KeyError,TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    @app.get(ADMIN_PAGE)
    @active_user(admin=True)
    def developer_survey_admin_page(user):
        try:
            data=aggregate()
        except (OSError,ValueError,KeyError,TypeError):
            return jsonify(error='Survey storage unavailable.'),503
        cards=''.join('<section><h2>'+escape(q['question'])+'</h2><ul>'+''.join('<li>'+escape(o['label'])+': <b>'+str(o['count'])+'</b></li>' for o in q['options'])+'</ul></section>' for q in data['questions'])
        return Response('<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>EPR Survey Results</title><style>body{background:#f3f6fa;color:#182b43;font:16px/1.6 system-ui;max-width:920px;margin:auto;padding:28px}section{background:white;padding:20px;border:1px solid #dbe5ee;border-radius:12px;margin:14px 0}h2{font-size:19px}li{margin:7px 0}</style><h1>Developer workflow survey results</h1><p><strong>'+str(data['response_count'])+' total responses</strong></p><p>'+escape(data['privacy'])+'</p>'+cards,mimetype='text/html')
