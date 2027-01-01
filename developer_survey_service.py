"""Isolated authenticated developer workflow survey. No existing EPR reports are changed."""
from contextlib import contextmanager
from collections import Counter
from functools import wraps
from io import BytesIO
import hashlib
import hmac
import json
import os
from pathlib import Path
import re
import secrets
from threading import RLock

from flask import Response, g, jsonify, request, send_file
from jira_oauth import save_private

PAGE = '/developer-workflow-survey.html'
ASSET = '/developer-workflow-survey/hero-illustration.svg'
STATUS = '/api/developer-workflow-survey/status'
SUBMIT = '/api/developer-workflow-survey/submit'
RESULTS = '/api/admin/developer-workflow-survey/results'
DASHBOARD = '/api/admin/developer-workflow-survey/dashboard'
PROFILE = '/api/admin/developer-workflow-survey/profile'
RESPONSES_XLSX = '/api/admin/developer-workflow-survey/responses.xlsx'
SUMMARY_PDF = '/api/admin/developer-workflow-survey/summary.pdf'
ADMIN_PAGE = '/settings/developer-workflow-survey-results'
MAX_BODY = 16_384
OWNER_SHARING = 'owner-v1'
NAMED_FORM_VERSION = 'named-v2'
LEGACY_REVIEW_VERSION = 'legacy-review-v1'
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

def _survey_json():
    if not request.is_json:
        raise ValueError('Expected JSON.')
    if request.content_length is not None and request.content_length > MAX_BODY:
        raise OverflowError('Request is too large.')
    raw = request.stream.read(MAX_BODY + 1)
    if len(raw) > MAX_BODY:
        raise OverflowError('Request is too large.')
    body = json.loads(raw)
    if not isinstance(body, dict):
        raise ValueError('Expected a JSON object.')
    return body

def _senior_years():
    values = request.args.getlist('senior_years') or ['5']
    if len(values) != 1 or not re.fullmatch(r'[0-9]{1,2}', values[0]):
        raise ValueError('Senior threshold must be a whole number from 1 to 50.')
    value = int(values[0])
    if not 1 <= value <= 50:
        raise ValueError('Senior threshold must be a whole number from 1 to 50.')
    return value

def _respondent_name(user):
    name = user.get('display_name')
    return name.strip() if isinstance(name, str) else ''

def _share_response(row, display_name):
    row['owner_sharing'] = {
        'consent': OWNER_SHARING,
        'id': secrets.token_hex(16),
        'name': display_name,
        'years': None,
        'lead': False,
    }

def _shared_profile(row):
    profile = row.get('owner_sharing')
    if isinstance(profile, dict) and profile.get('consent') == OWNER_SHARING:
        return profile
    return None

def _legacy_review_token(key, csrf_token):
    return hmac.new(bytes.fromhex(key), f'{LEGACY_REVIEW_VERSION}:{csrf_token}'.encode(), hashlib.sha256).hexdigest()

def _experience_group(years, lead, senior_years):
    if lead:
        return 'lead'
    if years is None:
        return 'unknown'
    return 'senior' if years >= senior_years else 'junior'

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

    @app.after_request
    def developer_survey_no_store(response):
        if request.path in (PAGE, ASSET, STATUS, SUBMIT, RESULTS, DASHBOARD, PROFILE,
                            RESPONSES_XLSX, SUMMARY_PDF, ADMIN_PAGE):
            response.headers['Cache-Control'] = 'no-store, private'
        return response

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
                row = read_responses().get(key)
                shared = row is not None and _shared_profile(row) is not None
                csrf_token = user.get('csrf_token', '')
                data = {'submitted': row is not None, 'shared': shared,
                        'sharing_token': csrf_token, 'display_name': _respondent_name(user)}
                if row is not None and not shared and csrf_token and request.args.get('review') == 'own':
                    data['answers'] = validate_answers(questions, {'answers': row['answers']})
                    data['review_token'] = _legacy_review_token(key, csrf_token)
                return jsonify(data)
        except (OSError, ValueError, KeyError, TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    @app.post(SUBMIT)
    @active_user()
    def developer_survey_submit(user):
        try:
            body = _survey_json()
            share_saved = body.get('review_version') == LEGACY_REVIEW_VERSION
            named_submission = body.get('submission_version') == NAMED_FORM_VERSION
            if not share_saved and not named_submission:
                return jsonify(error='Refresh the survey to read the current named-response notice before submitting.',
                               code='form_version_required'),428
            # The form or review must belong to the same session as this confirmation.
            token = user.get('csrf_token', '')
            supplied = request.headers.get('X-EPR-CSRF', '')
            if not token or not hmac.compare_digest(token.encode(), supplied.encode()):
                return jsonify(error='Refresh the survey before sharing your named response.'),403
            display_name = _respondent_name(user)
            if not display_name:
                return jsonify(error='Sign in again to load your EPR display name before submitting.'),403
            if body.pop('display_name', None) != display_name:
                return jsonify(error='Refresh the survey and confirm your current EPR display name.'),409
            if share_saved:
                if set(body) != {'review_version', 'review_token'} or not isinstance(body['review_token'], str):
                    return jsonify(error='Review your saved response before sharing it.'),400
                if not re.fullmatch(r'[a-f0-9]{64}', body['review_token']):
                    return jsonify(error='Review your saved response before sharing it.'),403
            else:
                body.pop('submission_version')
                answers = validate_answers(questions, body)
        except OverflowError:
            return jsonify(error='Response is too large.'),413
        except (ValueError, RecursionError):
            return jsonify(error='Invalid response. Answer every question using the offered options.'),400
        try:
            with store_lock(directory):
                key=_account_key(directory,user['account_id'])
                responses=read_responses()
                if share_saved:
                    row = responses.get(key)
                    if row is None:
                        return jsonify(error='No saved response to share.'),404
                    expected = _legacy_review_token(key, token)
                    if not hmac.compare_digest(expected.encode(), body['review_token'].encode()):
                        return jsonify(error='Review your saved response before sharing it.'),403
                    if _shared_profile(row) is None:
                        validate_answers(questions, {'answers': row['answers']})
                        _share_response(row, display_name)
                        save_private(directory/'responses.json', responses)
                    return jsonify(ok=True, shared=True)
                if key in responses:
                    return jsonify(error='A response is already recorded.', code='already_submitted'),409
                row = {'answers': answers, 'version': 1}
                _share_response(row, display_name)
                responses[key] = row
                save_private(directory/'responses.json',responses)
                return jsonify(ok=True, shared=True),201
        except (OSError, ValueError, KeyError, TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    def aggregate(responses):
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
            with store_lock(directory):
                responses = read_responses()
            return jsonify(aggregate(responses))
        except (OSError,ValueError,KeyError,TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    def dashboard(senior_years):
        with store_lock(directory):
            responses = read_responses()
        data = aggregate(responses)
        shared = []
        for row in responses.values():
            profile = _shared_profile(row)
            if profile is None:
                continue
            years, lead = profile['years'], profile['lead']
            shared.append({'id': profile['id'], 'name': profile['name'], 'years': years,
                           'lead': lead, 'group': _experience_group(years, lead, senior_years),
                           'answers': validate_answers(questions, {'answers': row['answers']})})
        return {'response_count': data['response_count'], 'private_count': len(responses) - len(shared),
                'senior_years': senior_years, 'questions': data['questions'], 'responses': shared}

    @app.get(DASHBOARD)
    @active_user(admin=True)
    def developer_survey_dashboard(user):
        try:
            senior_years = _senior_years()
        except ValueError as exc:
            return jsonify(error=str(exc)),400
        try:
            return jsonify(dashboard(senior_years))
        except (OSError, ValueError, KeyError, TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    @app.post(PROFILE)
    @active_user(admin=True)
    def developer_survey_profile(user):
        try:
            body = _survey_json()
            if set(body) != {'id', 'years', 'lead'}:
                raise ValueError('Expected a response ID, years and lead selection.')
            response_id, years, lead = body['id'], body['years'], body['lead']
            if not isinstance(response_id, str) or not re.fullmatch(r'[a-f0-9]{32}', response_id):
                raise ValueError('Invalid response ID.')
            if years is not None and (type(years) not in (int, float) or not 0 <= years <= 70):
                raise ValueError('Years must be a number from 0 to 70 or blank.')
            if not isinstance(lead, bool):
                raise ValueError('Lead selection must be true or false.')
        except OverflowError:
            return jsonify(error='Request is too large.'),413
        except (ValueError, RecursionError) as exc:
            return jsonify(error=str(exc)),400
        try:
            with store_lock(directory):
                responses = read_responses()
                for row in responses.values():
                    profile = _shared_profile(row)
                    if profile is not None and profile['id'] == response_id:
                        profile.update(years=years, lead=lead)
                        save_private(directory/'responses.json', responses)
                        return jsonify(ok=True)
            return jsonify(error='Shared response not found.'),404
        except (OSError, ValueError, KeyError, TypeError):
            return jsonify(error='Survey storage unavailable.'),503

    def export_results(filename, mimetype, build):
        try:
            senior_years = _senior_years()
        except ValueError as exc:
            return jsonify(error=str(exc)),400
        try:
            contents = build(dashboard(senior_years))
        except (OSError, ValueError, KeyError, TypeError):
            return jsonify(error='Survey export unavailable.'),503
        return send_file(BytesIO(contents), mimetype=mimetype, as_attachment=True,
                         download_name=filename, conditional=False)

    @app.get(RESPONSES_XLSX)
    @active_user(admin=True)
    def developer_survey_xlsx(user):
        from developer_survey_exports import build_xlsx
        return export_results('developer-workflow-survey-responses.xlsx',
                              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', build_xlsx)

    @app.get(SUMMARY_PDF)
    @active_user(admin=True)
    def developer_survey_pdf(user):
        from developer_survey_exports import build_pdf
        return export_results('developer-workflow-survey-summary.pdf', 'application/pdf', build_pdf)

    @app.get(ADMIN_PAGE)
    @active_user(admin=True)
    def developer_survey_admin_page(user):
        if not (assets/'results.html').is_file():
            return jsonify(error='Survey results page is unavailable.'),503
        return send_file(assets/'results.html', mimetype='text/html', conditional=False)
