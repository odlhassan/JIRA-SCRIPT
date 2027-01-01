"""Run the real survey routes with an isolated synthetic EPR fixture."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import threading

from werkzeug.serving import make_server

from developer_survey_service import ADMIN_PAGE, ASSET, DASHBOARD, PAGE, PROFILE, STATUS, SUBMIT
from test_developer_survey import ASSETS, SurveyTest

LOOPBACK = '127.0.0.1'
OWNER_COOKIE = 'epr_jira_session=' + 'a' * 64
SYNTHETIC_RESPONDENTS = (
    ('Avery Quinn', 1.5, False),
    ('Cameron Ellis', 2, False),
    ('Drew Moreno', 4, False),
    ('Harper Flynn', 5, False),
    ('Jordan Vale', 7.5, False),
    ('Morgan Reyes', 9, False),
    ('Rowan Blake', 6, True),
    ('Sasha Reed', 12, True),
    ('Taylor Lane', None, False),
)
PREVIEW_ROUTES = {ADMIN_PAGE, ASSET, DASHBOARD, PAGE, PROFILE, STATUS,
                  '/api/admin/developer-workflow-survey/responses.xlsx',
                  '/api/admin/developer-workflow-survey/summary.pdf'}


def choice(raw):
    return raw['label'] if isinstance(raw, dict) else raw


def submission(test, index):
    answers = []
    for question_index, question in enumerate(test.questions):
        options = [choice(raw) for raw in question['options']]
        first = 0 if index % 4 < 2 else (index + question_index) % len(options)
        selected = [options[first]]
        if question.get('multi') and index % 3 == 0 and len(options) > 2:
            second = (first + 1) % (len(options) - 1)
            exclusive = question.get('exclusive') or ('No difficulties' if question['id'] == 'friction' else None)
            if exclusive not in (options[first], options[second]) and second != first:
                selected.append(options[second])
        other = ''
        if index == 0 and 'Other' in options:
            selected = ['Other']
            other = 'Synthetic example: <workflow notes> and a short release checklist.'
        elif 'Other' in selected and index >= len(SYNTHETIC_RESPONDENTS):
            other = 'SYNTHETIC PRIVATE DETAIL'
        answers.append({'id': question['id'], 'options': selected, 'other': other})
    return {'answers': answers}


def seed_responses(test):
    identities = [name for name, _, _ in SYNTHETIC_RESPONDENTS] + ['Synthetic Private One', 'Synthetic Private Two']
    for index, name in enumerate(identities):
        session_id = test.approve('browser-fixture-' + str(index))
        session_path = test.oauth / (session_id + '.json')
        session = json.loads(session_path.read_text(encoding='utf-8'))
        session['epr_identity']['display_name'] = name
        session_path.write_text(json.dumps(session), encoding='utf-8')
        payload = submission(test, index)
        headers = dict(test.headers)
        if index < len(SYNTHETIC_RESPONDENTS):
            payload['sharing'] = 'owner-v1'
            headers['X-EPR-CSRF'] = session['epr_csrf']
        response = test.client.post(SUBMIT, json=payload, headers=headers)
        if response.status_code != 201:
            raise RuntimeError(f'Fixture submission {index} failed with status {response.status_code}: {response.get_json()}')
    test.login()
    dashboard = test.client.get(DASHBOARD).get_json()
    profiles = {response['name']: response['id'] for response in dashboard['responses']}
    for name, years, lead in SYNTHETIC_RESPONDENTS:
        response = test.client.post(PROFILE, json={'id': profiles[name], 'years': years, 'lead': lead},
                                    headers=test.headers)
        if response.status_code != 200:
            raise RuntimeError(f'Fixture profile {name} failed with status {response.status_code}: {response.get_json()}')


def preview_app(app, port):
    def with_synthetic_owner(environ, start_response):
        if environ.get('HTTP_HOST') != f'{LOOPBACK}:{port}' or environ.get('PATH_INFO') not in PREVIEW_ROUTES:
            start_response('404 Not Found', [('Content-Type', 'text/plain')])
            return [b'Synthetic survey preview routes only.']
        # Supply the isolated test cookie server-side. The browser keeps its own cookies.
        environ['HTTP_COOKIE'] = OWNER_COOKIE
        return app(environ, start_response)
    return with_synthetic_owner


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--preview', type=int, metavar='PORT', help='Serve synthetic results on loopback until stopped')
    args = parser.parse_args()
    test = SurveyTest()
    test.setUp()
    try:
        test.questions = json.loads((ASSETS / 'questions.json').read_text(encoding='utf-8'))
        seed_responses(test)
        if args.preview:
            with make_server(LOOPBACK, args.preview, preview_app(test.app, args.preview), threaded=True) as server:
                print(f'Synthetic survey preview: http://{LOOPBACK}:{server.server_port}{ADMIN_PAGE}', flush=True)
                try:
                    server.serve_forever()
                except KeyboardInterrupt:
                    pass
            return
        test.approve()
        with make_server(LOOPBACK, 0, test.app, threaded=True) as server:
            worker = threading.Thread(target=server.serve_forever, daemon=True)
            worker.start()
            env = dict(os.environ, SURVEY_TEST_URL=f'http://{LOOPBACK}:{server.server_port}')
            try:
                subprocess.run(['node', str(Path(__file__).with_name('test_developer_survey_browser.cjs'))],
                               env=env, check=True, timeout=90)
            finally:
                server.shutdown()
                worker.join()
    finally:
        test.doCleanups()


if __name__ == '__main__':
    main()
