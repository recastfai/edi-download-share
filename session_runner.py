"""Keep a scoped worker alive for reviewed retries, without saving credentials."""
import json
from copy import deepcopy
import os
from pathlib import Path
import subprocess
import sys
import time
import tempfile
import uuid

from session_secret import SessionSecret
from edi_util import safe_child, redact_data, redact_log


def _read_state_json(root, name):
    path = safe_child(root, name)
    with path.open('rb') as stream:
        data = stream.read(65537)
    if len(data) > 65536:
        raise ValueError('invalid_session_state')
    return json.loads(data)


def run_session(run_once, load_job, job_path, *, pause=time.sleep):
    secret = SessionSecret()
    secret.replace(os.environ.pop('CERT_PW', ''))
    try:
        return _run_session(run_once, load_job, job_path, secret, pause=pause)
    finally:
        os.environ.pop('CERT_PW', None)
        secret.clear()


def _run_session(run_once, load_job, job_path, secret, *, pause):
    job = deepcopy(load_job(job_path))
    state_dir = Path(job['session_state_dir'])
    if not state_dir.is_absolute():
        raise ValueError('Absolute session state directory required')
    state_dir = safe_child(state_dir, state_dir)
    state_dir.mkdir(parents=True, exist_ok=True)
    state_path = safe_child(state_dir, 'edi-session-state.json')
    command_path = safe_child(state_dir, 'edi-session-command.json')
    session_id = str(uuid.uuid4())
    state = {'session_id':session_id, 'companies':job['companies'], 'months':job['months'],
             'sites':job.get('sites', ['nps', 'health', 'comwel']),
             'running':False, 'credential_available':secret.present, 'review_required':False,
             'state':'starting', 'host':'worker'}

    def persist(status, running=False, review=False):
        state.update(state=status, running=running, review_required=review,
                     credential_available=secret.present)
        target = safe_child(state_dir, state_path)
        fd, name = tempfile.mkstemp(prefix='.edi-session-', suffix='.tmp', dir=state_dir)
        temporary = Path(name)
        try:
            with os.fdopen(fd, 'w', encoding='utf-8') as stream:
                json.dump(state, stream, ensure_ascii=False, indent=2)
            safe_child(state_dir, temporary).replace(safe_child(state_dir, target))
        finally:
            safe_child(state_dir, temporary).unlink(missing_ok=True)

    def cancelled():
        stop = os.environ.get('EDI_STOP_FILE')
        return bool(stop and Path(stop).is_file())

    try:
        if not secret.present:
            persist('waiting_for_password')
            return 3
        while not cancelled():
            if load_job(job_path) != job:
                print('SESSION_END=job_changed', flush=True)
                return 1
            persist('running', running=True)
            # run_periods owns semantic subset validation; this host guards files.
            safe_child(state_dir, 'edi-attempt-selection.json')
            os.environ['CERT_PW'] = secret.reveal_for_worker()
            try:
                code = run_once()
            finally:
                os.environ.pop('CERT_PW', None)
            if code in (0, 3):
                secret.clear()
                persist('downloads_complete' if code == 0 else 'waiting_for_password')
                return code
            if cancelled():
                break
            review = code == 2
            persist('authentication_review' if review else 'paused', review=review)
            print('>> 수집은 중지됐지만 이번 작업의 비밀번호는 메모리에 유지됩니다. 재입력하지 마세요.', flush=True)
            print('>> 원인 수정 후 재개 명령을 기다립니다. 이 창을 닫으면 보관값을 폐기합니다.', flush=True)
            try:
                report = _read_state_json(Path(job['directory']), 'periods-status.json')
                if any(type(report[key]) is not int or report[key] < 0 for key in ('received', 'expected')):
                    raise ValueError('invalid_session_state')
                print('PERIODS_PROGRESS=' + json.dumps({'state':'needs_attention',
                    'received':report['received'], 'expected':report['expected']}), flush=True)
            except (OSError, ValueError, KeyError):
                pass
            while not cancelled():
                command = None
                if safe_child(state_dir, command_path).is_file():
                    try:
                        command = _read_state_json(state_dir, command_path)
                    except (OSError, ValueError):
                        pass
                if isinstance(command, dict):
                    safe_child(state_dir, command_path).unlink()
                    if (command.get('session_id') != session_id
                            or set(command) != {'session_id', 'action'}):
                        pause(0.5)
                        continue
                    action = command.get('action')
                    if action == 'release':
                        return 1
                    if action == 'resume' and not review:
                        break
                    if action == 'resume_after_review' and review:
                        print('>> 인증 실패 원인 검토 후 단일 재개 요청을 받았습니다.', flush=True)
                        break
                pause(0.5)
        return 1
    finally:
        os.environ.pop('CERT_PW', None)
        secret.clear()
        if state['state'] not in ('downloads_complete', 'waiting_for_password'):
            persist('closed')
        else:
            persist(state['state'])


def entrypoint(run_once, load_job, argv):
    # Explicit per-job opt-in also works with older GUI launchers; no UI credential read.
    try:
        path = argv[argv.index('--job') + 1]
    except (ValueError, IndexError):
        return run_once()
    job = load_job(path)
    if job.get('keep_password_for_session') is True and os.environ.get('EDI_SESSION_OWNER') not in ('gui', 'worker'):
        return run_session(lambda: fresh_attempt(argv), load_job, path)
    return run_once()


def fresh_attempt(argv):
    """A new child reads deployed fixes; the session host retains only the credential."""
    env = os.environ.copy()
    env['EDI_SESSION_OWNER'] = 'worker'
    password = env.get('CERT_PW', '')
    process = None
    try:
        cmd = [sys.executable, '-u', '-B', str(Path(__file__).with_name('run_periods.py')), *argv[1:]]
        process = subprocess.Popen(cmd, cwd=Path(__file__).resolve().parent, env=env,
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding='utf-8',
            errors='replace', bufsize=1, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        env.pop('CERT_PW', None)
        for line in process.stdout:
            if line.startswith('PERIODS_PROGRESS='):
                try:
                    value = json.loads(line.split('=', 1)[1])
                    if (not isinstance(value, dict) or set(value) != {'state', 'received', 'expected'}
                            or value['state'] not in {'starting', 'waiting_for_login', 'waiting_for_security_bridge',
                                'waiting_for_security_confirmation', 'downloading', 'stopped', 'authentication_failed',
                                'login_not_started', 'site_preparation_failed', 'needs_attention',
                                'certificate_check_failed', 'downloads_complete', 'failed', 'partial', 'complete',
                                'waiting_for_browser_certificate', 'waiting_for_certificate_input',
                                'security_input_required', 'password_submitted'}
                            or any(type(value[key]) is not int or value[key] < 0 for key in ('received', 'expected'))):
                        raise ValueError('invalid_progress')
                    line = 'PERIODS_PROGRESS=' + json.dumps(redact_data(value, password)) + '\n'
                except (TypeError, ValueError, KeyError):
                    line = 'SESSION_EVENT=invalid_progress\n'
            else:
                line = redact_log(line, password)
            print(line, end='', flush=True)
        return process.wait()
    finally:
        env.pop('CERT_PW', None)
        password = None
        if process is not None:
            try:
                if process.poll() is None:
                    process.terminate()
                    try:
                        process.wait(timeout=10)
                    except subprocess.TimeoutExpired:
                        process.kill()
                        process.wait(timeout=10)
            finally:
                close_output = getattr(process.stdout, 'close', None)
                if callable(close_output):
                    close_output()
