"""Collect a scoped multi-month job using one live browser per insurance site."""
import argparse
from contextlib import nullcontext
import json
import os
from pathlib import Path
import queue
import re
import subprocess
import sys
import threading
import time

import edi_util

MARKERS = {'nps': ('국민연금가입자내역',),
           'health': ('사업장고지내역서(건강)',),
           'comwel': ('고용보험가입자내역', '산재보험가입자내역')}

# Operational ceilings, not measured portal SLAs; validate on a separate employee PC.
LOGIN_DEADLINE = 420
UNIT_DEADLINE = 240
CLEANUP_DEADLINE = 30
PROCESS_REAP_DEADLINE = 5
ACTION_TIMEOUT_MS = 15000
NAVIGATION_TIMEOUT_MS = 30000
SITE_CODES = {'session_expired', 'authentication_required', 'site_structure_changed',
              'browser_closed', 'site_timeout', 'unexpected_site_error', 'site_disabled',
              'unclassified_download_failure', 'popup_blocked'}
UNIT_CODES = {'company_not_selected', 'company_switch_unconfirmed', 'management_number_missing',
              'missing_or_invalid_original', 'not_enrolled_unverified', 'notice_not_issued',
              'no_subscribers', 'management_number_conflict'}
PROGRESS_KEYS = ('state', 'reason', 'site', 'company', 'month', 'login_stage', 'received',
                 'expected', 'missing', 'collector_phase', 'site_result')


# 실행기록 JSON(공유될 수 있음)에는 원문 대신 이 구조화 값만 남긴다. 원문은 로컬 log의 PERIODS_DETAIL.
DETAIL_CODES = frozenset(('no_result', 'no_exact_match', 'other', 'mapping', 'health_notice'))


class CollectionError(RuntimeError):
    def __init__(self, code, detail='', detail_code=''):
        if code not in SITE_CODES | UNIT_CODES | {'cancelled', 'authentication_failed'}:
            raise ValueError('Unknown collection error code')
        self.code = code
        self.detail = detail
        self.detail_code = detail_code
        super().__init__(code)


def _selection_detail_code(message):
    message = str(message or '')
    return 'no_result' if '검색결과0' in message else 'no_exact_match' if '정확일치 없음' in message else 'other'


def allowed_sites(job):
    sites = job.get('sites') or list(MARKERS)
    if (not isinstance(sites, (list, tuple)) or not sites or len(set(sites)) != len(sites)
            or any(site not in MARKERS for site in sites)):
        raise ValueError('Job sites must be a unique known subset')
    return list(sites)


def selected_sites(job, sites=None):
    allowed = allowed_sites(job)
    selected = allowed if sites is None else sites
    if (not isinstance(selected, (list, tuple)) or not selected or len(set(selected)) != len(selected)
            or any(site not in allowed for site in selected)):
        raise ValueError('Attempt sites cannot expand the job scope')
    return list(selected)


def load_job(path):
    job = json.loads(Path(path).read_text(encoding='utf-8'))
    if not job.get('companies') or len(set(job['companies'])) != len(job['companies']):
        raise ValueError('Unique company names are required')
    if any(not isinstance(name, str) or not name.strip() for name in job['companies']):
        raise ValueError('Empty company name')
    if not job.get('months') or len(set(job['months'])) != len(job['months']):
        raise ValueError('Unique months are required')
    if any(not re.fullmatch(r'\d{4}(0[1-9]|1[0-2])', month) for month in job['months']):
        raise ValueError('Invalid YYYYMM')
    if not Path(job['directory']).is_absolute():
        raise ValueError('Absolute output directory required')
    allowed_sites(job)
    return job


def expected(job, company, month, engine):
    return [Path(job['directory']) / month / (edi_util.sanitize_filename(f'{company}_{marker}_{month}') + '.xlsx')
            for marker in MARKERS[engine]]


def consume_attempt_selection(job):
    """One-shot subset selection for an already scoped resident session."""
    if not job.get('session_state_dir'):
        return None
    root = Path(job['session_state_dir'])
    path = root / 'edi-attempt-selection.json'
    if not path.is_file():
        return None
    selection = json.loads(path.read_text(encoding='utf-8'))
    state = json.loads((root / 'edi-session-state.json').read_text(encoding='utf-8'))
    if not state.get('session_id') or selection.get('session_id') != state['session_id']:
        raise ValueError('Attempt selection belongs to another session')
    if selection.get('companies') != job['companies'] or selection.get('months') != job['months']:
        raise ValueError('Attempt selection cannot change companies or months')
    sites = selected_sites(job, selection.get('sites'))
    selection['sites'] = sites
    if selection.get('health_login', 'native') not in ('native', 'browser'):
        raise ValueError('Unknown health login mode')
    executable = selection.get('browser_executable')
    if executable is not None and (not isinstance(executable, str) or not Path(executable).is_absolute()
                                   or not Path(executable).is_file()):
        raise ValueError('Browser executable must be an existing absolute path')
    profile_name = selection.get('profile_name')
    if profile_name is not None and (not isinstance(profile_name, str)
                                    or not re.fullmatch(r'[A-Za-z0-9_-]{1,48}', profile_name)):
        raise ValueError('Invalid EDI profile name')
    if selection.get('health_keyboard_setup', False) is not False:
        raise ValueError('Optional keyboard installation cannot be a login prerequisite')
    path.unlink()
    return selection


def browser_settings(job, engine, report):
    import common as C
    if job.get('workflow'):
        from owned_profile import prepare
        profile = prepare(Path(__file__).resolve().parent, engine)
        return nullcontext(str(profile)), {'channel': 'chrome', 'chromium_sandbox': True}
    options = {'channel': 'chrome'}
    if report.get('browser_executable'):
        options = {'channel': 'chromium', 'executable_path': report['browser_executable']}
    if report.get('profile_name'):
        root = Path(job['session_state_dir']) / 'edi-browser-profiles' / report['profile_name'] / engine
        root.mkdir(parents=True, exist_ok=True)
        return nullcontext(str(root)), options
    return C.browser_profile(), options


def missing(job, company, month, engine):
    return [path for path in expected(job, company, month, engine)
            if not path.is_file() or not edi_util.verify_xlsx(str(path))[0]]


def pending(job, engine):
    return [(company, month) for month in job['months'] for company in job['companies']
            if missing(job, company, month, engine)]


def inventory(job):
    engines = allowed_sites(job)
    paths = [path for month in job['months'] for company in job['companies']
             for engine in engines for path in missing(job, company, month, engine)]
    total = len(job['months']) * len(job['companies']) * sum(len(MARKERS[engine]) for engine in engines)
    return {'received': total - len(paths), 'expected': total,
            'missing': [str(path.relative_to(job['directory'])) for path in paths]}


def persist(job, report):
    report.update(inventory(job), updated_at=time.strftime('%Y-%m-%d %H:%M:%S'))
    target = Path(job['directory']) / 'periods-status.json'
    temporary = target.with_suffix('.tmp')
    payload = json.dumps(edi_util.redact_data(report, os.environ.get('CERT_PW')), ensure_ascii=False, indent=2)
    temporary.write_text(payload, encoding='utf-8')
    temporary.replace(target)
    print('PERIODS_PROGRESS=' + json.dumps({key: report[key] for key in ('state', 'received', 'expected')}, ensure_ascii=False), flush=True)


def cancelled():
    return bool(os.environ.get('EDI_STOP_FILE') and Path(os.environ['EDI_STOP_FILE']).exists())


def _finish_site(report, engine, tasks, state, reason, start_step):
    attempted = {(step.get('company'), step.get('month')) for step in report['steps'][start_step:]}
    report.update(state=state, reason=reason)
    report['site_result'] = dict(site=engine, state=state, reason=reason,
        unattempted=[dict(site=engine, company=company, month=month, reason=reason)
                     for company, month in tasks if (company, month) not in attempted])


def _error_code(exc):
    code = getattr(exc, 'code', None)
    if isinstance(code, str) and code in SITE_CODES | UNIT_CODES | {'cancelled', 'authentication_failed'}:
        return code
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
    return 'site_timeout' if isinstance(exc, PlaywrightTimeoutError) else 'unexpected_site_error'


def _collect_site_impl(job, engine, tasks, report, *, on_progress=None):
    """In-process engine adapter. Public collect_site supplies its process deadline."""
    selected_sites(job, [engine])
    if any(company not in job['companies'] or month not in job['months'] for company, month in tasks):
        raise ValueError('Collection tasks cannot expand the job scope')
    import common as C
    from playwright.sync_api import sync_playwright

    # Browser security permission prompts remain user-controlled.
    C.LOGIN_FAILED = False
    C.LOGIN_STAGE = 'preparing'
    previous_progress = C.LOGIN_PROGRESS
    previous_allow = C.click_allow
    report.setdefault('steps', [])
    start_step = len(report['steps'])

    def save_report():
        persist(job, report)
        if on_progress is not None:
            on_progress()

    def login_progress(stage):
        report.update(state=stage, login_stage=stage)
        save_report()

    module = __import__('edi_' + engine)
    report.pop('site_result', None)
    report.update(state='waiting_for_login', reason='', site=engine, company=None, month=None,
                  login_stage='preparing', collector_phase='login')
    save_report()
    print('PERIODS_SITE=' + engine, flush=True)
    print('>> 브라우저의 로컬 연결 권한 요청은 사용자가 직접 확인해야 합니다. 사이트별 로그인은 한 번만 진행합니다.', flush=True)
    profile_scope, browser_options = browser_settings(job, engine, report)
    with profile_scope as profile, sync_playwright() as pw:
        ctx = pw.chromium.launch_persistent_context(profile, **browser_options, headless=False,
                    env=C.browser_env(), accept_downloads=True,
                    viewport={'width': 1024 if engine == 'health' else 1280,
                              'height': 768 if engine == 'health' else 1024})
        pg = ctx.pages[0]
        ctx.set_default_timeout(ACTION_TIMEOUT_MS)
        ctx.set_default_navigation_timeout(NAVIGATION_TIMEOUT_MS)
        C.observe_browser(pg)
        if engine == 'health':
            from health_browser import user_security_dialog
            pg.on('dialog', user_security_dialog)
        else:
            pg.on('dialog', C.on_dialog)
        C.LOGIN_PROGRESS = login_progress
        C.click_allow = lambda: False
        try:
            if engine == 'nps':
                pg.goto(module.URL, wait_until='domcontentloaded')
                pg.wait_for_timeout(2500)
                logged_in = module.semi_login(pg)
            elif engine == 'health':
                env = C.load_env(module.ENV)
                if report.get('health_login') == 'browser':
                    from health_browser import login
                    logged_in = login(pg, env.get('PFX_PATH'), os.environ['CERT_PW'])
                else:
                    logged_in = C.login_anysign(pg, os.environ['CERT_PW'], module.URL, env.get('CERT_NAME'))
            else:
                if not module.COMWEL_ENABLED:
                    raise CollectionError('site_disabled')
                logged_in = module.login(pg)
            if not logged_in:
                report['login_stage'] = C.LOGIN_STAGE
                if C.LOGIN_STAGE == 'stopped' or cancelled():
                    state, reason = 'stopped', 'cancelled'
                elif C.LOGIN_STAGE in ('password_entered', 'password_submitted'):
                    state, reason = 'failed', 'authentication_failed'
                else:
                    state, reason = 'failed', 'login_not_started'
                _finish_site(report, engine, tasks, state, reason, start_step)
                save_report()
                return False
            C.LOGIN_STAGE = 'authenticated'
            report['login_stage'] = 'authenticated'
            clients = module.load_clients() if engine == 'comwel' else {}
            fingerprints = {}
            run_names = {C.sanitize_filename(company) for company in job['companies']}
            for company, month in tasks:
                if cancelled():
                    _finish_site(report, engine, tasks, 'stopped', 'cancelled', start_step)
                    save_report()
                    return False
                report.update(state='downloading', reason='', company=company, month=month,
                              collector_phase='unit')
                save_report()
                print(f'>> {engine}: {company} / {month}', flush=True)
                try:
                    if C.browser_closed(pg):
                        raise CollectionError('browser_closed')
                    # Engines may expose a structured probe; free-form messages are never classified.
                    probe = getattr(module, 'collection_error_code', None)
                    if callable(probe):
                        code = probe(pg)
                        if isinstance(code, str) and code in SITE_CODES:
                            raise CollectionError(code)
                    if engine == 'nps':
                        module.close_notice(pg, ctx)
                        fr = module.get_appfr(pg)
                        if fr is None:
                            raise CollectionError('site_structure_changed')
                        selected = module.change_busi(fr, company, pg, ctx)
                        if not selected or not selected.get('ok'):
                            err = (selected or {}).get('err', '')
                            raise CollectionError('company_not_selected', err, _selection_detail_code(err))
                        verified, _ = module._confirm_switch(fr, company)
                        if not verified:
                            raise CollectionError('company_switch_unconfirmed')
                        outcome = module.download_one(fr, pg, company, month)
                        if outcome is not None and outcome == getattr(module, 'NOTICE_NOT_ISSUED', None):
                            raise CollectionError('notice_not_issued')
                    elif engine == 'health':
                        outcome = module.download_one(pg, ctx, company, month)
                    else:
                        mgmt = clients.get(company)
                        source = 'mapping' if mgmt else 'health_notice'
                        notice = edi_util.find_health_notice(job['directory'], company, loose=False)
                        noticed = edi_util.extract_mgmt(notice) if notice else None
                        if mgmt and noticed and mgmt != noticed and not module.confirmed(company):
                            raise CollectionError('management_number_conflict')
                        mgmt = mgmt or noticed
                        if not mgmt:
                            raise CollectionError('management_number_missing')
                        if month not in fingerprints:
                            poisoned, tainted = set(), set()
                            fingerprints[month] = (module._prefill_fingerprints(month, poisoned), tainted, poisoned)
                        seen, tainted, poisoned = fingerprints[month]
                        kinds = tuple(kind for kind, path in zip(('gy', 'sj'), expected(job, company, month, engine))
                                      if not path.is_file() or not edi_util.verify_xlsx(str(path))[0])
                        outcome = module.download_one(pg, company, mgmt, month, kinds, {}, seen, tainted, poisoned, run_names)
                        if outcome == 'NOT_ENROLLED':
                            # 미가입·위임 누락·관리번호 오류가 같은 문구라 관리번호 출처를 남겨야 다음 조사가 짧아진다.
                            raise CollectionError('not_enrolled_unverified', f'근로복지공단 사업장 없음 · 관리번호 출처={source}',
                                                  source)
                    if cancelled():
                        raise CollectionError('cancelled')
                    if engine == 'comwel' and outcome is False and getattr(module, 'only_empty', lambda *_: False)(company, month) is True:
                        raise CollectionError('no_subscribers')
                    if outcome is None or outcome is False:
                        raise CollectionError('unclassified_download_failure')
                    remaining = missing(job, company, month, engine)
                    if remaining:
                        raise CollectionError('missing_or_invalid_original')
                    report['steps'].append({'site': engine, 'company': company, 'month': month, 'ok': True})
                except Exception as exc:
                    code = 'cancelled' if cancelled() else _error_code(exc)
                    step = {'site': engine, 'company': company, 'month': month, 'ok': False, 'reason': code, 'error': code}
                    detail_code = getattr(exc, 'detail_code', '')
                    if detail_code in DETAIL_CODES:
                        step['detail_code'] = detail_code
                    report['steps'].append(step)
                    print(f'PERIODS_ERROR={engine}: {code}', flush=True)
                    # 회사 단위 실패는 사이트가 준 사유(후보 상호 등)를 남겨야 원인을 다시 조사하지 않는다.
                    detail = getattr(exc, 'detail', '') if isinstance(exc, CollectionError) else str(exc)
                    if code in UNIT_CODES and detail:
                        print(f'PERIODS_DETAIL={engine}: {company} / {month}: '
                              + edi_util.redact_log(detail, os.environ.get('CERT_PW'))[:300], flush=True)
                    if code in SITE_CODES or code in ('cancelled', 'authentication_failed'):
                        state = 'stopped' if code == 'cancelled' else 'failed'
                        _finish_site(report, engine, tasks, state, code, start_step)
                        save_report()
                        return False
                save_report()
            failures = [step for step in report['steps'][start_step:] if not step.get('ok')]
            reason = failures[0]['reason'] if failures else ''
            _finish_site(report, engine, tasks, 'partial' if failures else 'downloads_complete', reason, start_step)
            save_report()
            return not failures
        except Exception as exc:
            code = ('cancelled' if cancelled() else 'popup_blocked' if getattr(exc, 'code', '') == 'popup_blocked'
                    else 'authentication_failed' if C.LOGIN_STAGE in ('password_entered', 'password_submitted') else _error_code(exc))
            _finish_site(report, engine, tasks, 'stopped' if code == 'cancelled' else 'failed', code, start_step)
            save_report()
            return False
        finally:
            C.LOGIN_PROGRESS = previous_progress
            C.click_allow = previous_allow
            report['collector_phase'] = 'cleanup'
            save_report()
            try:
                ctx.close()
            except Exception:
                report.setdefault('site_result', {})['cleanup'] = 'failed'
                raise


class _WorkerOwner:
    """Own a Windows Job Object before the worker can create any descendants."""

    def __init__(self, process):
        if os.name != 'nt':
            raise RuntimeError('unsupported_supervisor_platform')
        import ctypes
        from ctypes import wintypes as W

        class Limits(ctypes.Structure):
            _fields_ = [('process_time', ctypes.c_int64), ('job_time', ctypes.c_int64),
                        ('flags', W.DWORD), ('min_working', ctypes.c_size_t),
                        ('max_working', ctypes.c_size_t), ('active', W.DWORD),
                        ('affinity', ctypes.c_size_t), ('priority', W.DWORD), ('scheduling', W.DWORD)]

        class IoCounters(ctypes.Structure):
            _fields_ = [(name, ctypes.c_uint64) for name in
                        ('read_ops', 'write_ops', 'other_ops', 'read_bytes', 'write_bytes', 'other_bytes')]

        class ExtendedLimits(ctypes.Structure):
            _fields_ = [('basic', Limits), ('io', IoCounters), ('process_memory', ctypes.c_size_t),
                        ('job_memory', ctypes.c_size_t), ('peak_process', ctypes.c_size_t),
                        ('peak_job', ctypes.c_size_t)]

        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, W.LPCWSTR]
        kernel.CreateJobObjectW.restype = W.HANDLE
        kernel.SetInformationJobObject.argtypes = [W.HANDLE, ctypes.c_int, ctypes.c_void_p, W.DWORD]
        kernel.SetInformationJobObject.restype = W.BOOL
        kernel.AssignProcessToJobObject.argtypes = [W.HANDLE, W.HANDLE]
        kernel.AssignProcessToJobObject.restype = W.BOOL
        kernel.GetProcessTimes.argtypes = [W.HANDLE] + [ctypes.POINTER(W.FILETIME)] * 4
        kernel.GetProcessTimes.restype = W.BOOL
        kernel.CloseHandle.argtypes = [W.HANDLE]
        kernel.CloseHandle.restype = W.BOOL
        handle = kernel.CreateJobObjectW(None, None)
        if not handle:
            raise OSError('worker_job_creation_failed')
        try:
            limits = ExtendedLimits()
            limits.basic.flags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE, no breakaway.
            if not kernel.SetInformationJobObject(handle, 9, ctypes.byref(limits), ctypes.sizeof(limits)):
                raise OSError('worker_job_limits_failed')
            created, exited, system, user = (W.FILETIME() for _ in range(4))
            if not kernel.GetProcessTimes(int(process._handle), *(ctypes.byref(value) for value in
                                             (created, exited, system, user))):
                raise OSError('worker_identity_unavailable')
            self.identity = (process.pid, (created.dwHighDateTime << 32) | created.dwLowDateTime)
            # The Popen process HANDLE identifies this creation even if a PID is later reused.
            if not kernel.AssignProcessToJobObject(handle, int(process._handle)):
                raise OSError('worker_job_assignment_failed')
        except BaseException:
            kernel.CloseHandle(handle)
            raise
        self.kernel, self.handle = kernel, handle

    def close(self):
        if self.handle:
            if not self.kernel.CloseHandle(self.handle):
                raise OSError('worker_job_close_failed')
            self.handle = None


def _reader(stream, messages, password):
    try:
        for line in stream:
            messages.put(line.replace(password, '[REDACTED]') if password else line)
    finally:
        messages.put(None)


def _writer(stream, payload, messages):
    try:
        stream.write(json.dumps(payload, ensure_ascii=True) + '\n')
        stream.close()
    except (OSError, ValueError):
        messages.put(('input_error',))


def _merge_worker_report(report, update, base_steps, tasks, engine):
    """Only collection progress may cross the worker boundary."""
    if not isinstance(update, dict) or update.get('site') != engine:
        raise ValueError('invalid_worker_progress')
    steps = update.get('steps', [])
    if not isinstance(steps, list):
        raise ValueError('invalid_worker_progress')
    requested = set(tasks)
    seen = set()
    for step in steps:
        if not isinstance(step, dict):
            raise ValueError('invalid_worker_progress')
        key = (step.get('company'), step.get('month'))
        if step.get('site') != engine or key not in requested or key in seen or type(step.get('ok')) is not bool:
            raise ValueError('invalid_worker_progress')
        seen.add(key)
    report.update({key: update[key] for key in PROGRESS_KEYS if key in update})
    report['steps'] = base_steps + steps


def _progress_error_details(exc, stage):
    """Keep typed callback diagnostics, never exception text, paths or arguments."""
    code = ('status_write_failed' if getattr(exc, 'code', None) == 'status_write_failed'
            else 'permission_denied' if isinstance(exc, PermissionError)
            else 'status_write_failed' if isinstance(exc, OSError) else 'progress_callback_failed')
    operation = getattr(exc, 'operation', None)
    if operation not in ('status_create', 'status_write', 'status_replace', 'history_create', 'status_validate'):
        operation = 'on_progress'
    error_type = getattr(exc, 'error_type', type(exc).__name__)
    if error_type not in ('PermissionError', 'OSError', 'FileExistsError', 'FileNotFoundError',
                          'IsADirectoryError', 'NotADirectoryError', 'BrokenPipeError', 'TimeoutError',
                          'ValueError', 'TypeError', 'RuntimeError', 'UnicodeError', 'UnicodeEncodeError',
                          'UnicodeDecodeError', 'OverflowError', 'MemoryError', 'InterruptedError', 'BlockingIOError'):
        error_type = 'Exception'
    details = dict(code=code, operation=operation, stage=stage, error_type=error_type)
    for key in ('errno', 'winerror'):
        value = getattr(exc, key, None)
        if type(value) is int and 0 <= value <= 0xffffffff:
            details[key] = value
    return details


def collect_site(job, engine, tasks, report, *, on_progress=None):
    """Supervise one site/login; never kill by browser name or an unowned PID."""
    selected_sites(job, [engine])
    tasks = [tuple(task) for task in tasks]
    if (len(set(tasks)) != len(tasks) or any(company not in job['companies'] or month not in job['months']
                                           for company, month in tasks)):
        raise ValueError('Collection tasks cannot expand the job scope')
    base_steps = list(report.get('steps', []))
    report['steps'] = base_steps[:]
    report.update(site=engine, state='waiting_for_login', reason='', company=None, month=None,
                  collector_phase='login')
    report.pop('site_result', None)
    progress_exception = progress_error = None

    def notify(stage):
        nonlocal progress_exception, progress_error
        if on_progress:
            try:
                on_progress()
            except Exception as exc:
                progress_exception, progress_error = exc, _progress_error_details(exc, stage)
                return False
        return True

    def raise_progress_error():
        if progress_exception is None:
            return
        previous = report['site_result']
        prior_reason = report.get('reason', '')
        reason = prior_reason if prior_reason in ('cancelled', 'authentication_failed') else progress_error['code']
        _finish_site(report, engine, tasks, 'stopped' if reason == 'cancelled' else 'failed', reason, len(base_steps))
        report['site_result'].update({key: previous[key] for key in
            ('cleanup', 'cleanup_reason', 'deadline_seconds', 'prior_reason') if key in previous})
        report['site_result']['progress_error'] = progress_error
        if prior_reason and prior_reason != reason:
            report['site_result']['prior_reason'] = prior_reason
        try:
            print('PERIODS_CALLBACK_ERROR=' + json.dumps(progress_error), flush=True)
        except OSError:
            pass
        # The caller owns publication. Preserve its typed exception after owned cleanup.
        raise progress_exception from None

    if cancelled():
        _finish_site(report, engine, tasks, 'stopped', 'cancelled', len(base_steps))
        report['site_result']['cleanup'] = 'not_started'
        notify('prestart_progress')
        raise_progress_error()
        return False
    safe_job = {key: job[key] for key in ('companies', 'months', 'sites', 'directory', 'workflow',
                                        'session_state_dir') if key in job}
    settings = {key: report[key] for key in ('health_login', 'browser_executable', 'profile_name')
                if key in report}
    payload = dict(job=safe_job, engine=engine, tasks=tasks, settings=settings)
    environment = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONDONTWRITEBYTECODE='1')
    password = environment.get('CERT_PW', '')
    process = owner = None
    reader = None
    writer = None
    terminal_received = False
    force_reason = ''
    cleanup_complete = True
    cleanup_failure_reason = ''
    deadline = time.monotonic() + LOGIN_DEADLINE
    phase_key = ('login', None, None)
    messages = queue.Queue()
    try:
        process = subprocess.Popen([sys.executable, '-B', str(Path(__file__).resolve()), '--collect-worker'],
            cwd=Path(__file__).resolve().parent, env=environment,
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            encoding='utf-8', errors='replace', text=True, bufsize=1,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        owner = _WorkerOwner(process)
        # The worker waits on stdin until it belongs to the owned process tree.
        reader = threading.Thread(target=_reader, args=(process.stdout, messages, password), daemon=True)
        reader.start()
        writer = threading.Thread(target=_writer, args=(process.stdin, payload, messages), daemon=True)
        writer.start()
        while True:
            now = time.monotonic()
            if cancelled() and not force_reason:
                force_reason = 'cancelled'
                deadline = min(deadline, now + CLEANUP_DEADLINE)
                report.update(state='stopped', reason='cancelled')
                if not notify('stop_progress'):
                    break
            if now >= deadline:
                force_reason = force_reason or ('cleanup_timeout' if phase_key[0] == 'cleanup'
                                                else 'unit_timeout' if phase_key[0] == 'unit' else 'login_timeout')
                break
            try:
                line = messages.get(timeout=min(0.1, max(0.001, deadline - now)))
            except queue.Empty:
                if process.poll() is not None and not reader.is_alive():
                    break
                continue
            if line is None:
                break
            if line == ('input_error',):
                force_reason = 'worker_input_failed'
                break
            if line.startswith('PERIODS_WORKER_REPORT='):
                update = json.loads(line.split('=', 1)[1])
                _merge_worker_report(report, update, base_steps, tasks, engine)
                new_key = (report.get('collector_phase'), report.get('company'), report.get('month'))
                if not force_reason and new_key != phase_key:
                    phase_key = new_key
                    ceiling = CLEANUP_DEADLINE if new_key[0] == 'cleanup' else UNIT_DEADLINE if new_key[0] == 'unit' else LOGIN_DEADLINE
                    deadline = time.monotonic() + ceiling
                if force_reason == 'cancelled':
                    report.update(state='stopped', reason='cancelled')
                if not notify('worker_progress'):
                    force_reason = force_reason or progress_error['code']
                    break
            elif line.strip() == 'PERIODS_WORKER_DONE':
                terminal_received = True
            else:
                print(line, end='', flush=True)
        if not force_reason:
            try:
                code = process.wait(timeout=min(PROCESS_REAP_DEADLINE, max(0.001, deadline - time.monotonic())))
            except subprocess.TimeoutExpired:
                force_reason = 'cleanup_timeout'
            else:
                if code != 0 or not terminal_received or not isinstance(report.get('site_result'), dict):
                    force_reason = 'worker_crashed'
                elif report.get('state') not in ('downloads_complete', 'partial', 'failed', 'stopped'):
                    force_reason = 'worker_protocol_error'
                elif report['state'] == 'downloads_complete' and (
                        len(report['steps']) - len(base_steps) != len(tasks)
                        or any(not step['ok'] for step in report['steps'][len(base_steps):])):
                    force_reason = 'worker_protocol_error'
    except Exception:
        force_reason = 'cancelled' if cancelled() else 'worker_start_failed' if process is None or owner is None else 'worker_protocol_error'
    finally:
        environment.pop('CERT_PW', None)
        if owner is not None:
            try:
                owner.close()
            except OSError:
                force_reason = force_reason or 'cleanup_failed'
                cleanup_complete = False
                cleanup_failure_reason = 'cleanup_failed'
        elif process is not None and process.poll() is None:
            # No stdin payload was released, so this exact process has no browser descendants.
            process.kill()
        if process is not None:
            try:
                process.wait(timeout=PROCESS_REAP_DEADLINE)
            except subprocess.TimeoutExpired:
                force_reason = force_reason or 'cleanup_timeout'
                cleanup_complete = False
                cleanup_failure_reason = cleanup_failure_reason or 'cleanup_timeout'
            except OSError:
                force_reason = force_reason or 'cleanup_failed'
                cleanup_complete = False
                cleanup_failure_reason = cleanup_failure_reason or 'cleanup_failed'
            if reader is not None:
                reader.join(timeout=1)
            if writer is not None:
                writer.join(timeout=1)
            for stream in (process.stdin, process.stdout):
                busy = ((stream is process.stdout and reader is not None and reader.is_alive())
                        or (stream is process.stdin and writer is not None and writer.is_alive()))
                if busy:
                    cleanup_complete = False
                    force_reason = force_reason or 'cleanup_timeout'
                    cleanup_failure_reason = cleanup_failure_reason or 'cleanup_timeout'
                if stream is not None and not stream.closed and not busy:
                    try:
                        stream.close()
                    except OSError:
                        force_reason = force_reason or 'cleanup_failed'
                        cleanup_complete = False
                        cleanup_failure_reason = cleanup_failure_reason or 'cleanup_failed'
        password = None
    if force_reason:
        prior_reason = report.get('reason', '')
        reason = prior_reason if prior_reason in ('authentication_failed', 'cancelled') else force_reason
        active = (report.get('company'), report.get('month'))
        attempted = {(step.get('company'), step.get('month')) for step in report['steps'][len(base_steps):]}
        if active in tasks and active not in attempted:
            report['steps'].append(dict(site=engine, company=active[0], month=active[1], ok=False,
                                        reason=force_reason, error=force_reason))
        _finish_site(report, engine, tasks, 'stopped' if reason == 'cancelled' else 'failed',
                     reason, len(base_steps))
        report['site_result']['cleanup_reason'] = cleanup_failure_reason or force_reason
        if prior_reason and prior_reason != reason:
            report['site_result']['prior_reason'] = prior_reason
    report['site_result']['cleanup'] = 'failed' if not cleanup_complete else 'forced' if force_reason else 'complete'
    report['site_result']['deadline_seconds'] = dict(login=LOGIN_DEADLINE, unit=UNIT_DEADLINE, cleanup=CLEANUP_DEADLINE)
    if progress_exception is None:
        notify('final_progress')
    raise_progress_error()
    return report['state'] == 'downloads_complete'


def _collection_worker():
    payload = json.loads(sys.stdin.readline())
    report = dict(payload.get('settings', {}), steps=[])

    def progress():
        fields = {key: report[key] for key in (*PROGRESS_KEYS, 'steps') if key in report}
        fields = edi_util.redact_data(fields, os.environ.get('CERT_PW'))
        print('PERIODS_WORKER_REPORT=' + json.dumps(fields, ensure_ascii=True), flush=True)

    _collect_site_impl(payload['job'], payload['engine'], payload['tasks'], report, on_progress=progress)
    progress()
    print('PERIODS_WORKER_DONE', flush=True)
    return 0


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--job', required=True)
    parser.add_argument('--sites', nargs='+', choices=tuple(MARKERS))
    parser.add_argument('--health-login', choices=('native', 'browser'), default='native')
    args = parser.parse_args()
    job = load_job(args.job)
    import common as C
    C.LOGIN_STAGE = 'preparing'
    if not os.environ.get('CERT_PW'):
        raise RuntimeError('Certificate password must come from the GUI process environment')
    os.environ['EDI_SAVE_DIR'] = job['directory']
    Path(job['directory']).mkdir(parents=True, exist_ok=True)
    report = {'state': 'starting', 'companies': job['companies'], 'months': job['months'], 'steps': []}
    try:
        cli_sites = selected_sites(job, args.sites)
        selection = consume_attempt_selection(job) or {'sites': cli_sites, 'health_login': args.health_login}
        job['sites'] = selected_sites(job, selection['sites'])
        report.update(sites=selection['sites'], health_login=selection.get('health_login', 'native'))
        report.update({key: selection[key] for key in
                       ('browser_executable', 'profile_name') if key in selection})
        from certificate_check import check_pfx, MESSAGES
        environment = edi_util.load_env(str(Path(__file__).resolve().parent / '.env'))
        certificate_state = check_pfx(environment.get('PFX_PATH'), os.environ['CERT_PW'])
        report['certificate_check'] = certificate_state
        print('LOCAL_CERT_CHECK=' + certificate_state, flush=True)
        if certificate_state != 'ok':
            report.update(state='failed', reason='certificate_check_failed')
            print('>> ' + MESSAGES[certificate_state] + ' 공단 로그인은 시도하지 않았습니다.', flush=True)
            persist(job, report)
            return 3
        print('>> 인증서 파일·비밀번호 로컬 검사 통과. 실제 사이트 인증을 시작합니다.', flush=True)
        for engine in selection['sites']:
            if cancelled():
                report.update(state='stopped', reason='cancelled')
                persist(job, report)
                return 1
            tasks = pending(job, engine)
            if not tasks:
                continue
            if not collect_site(job, engine, tasks, report):
                if report['state'] == 'stopped':
                    return 1
                if report['state'] == 'authentication_failed' or report.get('reason') == 'authentication_failed':
                    print('AUTH_FAILED', flush=True)
                    return 2
                if (report['state'] == 'login_not_started' or report.get('reason') == 'login_not_started') and report.get('login_stage') in (
                        'dialog_not_ready', 'security_bridge_timeout',
                        'security_bridge_unavailable', 'local_permission_denied'):
                    report['steps'].append({'site': engine, 'ok': False,
                                            'error': report['login_stage'], 'password_submitted': False})
                    report['state'] = 'site_preparation_failed'
                    persist(job, report)
                    print(f'>> {engine}: 암호 입력 전 준비 실패. 다른 공단의 남은 자료를 확인합니다.', flush=True)
                    continue
                # Preparation failure is not retried on another company with the same broken dialog.
                if report['state'] not in ('failed', 'partial', 'stopped'):
                    report['state'] = 'failed'
                persist(job, report)
                return 1
        failed = any(not step.get('ok') for step in report['steps'])
        report['state'] = 'downloads_complete' if not inventory(job)['missing'] and not failed else 'partial'
        persist(job, report)
        return 0 if report['state'] == 'downloads_complete' else 1
    except Exception as exc:
        submitted = C.LOGIN_STAGE in ('password_entered', 'password_submitted')
        report.update(state='stopped' if cancelled() else 'failed',
                      reason='cancelled' if cancelled() else 'authentication_failed' if submitted else 'collection_failed',
                      login_stage=C.LOGIN_STAGE, error=type(exc).__name__)
        persist(job, report)
        if submitted and not cancelled():
            print('AUTH_FAILED', flush=True)
        return 2 if submitted and not cancelled() else 1
    finally:
        os.environ.pop('CERT_PW', None)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    if sys.argv[1:] == ['--collect-worker']:
        sys.exit(_collection_worker())
    else:
        from session_runner import entrypoint
        sys.exit(entrypoint(main, load_job, sys.argv))
