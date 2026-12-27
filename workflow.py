"""Employee GUI entry point: a fixed request, fresh collection, then comparison."""
import argparse
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import datetime, timezone
from functools import partial
import hashlib
import json
import os
import platform
from pathlib import Path
import re
import sys
import time
import uuid

import edi_util
import run_periods as periods

ROOT = Path(__file__).resolve().parent
STATUS_REPLACE_TIMEOUT = 2.0
KINDS = {'nps': ('연금',), 'health': ('건강',), 'comwel': ('고용', '산재')}
ERROR_CODES = {'unwritable_directory', 'existing_originals', 'missing_or_invalid_original',
               'cancelled', 'incomplete_comparison', 'comparison_output_mismatch', 'invalid_comparison',
               'missing_password', 'certificate_check_failed', 'site_failed', 'download_step_failed',
               'download_step_mismatch', 'original_changed', 'status_write_failed',
               'original_context_mismatch', 'duplicate_original_key', 'invalid_original_amount',
               'invalid_original_structure', 'original_total_mismatch', 'parse_error',
               'unsafe_path', 'missing_baseline', 'invalid_baseline', 'partial_completion',
               'authentication_failed', 'site_unavailable', 'storage_busy', 'invalid_run_id',
               'xlsx_limit_exceeded', 'invalid_xlsx_package', 'comparison_publish_failed', 'cleanup_failed'}


class OriginalAuditError(ValueError):
    def __init__(self, code, companies):
        super().__init__(code)
        self.companies = frozenset(companies)


class StatusWriteError(OSError):
    code = 'status_write_failed'

    def __init__(self, operation, cause, target_role):
        super().__init__('status_write_failed')
        self.operation = operation if operation in ('status_create', 'status_write', 'status_replace',
                                                    'history_create', 'status_validate') else 'status_validate'
        self.target_role = target_role if target_role in ('history', 'latest') else 'unknown'
        self.error_type = type(cause).__name__ if type(cause).__name__ in (
            'PermissionError', 'OSError', 'FileExistsError', 'FileNotFoundError', 'IsADirectoryError',
            'NotADirectoryError', 'BrokenPipeError', 'TimeoutError', 'InterruptedError', 'BlockingIOError') else 'OSError'
        self.errno = cause.errno if type(cause.errno) is int and 0 <= cause.errno <= 0xffffffff else None
        value = getattr(cause, 'winerror', None)
        self.winerror = value if type(value) is int and 0 <= value <= 0xffffffff else None

    def diagnostic(self):
        return dict(operation=self.operation, error_type=self.error_type,
                    errno=self.errno, winerror=self.winerror, target_role=self.target_role)


@dataclass(frozen=True)
class Job:
    companies: tuple
    months: tuple
    sites: tuple
    directory: str
    compare: bool
    compare_only: bool

    @property
    def expected(self):
        return len(self.companies) * len(self.months) * sum(len(KINDS[site]) for site in self.sites)

    @property
    def kinds(self):
        return tuple(kind for site in self.sites for kind in KINDS[site])

    @property
    def comparison_pairs(self):
        if not self.compare:
            return ()
        if len(self.months) == 1:
            return ((previous_month(self.months[0]), self.months[0]),)
        return tuple(zip(self.months, self.months[1:]))

    @property
    def comparisons_expected(self):
        return len(self.companies) * len(self.comparison_pairs)

    @property
    def job_id(self):
        value = [self.companies, self.months, self.sites, self.directory, self.compare, self.compare_only]
        return hashlib.sha256(json.dumps(value, ensure_ascii=True).encode()).hexdigest()

    def collection_job(self):
        return dict(companies=list(self.companies), months=list(self.months),
                    sites=list(self.sites), directory=self.directory, workflow=True)


def month_range(start, end):
    end = end or start
    for month in (start, end):
        if not re.fullmatch(r'20\d{2}(0[1-9]|1[0-2])', month):
            raise ValueError('고지기간은 YYYYMM 형식으로 입력하세요.')
    first = int(start[:4]) * 12 + int(start[4:]) - 1
    last = int(end[:4]) * 12 + int(end[4:]) - 1
    if first > last:
        raise ValueError('시작월이 종료월보다 늦습니다. 고지기간을 확인하세요.')
    if last - first >= 12:
        raise ValueError('고지기간은 시작월부터 종료월까지 1~12개월이어야 합니다.')
    return tuple(f'{value // 12:04d}{value % 12 + 1:02d}' for value in range(first, last + 1))


def previous_month(month):
    month_range(month, month)
    value = int(month[:4]) * 12 + int(month[4:]) - 2
    return f'{value // 12:04d}{value % 12 + 1:02d}'


def make_job(companies, start, end, directory, sites, *, compare=True, compare_only=False):
    names = tuple(name.strip() for name in companies)
    if not names or any(not name or re.search(r'[\x00-\x1f|]', name) for name in names):
        raise ValueError('수임처 정식 상호를 확인하세요.')
    filenames = [edi_util.sanitize_filename(name).casefold() for name in names]
    if len(set(filenames)) != len(names):
        raise ValueError('중복되거나 같은 파일명이 되는 수임처가 있습니다.')
    months = month_range(start, end)
    if not sites or len(set(sites)) != len(sites) or any(site not in KINDS for site in sites):
        raise ValueError('받을 보험을 선택하세요.')
    selected = tuple(site for site in KINDS if site in sites)
    root = Path(directory)
    if not root.is_absolute():
        raise ValueError('저장 폴더는 절대경로여야 합니다.')
    return Job(names, months, selected, str(root.resolve()), bool(compare or compare_only), bool(compare_only))


def original_requests(job, months=None):
    raw = job.collection_job()
    return [(company, month, edi_util.safe_child(job.directory, path))
            for month in (job.months if months is None else months) for company in job.companies for site in job.sites
            for path in periods.expected(raw, company, month, site)]


def original_paths(job):
    return [path for _, _, path in original_requests(job)]


def digest(path):
    hasher = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            hasher.update(block)
    return hasher.hexdigest()


def file_record(job, path):
    path = edi_util.safe_child(job.directory, path)
    return {'path': str(path.relative_to(job.directory)), 'sha256': digest(path), 'bytes': path.stat().st_size}


# 근로복지공단이 원본을 주지 않은 사유 중, 등록부 회사라면 '해당 없음'으로 볼 수 있는 것.
# (관리번호 없음: 미가입 회사는 매핑이 없고 건강 고지서도 없을 수 있다)
COMWEL_ABSENT_REASONS = frozenset(('not_enrolled_unverified', 'management_number_missing'))


def declared_unenrolled(job):
    """실행 시점 등록부 스냅샷 → (회사 목록, {회사: 확인일}, 오류 코드).
    실행기록에 남겨 계획·화면·비교·공유 JSON이 같은 근거를 쓰게 한다. 등록부를 읽지 못하면
    아무 회사도 미가입으로 보지 않는다(fail-closed: 모두 실패로 보이고 조치 항목에 오류가 뜬다)."""
    if 'comwel' not in job.sites:
        return [], {}, ''
    try:
        registry = edi_util.load_comwel_not_enrolled(ROOT)
    except edi_util.ComwelRegistryUnreadable as exc:
        return [], {}, exc.code
    companies = [company for company in job.companies if edi_util.comwel_registry_key(company) in registry]
    return companies, {company: registry[edi_util.comwel_registry_key(company)][0] for company in companies}, ''


def _comwel_months(job):
    """등록부 모순을 볼 범위: 이번 실행 월 + 비교 기준월."""
    return tuple(dict.fromkeys(list(job.months) + [previous for previous, _ in job.comparison_pairs]))


def declared_received_months(job, report, company):
    """미가입 등록 회사인데 고용·산재 원본이 검증된 달 — 등록부와 모순."""
    if company not in report.get('declared_unenrolled', ()):
        return []
    received = {record.get('path') for record in report.get('originals', []) + report.get('baseline_originals', [])}
    return [month for month in _comwel_months(job)
            if any(str(path.relative_to(job.directory)) in received
                   for path in periods.expected(job.collection_job(), company, month, 'comwel'))]


def unenrolled_month(job, report, company, month):
    """등록부 회사이고, 그 달 고용·산재 원본이 없고, 이번 실행에서 조회했다면 공단이 사업장 없음(또는
    관리번호 없음)으로 답한 경우만 True. 사업장 없음 문구 하나만으로는 판정하지 않는다(OPERATION_CONTRACT)."""
    if company not in report.get('declared_unenrolled', ()):
        return False
    if any(path.exists() for path in periods.expected(job.collection_job(), company, month, 'comwel')):
        return False
    if declared_received_months(job, report, company):
        return False   # 어느 달이든 받아졌다면 등록부가 틀렸다 → 해당없음으로 보지 않는다(fail-closed)
    steps = [step for step in report.get('steps', []) if step.get('site') == 'comwel'
             and step.get('company') == company and step.get('month') == month]
    if not steps:
        # 이번에 받을 달인데 아직 조회 전이면 판정 보류. 비교만/기준월은 원본 부재로 판정한다.
        return job.compare_only or month not in job.months
    return all(not step.get('ok') and step.get('reason') in COMWEL_ABSENT_REASONS for step in steps)


def _site_of(path):
    name = Path(path).name
    return next((site for site, markers in periods.MARKERS.items() if any(marker in name for marker in markers)), '')


def action_items(job, report):
    """사람이 조치해야 할 항목만 회사·영역·사유별로 묶는다. 사유 코드·건수·월만 담는다(원문 금지 —
    실행기록 JSON은 Drive로 공유될 수 있다). 같은 원인을 두 번 세지 않는다."""
    grouped = {}
    def add(company, area, month, reason, detail=''):
        entry = grouped.setdefault((company, area, reason), dict(company=company, area=area, reason=reason,
                                                                 months=[], details=[]))
        if month and month not in entry['months']:
            entry['months'].append(month)
        if detail in periods.DETAIL_CODES and detail not in entry['details']:
            entry['details'].append(detail)
    failed_units, failed_months, unattempted = set(), set(), {}
    for step in report.get('steps', []):
        if step.get('ok'):
            continue
        company, month, site = step.get('company'), step.get('month'), step.get('site')
        if site == 'comwel' and unenrolled_month(job, report, company, month):
            continue
        failed_units.add((company, month, site))
        failed_months.add((company, month))
        reason = step.get('reason') or 'unknown'
        if step.get('attempted') is False:
            # 사이트가 중단돼 시도하지 못한 회사는 사이트·사유당 한 줄로 묶는다.
            bucket = unattempted.setdefault((site, reason), dict(companies=set(), months=set()))
            bucket['companies'].add(company)
            bucket['months'].add(month)
            continue
        add(company, site, month, reason, step.get('detail_code', ''))
    for (site, reason), bucket in unattempted.items():
        for month in sorted(bucket['months']):
            add(f"미시도 {len(bucket['companies'])}곳", site, month, reason)
    for record in report.get('input_errors', []):
        site = _site_of(record.get('path', ''))
        company, month = record.get('company'), record.get('month')
        if (company, month, site) in failed_units or (site == 'comwel' and unenrolled_month(job, report, company, month)):
            continue
        failed_months.add((company, month))
        add(company, site, month, record.get('reason') or 'unknown')
    for row in report.get('comparison_results', []):
        if row.get('state') in ('complete', 'reference') or row.get('reason') == 'no_comparable_insurance':
            continue
        company = row.get('company')
        if (company, row.get('previous')) in failed_months or (company, row.get('current')) in failed_months:
            continue   # 원본 실패가 원인인 비교 보류는 원본 항목으로 이미 보인다
        add(company, 'compare', row.get('current'), row.get('reason') or row.get('state') or 'unknown')
    for company in report.get('declared_unenrolled', ()):
        for month in declared_received_months(job, report, company):
            add(company, 'comwel', month, 'declared_unenrolled_but_received')
    if report.get('registry_error'):
        add('조회 제외 등록부', 'comwel', '', report['registry_error'])
    for entry in grouped.values():
        entry['months'].sort()
    return sorted(grouped.values(), key=lambda entry: (entry['company'], entry['area'], entry['reason']))


def plan_job(job, declared=None):
    """Resolve exactly the requested operation without credentials or filesystem writes."""
    baseline_months = tuple(dict.fromkeys(previous for previous, _ in job.comparison_pairs
                                          if previous not in job.months))
    baseline = original_requests(job, baseline_months)
    declared = declared_unenrolled(job)[0] if declared is None else declared
    missing = []
    for company, month, path in baseline:
        if company in declared and _site_of(path) == 'comwel':
            continue   # 미가입 등록 회사의 고용·산재는 비교에서 빠지므로 '보류 예정'이 아니다
        if not path.is_file():
            kind = next(kind for site in job.sites for kind, marker in zip(KINDS[site], periods.MARKERS[site])
                        if marker in path.name)
            missing.append(dict(company=company, month=month, kind=kind,
                                path=str(path.relative_to(job.directory))))
    return dict(mode='compare_only' if job.compare_only else 'download_compare' if job.compare else 'download_only',
                download_months=[] if job.compare_only else list(job.months),
                comparison_pairs=[dict(previous=previous, current=current) for previous, current in job.comparison_pairs],
                expected_originals=job.expected, expected_comparisons=job.comparisons_expected,
                missing_baselines=missing,
                existing_originals=[str(path.relative_to(job.directory)) for path in original_paths(job) if path.exists()])


def error_code(exc):
    from compare_parse import ParseError
    if isinstance(exc, StatusWriteError):
        return exc.code
    if isinstance(exc, ParseError):
        return 'parse_error'
    if isinstance(exc, ValueError) and str(exc) in ERROR_CODES:
        return str(exc)
    if isinstance(exc, PermissionError):
        return 'permission_denied'
    return type(exc).__name__


def company_status(job, report):
    """Aggregate every requested month, keeping the two COMWEL files separate."""
    audited = {record['path'] for record in report.get('originals', [])}
    rejected = {record['path'] for record in report.get('input_errors', [])}
    final = report.get('state') in ('failed', 'stopped', 'complete', 'partial')
    audit_failed = report.get('reason') in {
        'missing_or_invalid_original', 'original_changed', 'original_context_mismatch',
        'duplicate_original_key', 'invalid_original_amount', 'invalid_original_structure',
        'original_total_mismatch', 'parse_error',
    }
    rows = {}
    raw = job.collection_job()
    for company in job.companies:
        cells = []
        for site, kinds in KINDS.items():
            if site not in job.sites:
                cells.extend('-' for _ in kinds)
                continue
            for index in range(len(kinds)):
                months = []
                for month in job.months:
                    paths = [str(path.relative_to(job.directory))
                             for path in periods.expected(raw, company, month, site)]
                    path = paths[index]
                    if audit_failed:
                        value = 'X'
                    elif site == 'comwel' and unenrolled_month(job, report, company, month):
                        value = 'N'   # 등록부 미가입 + 원본 없음 + 공단 사업장 없음 → 해당 없음
                    elif path in rejected:
                        value = 'X'
                    elif path in audited:
                        value = 'O'
                    else:
                        value = 'X' if final else '?'
                    months.append(value)
                # 실패 > 진행 중 > 해당없음 > 받음. 받은 달이 있으면 unenrolled_month가 이미 N을 막는다.
                cells.append('X' if 'X' in months else '?' if '?' in months else 'N' if 'N' in months else 'O')
        rows[company] = cells
    return rows


def _replace_status(root, temporary, target):
    # Windows readers can briefly deny atomic replacement. Never truncate the old JSON.
    deadline = time.monotonic() + STATUS_REPLACE_TIMEOUT
    while True:
        edi_util.safe_child(root, temporary)
        edi_util.safe_child(root, target)
        try:
            temporary.replace(target)
            return
        except OSError as exc:
            if (os.name != 'nt' or getattr(exc, 'winerror', None) not in (5, 32, 33)
                    or time.monotonic() >= deadline):
                raise
            time.sleep(min(0.05, max(0, deadline - time.monotonic())))


def _publish_status(job, report):
    report['company_status'] = company_status(job, report)
    report['action_items'] = action_items(job, report)
    report['unenrolled_excluded'] = sorted(company for company, cells in report['company_status'].items()
                                           if 'N' in cells)
    report['updated_at'] = datetime.now(timezone.utc).isoformat()
    payload = json.dumps(edi_util.redact_data(report, os.environ.get('CERT_PW')), ensure_ascii=False, indent=2)
    run_id = report['run_id']
    if not re.fullmatch(r'[A-Za-z0-9_-]{1,64}', run_id):
        raise ValueError('invalid_run_id')
    operation = 'status_validate'
    target_role = 'history'
    try:
        history = edi_util.safe_child(job.directory, Path(job.directory) / '실행기록' / run_id)
        operation = 'history_create'
        history.mkdir(parents=True, exist_ok=True)
        for target in (history / 'workflow-status.json', Path(job.directory) / 'workflow-status.json'):
            target_role = 'history' if target.parent == history else 'latest'
            operation = 'status_validate'
            target = edi_util.safe_child(job.directory, target)
            temporary = edi_util.safe_child(job.directory, target.with_name('.workflow-' + str(uuid.uuid4()) + '.tmp'))
            created = False
            try:
                operation = 'status_create'
                with temporary.open('x', encoding='utf-8') as stream:
                    created = True
                    operation = 'status_write'
                    stream.write(payload)
                    stream.flush()
                    os.fsync(stream.fileno())
                operation = 'status_replace'
                _replace_status(job.directory, temporary, target)
            finally:
                if created:
                    active_error = sys.exc_info()[0] is not None
                    try:
                        temporary.unlink(missing_ok=True)
                    except OSError:
                        if not active_error:
                            raise
    except OSError as exc:
        failure = StatusWriteError(operation, exc, target_role)
        report['status_error'] = failure.diagnostic()
        try:
            print('STATUS_WRITE_ERROR=' + json.dumps(report['status_error']), flush=True)
        except OSError:
            pass
        raise failure from None


def publish(job, report):
    _publish_status(job, report)
    progress = {key: report[key] for key in ('state', 'received', 'expected', 'comparisons')}
    progress['site'] = report.get('site', '')
    progress['failed_steps'] = sum(not step.get('ok') and not (step.get('site') == 'comwel' and unenrolled_month(
        job, report, step.get('company'), step.get('month'))) for step in report.get('steps', []))
    progress['declared_unenrolled'] = report.get('declared_unenrolled', [])
    progress.update(job_id=job.job_id, run_id=report['run_id'], company_status=report['company_status'])
    progress.update(reason=report.get('reason', ''),
                    comparisons_expected=job.comparisons_expected,
                    comparison_results=[{key: row[key] for key in ('company', 'previous', 'current', 'state', 'reason', 'path')
                                         if key in row} for row in report.get('comparison_results', [])])
    print('WORKFLOW_PROGRESS=' + json.dumps(edi_util.redact_data(progress, os.environ.get('CERT_PW'))), flush=True)


def preflight(job, report=None):
    plan = plan_job(job, None if report is None else report.get('declared_unenrolled', []))
    ok, _ = edi_util.check_writable(job.directory)
    if not ok:
        raise ValueError('unwritable_directory')
    if not job.compare_only and any(path.exists() for path in original_paths(job)):
        raise ValueError('existing_originals')
    return plan


def certificate_check():
    from certificate_check import check_pfx
    environment = edi_util.load_env(str(ROOT / '.env'))
    return check_pfx(environment.get('PFX_PATH'), os.environ.get('CERT_PW', ''))


def audit_originals(job, *, requests=None):
    from compare_parse import read_file, key_of, find_col
    records, management, payloads = [], {}, {}
    for company, month, path in (original_requests(job) if requests is None else requests):
        path = edi_util.safe_child(job.directory, path)
        if not path.is_file() or not edi_util.verify_xlsx(str(path))[0]:
            raise ValueError('missing_or_invalid_original')
        before = digest(path)
        with edi_util.bounded_xlsx(path) as package:
            if package.testzip() is not None or any(
                    name.startswith('xl/externalLinks/') or name.endswith('vbaProject.bin')
                    for name in package.namelist()):
                raise ValueError('invalid_original_structure')
        source = read_file(path)
        try:
            ws, rows, kind = source['ws'], source['rows'], source['kind']
            if len(ws.parent.worksheets) != 1:
                raise ValueError('invalid_original_structure')
            keys = [key_of(source, values) for _, values in rows]
            if len(keys) != len(set(keys)):
                raise ValueError('duplicate_original_key')
            amounts = source['cols']['amounts']
            totals = [values for values in ws.iter_rows(min_row=source['top'], values_only=True)
                      if any(str(value).strip() == '합계' for value in values[:2])]
            if len(totals) != int(source['spec']['has_total']):
                raise ValueError('invalid_original_structure')
            for values in [values for _, values in rows] + totals:
                for col in amounts:
                    value = values[col - 1]
                    if isinstance(value, bool) or not isinstance(value, (int, float)) or not float(value).is_integer():
                        raise ValueError('invalid_original_amount')
            if totals and any(sum(values[col - 1] for _, values in rows) != totals[0][col - 1] for col in amounts):
                raise ValueError('original_total_mismatch')
            if kind == '건강':
                month_col = find_col(source['hmap'], '고지년월', path, kind)
                mgmt_col = find_col(source['hmap'], '사업장관리번호', path, kind)
                clean = lambda value: re.sub(r'[\s./-]', '', str(value or ''))
                months = {clean(values[month_col - 1]) for _, values in rows}
                numbers = {clean(values[mgmt_col - 1]) for _, values in rows}
                if months != {month} or len(numbers) != 1:
                    raise ValueError('original_context_mismatch')
                number = next(iter(numbers))
                if not re.fullmatch(r'[0-9]{11}', number):
                    raise ValueError('original_context_mismatch')
                if company in management and management[company] != number:
                    raise OriginalAuditError('original_context_mismatch', [company])
                if number in management.values() and management.get(company) != number:
                    previous = next(name for name, value in management.items() if value == number)
                    raise OriginalAuditError('original_context_mismatch', [previous, company])
                management[company] = number
            # These exports lack company/month fields; identical cross-company payloads cannot pass.
            payload = hashlib.sha256(json.dumps([values for _, values in rows], default=str,
                                                 ensure_ascii=True).encode()).hexdigest()
            fingerprint = (month, kind, payload)
            if fingerprint in payloads and payloads[fingerprint] != company:
                raise OriginalAuditError('original_context_mismatch', [payloads[fingerprint], company])
            payloads[fingerprint] = company
            record = file_record(job, path)
            if record['sha256'] != before:
                raise ValueError('original_changed')
            record.update(kind=kind, rows=len(rows), company=company, month=month)
            records.append(record)
        finally:
            source['ws'].parent.close()
    return records


def audit_available(job, requests):
    """Keep isolated file failures visible without discarding verified peers."""
    records, errors, valid_requests = [], [], []
    for company, month, path in requests:
        try:
            records.extend(audit_originals(job, requests=[(company, month, path)]))
            valid_requests.append((company, month, path))
        except Exception as exc:
            errors.append(dict(company=company, month=month, path=str(path.relative_to(job.directory)),
                               reason=error_code(exc)))
    while valid_requests:
        try:
            # Cross-company/month identity checks need the whole valid set, not isolated files.
            records = audit_originals(job, requests=valid_requests)
            break
        except Exception as exc:
            affected = getattr(exc, 'companies', {company for company, _, _ in valid_requests})
            errors.extend(dict(company=company, month=month, path=str(path.relative_to(job.directory)),
                               reason=error_code(exc)) for company, month, path in valid_requests if company in affected)
            valid_requests = [request for request in valid_requests if request[0] not in affected]
            records = []
    return records, errors


def create_comparisons(job, report):
    import run_compare
    for previous, month in job.comparison_pairs:
        if periods.cancelled():
            raise ValueError('cancelled')
        args = ['--ym', month, '--previous-ym', previous, '--save-dir', job.directory,
                '--run-id', report['run_id'], '--insurance', *job.kinds]
        args += ['--', *job.companies]
        summary = {}
        invalid = {record['path']: record['reason']
                   for record in report['input_errors'] + report['baseline_errors']}
        # 미가입 등록부 회사가 두 달 모두 해당 없음일 때만 고용·산재를 빼고 비교한다.
        # 등록 안 된 회사의 '사업장 없음'은 위임 누락·관리번호 오류일 수 있어 비교 보류로 남긴다.
        company_kinds = {company: tuple(kind for kind in job.kinds if kind not in KINDS['comwel'])
                         for company in job.companies
                         if unenrolled_month(job, report, company, previous)
                         and unenrolled_month(job, report, company, month)}
        run_compare.main(args, result=summary, storage_locked=True, rejected_inputs=invalid,
                         company_kinds=company_kinds or None)
        report['comparison_results'].extend(summary.get('results', []))
        if summary.get('publication_failed'):
            report.setdefault('unpublished_comparisons', []).append({key: summary[key] for key in
                ('run_id', 'error', 'unpublished_directory', 'unpublished_artifacts') if key in summary})
            raise ValueError(summary['error'] if summary.get('error') in ('cancelled', 'original_changed', 'unsafe_path')
                             else 'comparison_publish_failed')
        expected = {Path(job.directory) / '비교표' / month / report['run_id'] /
                    (edi_util.sanitize_filename(f'{company}_증감검증_{month}') + tail + '.xlsx')
                    for company in job.companies for tail in ('', '_일부보험')}
        actual = [Path(path) for path in summary.get('files', [])]
        if len(actual) != len(set(actual)) or not set(actual).issubset(expected):
            raise ValueError('comparison_output_mismatch')
        for path in actual:
            if not edi_util.verify_xlsx(str(path))[0]:
                raise ValueError('invalid_comparison')
            report['outputs'].append(file_record(job, path))
        for path in summary.get('indexes', []):
            report['indexes'].append(file_record(job, path))
        report['comparisons'] += len(actual)
        publish(job, report)


def runtime_identity():
    names = ('workflow.py', 'run_periods.py', 'run_compare.py', 'compare_build.py', 'compare_parse.py',
             'edi_util.py', 'common.py', 'edi_nps.py', 'edi_health.py', 'edi_comwel.py', 'gui.py')
    sources = {name: digest(ROOT / name) for name in names if (ROOT / name).is_file()}
    return dict(python=platform.python_version(), system=platform.system(), source_sha256=sources,
                fingerprint=hashlib.sha256(json.dumps(sources, sort_keys=True).encode()).hexdigest())


def new_report(job):
    return dict(schema=2, run_id=str(uuid.uuid4()), job_id=job.job_id, state='starting',
                companies=list(job.companies), months=list(job.months), sites=list(job.sites),
                compare=job.compare, compare_only=job.compare_only, steps=[],
                received=0, expected=job.expected, comparisons=0, comparisons_expected=job.comparisons_expected,
                originals=[], baseline_originals=[], input_errors=[], baseline_errors=[],
                outputs=[], indexes=[], comparison_results=[], runtime=runtime_identity(),
                **dict(zip(('declared_unenrolled', 'declared_unenrolled_checked', 'registry_error'),
                           declared_unenrolled(job))))


def invalidate_comparisons(job, report, reason):
    """Keep evidence, but move this run's now-invalid output out of its normal location."""
    records = report.get('outputs', []) + report.get('indexes', [])
    moved = {}
    for record in records:
        parent = (Path(job.directory) / record['path']).parent
        if parent in moved:
            continue
        try:
            relative = parent.relative_to(job.directory)
            if len(relative.parts) != 3 or relative.parts[0] != '비교표' or relative.parts[2] != report['run_id']:
                raise ValueError('unsafe_path')
            source = edi_util.safe_child(job.directory, parent)
            target = edi_util.safe_child(job.directory, parent.with_name('.invalid-' + report['run_id']))
            if target.exists():
                raise FileExistsError('Invalidated output already exists')
            source.rename(target)
            moved[parent] = target
        except (OSError, ValueError):
            report['invalidation_incomplete'] = True
            moved[parent] = parent
    for record in records:
        path = Path(job.directory) / record['path']
        record['path'] = str((moved[path.parent] / path.name).relative_to(job.directory))
        record.update(state='invalidated', reason=reason)
    for row in report['comparison_results']:
        if row.get('state') in ('complete', 'reference'):
            if row.get('path'):
                old = Path(job.directory) / row.pop('path')
                row['invalidated_path'] = str((moved.get(old.parent, old.parent) / old.name).relative_to(job.directory))
            row.update(state='invalidated', reason=reason)
    report['invalidated_outputs'] = report['outputs']
    report['invalidated_indexes'] = report['indexes']
    report.update(outputs=[], indexes=[], comparisons=0)


def _execute(job, report, *, collector=None, comparator=None, certificate=None):
    collector = collector or partial(periods.collect_site, on_progress=lambda: publish(job, report))
    comparator = comparator or create_comparisons
    certificate = certificate or certificate_check
    try:
        report['plan'] = preflight(job, report)
        baseline_months = tuple(dict.fromkeys(previous for previous, _ in job.comparison_pairs
                                              if previous not in job.months))
        report['baseline_originals'], report['baseline_errors'] = audit_available(
            job, original_requests(job, baseline_months))
        publish(job, report)
        if periods.cancelled():
            raise ValueError('cancelled')
        if not job.compare_only:
            if not os.environ.get('CERT_PW'):
                raise ValueError('missing_password')
            certificate_status = certificate()
            if certificate_status != 'ok':
                from certificate_check import MESSAGES
                report['certificate_status'] = (certificate_status if isinstance(certificate_status, str)
                                                and certificate_status in MESSAGES else 'unknown_certificate_error')
                try:
                    print('CERTIFICATE_CHECK_RESULT=' + report['certificate_status'], flush=True)
                except (OSError, UnicodeError):
                    report['certificate_diagnostic_output_failed'] = True
                raise ValueError('certificate_check_failed')
            raw = job.collection_job()
            for site in job.sites:
                if periods.cancelled():
                    raise ValueError('cancelled')
                tasks = [(company, month) for month in job.months for company in job.companies]
                if not collector(raw, site, tasks, report):
                    if report.get('state') == 'stopped' or periods.cancelled():
                        raise ValueError('cancelled')
                    if report.get('reason') == 'authentication_failed' or report.get('state') == 'authentication_failed':
                        raise ValueError('authentication_failed')
                    if report.get('site_result', {}).get('cleanup') == 'failed':
                        raise ValueError('cleanup_failed')
                    attempted = {(step.get('company'), step.get('month')) for step in report['steps']
                                 if step.get('site') == site}
                    for company, month in tasks:
                        if (company, month) not in attempted:
                            report['steps'].append(dict(site=site, company=company, month=month, ok=False,
                                                        reason=report.get('reason', 'site_unavailable'), attempted=False))
            expected_steps = {(site, company, month) for site in job.sites
                              for company in job.companies for month in job.months}
            actual_steps = [(step.get('site'), step.get('company'), step.get('month')) for step in report['steps']]
            if len(actual_steps) != len(expected_steps) or set(actual_steps) != expected_steps:
                raise ValueError('download_step_mismatch')
        report['state'] = 'verifying'
        publish(job, report)
        report['originals'], report['input_errors'] = audit_available(job, original_requests(job))
        if not job.compare_only:
            failed_units = {(step['company'], step['month'], step['site']) for step in report['steps']
                            if not step.get('ok')}
            trusted = []
            for record in report['originals']:
                site = next(site for site, kinds in KINDS.items() if record['kind'] in kinds)
                if (record['company'], record['month'], site) in failed_units:
                    report['input_errors'].append({**record, 'reason': 'download_step_failed'})
                else:
                    trusted.append(record)
            report['originals'] = trusted
        report['received'] = len(report['originals'])
        report['state'] = 'comparing' if job.compare else 'verifying'
        publish(job, report)
        if job.compare:
            comparator(job, report)
        for record in report['originals'] + report['baseline_originals']:
            path = edi_util.safe_child(job.directory, Path(job.directory) / record['path'])
            if not path.is_file() or digest(path) != record['sha256']:
                raise ValueError('original_changed')
        if periods.cancelled():
            raise ValueError('cancelled')
        all_inputs = report['received'] == job.expected and not report['input_errors']
        all_outputs = report['comparisons'] == job.comparisons_expected and len(report['outputs']) == job.comparisons_expected
        if all_inputs and all_outputs:
            report['state'] = 'complete'
            report.pop('reason', None)
        else:
            report['state'] = 'partial' if report['originals'] or report['outputs'] else 'failed'
            report['reason'] = 'partial_completion'
    except Exception as exc:
        report['reason'] = error_code(exc)
        report['state'] = 'stopped' if report['reason'] == 'cancelled' else 'failed'
        if report['reason'] in ('original_changed', 'unsafe_path'):
            invalidate_comparisons(job, report, report['reason'])
    try:
        publish(job, report)
    except OSError:
        report.update(state='failed', reason='status_write_failed')
    return report


def execute(job, *, collector=None, comparator=None, certificate=None):
    report = new_report(job)
    try:
        ok, _ = edi_util.check_writable(job.directory)
        if not ok:
            raise ValueError('unwritable_directory')
        with storage_lock(job.directory):
            return _execute(job, report, collector=collector, comparator=comparator, certificate=certificate)
    except Exception as exc:
        report.update(state='failed', reason='storage_busy' if isinstance(exc, BlockingIOError) else error_code(exc))
        # A competing writer owns the latest status file; never overwrite its evidence.
        return report


@contextmanager
def file_lock(path):
    stream = Path(path).open('a+b')
    locked = False
    try:
        stream.seek(0, 2)
        if stream.tell() == 0:
            stream.write(b'0')
            stream.flush()
        stream.seek(0)
        try:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise BlockingIOError('storage_busy') from exc
        locked = True
        yield
    finally:
        if locked:
            stream.seek(0)
            if os.name == 'nt':
                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        stream.close()


def workflow_lock():
    """One process owns the portal profiles; the OS releases the lock after a crash."""
    return file_lock(edi_util.safe_child(ROOT, ROOT / '.workflow.lock'))


def storage_lock(directory):
    return file_lock(edi_util.safe_child(directory, Path(directory) / '.edi-storage.lock'))


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('names', nargs='+')
    parser.add_argument('--ym', required=True)
    parser.add_argument('--end-ym', default='')
    parser.add_argument('--save-dir', required=True)
    parser.add_argument('--compare-only', action='store_true')
    parser.add_argument('--no-compare', action='store_true')
    for site in KINDS:
        parser.add_argument('--' + site, action='store_true')
    args = parser.parse_args(argv)
    try:
        sites = [site for site in KINDS if getattr(args, site)] or list(KINDS)
        job = make_job(args.names, args.ym, args.end_ym, args.save_dir, sites,
                       compare=not args.no_compare, compare_only=args.compare_only)
        from setup_runtime import check_environment
        check_environment(browser=not job.compare_only)
        os.environ['EDI_SAVE_DIR'] = job.directory
        with workflow_lock():
            result = execute(job)
        terminal = {key: result[key] for key in ('schema', 'run_id', 'job_id', 'state', 'received', 'expected', 'comparisons', 'comparisons_expected')}
        terminal['reason'] = result.get('reason', '')
        if result.get('status_error'):
            terminal['status_error'] = result['status_error']
        if result.get('certificate_status'):
            terminal['certificate_status'] = result['certificate_status']
        print('WORKFLOW_RESULT=' + json.dumps(terminal), flush=True)
        return 0 if result['state'] == 'complete' else 1
    except Exception as exc:
        print('WORKFLOW_ERROR=' + type(exc).__name__, flush=True)
        return 1
    finally:
        os.environ.pop('CERT_PW', None)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
