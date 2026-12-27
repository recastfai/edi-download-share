"""Offline comparison of explicit monthly inputs into a new run folder."""
import argparse
from contextlib import nullcontext
from dataclasses import replace
import os
from pathlib import Path
import re
import sys
import uuid

import openpyxl

import edi_util
import run_periods as periods
from compare_build import build, month_gap, ORDER, _find, literal_cell, atomic_save, format_workbook

DEF_SAVE = edi_util.DEF_SAVE


BROKEN_FILE = {'missing_or_invalid_original', 'invalid_original_structure', 'duplicate_original_key',
               'invalid_original_amount', 'original_total_mismatch', 'parse_error', 'invalid_xlsx_package',
               'xlsx_limit_exceeded'}


def prev_month_folder(save, name, ym, back=1, *, kinds=None):
    """Only the calendar previous month qualifies; never silently fill a gap."""
    from workflow import previous_month
    candidate = previous_month(ym)
    folder = edi_util.safe_child(save, Path(save) / candidate)
    return candidate if all(_find(folder, name, kind, candidate) for kind in (kinds or ORDER)) else None


def _index(month, rows, target):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = '전체현황'
    sheet['A1'] = f'증감검증 전체 현황  대상 {month}  ({len(rows)}개사)'
    sheet['A2'] = '이번 실행 결과'
    for column, label in enumerate(('수임처', '판정', '비교기준월', '처리한 보험', '파일', '사유'), 1):
        sheet.cell(4, column, label)
    for row, values in enumerate(rows, 5):
        for column, value in enumerate(values, 1):
            literal_cell(sheet, row, column, value)
    for width, column in ((26, 'A'), (12, 'B'), (12, 'C'), (20, 'D'), (34, 'E'), (46, 'F')):
        sheet.column_dimensions[column].width = width
    format_workbook(workbook)
    try:
        atomic_save(workbook, target)
    finally:
        workbook.close()


def _run(args, result, rejected_inputs, company_kinds=None):
    from workflow import KINDS, audit_available, error_code, make_job, original_requests, previous_month
    save = Path(args.save_dir).resolve()
    selected = tuple(dict.fromkeys(args.insurance or ORDER))
    sites = [site for site, kinds in KINDS.items() if any(kind in selected for kind in kinds)]
    job = make_job(args.names, args.ym, args.ym, str(save), sites, compare_only=True)
    previous = args.previous_ym or previous_month(args.ym)
    markers = [marker for site in sites for kind, marker in zip(KINDS[site], periods.MARKERS[site]) if kind in selected]
    all_requests = [(company, month, path) for company, month, path in original_requests(job, (previous, args.ym))
                    if any(marker in path.name for marker in markers)]
    _, errors = audit_available(job, all_requests)
    rejected_inputs = {**rejected_inputs, **{row['path']: row['reason'] for row in errors}}
    run_id = args.run_id or str(uuid.uuid4())
    if not re.fullmatch(r'[A-Za-z0-9_-]{1,64}', run_id):
        raise ValueError('invalid_run_id')
    month_root = edi_util.safe_child(save, save / '비교표' / args.ym)
    month_root.mkdir(parents=True, exist_ok=True)
    output = edi_util.safe_child(save, month_root / run_id)
    if output.exists():
        raise FileExistsError('comparison_run_exists')
    staging = edi_util.safe_child(save, month_root / ('.pending-' + run_id))
    staging.mkdir(exist_ok=False)
    results = []
    summary = dict(made=0, skipped=0, failed=0, files=[], indexes=[], results=results, run_id=run_id)
    if result is not None:
        result.update(summary)
    identity = staging.stat()
    try:
        return _build_staged(args, job, selected, previous, output, staging, summary, result, rejected_inputs,
                             company_kinds or {})
    except Exception as exc:
        reason = error_code(exc)
        summary.update(made=0, files=[], indexes=[], error=reason, publication_failed=True)
        evidence_directory = output if summary.get('published') else staging
        if evidence_directory.exists():
            try:
                current = edi_util.safe_child(save, evidence_directory).stat()
                if (current.st_dev, current.st_ino) == (identity.st_dev, identity.st_ino):
                    from workflow import file_record
                    summary['unpublished_directory'] = str(evidence_directory.relative_to(save))
                    summary['artifact_phase'] = 'published_with_error' if summary.get('published') else 'unpublished'
                    candidates = [evidence_directory / (edi_util.sanitize_filename(f'{name}_증감검증_{args.ym}') + tail + '.xlsx')
                                  for name in job.companies for tail in ('', '_일부보험')] + [evidence_directory / f'_전체현황_{args.ym}.xlsx']
                    summary['unpublished_artifacts'] = [file_record(job, path) for path in candidates if path.is_file()]
            except (OSError, ValueError):
                summary['unpublished_state'] = 'unsafe_or_unreadable'
        for entry in results:
            if entry['state'] in ('complete', 'reference'):
                entry.update(state='unpublished', reason=reason)
                entry.pop('path', None)
                summary['failed'] += 1
        recorded = {entry['company'] for entry in results}
        for name in job.companies:
            if name not in recorded:
                results.append(dict(company=name, previous=previous, current=args.ym,
                                    state='unpublished', reason=reason))
                summary['failed'] += 1
        if result is not None:
            result.update(summary)
        return 1


def _build_staged(args, job, selected, previous, output, staging, summary, result, rejected_inputs, company_kinds):
    from workflow import KINDS, audit_originals, digest, error_code, original_requests
    save, sites = Path(job.directory), job.sites
    rows, files, results = [], [], summary['results']
    for name in job.companies:
        if periods.cancelled():
            raise ValueError('cancelled')
        company_job = replace(job, companies=(name,))
        # 공단에 사업장이 없다고 확인된 보험(workflow가 넘김)은 이 회사 비교에서만 뺀다.
        kinds = tuple(kind for kind in selected if kind in company_kinds.get(name, selected))
        excluded = [kind for kind in selected if kind not in kinds]
        markers = [marker for site in sites for kind, marker in zip(KINDS[site], periods.MARKERS[site])
                   if kind in kinds]
        requests = [(company, month, path) for company, month, path in original_requests(company_job, (previous, args.ym))
                    if any(marker in path.name for marker in markers)]
        entry = dict(company=name, previous=previous, current=args.ym, state='failed', reason='')
        try:
            if not kinds:
                entry.update(state='blocked', reason='no_comparable_insurance')
                summary['skipped'] += 1
                rows.append([name, '비교 보류', previous, '', '', entry['reason']])
                results.append(entry)
                continue
            missing = [path for _, _, path in requests if not path.is_file()]
            if missing:
                reason = 'missing_baseline' if any(path.parent.name == previous for path in missing) else 'missing_or_invalid_original'
                entry.update(state='blocked', reason=reason)
                summary['skipped'] += 1
                rows.append([name, '비교 보류', previous, '', '', reason])
                results.append(entry)
                continue
            broken = {}
            for kind, marker in ((k, m) for site in sites for k, m in zip(KINDS[site], periods.MARKERS[site]) if k in kinds):
                for _, _, path in requests:
                    if marker in path.name and str(path.relative_to(save)) in rejected_inputs:
                        broken.setdefault(kind, (marker, rejected_inputs[str(path.relative_to(save))]))
            codes = {code for _, code in broken.values()}
            if broken and len(broken) < len(kinds) and codes <= BROKEN_FILE:
                kinds = tuple(kind for kind in kinds if kind not in broken)
                requests = [item for item in requests if not any(marker in item[2].name for marker, _ in broken.values())]
            else:
                broken = {}
            rejected = [rejected_inputs[str(path.relative_to(save))] for _, _, path in requests
                        if str(path.relative_to(save)) in rejected_inputs]
            if rejected:
                reason = rejected[0]
                entry.update(reason=reason)
                summary['failed'] += 1
                rows.append([name, '검증 실패', previous, '', '', reason])
                results.append(entry)
                continue
            inputs = audit_originals(company_job, requests=requests)
            path, done, failed = build(name, str(save / previous), str(save / args.ym), previous,
                                       args.ym, str(staging), kinds=kinds,
                                       allow_nonadjacent=args.previous_ym is not None,
                                       missing={kind: '파일을 읽지 못했습니다. 공단에서 다시 받으세요' for kind in broken})
            if failed or set(done) != set(kinds):
                raise ValueError('incomplete_comparison')
            if any(digest(edi_util.safe_child(save, save / record['path'])) != record['sha256'] for record in inputs):
                raise ValueError('original_changed')
            path = edi_util.safe_child(save, path)
            if path.parent != staging or not edi_util.verify_xlsx(str(path))[0]:
                raise ValueError('invalid_comparison')
            reference = month_gap(previous, args.ym) != 1
            entry.update(state='reference' if reference else 'complete', reason='nonadjacent_reference' if reference else '',
                         path=str((output / path.name).relative_to(save)), inputs=inputs)
            if excluded:
                entry['excluded_kinds'] = excluded
            if broken:
                entry['broken_kinds'] = sorted(broken)
            note = entry['reason'] or (f"{'·'.join(broken)} 파일을 읽지 못해 빠짐" if broken else '') or (f"{'·'.join(excluded)} 조회 제외 등록으로 제외" if excluded else '')
            rows.append([name, '참고 비교' if reference else '생성', previous, ','.join(done), path.name, note])
            files.append(path.name)
            summary['made'] += 1
        except Exception as exc:
            if isinstance(exc, OSError) or error_code(exc) in ('original_changed', 'unsafe_path'):
                raise
            entry.update(reason=error_code(exc))
            summary['failed'] += 1
            rows.append([name, '실패', previous, '', '', entry['reason']])
        results.append(entry)
    index_name = f'_전체현황_{args.ym}.xlsx'
    _index(args.ym, rows, staging / index_name)
    for entry in results:
        for record in entry.get('inputs', []):
            if digest(edi_util.safe_child(save, save / record['path'])) != record['sha256']:
                raise ValueError('original_changed')
    # Never delete an unrecognized file, even inside our staging directory.
    allowed = set(files) | {index_name}
    for child in staging.iterdir():
        if child.name not in allowed:
            raise ValueError('invalid_comparison')
    if output.exists():
        raise FileExistsError('comparison_run_exists')
    staging.rename(output)
    summary['published'] = True
    summary['files'] = [str(output / name) for name in files]
    summary['indexes'] = [str(output / index_name)]
    if result is not None:
        result.update(summary)
    try:
        print(f'COMPARE_RESULT={summary["made"]}|{summary["skipped"]}|{summary["failed"]}', flush=True)
    except (OSError, UnicodeError):
        summary['logging_error'] = 'stdout_unavailable'
        if result is not None:
            result['logging_error'] = 'stdout_unavailable'
    return 1 if summary['failed'] or summary['skipped'] else 0


def main(argv=None, *, result=None, storage_locked=False, rejected_inputs=None, company_kinds=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('names', nargs='+', help='수임처 정식 상호')
    parser.add_argument('--ym', required=True)
    parser.add_argument('--save-dir', default=os.environ.get('EDI_SAVE_DIR') or DEF_SAVE)
    parser.add_argument('--previous-ym')
    parser.add_argument('--insurance', nargs='+', choices=ORDER)
    parser.add_argument('--run-id')
    args = parser.parse_args(argv)
    for month in (args.ym, args.previous_ym):
        if month is not None and not re.fullmatch(r'20\d{2}(0[1-9]|1[0-2])', month):
            parser.error('Invalid YYYYMM')
    if args.previous_ym and month_gap(args.previous_ym, args.ym) <= 0:
        parser.error('Previous month must precede target month')
    from workflow import storage_lock
    if not Path(args.save_dir).is_absolute():
        raise ValueError('Absolute output directory required')
    ok, _ = edi_util.check_writable(args.save_dir)
    if not ok:
        raise ValueError('unwritable_directory')
    with nullcontext() if storage_locked else storage_lock(args.save_dir):
        return _run(args, result, rejected_inputs or {}, company_kinds)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
