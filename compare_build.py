import os, tempfile, warnings
import math
import unicodedata
warnings.filterwarnings("ignore")
import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter
from compare_parse import NEVER, read_file, key_of, ParseError, SPECS, validate_comparison_source
from edi_util import mask_person_id, sanitize_filename, verify_xlsx

ORDER = ["건강", "연금", "고용", "산재"]
# 비교한 금액이 누구 부담이고 파일의 어느 열인지. 보험마다 달라서 요약 시트에 적는다.
BASIS = {"건강": ("개인별 고지액", "고지보험료계(건강+요양). 정산보험료가 들어 있습니다"),
         "연금": ("근로자 + 사용자", "보험료지원금 공제 전 연금보험료 = 근로자기여금 + 사용자부담금"),
         "고용": ("근로자 + 사업주", "보험료합계 = 근로자실업급여 + 사업주실업급여 + 사업주고안직능. 정산보험료가 들어 있습니다"),
         "산재": ("사업주", "보험료합계(①+②+③). 정산보험료가 들어 있습니다")}
NO_FILE = "파일 없음"
NOT_COMPARED = "비교 안 함"
INFO_FROM = 13   # 대사 시트에서 함께 보여 주는 열이 시작하는 자리(M열)


def format_workbook(wb):
    """Readable employee output without changing source values or calculation rules."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill

    def units(value):
        return max((sum(2 if unicodedata.east_asian_width(ch) in 'WF' else 1 for ch in line)
                    for line in str(value).splitlines()), default=0)

    integer = '#,##0;[Red]-#,##0;0'
    header_fill = PatternFill('solid', fgColor='E8EEF1')
    for ws in wb:
        raw = ws.title.startswith('원본_')
        detail = ws.title.startswith('대사_')
        audit = ws.title.startswith('검증_')
        if raw:
            kind = ws.title.rsplit('_', 1)[1]
            header_rows = SPECS[kind]['hdr']
        else:
            header_rows = (3,) if ws.title == '00_요약' else (2,) if detail or audit else (4,) if ws.title == '전체현황' else (1,)
        header_end = max(header_rows)
        ws.sheet_view.showGridLines = False
        for row in ws:
            for cell in row:
                cell.font = Font(name='맑은 고딕', size=10)
                cell.alignment = Alignment(vertical='center', horizontal='right' if cell.data_type == 'n' else 'left')
            ws.row_dimensions[row[0].row].height = 22
        for row in header_rows:
            for cell in ws[row]:
                cell.font = Font(name='맑은 고딕', size=10, bold=True, color='20303A')
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if ws.title == '00_요약':
            widths = [20, 16, 16, 16, 18, 12, 12, 12, 12, 10, 10, 13, 12, 16, 22, 20]
        elif detail:
            widths = [26, 14, 16, 16, 16, 22, 12, 12, 12] + [12] * 3 + [18] * max(0, ws.max_column - 12)
        elif audit:
            widths = [14, 12, 30, 18, 18, 14, 18, 28, 28]
        elif ws.title == '설정':
            widths = [40, 16, 58]
        elif ws.title == '전체현황':
            widths = [44, 14, 14, 24, 68, 46]
        else:
            widths = []
            for col in range(1, ws.max_column + 1):
                content = [units(ws.cell(row, col).value) for row in range(1, ws.max_row + 1)
                           if ws.cell(row, col).value is not None]
                widths.append(max(14, min(38, max(content, default=12) + 3)))
        for col, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(col)].width = width
        for row in ws:
            height = 38 if row[0].row in header_rows else 22
            for cell in row:
                # Standalone titles/notes may flow across empty cells; occupied rows wrap.
                wrap = raw or ((detail or audit) and cell.row >= 2) or ws.title == '설정' or cell.row in header_rows
                wrap = wrap or (ws.title == '전체현황' and cell.row >= 4)
                wrap = wrap or (ws.title == '00_요약' and cell.row > 7 and ws.cell(cell.row, 2).value is not None
                                and ws.cell(cell.row, 1).value not in (*ORDER, '보험'))
                if wrap and cell.value is not None:
                    cell.alignment = Alignment(horizontal=cell.alignment.horizontal, vertical='center', wrap_text=True)
                    # Formula text is not its displayed result.
                    length = (28 if cell.data_type == 'f' and cell.column in (2, 6) else 12
                              if cell.data_type == 'f' else units(cell.value))
                    width = ws.column_dimensions[cell.column_letter].width - 3
                    height = max(height, 16 * math.ceil(length / max(1, width)) + 6)
            ws.row_dimensions[row[0].row].height = height
        if detail:
            ws.freeze_panes = 'C3'
            ws.auto_filter.ref = f'A2:{get_column_letter(max(9, ws.max_column))}{ws.max_row}'
            texts = [cell.column for cell in ws[2] if str(cell.value) in ('상실일', '고용종료일', '정산사유', '생년월일')]
            for row in ws.iter_rows(min_row=3):
                for cell in row:
                    if 3 <= cell.column <= 5 or cell.column >= INFO_FROM and cell.column not in texts:
                        cell.number_format = integer
                        cell.alignment = Alignment(horizontal='right', vertical='center')
            if ws.max_column >= INFO_FROM - 1:
                for column in 'GHIJKL':   # 계산에만 쓰는 열. 위쪽 [+]를 누르면 펼쳐진다
                    ws.column_dimensions[column].hidden = True
                    ws.column_dimensions[column].outlineLevel = 1
                area = f'A3:{get_column_letter(ws.max_column)}{ws.max_row}'
                for words, color in ((('신규',), 'DDEFE0'), (('제외', '퇴사·정산'), 'F8D7D3'),
                                     (('유지(금액변동)', '유지(지원금변동)'), 'FFF2CC')):
                    test = ','.join(f'$F3="{word}"' for word in words)
                    ws.conditional_formatting.add(area, FormulaRule(formula=[f'OR({test})'], fill=PatternFill('solid', bgColor=color)))
                ws.conditional_formatting.add(area, FormulaRule(formula=['AND($F3="지난달 퇴사",$D3<>0)'], fill=PatternFill('solid', bgColor='FFF2CC')))
        elif audit:
            ws.freeze_panes = 'D3'
            ws.auto_filter.ref = f'A2:I{ws.max_row}'
            for row in ws.iter_rows(min_row=3, min_col=4, max_col=5):
                for cell in row:
                    cell.number_format = integer
        elif ws.title == '00_요약':
            for row in ws.iter_rows(min_row=4, max_row=7, min_col=2, max_col=14):
                for cell in row:
                    cell.number_format = integer
                    cell.alignment = Alignment(horizontal='right', vertical='center')
            for cell in ws[3]:
                if '비율' in str(cell.value or ''):
                    for row in range(4, 8):
                        ws.cell(row, cell.column).number_format = '0.0%'
            for row in range(4, 8):
                if ws.cell(row, 2).value == NOT_COMPARED:
                    color = '777777' if str(ws.cell(row, 3).value).startswith(NO_FILE) else 'C00000'
                    for column in (1, 2, 3):
                        ws.cell(row, column).alignment = Alignment(horizontal='left', vertical='center')
                        ws.cell(row, column).font = Font(name='맑은 고딕', size=10, bold=True, color=color)
            if str(ws['A2'].value or '').startswith('★'):
                ws['A2'].font = Font(name='맑은 고딕', size=12, bold=True, color='C00000')
        elif raw:
            ws.freeze_panes = f'B{header_end + 1}'
        elif ws.title == '전체현황':
            ws.freeze_panes = 'B5'
        if not raw and ws.title != '설정':
            ws['A1'].font = Font(name='맑은 고딕', size=12, bold=True)
            ws.row_dimensions[1].height = 26

def literal_cell(ws, row, column, value):
    """Preserve external text as text, including strings beginning with '='."""
    cell = ws.cell(row, column, value)
    if isinstance(value, str):
        cell.data_type = 's'
    return cell


def atomic_save(wb, target):
    """Publish a validated new file; never replace a pre-existing result."""
    target = os.path.abspath(target)
    if os.path.lexists(target):
        raise FileExistsError('Comparison output already exists')
    directory = os.path.dirname(target)
    os.makedirs(directory, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix='.comparison-', suffix='.xlsx', dir=directory)
    os.close(fd)
    try:
        wb.save(temporary)
        if not verify_xlsx(temporary)[0]:
            raise OSError('Generated workbook validation failed')
        # Windows rename and POSIX hard-link creation both reject an occupied name.
        if os.name == 'nt':
            os.rename(temporary, target)
        else:
            os.link(temporary, target)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)

def person_id_columns(rec):
    """주민등록번호·외국인등록번호 열. 비교표에는 뒷자리를 가려 넣는다(비교 계산은 원본 값으로 끝낸 뒤다)."""
    return {col for col, name in rec['hmap'].items() if '번호' in name and ('주민' in name or '외국인' in name)}


def split_dupes(rec):
    """같은 키가 2건 이상이면 그 사람들을 판정 불가로 뺀다.
       임의로 짝지으면 엉뚱한 사람끼리 증감이 계산되므로, 짝짓지 않고 빼서 건수를 보고한다.
       연금은 사업장 식별자가 없어 성명+주민앞6이 키라 동명이인+같은 생년월일이면 실제로 충돌한다."""
    seen = {}
    for _, vals in rec["rows"]:
        k = key_of(rec, vals)
        seen[k] = seen.get(k, 0) + 1
    dupe = {k for k, n in seen.items() if n > 1}
    good = [(r, v) for r, v in rec["rows"] if key_of(rec, v) not in dupe]
    bad  = [(r, v) for r, v in rec["rows"] if key_of(rec, v) in dupe]
    return good, bad, dupe

def month_gap(prev_ym, cur_ym):
    """두 고지년월 사이의 개월수. 202604→202605면 1, 202603→202605면 2."""
    a, b = int(prev_ym[:4]) * 12 + int(prev_ym[4:]), int(cur_ym[:4]) * 12 + int(cur_ym[4:])
    return b - a

def prev_existing_month(folder, company, cur_ym, back=12):
    """직전월이 비어 있을 수 있다. '직전으로 존재하는 월'을 찾는다.
       못 찾으면 None — 그건 실패가 아니라 '비교불가'다."""
    y, m = int(cur_ym[:4]), int(cur_ym[4:])
    for _ in range(back):
        m -= 1
        if m == 0: y, m = y - 1, 12
        ym = f"{y}{m:02d}"
        if any(_find(folder, company, k, ym) for k in ORDER): return ym
    return None

def _find(folder, company, kind, ym):
    """폴더 안에서 그 회사·보험·**해당 연월**의 파일을 찾는다.
       연월까지 보는 이유: 폴더 분리에만 기대면 한 폴더에 여러 달이 섞였을 때
       전월·당월로 같은 파일을 집어 '증감 0'이 조용히 나온다."""
    marker = SPECS[kind]["marker"]
    path = os.path.join(folder, sanitize_filename(f'{company}_{marker}_{ym}') + '.xlsx')
    return path if os.path.isfile(path) else None

def build(company, prev_dir, cur_dir, prev_ym, cur_ym, out_dir, *, kinds=None, allow_nonadjacent=False, missing=None):
    selected = ORDER if kinds is None else [kind for kind in ORDER if kind in kinds]
    if not selected or (kinds is not None and set(kinds) - set(ORDER)):
        raise ValueError('Unknown or empty insurance selection')
    gap = month_gap(prev_ym, cur_ym)
    if gap <= 0 or (gap != 1 and not allow_nonadjacent):
        raise ValueError('Nonadjacent comparison requires explicit reference mode')
    sources = {}
    try:
        for kind in selected:
            pair_keys = {}
            for tag, folder, month in (('전월', prev_dir, prev_ym), ('당월', cur_dir, cur_ym)):
                path = _find(folder, company, kind, month)
                if not path:
                    raise ParseError(f'[{kind}] {tag} {month} 원본이 없다', code='missing_or_invalid_original')
                rec = read_file(path)
                sources[kind, tag] = rec
                validate_comparison_source(rec)
                for _, vals in rec['rows']:
                    key = key_of(rec, vals)
                    if key.casefold() in pair_keys and pair_keys[key.casefold()] != key:
                        raise ParseError(f'[{kind}] 대소문자로만 구분되는 키는 비교할 수 없다',
                                         code='duplicate_original_key')
                    pair_keys[key.casefold()] = key
        return _build_validated(company, prev_ym, cur_ym, out_dir, selected, sources, missing)
    finally:
        for rec in sources.values():
            rec['ws'].parent.close()


def _build_validated(company, prev_ym, cur_ym, out_dir, selected, sources, missing=None):
    wb = openpyxl.Workbook()
    cfg = wb.active; cfg.title = "설정"
    cfg["A1"], cfg["B1"], cfg["C1"] = "항목", "값", "설명"
    crow = 2
    def put_cfg(name, val, memo):
        """상수는 수식에 직접 적지 않는다. 여기 두고 이름으로만 참조한다."""
        nonlocal crow
        cfg[f"A{crow}"], cfg[f"B{crow}"], cfg[f"C{crow}"] = name, val, memo
        wb.defined_names.add(DefinedName(name, attr_text=f"설정!$B${crow}"))
        crow += 1
        return name

    N_SMALL = put_cfg("설정_소규모_인원기준", 3, "이 인원 미만이면 교집합 0일 때만 신호")
    N_RATIO = put_cfg("설정_교집합_임계", 0.5, "인원이 기준 이상일 때 이 비율 미만이면 신호")

    done, source_info = [], {}
    for kind in selected:
        rp, rc = sources[kind, '전월'], sources[kind, '당월']

        # ── 원본 시트(값 복사) + A열 식별키 보조열 ──────────────────────────
        #    VLOOKUP은 키가 범위 맨 왼쪽이어야 한다.
        info = {}
        for tag, rec, ym in (("전월", rp, prev_ym), ("당월", rc, cur_ym)):
            ws = wb.create_sheet(f"원본_{tag}_{kind}")
            ws.cell(1, 1, "식별키")
            hidden = person_id_columns(rec)
            for source_row in rec['ws'].iter_rows():
                for cell in source_row:
                    header = cell.row <= max(rec['spec']['hdr'])
                    literal_cell(ws, cell.row, cell.column + 1,
                                 cell.value if header else mask_person_id(cell.value, cell.column in hidden))
            top = max(rec["spec"]["hdr"]) + 1
            for r, vals in rec['rows']:
                literal_cell(ws, r, 1, key_of(rec, vals))
                for col in rec['cols']['amounts']:
                    ws.cell(r, col + 1).number_format = '#,##0;[Red]-#,##0;0'
            bot = rec['rows'][-1][0]
            last = get_column_letter(rec["ncol"] + 1)
            wb.defined_names.add(DefinedName(f"{kind}_{tag}_명단", attr_text=f"'{ws.title}'!$A${top}:${last}${bot}"))
            wb.defined_names.add(DefinedName(f"{kind}_{tag}_키",   attr_text=f"'{ws.title}'!$A${top}:$A${bot}"))
            amount_names, total_names = [], []
            for i, col in enumerate(rec['cols']['amounts'], 1):
                letter = get_column_letter(col + 1)
                name = f'{kind}_{tag}_원본금액{i}'
                wb.defined_names.add(DefinedName(name, attr_text=f"'{ws.title}'!${letter}${top}:${letter}${bot}"))
                amount_names.append(name)
                if rec['total']:
                    total_name = f'{kind}_{tag}_공단합계{i}'
                    wb.defined_names.add(DefinedName(total_name,
                        attr_text=f"'{ws.title}'!${letter}${rec['total'][0]}"))
                    total_names.append(total_name)
            info[tag] = dict(rec=rec, top=top, bot=bot, sheet=ws.title,
                             amount_names=amount_names, total_names=total_names)
        source_info[kind] = info

        # 열 번호도 상수이므로 설정 시트를 거친다(명단은 A열이 키라 원본 n열 → n+1).
        c_names, c_amounts = {}, {}
        for tag, rec in (("전월", rp), ("당월", rc)):
            c_names[tag] = put_cfg(f"설정_{kind}_{tag}_열_성명", rec["cols"]["name"] + 1, f"{kind} {tag} 성명 열")
            c_amounts[tag] = [put_cfg(f"설정_{kind}_{tag}_열_금액{i+1}", c + 1, f"{kind} {tag} 금액 열 {i+1}")
                              for i, c in enumerate(rec["cols"]["amounts"])]

        # 퇴사자를 가르는 열과 함께 보여 줄 열. 두 달 파일에 모두 있을 때만 쓴다.
        extra = {tag: rec['extra'] for tag, rec in (("전월", rp), ("당월", rc))}
        x_cols = {}
        def use(label, pick):
            found = {tag: pick(item) for tag, item in extra.items()}
            if all(found.values()):
                for tag, cols in found.items():
                    x_cols[tag, label] = [put_cfg(f"설정_{kind}_{tag}_열_{label.replace(' ', '_')}{i+1}", c + 1, f"{kind} {tag} {label} 열 {i+1}")
                                          for i, c in enumerate(cols)]
        for label in ('left', 'reason'):
            use({'left': '퇴사일', 'reason': '사유'}[label], lambda item: [item[label]] if item[label] else [])
        use('산출', lambda item: item['monthly'])
        use('지원금공제후', lambda item: item['support'])
        shown = []
        for title, _, how in SPECS[kind].get('info', []):
            use('보기 ' + title, lambda item: item['info'].get(title) or [])
            if ('당월', '보기 ' + title) in x_cols:
                shown += [(f'{title} 전월', title, '전월'), (f'{title} 당월', title, '당월')] if how == '두 달' else [(title, title, how)]

        # ── 대사 시트: 값은 식별키뿐, 나머지 전부 수식 ─────────────────────
        ws = wb.create_sheet(f"대사_{kind}")
        literal_cell(ws, 1, 1, f"{company}  {kind}  인원별 대사  {prev_ym} → {cur_ym}")
        for c, h in enumerate(["식별키","성명","전월액","당월액","차액","판정","전월존재","당월존재","양쪽존재",
                               "전월재직","당월재직","양쪽재직",*[title for title, _, _ in shown]], start=1):
            ws.cell(2, c, h)
        keys, seen = [], set()
        for tag in ("전월", "당월"):
            for _, vals in info[tag]["rec"]["rows"]:
                k = key_of(info[tag]["rec"], vals)
                if k not in seen: seen.add(k); keys.append(k)
        top = 3; bot = max(top, top + len(keys) - 1)
        for i, k in enumerate(keys):
            r = top + i
            literal_cell(ws, r, 1, k)
            g, h = f"G{r}", f"H{r}"
            ws.cell(r, 7, f'=COUNTIF({kind}_전월_키,"="&$A{r})')
            ws.cell(r, 8, f'=COUNTIF({kind}_당월_키,"="&$A{r})')
            ws.cell(r, 9, f"=IF({g}*{h}>0,1,0)")
            ws.cell(r, 2, f"=IF({h}>0,VLOOKUP($A{r},{kind}_당월_명단,{c_names['당월']},FALSE),"
                          f"VLOOKUP($A{r},{kind}_전월_명단,{c_names['전월']},FALSE))")
            for col, tag, ex in ((3, "전월", g), (4, "당월", h)):
                terms = "+".join(f"VLOOKUP($A{r},{kind}_{tag}_명단,{a},FALSE)" for a in c_amounts[tag])
                ws.cell(r, col, f"=IF({ex}=0,0,{terms})")
            ws.cell(r, 5, f"=D{r}-C{r}")
            look = lambda tag, label: [f"VLOOKUP($A{r},{kind}_{tag}_명단,{name},FALSE)" for name in x_cols.get((tag, label), [])]
            same = '"유지(금액동일)"'
            if ('당월', '지원금공제후') in x_cols:
                same = f'IF({look("당월", "지원금공제후")[0]}+0={look("전월", "지원금공제후")[0]}+0,{same},"유지(지원금변동)")'
            ws.cell(r, 6, f'=IF(L{r}=1,IF(E{r}<>0,"유지(금액변동)",{same}),IF(K{r}=1,"신규",IF({h}=0,IF(J{r}=1,"제외","지난달 퇴사"),'
                          f'IF({g}=0,"퇴사·정산",IF(J{r}=1,"퇴사·정산","지난달 퇴사")))))')
            for col, tag, ex in ((10, "전월", g), (11, "당월", h)):
                if (tag, '퇴사일') not in x_cols:
                    ws.cell(r, col, f"=IF({ex}>0,1,0)")
                    continue
                day, why, made = f'TRIM({look(tag, "퇴사일")[0]}&"")', look(tag, '사유'), look(tag, '산출')
                for mark in '-./':
                    day = f'SUBSTITUTE({day},"{mark}","")'
                blank = f'IF({"+".join(made)}<>0,1,IF(OR({why[0]}&""="",{why[0]}&""="00"),1,0))' if why and made else '1'
                ws.cell(r, col, f'=IF({ex}=0,0,IF(OR(LEFT({day},4)="9999",LEFT({day},7)="{NEVER}"),1,IF(SUBSTITUTE({day},"0","")="",{blank},0)))')
            ws.cell(r, 12, f"=J{r}*K{r}")
            for col, (_, title, how) in enumerate(shown, INFO_FROM):
                now, before = '+'.join(look('당월', '보기 ' + title)), '+'.join(look('전월', '보기 ' + title))
                if how in ('전월', '당월'):
                    ws.cell(r, col, f'=IF({g}=0,"",{before}+0)' if how == '전월' else f'=IF({h}=0,"",{now}+0)')
                    continue
                form = {'날짜': lambda x: f'IF(OR({x}&""="0",LEFT({x}&"",4)="9999",LEFT({x}&"",7)="{NEVER}"),"",IF(ISNUMBER({x}),IF({x}<{NEVER},TEXT({x},"yyyy-mm-dd"),{x}&""),{x}&""))', '글': lambda x: f'{x}&""',
                        '생일': lambda x: f'LEFT({x}&"",6)'}[how]
                ws.cell(r, col, f"=IF({h}>0,{form(now)},{form(before)})")
        for tag, col in (("전월액","C"),("당월액","D"),("차액","E"),("판정","F"),
                         ("전월존재","G"),("당월존재","H"),("양쪽존재","I"),("키","A"),
                         ("전월재직","J"),("당월재직","K"),("양쪽재직","L")):
            wb.defined_names.add(DefinedName(f"대사_{kind}_{tag}", attr_text=f"'대사_{kind}'!${col}${top}:${col}${bot}"))
        for w, col in ((22,"A"),(12,"B"),(13,"C"),(13,"D"),(12,"E"),(17,"F")): ws.column_dimensions[col].width = w
        done.append(kind)
        _add_reconciliation(wb, kind, info, keys)

    # ── 요약 ────────────────────────────────────────────────────────────
    s = wb.create_sheet("00_요약", 0)
    literal_cell(s, 1, 1, f"{company}  {'·'.join(done)}보험 증감검증  {prev_ym} → {cur_ym}")
    gap = month_gap(prev_ym, cur_ym)
    missing = missing or {}
    lost = [f'{kind} ({reason})' for kind, reason in missing.items() if not reason.startswith(NO_FILE)]
    warning = f"★ 빠진 보험이 있습니다: {', '.join(lost)}. 이 비교표는 전체가 아닙니다. " if lost else ''
    if warning:
        literal_cell(s, 2, 1, warning)
    if gap != 1:
        s["A2"] = warning + (f"※ 참고 — 비교 간격이 {gap}개월이다(직전월이 아니다). "
                   f"그 사이 변동이 모두 쌓인 참고용 비교다.")
    hdr = ["보험","전월액","당월액","증감액","사람별차액합","검증","전월인원","당월인원","계속인원",
           "신규","제외","퇴사·정산","금액변동","지난달 사람이 남은 비율","확인할 것","부담 기준"]
    for c, h in enumerate(hdr, start=1): s.cell(3, c, h)
    r = 4
    for kind in done:
        s.cell(r, 1, kind)
        info = source_info[kind]
        for col, tag in ((2, '전월'), (3, '당월')):
            s.cell(r, col, '=' + '+'.join(f'SUM({name})' for name in info[tag]['amount_names']))
        s.cell(r, 4, f"=C{r}-B{r}")
        s.cell(r, 5, f"=SUM(대사_{kind}_차액)")
        checks = [f'B{r}=SUM(대사_{kind}_전월액)', f'C{r}=SUM(대사_{kind}_당월액)',
                  f'D{r}=E{r}', f'COUNTIF({kind}_전월_키,"<>")=SUM(대사_{kind}_전월존재)',
                  f'COUNTIF({kind}_당월_키,"<>")=SUM(대사_{kind}_당월존재)',
                  f'H{r}=G{r}+J{r}-K{r}-SUMIF(대사_{kind}_판정,"퇴사·정산",대사_{kind}_전월재직)',
                  f'COUNTIF(검증_{kind}_결과,"<>일치")=0']
        for tag in ('전월', '당월'):
            checks.extend(f'SUM({amount})={total}' for amount, total in
                          zip(info[tag]['amount_names'], info[tag]['total_names']))
        verdict = '"일치"'
        for condition in reversed(checks):
            verdict = f'IF({condition},{verdict},"★불일치")'
        s.cell(r, 6, '=' + verdict)
        s.cell(r, 7, f"=SUM(대사_{kind}_전월재직)")
        s.cell(r, 8, f"=SUM(대사_{kind}_당월재직)")
        s.cell(r, 9, f"=SUM(대사_{kind}_양쪽재직)")
        s.cell(r, 10, f'=COUNTIF(대사_{kind}_판정,"신규")')
        s.cell(r, 11, f'=COUNTIF(대사_{kind}_판정,"제외")')
        s.cell(r, 12, f'=COUNTIF(대사_{kind}_판정,"퇴사·정산")')
        s.cell(r, 13, f'=COUNTIF(대사_{kind}_판정,"유지(금액변동)")+COUNTIF(대사_{kind}_판정,"유지(지원금변동)")')
        s.cell(r, 14, f"=IF(G{r}=0,1,I{r}/G{r})")
        signal = '★ 같은 회사 파일인지' if gap == 1 else '참고: 같은 회사 파일인지'
        s.cell(r, 15, f'=IF(G{r}<{N_SMALL},IF(I{r}=0,"{signal}",""),IF(N{r}<{N_RATIO},"{signal}",""))')
        s.cell(r, 16, BASIS[kind][0])
        r += 1
    for kind in ORDER:
        if kind in missing:
            s.cell(r, 1, kind)
            s.cell(r, 2, NOT_COMPARED)
            literal_cell(s, r, 3, missing[kind])
            r += 1
    # 보험 간 인원 정합 — "건강 1명인데 고용 9명" 유형
    if set(["건강","고용"]) <= set(done):
        s.cell(r+1, 1, "보험끼리 인원 비교 (참고용)")
        rows = {k: 4 + done.index(k) for k in done}
        s.cell(r+2, 1, "건강보다 인원이 많은 보험")
        parts = [f'IF(H{rows[k]}>H{rows["건강"]},"{k} ","")' for k in ("고용","산재") if k in rows]
        s.cell(r+2, 2, f'=IF({"&".join(parts)}="","없음",{"&".join(parts)})')
        r += 3
    for c, text in ((1, "보험"), (2, "부담 기준"), (4, "비교한 금액 (파일의 열)")):
        s.cell(r+1, c, text)
    for i, kind in enumerate(done, 2):
        for c, text in ((1, kind), (2, BASIS[kind][0]), (4, BASIS[kind][1])):
            s.cell(r+i, c, text)
    r += len(done) + 2
    notes = ["급여대장에서 뗀 금액과 바로 맞추지 않습니다. 이 표는 지난달과 달라진 사람을 찾는 데 씁니다.",
             "대사_ 시트의 판정 열에서 신규, 제외, 퇴사·정산, 유지(금액변동), 유지(지원금변동)을 걸러 봅니다. 「지난달 퇴사」도 당월액이 있으면 봅니다. 차액은 당월 - 전월입니다.",
             "제외는 당월 파일에 없는 사람, 퇴사·정산은 상실일이나 고용종료일이 있거나 정산 금액만 남은 사람입니다. 둘 다 당월인원에서 뺐습니다.",
             "퇴사·정산에는 이번 달 보험료가 그대로 나온 퇴사자도 들어갑니다. 당월인원은 고지서 인원과 다를 수 있습니다.",
             "「지난달 퇴사」는 지난달에 이미 퇴사한 사람의 줄입니다. 당월액이 있으면 급여에 반영했는지 봅니다. 주민등록번호 뒷자리는 가렸습니다."]
    blind = [kind for kind in done if kind != '연금' and not all(source_info[kind][tag]['rec']['extra']['left'] for tag in ('전월', '당월'))]
    if blind:
        notes.insert(0, f"★ {'·'.join(blind)}: 파일에 상실일이나 고용종료일 열이 없어 퇴사자를 가르지 못했습니다. 금액이 마이너스인 사람을 확인하세요.")
    for i, text in enumerate(notes, 1):
        s.cell(r+i, 1, text)
    # 볼 시트를 앞에 두고, 원본은 맨 뒤로 보낸다.
    place = ('00_요약', '대사_', '검증_', '설정', '원본_')
    wb._sheets.sort(key=lambda ws: next(i for i, name in enumerate(place) if ws.title.startswith(name)))
    wb.active = 0
    for ws in wb:
        ws.sheet_view.tabSelected = ws is wb.active
    for w, col in ((16,"A"),(14,"B"),(14,"C"),(14,"D"),(15,"E"),(10,"F")): s.column_dimensions[col].width = w

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, sanitize_filename(f"{company}_증감검증_{cur_ym}") + ('_일부보험' if lost else '') + '.xlsx')
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = 'auto'
        format_workbook(wb)
        atomic_save(wb, out)
        return out, done, []
    finally:
        wb.close()


def _add_reconciliation(wb, kind, info, keys):
    """Tie each untouched source row to detail, then check detail keys in reverse."""
    ws = wb.create_sheet(f'검증_{kind}')
    ws['A1'] = f'{kind} 원본·대사 독립 검증'
    for col, value in enumerate(('구분', '원본행', '식별키', '원본액/존재', '대사액', '대사키건수',
                                 '검증', '원본 식별값 1', '원본 식별값 2'), 1):
        ws.cell(2, col, value)
    row = 3
    for tag in ('전월', '당월'):
        rec, sheet = info[tag]['rec'], info[tag]['sheet']
        for source_row, values in rec['rows']:
            ws.cell(row, 1, tag)
            ws.cell(row, 2, source_row)
            ws.cell(row, 3, f"='{sheet}'!A{source_row}")
            ws.cell(row, 4, '=' + '+'.join(f"'{sheet}'!{get_column_letter(col + 1)}{source_row}"
                                          for col in rec['cols']['amounts']))
            ws.cell(row, 5, f'=SUMIF(대사_{kind}_키,"="&C{row},대사_{kind}_{tag}액)')
            ws.cell(row, 6, f'=COUNTIF(대사_{kind}_키,"="&C{row})')
            verdict = f'IF(F{row}=1,IF(D{row}=E{row},"일치","★불일치"),"★불일치")'
            for index, col in enumerate(rec['cols']['key'], 8):
                literal_cell(ws, row, index, mask_person_id(values[col - 1], col in person_id_columns(rec)))
                original = f"'{sheet}'!{get_column_letter(col + 1)}{source_row}"
                verdict = f'IF({original}={get_column_letter(index)}{row},{verdict},"★불일치")'
            ws.cell(row, 7, '=' + verdict)
            row += 1
    for index in range(len(keys)):
        source_row = index + 3
        ws.cell(row, 1, '대사')
        ws.cell(row, 2, source_row)
        ws.cell(row, 3, f"='대사_{kind}'!A{source_row}")
        ws.cell(row, 4, f'=COUNTIF({kind}_전월_키,"="&C{row})+COUNTIF({kind}_당월_키,"="&C{row})')
        ws.cell(row, 6, f'=COUNTIF(대사_{kind}_키,"="&C{row})')
        ws.cell(row, 7, f'=IF(F{row}=1,IF(D{row}>0,"일치","★불일치"),"★불일치")')
        row += 1
    wb.defined_names.add(DefinedName(f'검증_{kind}_결과', attr_text=f"'{ws.title}'!$G$3:$G${row - 1}"))
