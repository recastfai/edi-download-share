import math, os, re, unicodedata, warnings
warnings.filterwarnings("ignore")
import openpyxl

class ParseError(Exception):
    """컬럼을 못 찾았거나 구조가 예상과 다르다. 이 회사·보험은 실패로 처리한다."""

    def __init__(self, message, *, code='invalid_original_structure'):
        super().__init__(message)
        self.code = code

# 보험별 구조. hdr = 헤더로 쓰는 행 번호들(연금은 1~2행이 제목이라 3~4행만 헤더다).
SPECS = {
    "건강": dict(marker="사업장고지내역서(건강)", hdr=(1,),    has_total=False,
                 key=["증번호"], name="성명",
                 amounts=["고지보험료계(건강+요양)"],
                 monthly=["산출보험료계(건강+요양)"], left="상실일", reason="정산사유",
                 info=[("보수월액", ["보수월액"], "두 달"), ("당월 정산보험료", ["정산보험료계(건강+요양)"], "당월"),
                       ("상실일", ["상실일"], "날짜"), ("정산사유", ["정산사유"], "글"), ("생년월일", ["주민등록번호"], "생일")]),
    "연금": dict(marker="국민연금가입자내역",     hdr=(3, 4), has_total=False,
                 key=["성명", "주민등록번호"], name="성명",
                 amounts=["보험료지원금 공제 전/연금보험료(원)"],
                 support=["보험료지원금 공제 후(대상자만 표기)/근로자기여금(원)"],
                 info=[("기준소득월액", ["보험료지원금 공제 전/기준소득월액(원)"], "두 달"),
                       ("근로자기여금", ["보험료지원금 공제 전/근로자기여금(원)"], "두 달"),
                       ("지원금 뺀 근로자기여금", ["보험료지원금 공제 후(대상자만 표기)/근로자기여금(원)"], "두 달"),
                       ("생년월일", ["주민등록번호"], "생일")]),
    "고용": dict(marker="고용보험가입자내역",     hdr=(1, 2), has_total=True,
                 key=["근로자원부번호"], name="근로자명",
                 # 사람 행의 '합계'는 쉼표가 든 문자열이라 못 쓴다. 숫자인 구성 3열을 더한다.
                 amounts=["보험료합계(①+②+③)/근로자실업급여보험료",
                          "보험료합계(①+②+③)/사업주실업급여보험료",
                          "보험료합계(①+②+③)/사업주고안직능보험료"],
                 left="고용종료일",
                 info=[("월평균보수", ["월평균보수금액"], "두 달"),
                       ("근로자실업급여보험료", ["보험료합계(①+②+③)/근로자실업급여보험료"], "두 달"),
                       ("당월 정산보험료", ["정산보험료(③)/근로자실업급여보험료", "정산보험료(③)/사업주실업급여보험료",
                                      "정산보험료(③)/사업주고안직능보험료"], "당월"),
                       ("고용종료일", ["고용종료일"], "날짜"), ("생년월일", ["생년월일"], "글")]),
    "산재": dict(marker="산재보험가입자내역",     hdr=(1,),    has_total=True,
                 key=["근로자원부번호"], name="근로자명",
                 amounts=["보험료합계(①+②+③)"], left="고용종료일",
                 info=[("월평균보수", ["월평균보수액"], "두 달"), ("당월 정산보험료", ["정산보험료(③)"], "당월"),
                       ("고용종료일", ["고용종료일"], "날짜"), ("생년월일", ["생년월일"], "글")]),
}

def kind_of(path):
    b = os.path.basename(path)
    for k, s in SPECS.items():
        if s["marker"] in b: return k
    raise ParseError(f"보험 종류를 알 수 없다: {b}")

def _norm(s):
    return re.sub(r"\s+", "", str(s or "")).replace("\n", "")

# 공단이 같은 열을 다르게 적은 이름. 왼쪽을 오른쪽과 같은 열로 본다.
SAME_NAME = {'주민번호': '주민등록번호', '건강보험증번호': '증번호', '가입자명': '성명', '가입자성명': '성명', '근로자성명': '근로자명'}
PERSON_NUMBER = re.compile(r'주민(?:등록번호)?[(/·,]*외국인(?:등록번호)?\)?(?:등록번호)?\)?')


def _loose(name):
    """띄어쓰기, 괄호, 기호, (원) 표시만 다른 이름을 같게 만든다. 글자가 다르면 다른 열이다."""
    text = PERSON_NUMBER.sub('주민등록번호', unicodedata.normalize('NFKC', _norm(name))).replace('(원)', '')
    parts = (re.sub(r'[^0-9A-Za-z가-힣]', '', part) for part in text.split('/'))
    return '/'.join(SAME_NAME.get(part, part) for part in parts)


def header_map(ws, hdr_rows):
    """열 번호 → 조립된 컬럼명. 2단 헤더는 상위/하위를 '/'로 잇는다.
       병합 셀은 좌측 셀에만 값이 있으므로 왼쪽으로 되짚어 채운다."""
    out = {}
    for c in range(1, ws.max_column + 1):
        parts = []
        for r in hdr_rows:
            v = ws.cell(r, c).value
            if v is None:
                for cc in range(c, 0, -1):
                    v2 = ws.cell(r, cc).value
                    if v2 is not None: v = v2; break
            v = _norm(v)
            if v and v not in parts: parts.append(v)
        if parts: out[c] = "/".join(parts)
    return out

def find_col(hmap, want, path, kind):
    """컬럼명으로 열을 찾는다. 완전일치 우선, 없으면 끝부분 일치(2단 헤더의 하위 이름)."""
    w = _norm(want)
    exact = [c for c, name in hmap.items() if name == w]
    if len(exact) == 1: return exact[0]
    if len(exact) > 1:
        raise ParseError(f"[{kind}] 중복 컬럼 '{want}' — {os.path.basename(path)}")
    hit = [c for c, name in hmap.items() if name.endswith("/" + w) or name == w]
    if len(hit) == 1: return hit[0]
    if len(hit) > 1:
        raise ParseError(f"[{kind}] 컬럼명 '{want}'이 {len(hit)}곳에서 걸린다 — 파일: {os.path.basename(path)}")
    w = _loose(want)
    hit = [c for c, name in hmap.items() if _loose(name) == w or _loose(name).endswith("/" + w)]
    if len(hit) == 1: return hit[0]
    if len(hit) > 1:
        raise ParseError(f"[{kind}] 컬럼명 '{want}'이 {len(hit)}곳에서 걸린다 — 파일: {os.path.basename(path)}")
    raise ParseError(f"[{kind}] 컬럼 '{want}'을 못 찾았다 — 파일: {os.path.basename(path)} / 실제 컬럼: {sorted(hmap.values())[:12]}")

def read_file(path):
    """(kind, 헤더행수, 사람행 리스트, 합계행, 열매핑)을 돌려준다. 값은 원본 그대로 둔다."""
    kind = kind_of(path)
    sp = SPECS[kind]
    wb = openpyxl.load_workbook(path)
    try:
        return _read_sheet(wb.active, path, kind, sp)
    except Exception:
        wb.close()
        raise


def _read_sheet(ws, path, kind, sp):
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type in ('f', 'e'):
                raise ParseError(f"[{kind}] 원본에 수식 또는 오류 셀 {cell.coordinate} — {os.path.basename(path)}")
    hmap = header_map(ws, sp["hdr"])
    cols = {"key": [find_col(hmap, k, path, kind) for k in sp["key"]],
            "name": find_col(hmap, sp["name"], path, kind),
            "amounts": [find_col(hmap, a, path, kind) for a in sp["amounts"]]}
    top = max(sp["hdr"]) + 1
    rows, total, totals = [], None, []
    for r in range(top, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(str(v).strip() == "합계" for v in vals[:2]):
            total = (r, vals)
            totals.append(total)
            continue
        if all(v in (None, "") for v in vals): continue
        if any(not _norm(vals[c - 1]) for c in cols['key']):
            raise ParseError(f"[{kind}] {r}행 식별키 누락 — {os.path.basename(path)}")
        if any(isinstance(vals[c - 1], bool) or not isinstance(vals[c - 1], (int, float))
               or not math.isfinite(vals[c - 1]) for c in cols['amounts']):
            raise ParseError(f"[{kind}] {r}행 금액이 유효한 숫자가 아님 — {os.path.basename(path)}")
        rows.append((r, vals))
    if sp["has_total"] and total is None:
        raise ParseError(f"[{kind}] 합계행이 있어야 하는데 없다 — {os.path.basename(path)}")
    if not rows:
        raise ParseError(f"[{kind}] 사람 행이 0건이다. 가입자 없음의 근거 확인이 필요하다 — {os.path.basename(path)}",
                         code='empty_original')
    rows = _fold_health_details(rows, kind, cols, hmap)
    return dict(extra=_extra_columns(sp, hmap, rows, path, kind), kind=kind, spec=sp, ws=ws, hmap=hmap, cols=cols,
                top=top, rows=rows, total=total, totals=totals, ncol=ws.max_column)


def _extra_columns(spec, hmap, rows, path, kind):
    """퇴사자를 가르는 열과 함께 보여 줄 열. 없는 파일도 있으니 못 찾으면 비워 둔다."""
    def cols(names, number=True):
        try:
            found = [find_col(hmap, name, path, kind) for name in names]
        except ParseError:
            return []
        for _, vals in rows:
            for c in found:
                if number and vals[c - 1] is not None and (isinstance(vals[c - 1], bool) or not isinstance(vals[c - 1], (int, float))
                                                           or not math.isfinite(vals[c - 1])):
                    return []
        return found
    text = lambda name: (cols([spec[name]], False) or [None])[0] if name in spec else None
    return dict(left=text('left'), reason=text('reason'), monthly=cols(spec.get('monthly', [])), support=cols(spec.get('support', [])),
                info={title: cols(names, how in ('두 달', '당월')) for title, names, how in spec.get('info', [])})


NEVER = '2958465'   # 엑셀 날짜 9999-12-31의 숫자값. 퇴사하지 않았다는 뜻이다


def has_left(rec, vals):
    """퇴사한 사람의 줄인가. 상실일이나 고용종료일이 있거나, 이번 달 보험료 없이 정산만 남은 줄이다.
    비교표의 재직 수식과 같은 규칙이다."""
    extra = rec['extra']
    if not extra['left']:
        return False
    value = vals[extra['left'] - 1]
    day = re.sub(r'[-./\s]', '', _norm(value.strftime('%Y%m%d') if hasattr(value, 'strftime') else value))
    if day.startswith(('9999', NEVER)):
        return False
    if day.strip('0'):
        return True
    return bool(extra['monthly'] and extra['reason'] and not any(vals[c - 1] for c in extra['monthly'])
                and _norm(vals[extra['reason'] - 1]) not in ('', '00'))


def _fold_health_details(rows, kind, cols, hmap):
    """건강 고지서는 정산사유가 둘이면 한 사람을 여러 줄로 준다(예: 퇴사 정산 73 + 분할 정산 74).
    고지액은 한 줄에만 있고 나머지는 0원이다. 그 형태일 때만 0원 줄을 사람 행에서 뺀다.
    증번호·성명·주민번호가 모두 같고 정산사유가 서로 달라야 하며, 아니면 그대로 두어 중복으로 거절되게 한다."""
    if kind != '건강':
        return rows
    named = {_loose(name): col for col, name in hmap.items()}
    if not {'주민등록번호', '정산사유'} <= named.keys():
        return rows
    identity = cols['key'] + [cols['name'], named['주민등록번호']]
    groups = {}
    for row in rows:
        groups.setdefault(tuple(_norm(row[1][col - 1]) for col in identity), []).append(row)
    dropped = set()
    for person, group in groups.items():
        reasons = {_norm(vals[named['정산사유'] - 1]) for _, vals in group}
        billed = [r for r, vals in group if any(vals[col - 1] for col in cols['amounts'])]
        if len(group) > 1 and all(person) and all(reasons) and len(reasons) == len(group) and len(billed) == 1:
            dropped.update(r for r, _ in group if r != billed[0])
    return [row for row in rows if row[0] not in dropped]


def validate_comparison_source(rec):
    """Validate every input before building, without removing any source row."""
    kind = rec['kind']
    if len(rec['ws'].parent.worksheets) != 1:
        raise ParseError(f'[{kind}] 원본 시트 수가 예상과 다르다')
    keys = [key_of(rec, vals) for _, vals in rec['rows']]
    if len(set(key.casefold() for key in keys)) != len(keys):
        raise ParseError(f'[{kind}] 식별키 중복으로 비교할 수 없다', code='duplicate_original_key')
    totals = rec['totals']
    if len(totals) != int(rec['spec']['has_total']):
        raise ParseError(f'[{kind}] 합계행 수가 예상과 다르다')
    if totals and totals[0][0] <= rec['rows'][-1][0]:
        raise ParseError(f'[{kind}] 합계행 뒤에 사람 행이 있다')
    for _, vals in rec['rows'] + totals:
        for col in rec['cols']['amounts']:
            value = vals[col - 1]
            if (isinstance(value, bool) or not isinstance(value, (int, float))
                    or not math.isfinite(value) or not float(value).is_integer()):
                raise ParseError(f'[{kind}] 금액은 유효한 정수여야 한다', code='invalid_original_amount')
    if totals and any(sum(vals[col - 1] for _, vals in rec['rows']) != totals[0][1][col - 1]
                      for col in rec['cols']['amounts']):
        raise ParseError(f'[{kind}] 사람별 금액과 합계행이 다르다', code='original_total_mismatch')

def key_of(rec, vals):
    """식별키. 연금은 사업장 식별자가 없어 성명+주민앞6으로 만든다."""
    ks = [vals[c - 1] for c in rec["cols"]["key"]]
    if rec["kind"] == "연금":
        name, jumin = _norm(ks[0]), _norm(ks[1])
        return f"{name}|{jumin[:6]}"
    return _norm(ks[0])
