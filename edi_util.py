import os, re, zipfile
from contextlib import contextmanager
from pathlib import Path
import stat
import tempfile
import math
from xml.etree import ElementTree as ET

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

MAX_XLSX_BYTES = 64 * 1024 * 1024
MAX_XLSX_EXPANDED_BYTES = 256 * 1024 * 1024
MAX_XLSX_XML_BYTES = 64 * 1024 * 1024
MAX_XLSX_MEMBERS = 2048
MAX_XLSX_RATIO = 1000

DEF_SAVE = r'C:\EDI'   # 받은 자료의 기본 위치. 프로그램 폴더 밖에 둔다.
PERSON_ID = re.compile(r'(?<!\d)(\d{6})[-\s]?([0-9])\d{6}(?!\d)')


def mask_person_id(value, column=False):
    """주민등록번호 뒷자리를 가린다(900101-1******). column은 그 칸이 주민등록번호 열인지.
    이미 가려진 값과 다른 값은 그대로 둔다."""
    if value is None or isinstance(value, bool):
        return value
    if not column:
        return PERSON_ID.sub(r'\1-\2******', value) if isinstance(value, str) else value
    text = str(int(value)).zfill(13) if isinstance(value, (int, float)) else str(value)
    digits = re.sub(r'\D', '', text)
    return f'{digits[:6]}-{digits[6]}******' if len(digits) > 7 else value


def cloud_folder(path):
    """저장 폴더가 인터넷으로 올라가는 폴더 안이면 그 이름을, 아니면 빈 문자열을 돌려준다."""
    parts = [part.casefold() for part in Path(path).parts]
    for name in ('OneDrive', 'Google Drive', '내 드라이브', 'My Drive', 'Dropbox', 'iCloudDrive', 'MYBOX'):
        if any(part == name.casefold() or part.startswith(name.casefold() + ' - ') for part in parts):
            return name
    for key in ('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer'):
        root = os.environ.get(key)
        if root:
            base = [part.casefold() for part in Path(root).parts]
            if parts[:len(base)] == base:
                return 'OneDrive'
    return ''


def safe_child(root, path):
    """Return an absolute child without I/O mutations; reject unsafe paths uniformly.

    Relative paths are rooted at root.resolve(). Missing descendants are allowed.
    This is a point-in-time check, not a lock against concurrent directory changes.
    """
    try:
        base = Path(root)
        if not base.is_absolute():
            raise ValueError('unsafe_path')
        base = base.resolve()
        child = Path(path)
        if '..' in child.parts or (child.drive and not child.is_absolute()):
            raise ValueError('unsafe_path')
        if not child.is_absolute():
            child = base / child
        relative = child.relative_to(base)
        if os.name == 'nt' and any(':' in part or part.endswith(('.', ' '))
                                   for part in relative.parts):
            raise ValueError('unsafe_path')
        current = base
        for part in (None, *relative.parts):
            if part is not None:
                current /= part
            try:
                info = current.lstat()
            except FileNotFoundError:
                continue
            if (stat.S_ISLNK(info.st_mode)
                    or getattr(info, 'st_file_attributes', 0) & 0x400
                    or not (stat.S_ISDIR(info.st_mode) or stat.S_ISREG(info.st_mode))
                    or (stat.S_ISREG(info.st_mode) and info.st_nlink != 1)):
                raise ValueError('unsafe_path')
            if (current == base or current != child) and not stat.S_ISDIR(info.st_mode):
                raise ValueError('unsafe_path')
        resolved = child.resolve()
        if not resolved.is_relative_to(base) or resolved != child:
            raise ValueError('unsafe_path')
        return child
    except (OSError, RuntimeError, TypeError, ValueError):
        raise ValueError('unsafe_path') from None


def redact_log(text, secret=None):
    """Minimize free-form diagnostics before truncation; never log raw page content."""
    text = str(text)
    if secret:
        text = text.replace(secret, '[REDACTED]')
    text = re.sub(r'https?://[^\s<>\"\']+', '[URL]', text)
    text = re.sub(r'\b[^\s@]+@[^\s@]+\.[^\s@]+\b', '[EMAIL]', text)
    text = re.sub(r'(?<!\d)\d{6}[-\s]?[1-8]\d{6}(?!\d)', '[PERSON_ID]', text)
    text = re.sub(r'(?<!\d)\d{6,}(?!\d)', '[IDENTIFIER]', text)
    return text


_DIAGNOSTIC_TAGS = frozenset({
    'health_firmlist_missing', 'health_switch_unconfirmed', 'health_dl_timeout',
    'health_login_fail', 'nps_register_nopopup', 'nps_login_fail', 'nps_tab_fail',
    'nps_excel_fail', 'nps_confirm_fail',
})


def capture_diagnostic(page, tag, *, approved=False, directory=None, clip=None):
    """Default off; approval must specify an existing directory and small crop.

    Masked crops are still restricted diagnostics, not anonymized screenshots.
    """
    if approved is not True:
        print('DIAGNOSTIC=disabled', flush=True)
        return None
    try:
        if (tag not in _DIAGNOSTIC_TAGS or not isinstance(clip, dict)
                or set(clip) != {'x', 'y', 'width', 'height'}):
            raise ValueError('invalid_diagnostic_scope')
        if any(type(value) not in (int, float) or not math.isfinite(value) for value in clip.values()):
            raise ValueError('invalid_diagnostic_scope')
        if (clip['x'] < 0 or clip['y'] < 0 or not 0 < clip['width'] <= 1024
                or not 0 < clip['height'] <= 768 or clip['width'] * clip['height'] > 200000):
            raise ValueError('invalid_diagnostic_scope')
        root = Path(directory)
        root = safe_child(root, root)
        if not root.is_dir():
            raise ValueError('invalid_diagnostic_directory')
        # Retain a small layout crop; input fields and data surfaces are masked.
        payload = page.screenshot(clip=dict(clip), full_page=False, animations='disabled',
                                 mask=[page.locator('input, textarea, [contenteditable], [role="grid"], table, canvas')])
        fd, name = tempfile.mkstemp(prefix=tag + '-', suffix='.png', dir=root)
        identity = os.fstat(fd)
        try:
            with os.fdopen(fd, 'wb') as stream:
                stream.write(payload)
        except BaseException:
            try:
                created = safe_child(root, name)
                current = created.lstat()
                if (current.st_dev, current.st_ino) == (identity.st_dev, identity.st_ino):
                    created.unlink()
            except (OSError, ValueError):
                pass
            raise
        print('DIAGNOSTIC=saved_restricted_crop', flush=True)
        return name
    except Exception:
        print('DIAGNOSTIC=unavailable', flush=True)
        return None


@contextmanager
def bounded_xlsx(path):
    """Bound ZIP metadata before any XML parsing or decompression by callers."""
    if os.path.getsize(path) > MAX_XLSX_BYTES:
        raise ValueError('xlsx_limit_exceeded')
    with zipfile.ZipFile(path) as package:
        members = package.infolist()
        if len(members) > MAX_XLSX_MEMBERS:
            raise ValueError('xlsx_limit_exceeded')
        total, names = 0, set()
        for member in members:
            name = member.filename
            if (name in names or '\\' in member.orig_filename or name.startswith('/')
                    or '..' in name.split('/') or member.flag_bits & 1):
                raise ValueError('invalid_xlsx_package')
            names.add(name)
            total += member.file_size
            if (total > MAX_XLSX_EXPANDED_BYTES
                    or member.file_size > MAX_XLSX_XML_BYTES
                    or (member.file_size > 1024 * 1024
                        and member.file_size > max(member.compress_size, 1) * MAX_XLSX_RATIO)):
                raise ValueError('xlsx_limit_exceeded')
        yield package


def redact_data(value, secret):
    """Redact before JSON escaping, including nested diagnostic strings."""
    if not secret:
        return value
    if isinstance(value, str):
        return value.replace(secret, '[REDACTED]')
    if isinstance(value, dict):
        return {redact_data(key, secret): redact_data(item, secret) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [redact_data(item, secret) for item in value]
    return value


def load_env(path):
    """`.env`(key=value) 파싱 + 환경변수 우선(CERT_PW/CERT_NAME/PFX_PATH는 GUI가 메모리로 전달).
    세 다운로드 코드가 함께 쓴다."""
    env = {}
    try:
        for line in open(path, encoding="utf-8"):
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    except FileNotFoundError:
        pass
    for k in ("CERT_PW", "CERT_NAME", "PFX_PATH"):
        if os.environ.get(k):
            env[k] = os.environ[k]
    return env


def sanitize_filename(name):
    """파일명 금지문자 제거. 연금·건강·고용·산재가 같은 규칙을 쓴다."""
    return re.sub(r'[\\/:*?"<>|]', "", name).strip()


def company_search_term(name):
    """검색어만 법인 표기와 공백을 정리한다. 선택 단계의 정식 상호 검증은 유지한다."""
    compact = re.sub(r"\s+", "", str(name or ""))
    legal = r"(?:주식회사|유한책임회사|유한회사|\(주\)|㈜)"
    term = re.sub(r"^" + legal + r"|" + legal + r"$", "", compact)
    return term or compact


COMWEL_NOT_ENROLLED_FILE = 'comwel_not_enrolled.txt'


class ComwelRegistryUnreadable(ValueError):
    code = 'comwel_registry_unreadable'


def comwel_registry_key(name):
    """등록부 매칭 키: 공백·영문 대소문자만 무시. 법인 표기는 남긴다 — '주식회사 A'와 'A 유한회사'는
    다른 법인이라 하나를 등록했다고 다른 쪽 실패가 '미'로 가려지면 안 된다(회사 선택 exact_company_index와 같은 기준)."""
    return re.sub(r"\s+", "", str(name or "")).casefold()


def load_comwel_not_enrolled(root):
    """고용·산재 조회 제외로 사람이 확인해 등록한 회사(미가입 또는 수임대리 불필요) → {회사 키: (확인일, 근거)}.

    근로복지공단은 미가입·위임 누락·관리번호 오류 모두 같은 '사업장 정보 없음'을 돌려준다.
    그래서 도구가 판정하지 않는다 — 이 등록부에 있는 회사만 '해당 없음'으로 본다.
    줄 형식: `회사명 | 확인일 | 근거` (확인일·근거는 비워도 된다). '#' 이후는 주석.
    키는 comwel_registry_key(공백·대소문자만 무시). 읽을 수 없으면(인코딩·권한) ComwelRegistryUnreadable."""
    entries = {}
    try:
        lines = (Path(root) / COMWEL_NOT_ENROLLED_FILE).read_text(encoding='utf-8-sig').splitlines()
    except FileNotFoundError:
        return entries
    except (OSError, UnicodeError):
        raise ComwelRegistryUnreadable('comwel_registry_unreadable') from None
    for line in lines:
        line = line.split('#', 1)[0].strip()
        if not line:
            continue
        parts = [part.strip() for part in line.split('|')]
        key = comwel_registry_key(parts[0])
        if key:
            entries[key] = (parts[1] if len(parts) > 1 else '', parts[2] if len(parts) > 2 else '')
    return entries


def exact_company_index(names, requested):
    """공백만 다른 유일한 정식 상호를 선택한다. 부분일치와 중복 사업장은 거절한다."""
    norm = lambda value: re.sub(r"\s+", "", str(value or ""))
    key = norm(requested)
    matches = [i for i, name in enumerate(names) if key and norm(name) == key]
    return matches[0] if len(matches) == 1 else None


def month_dir(base, ym):
    """base/{ym}/ 생성 후 경로 반환. ym이 YYYYMM 형식 아니면 base/미분류/."""
    sub = ym if (ym and re.fullmatch(r"\d{6}", str(ym))) else "미분류"
    d = os.path.join(base, sub)
    os.makedirs(d, exist_ok=True)
    return d


def _cell_text(c, ss):
    t = c.get("t"); v = c.find(f"{NS}v")
    if t == "s" and v is not None: return ss[int(v.text)]
    if t == "inlineStr":
        isn = c.find(f"{NS}is")
        return "".join(x.text or "" for x in isn.iter(f"{NS}t")) if isn is not None else ""
    return v.text if v is not None else ""


def _col(ref): return re.match(r"[A-Z]+", ref or "A").group()


def extract_mgmt(path):
    """건강 고지서 xlsx 첫 데이터행의 '사업장관리번호'(comwel 관리번호 11자리). 없으면 None.
    ⚠️ 성명·주민번호 등 개인정보 컬럼은 읽지 않음 — '사업장관리번호' 컬럼값만."""
    try:
        with bounded_xlsx(path) as z:
            ss = []
            if "xl/sharedStrings.xml" in z.namelist():
                r = ET.fromstring(z.read("xl/sharedStrings.xml"))
                for si in r.findall(f"{NS}si"):
                    ss.append("".join(t.text or "" for t in si.iter(f"{NS}t")))
            for sn in [n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)]:
                root = ET.fromstring(z.read(sn))
                want_col = None
                for row in root.iter(f"{NS}row"):
                    cells = {_col(c.get("r")): _cell_text(c, ss) for c in row.findall(f"{NS}c")}
                    if want_col is None:
                        for col, txt in cells.items():
                            if "사업장관리번호" in (txt or ""): want_col = col; break
                        continue
                    val = re.sub(r"\D", "", cells.get(want_col, "") or "")
                    if len(val) == 11: return val
    except (OSError, ValueError, KeyError, IndexError, zipfile.BadZipFile, ET.ParseError):
        return None
    return None


def verify_xlsx(path):
    """다운로드 xlsx 정상성 검증. (ok: bool, reason: str).
    0byte·HTML에러페이지·깨진 zip·워크시트 없음을 검출 (내용/개인정보는 안 읽음)."""
    try:
        if not os.path.exists(path):
            return False, "파일 없음"
        sz = os.path.getsize(path)
        if sz == 0:
            return False, "0byte (다운로드 실패)"
        if sz < 200:
            return False, f"너무 작음({sz}byte — 에러페이지 의심)"
        with bounded_xlsx(path) as z:
            names = z.namelist()
            if "[Content_Types].xml" not in names:
                return False, "xlsx 형식 아님 (HTML 에러페이지 의심)"
            if not any(re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n) for n in names):
                return False, "워크시트 없음 (깨진 파일)"
    except ValueError as e:
        return False, str(e) if str(e) in ('xlsx_limit_exceeded', 'invalid_xlsx_package') else 'invalid_xlsx_package'
    except zipfile.BadZipFile:
        return False, "zip 깨짐 (HTML 에러페이지 의심)"
    except Exception as e:
        return False, f"열기 실패: {type(e).__name__}"
    return True, "ok"


def find_health_notice(folder, company, recursive=True, loose=True):
    """folder(및 하위)에서 '{company}...사업장고지내역서(건강)...xlsx' 경로. 없으면 None.

    파일명은 사이트가 돌려준 '정식 상호'로 저장되는데(edi_health), comwel 쪽 company 는
    사용자가 GUI에 입력한 문자열이라 서로 다를 수 있다. 예전엔 startswith 정확매칭뿐이라
    '가나상사'로는 '주식회사 가나상사_...'를 못 찾아 인원 대조가 조용히 건너뛰어졌다.
    → ① 정확매칭 우선 ② 없으면 공백 제거 후 부분매칭, 단 **후보가 1건일 때만** 채택한다.
       (여러 건이면 '가나상사'가 '가나상사물류'를 잡는 오매칭 위험이 있어 포기하는 편이 안전하다)
    loose=False 면 ①만 수행한다 — 관리번호 자동확보처럼 틀리면 다른 회사 자료를 받게 되는
    용도에 쓴다."""
    import glob, re as _re
    if not folder:
        return None
    pat = "**/*사업장고지내역서(건강)*.xls*" if recursive else "*사업장고지내역서(건강)*.xls*"
    paths = glob.glob(os.path.join(folder, pat), recursive=recursive)
    for p in paths:
        if os.path.basename(p).startswith(company + "_"):
            return p
    if not loose:
        return None
    key = _re.sub(r"\s+", "", company or "")
    if not key:
        return None
    cands = [p for p in paths
             if key in _re.sub(r"\s+", "", os.path.basename(p).split("_사업장고지내역서")[0])]
    return cands[0] if len(cands) == 1 else None


def check_writable(path):
    """폴더가 실제로 쓸 수 있는지 확인. (ok, 사유) 반환.
    NAS·네트워크 드라이브를 저장 위치로 쓰면 연결이 끊긴 채 실행되는 일이 생긴다.
    로그인·인증서 처리를 다 하고 마지막 저장에서 실패하면 헛돌린 데다 원인도 불명확해진다
    — 실행 시작 전에 잡는다. 폴더가 없으면 만들어 보는 것까지 포함한다."""
    try:
        root = Path(path).absolute()
        root = safe_child(root, root)
        root.mkdir(parents=True, exist_ok=True)
        fd, name = tempfile.mkstemp(prefix='.edi-write-', dir=root)
        identity = os.fstat(fd)
        try:
            with os.fdopen(fd, 'wb') as stream:
                stream.write(b'ok')
                stream.flush()
        finally:
            created = safe_child(root, name)
            current = created.lstat()
            if (current.st_dev, current.st_ino) != (identity.st_dev, identity.st_ino):
                raise ValueError('unsafe_path')
            created.unlink()
        return True, "ok"
    except Exception as e:
        return False, str(e) if str(e) == 'unsafe_path' else type(e).__name__


def sheet_fingerprint(path):
    """데이터 시트(sheet1.xml) 바이트 md5. 서로 다른 회사 파일이 같은 값이면 다른 회사 자료(오염) 확정.
    같은 데이터는 재다운로드해도 사이트가 동일 XML을 내려줌을 확인(바이트 동일 —
    생성시각 등 메타데이터는 docProps에 있어 시트에는 안 섞임). ⚠️ 내용은 읽지 않음(해시만)."""
    import hashlib
    try:
        with bounded_xlsx(path) as z:
            for n in sorted(z.namelist()):
                if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
                    return hashlib.md5(z.read(n)).hexdigest()
    except Exception:
        pass
    return None


def count_persons(path, header_rows=1):
    """데이터 행 수(=가입자 수). 마지막 행이 합계행이면 제외. 판정 불가면 None.
    ⚠️ 개인정보 미판독 — 행 개수와 앞쪽 두 열('합계' 판정)만 읽음.
    ⚠️ 음수를 0으로 뭉개지 않는다. 행수가 헤더보다 적다는 건 '0명'이 아니라 '구조가 예상과 다름'이고,
       호출부는 0명(실제 가입자 없음)과 구분해서 다뤄야 한다 → None(판정 불가)로 돌려준다."""
    try:
        with bounded_xlsx(path) as package:
            return _count_persons(package, header_rows)
    except Exception:
        return None


def _count_persons(z, header_rows):
    try:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            r = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in r.findall(f"{NS}si"):
                ss.append("".join(t.text or "" for t in si.iter(f"{NS}t")))
        for sn in [n for n in sorted(z.namelist()) if re.match(r"xl/worksheets/sheet\d+\.xml", n)]:
            rows = list(ET.fromstring(z.read(sn)).iter(f"{NS}row"))
            n = len(rows) - header_rows
            if rows:
                # ⚠️ cells[0]이 A열이라는 보장이 없다 — 빈 셀은 XML에 아예 안 나와서, A가 비면
                #    첫 <c>가 B열이다. 열 문자를 보고 A·B만 확인한다(합계행은 앞쪽에 '합계'가 온다).
                head = {}
                for c in rows[-1].findall(f"{NS}c"):
                    col = _col(c.get("r"))
                    if col in ("A", "B"):
                        head[col] = _cell_text(c, ss) or ""
                if any("합계" in v for v in head.values()):
                    n -= 1
            return n if n >= 0 else None
    except Exception:
        pass
    return None
