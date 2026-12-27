"""First-run employee setup; stdlib only, with no certificate-content access.

Call ensure_setup before a download, never unconditionally at app startup.
Compare-only needs no authentication setup. Existing valid
settings are read-only. Every write requires the dialog's Save action.
"""

from contextlib import ExitStack, contextmanager
from dataclasses import dataclass, field
import os
from pathlib import Path
import re
import stat
import tempfile
from typing import Iterable, Mapping


ALLOWED_KEYS = ("PFX_PATH", "NPS_MGMT_NO", "OFFICE_BIZ_NO", "CERT_NAME")
ALL_SITES = frozenset(("nps", "health", "comwel"))
MAX_ENV_BYTES = 65536
EXAMPLE_NUMBERS = frozenset((
    "01234567890", "12345678900", "12345678901", "98765432100",
))
EXPORT_GUIDANCE = (
    "NPKI 폴더의 signCert.der / signPri.key는 PFX 파일이 아닙니다. "
    "인증서 발급기관의 공식 인증서 관리 도구에서 개인키를 포함한 "
    "PKCS#12(.pfx 또는 .p12) 파일로 내보낸 뒤 선택해 주세요. "
    "내보내기가 지원되지 않으면 발급기관에 문의해 주세요. "
    "확장자만 바꾸거나 이 프로그램에서 자동 변환하지 않습니다."
)
MESSAGES = {
    "unsafe_path": "연결된 폴더나 파일(심볼릭 링크, 정션, 재분석 지점, 하드링크)은 사용할 수 없습니다. 일반 로컬 폴더와 파일을 선택해 주세요.",
    "missing_root": "실행 폴더를 찾을 수 없습니다. ZIP을 일반 폴더에 완전히 압축 해제한 뒤 start-edi.bat을 실행해 주세요.",
    "unreadable": "설정 파일에 접근할 수 없습니다. 파일 접근 권한을 확인해 주세요.",
    "read_only": "설정을 저장할 권한이 없거나 폴더·파일이 읽기 전용입니다. 쓰기 가능한 폴더에 ZIP을 압축 해제한 뒤 start-edi.bat을 실행해 주세요.",
    "changed": "설정 파일이나 폴더가 설정 화면을 연 뒤 변경되었습니다. 저장하지 않았습니다. EDI를 다시 실행해 주세요.",
    "bad_env": "설정 파일의 형식이나 크기를 확인할 수 없습니다. .env 파일을 지우고 다시 설정해 주세요.",
    "bad_number": "실제 연금 EDI 관리번호를 숫자 11자리로 입력해 주세요. 0만 있는 번호나 예시 번호는 사용할 수 없습니다.",
    "bad_biz_no": "내 사무소 사업자번호 10자리가 맞는지 확인해 주세요. 자릿수가 다르거나 번호가 맞지 않습니다.",
    "bad_value": "입력값에 줄바꿈, 제어문자 또는 앞뒤 따옴표를 사용할 수 없습니다.",
    "missing_pfx": "존재하는 .pfx 또는 .p12 인증서 파일을 선택해 주세요.\n\n" + EXPORT_GUIDANCE,
    "save_failed": "설정을 저장하지 못했습니다. 디스크 여유 공간과 폴더 접근 권한을 확인해 주세요.",
    "bad_sites": "선택한 보험 종류를 확인할 수 없습니다. 실행을 중단했습니다.",
}


class SetupError(Exception):
    """Only fixed messages are surfaced; never include file contents or values."""

    def __init__(self, code: str):
        self.code = code
        super().__init__(MESSAGES[code])


@dataclass(frozen=True)
class SettingsSnapshot:
    values: dict[str, str] = field(repr=False)
    stamp: tuple | None = None


def parse_allowed_env(lines: Iterable[str]) -> dict[str, str]:
    """Pure subset of edi_util.load_env syntax, without process-env overrides.

    Reject keys before extracting their values. Unknown values, including
    CERT_PW, are never returned, interpreted, copied, or logged.
    """
    result = {}
    for line in lines:
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key = line.split("=", 1)[0].strip()
        if key in ALLOWED_KEYS:
            result[key] = line.split("=", 1)[1].strip().strip('"').strip("'")
    return result


def valid_management_number(value: str) -> bool:
    """Format and known-placeholder check, not verification with the NPS."""
    return (isinstance(value, str) and re.fullmatch(r"[0-9]{11}", value) is not None
            and len(set(value)) > 1 and value not in EXAMPLE_NUMBERS)


def valid_business_number(value: str) -> bool:
    """사업자번호 10자리이고 마지막 자리(검증번호)가 맞는가."""
    if not isinstance(value, str) or re.fullmatch(r"[0-9]{10}", value) is None or len(set(value)) == 1:
        return False
    digits = [int(ch) for ch in value]
    total = sum(d * w for d, w in zip(digits, (1, 3, 7, 1, 3, 7, 1, 3, 5))) + digits[8] * 5 // 10
    return -total % 10 == digits[9]


def _plain_value(value: str) -> str:
    if not isinstance(value, str) or any(
            ord(ch) < 32 or 127 <= ord(ch) <= 159 or ch in "\u2028\u2029"
            for ch in value):
        raise SetupError("bad_value")
    value = value.strip()
    if value != value.strip('"').strip("'"):
        raise SetupError("bad_value")
    return value


def _absolute_path(path: Path) -> Path:
    """Lexical only: never resolve away a link or a parent traversal."""
    path = Path(path)
    if ".." in path.parts:
        raise SetupError("unsafe_path")
    if os.name == "nt":
        if (str(path).startswith(("\\\\", "//"))
                or (path.drive and not path.is_absolute())
                or any(":" in part or part.endswith((".", " "))
                       for part in path.parts if part != path.anchor)
                or path.is_reserved()):
            raise SetupError("unsafe_path")
    return Path(os.path.abspath(path))


def _selected_sites(sites: Iterable[str] | None) -> frozenset[str]:
    if sites is None:
        return ALL_SITES
    if isinstance(sites, str):
        raise SetupError("bad_sites")
    selected = frozenset(sites)
    if not selected <= ALL_SITES:
        raise SetupError("bad_sites")
    return selected


def normalize_settings(values: Mapping[str, str], base: Path, *,
                       sites: Iterable[str] | None = None) -> dict[str, str]:
    """Pure validation/normalization; a relative certificate belongs to base."""
    clean = {key: _plain_value(values.get(key, "")) for key in ALLOWED_KEYS}
    if "nps" in _selected_sites(sites) and not valid_management_number(clean["NPS_MGMT_NO"]):
        raise SetupError("bad_number")
    clean["OFFICE_BIZ_NO"] = clean["OFFICE_BIZ_NO"].replace("-", "")
    if "comwel" in _selected_sites(sites) and not valid_business_number(clean["OFFICE_BIZ_NO"]):
        raise SetupError("bad_biz_no")
    if not clean["PFX_PATH"]:
        raise SetupError("missing_pfx")
    path = Path(clean["PFX_PATH"])
    if os.name == "nt" and (path.drive or path.root) and not path.is_absolute():
        raise SetupError("unsafe_path")
    path = _absolute_path(path if path.is_absolute() else Path(base) / path)
    if path.suffix.lower() not in (".pfx", ".p12"):
        raise SetupError("missing_pfx")
    clean["PFX_PATH"] = str(path)
    return clean


def serialize_settings(values: Mapping[str, str], base: Path, *,
                       sites: Iterable[str] | None = None) -> bytes:
    """Pure, deterministic allowlist output compatible with load_env."""
    clean = normalize_settings(values, base, sites=sites)
    return ("".join(f"{key}={clean[key]}\n" for key in ALLOWED_KEYS)).encode("utf-8")


def _stamp(info) -> tuple:
    # Windows Python 3.12 stat/fstat disagree on ctime (birth vs change time).
    # Identity, length, mtime and link count are comparable across both APIs.
    return (info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns,
            None if os.name == "nt" else info.st_ctime_ns, info.st_mode, info.st_nlink)


def _check_info(info, *, directory: bool = False):
    if (stat.S_ISLNK(info.st_mode)
            or getattr(info, "st_file_attributes", 0) & 0x400):
        raise SetupError("unsafe_path")
    if directory:
        if not stat.S_ISDIR(info.st_mode):
            raise SetupError("unsafe_path")
    elif not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
        raise SetupError("unsafe_path")


def _windows_open(path: Path, *, directory: bool = False, for_rename: bool = False):
    # Pin directories against rename/delete for the entire read or transaction.
    # OPEN_REPARSE_POINT inspects the object itself, including a raced-in link.
    import ctypes
    from ctypes import wintypes

    class FileInfo(ctypes.Structure):
        _fields_ = [("attributes", wintypes.DWORD),
                    ("created", wintypes.FILETIME),
                    ("accessed", wintypes.FILETIME),
                    ("written", wintypes.FILETIME),
                    ("volume", wintypes.DWORD),
                    ("size_high", wintypes.DWORD),
                    ("size_low", wintypes.DWORD),
                    ("links", wintypes.DWORD),
                    ("index_high", wintypes.DWORD),
                    ("index_low", wintypes.DWORD)]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD,
                                  wintypes.DWORD, ctypes.c_void_p,
                                  wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    kernel.CreateFileW.restype = wintypes.HANDLE
    kernel.GetFileInformationByHandle.argtypes = [wintypes.HANDLE,
                                                 ctypes.POINTER(FileInfo)]
    kernel.GetFileInformationByHandle.restype = wintypes.BOOL
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel.CloseHandle.restype = wintypes.BOOL
    access = 0x81 if directory else 0x80000000 | (0x10000 if for_rename else 0)
    handle = kernel.CreateFileW(str(path), access,
                                3 if directory else 1, None, 3,
                                0x02200000 if directory else 0x00200000, None)
    if handle == ctypes.c_void_p(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        info = FileInfo()
        if not kernel.GetFileInformationByHandle(handle, ctypes.byref(info)):
            raise ctypes.WinError(ctypes.get_last_error())
        if (info.attributes & 0x400 or bool(info.attributes & 0x10) != directory
                or (not directory and info.links != 1)):
            raise SetupError("unsafe_path")
    except BaseException:
        kernel.CloseHandle(handle)
        raise
    return handle, kernel


@contextmanager
def _pin_directory(path: Path):
    if os.name != "nt":
        yield
        return
    handle, kernel = _windows_open(path, directory=True)
    try:
        yield
    finally:
        kernel.CloseHandle(handle)


@contextmanager
def _guard_directory(root: Path):
    root = _absolute_path(root)
    with ExitStack() as stack:
        for directory in (*reversed(root.parents), root):
            before = directory.lstat()
            _check_info(before, directory=True)
            stack.enter_context(_pin_directory(directory))
            after = directory.lstat()
            _check_info(after, directory=True)
            if (before.st_dev, before.st_ino) != (after.st_dev, after.st_ino):
                raise SetupError("changed")
        yield root


def _env_info(root: Path):
    try:
        info = (root / ".env").lstat()
    except FileNotFoundError:
        return None
    _check_info(info)
    return info


@contextmanager
def _open_env(path: Path):
    if os.name == "nt":
        import msvcrt
        handle, kernel = _windows_open(path)
        try:
            descriptor = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
        except BaseException:
            kernel.CloseHandle(handle)
            raise
    else:
        descriptor = os.open(path, os.O_RDONLY | getattr(os, "O_NOFOLLOW", 0))
    with os.fdopen(descriptor, "r", encoding="utf-8") as stream:
        yield stream


def read_settings(root: Path) -> SettingsSnapshot:
    """Read only the named .env; never search for or open a certificate."""
    try:
        with _guard_directory(root) as root:
            before = _env_info(root)
            if before is None:
                return SettingsSnapshot({})
            if before.st_size > MAX_ENV_BYTES:
                raise SetupError("bad_env")
            with _open_env(root / ".env") as stream:
                opened = os.fstat(stream.fileno())
                _check_info(opened)
                if _stamp(before) != _stamp(opened):
                    raise SetupError("changed")
                values = parse_allowed_env(stream)
                after = _env_info(root)
                if after is None or _stamp(before) != _stamp(after):
                    raise SetupError("changed")
            return SettingsSnapshot(values, _stamp(before))
    except FileNotFoundError:
        raise SetupError("missing_root") from None
    except UnicodeError:
        raise SetupError("bad_env") from None
    except OSError:
        raise SetupError("unreadable") from None


def validate_settings(values: Mapping[str, str], root: Path, *,
                      sites: Iterable[str] | None = None) -> dict[str, str]:
    """Check certificate metadata only; cryptographic validation occurs later."""
    clean = normalize_settings(values, root, sites=sites)
    path = Path(clean["PFX_PATH"])
    try:
        with _guard_directory(path.parent):
            info = path.lstat()
            _check_info(info)
            if info.st_size == 0:
                raise SetupError("missing_pfx")
    except OSError:
        raise SetupError("missing_pfx") from None
    return clean


def _check_writable(info):
    if (not info.st_mode & (stat.S_IWUSR | stat.S_IWGRP | stat.S_IWOTH)
            or getattr(info, "st_file_attributes", 0) & 1):
        raise SetupError("read_only")


def _check_expected(root: Path, expected: tuple | None):
    current = _env_info(root)
    if (None if current is None else _stamp(current)) != expected:
        raise SetupError("changed")
    _check_writable(root.lstat())
    if current is not None:
        _check_writable(current)


def _commit_windows(source: Path, destination: Path, prepared: tuple, *, replace: bool):
    """Rename the verified open handle, so a substituted temp path is never used."""
    import ctypes
    from ctypes import wintypes
    import msvcrt

    class RenameInfo(ctypes.Structure):
        _fields_ = [("replace", wintypes.BOOL), ("root", wintypes.HANDLE),
                    ("length", wintypes.DWORD), ("name", wintypes.WCHAR * 1)]

    handle, kernel = _windows_open(source, for_rename=True)
    try:
        descriptor = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
    except BaseException:
        kernel.CloseHandle(handle)
        raise
    try:
        info = os.fstat(descriptor)
        _check_info(info)
        if _stamp(info) != prepared:
            raise SetupError("changed")
        encoded = str(destination).encode("utf-16-le")
        buffer = ctypes.create_string_buffer(RenameInfo.name.offset + len(encoded) + 2)
        rename = RenameInfo.from_buffer(buffer)
        rename.replace, rename.root, rename.length = replace, None, len(encoded)
        ctypes.memmove(ctypes.addressof(buffer) + RenameInfo.name.offset, encoded, len(encoded))
        kernel.SetFileInformationByHandle.argtypes = [wintypes.HANDLE, ctypes.c_int,
                                                      ctypes.c_void_p, wintypes.DWORD]
        kernel.SetFileInformationByHandle.restype = wintypes.BOOL
        if not kernel.SetFileInformationByHandle(handle, 3, buffer, len(buffer)):
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        os.close(descriptor)


def save_settings(root: Path, values: Mapping[str, str], *, expected: tuple | None,
                  sites: Iterable[str] | None = None):
    """Atomically replace exactly .env, rejecting links and stale snapshots.

    expected=None means create-only (legacy first migration or a new dialog).
    Unknown existing keys are deliberately not preserved or backed up. The
    existing-file dialog explains that policy before the explicit Save action.
    """
    clean = validate_settings(values, root, sites=sites)
    payload = serialize_settings(clean, root, sites=sites)
    temporary = None
    try:
        with _guard_directory(root) as root:
            _check_expected(root, expected)
            descriptor, name = tempfile.mkstemp(prefix=".edi-setup-", suffix=".tmp", dir=root)
            temporary = Path(name)
            try:
                with os.fdopen(descriptor, "wb") as stream:
                    created = os.fstat(stream.fileno())
                    _check_info(created)
                    stream.write(payload)
                    stream.flush()
                    os.fsync(stream.fileno())
                    prepared = _stamp(os.fstat(stream.fileno()))
                _check_expected(root, expected)
                info = temporary.lstat()
                _check_info(info)
                if _stamp(info) != prepared:
                    raise SetupError("changed")
                destination = root / ".env"
                if os.name == "nt":
                    _commit_windows(temporary, destination, prepared, replace=expected is not None)
                elif expected is not None:
                    os.replace(temporary, destination)
                else:
                    os.link(temporary, destination, follow_symlinks=False)
                    temporary.unlink()
                temporary = None
            finally:
                if temporary is not None:
                    # Do not remove a substituted file, even during cleanup.
                    try:
                        info = temporary.lstat()
                        _check_info(info)
                        if (info.st_dev, info.st_ino) == (created.st_dev, created.st_ino):
                            temporary.unlink()
                    except (OSError, SetupError):
                        pass
    except FileExistsError:
        raise SetupError("changed") from None
    except PermissionError:
        raise SetupError("read_only") from None
    except OSError:
        raise SetupError("save_failed") from None


def _show_error(error: SetupError, parent=None):
    import tkinter as tk
    from tkinter import messagebox
    owner = None
    try:
        if parent is None:
            owner = tk.Tk()
            owner.withdraw()
        messagebox.showerror("EDI 설정", str(error), parent=parent or owner)
    except tk.TclError:
        pass
    finally:
        if owner is not None:
            owner.destroy()


class _SetupDialog:
    def __init__(self, window, root, initial, expected, notice, sites=None):
        import tkinter as tk
        from tkinter import ttk
        self.window, self.root, self.expected = window, root, expected
        self.sites = _selected_sites(sites)
        self.saved = False
        self.pfx_path = tk.StringVar(window, value=initial.get("PFX_PATH", ""))
        self.management_number = tk.StringVar(window, value=initial.get("NPS_MGMT_NO", ""))
        self.business_number = tk.StringVar(window, value=initial.get("OFFICE_BIZ_NO", ""))
        self.certificate_name = tk.StringVar(window, value=initial.get("CERT_NAME", ""))
        window.title("EDI 최초 설정")
        window.protocol("WM_DELETE_WINDOW", self.cancel)
        window.bind("<Escape>", lambda event: self.cancel())
        body = ttk.Frame(window, padding=20)
        body.grid(sticky="nsew")
        window.columnconfigure(0, weight=1)
        window.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        wrapped = []

        def explanation(text, row):
            label = ttk.Label(body, text=text, wraplength=530, justify="left")
            label.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(0, 12))
            wrapped.append(label)

        explanation(notice or "처음 한 번만 넣는 창입니다. 저장하면 다음부터는 묻지 않습니다. 비밀번호는 저장하지 않고, 받을 때마다 앞 화면에서 넣습니다.", 0)
        ttk.Label(body, text="내 사무소 인증서 파일 (.pfx / .p12)").grid(row=1, column=0, sticky="w")
        ttk.Entry(body, textvariable=self.pfx_path, state="readonly", width=58).grid(
            row=2, column=0, sticky="ew", pady=(4, 14))
        ttk.Button(body, text="파일 선택…", command=self.choose_file).grid(
            row=2, column=1, padx=(8, 0), pady=(4, 14))
        number_label = ("내 사무소의 연금 EDI 관리번호 (숫자 11자리, 국민연금 로그인용)" if "nps" in self.sites
                        else "연금 EDI 관리번호 (연금 미선택 시 생략 가능)")
        ttk.Label(body, text=number_label).grid(row=3, column=0, sticky="w")
        number = ttk.Entry(body, textvariable=self.management_number, width=24)
        number.grid(row=4, column=0, sticky="w", pady=(4, 14))
        ttk.Label(body, text="내 사무소 사업자번호 (숫자 10자리, 고용·산재 로그인용). 수임처 번호가 아닙니다.").grid(
            row=5, column=0, columnspan=2, sticky="w")
        ttk.Entry(body, textvariable=self.business_number, width=24).grid(row=6, column=0, sticky="w", pady=(4, 14))
        ttk.Label(body, text="인증서 이름 (비워도 됩니다. 건강보험 로그인 창에 인증서가 여러 개일 때만)").grid(
            row=7, column=0, columnspan=2, sticky="w")
        ttk.Entry(body, textvariable=self.certificate_name, width=40).grid(
            row=8, column=0, columnspan=2, sticky="ew", pady=(4, 14))
        explanation(EXPORT_GUIDANCE, 9)
        if expected is not None:
            explanation("저장하면 현재 설정에는 인증서 경로, 연금 관리번호, 사무소 사업자번호, 인증서 이름만 남습니다. "
                        "그 밖의 기존 항목은 보존하지 않습니다. 취소하면 변경하지 않습니다.", 10)
        buttons = ttk.Frame(body)
        buttons.grid(row=11, column=0, columnspan=2, sticky="e", pady=(4, 0))
        ttk.Button(buttons, text="취소", command=self.cancel).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="설정 저장", command=self.save).pack(side="left")
        body.bind("<Configure>", lambda event: [
            label.configure(wraplength=max(240, event.width - 40)) for label in wrapped])
        window.minsize(520, 400)
        number.focus_set()

    def choose_file(self):
        from tkinter import filedialog
        selected = filedialog.askopenfilename(
            parent=self.window, title="EDI 인증서 파일 선택",
            filetypes=[("PKCS#12 인증서", "*.pfx *.p12 *.PFX *.P12")])
        if selected:
            self.pfx_path.set(selected)

    def save(self):
        values = {"PFX_PATH": self.pfx_path.get(),
                  "NPS_MGMT_NO": self.management_number.get(),
                  "OFFICE_BIZ_NO": self.business_number.get(),
                  "CERT_NAME": self.certificate_name.get()}
        try:
            save_settings(self.root, values, expected=self.expected, sites=self.sites)
        except SetupError as error:
            _show_error(error, self.window)
            return
        self.saved = True
        self.window.destroy()

    def cancel(self):
        self.window.destroy()


def _show_setup(root, initial, expected, parent, notice, sites=None) -> bool:
    import tkinter as tk
    window = None
    previous_grab = None
    try:
        window = tk.Toplevel(parent) if parent is not None else tk.Tk()
        if parent is not None:
            previous_grab = parent.grab_current()
            if parent.winfo_viewable():
                window.transient(parent.winfo_toplevel())
        dialog = _SetupDialog(window, root, initial, expected, notice, sites)
        window.update_idletasks()
        window.grab_set()
        window.wait_window()
        return dialog.saved
    except tk.TclError:
        return False
    finally:
        if window is not None:
            try:
                if window.winfo_exists():
                    window.destroy()
            except tk.TclError:
                pass
        if previous_grab is not None:
            try:
                previous_grab.grab_set()
            except tk.TclError:
                pass


def ensure_setup(root: Path, parent=None, *, force: bool = False,
                 sites: Iterable[str] | None = None) -> bool:
    """Check setup for selected downloads; force opens an explicit editor.

    sites uses nps/health/comwel, defaults to all, and an empty selection is a
    no-op unless force=True. nps requires a management number, comwel the office business number. No app
    startup hook is installed here: compare-only must bypass this function.
    """
    try:
        sites = _selected_sites(sites)
        if not sites and not force:
            return True
        root = _absolute_path(root)
        current = read_settings(root)
        if current.stamp is not None:
            try:
                validate_settings(current.values, root, sites=sites)
            except SetupError:
                pass
            else:
                if not force:
                    return True
            return _show_setup(root, current.values, current.stamp, parent,
                               "저장된 값입니다. 바뀐 것만 고쳐 주세요. 저장된 인증서 파일을 찾지 못하거나 빠진 값이 있을 때도 이 창이 뜹니다.", sites)

        return _show_setup(root, {}, None, parent, "", sites)
    except SetupError as error:
        _show_error(error, parent)
        return False
