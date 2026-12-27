"""Install the employee-only runtime without touching global Python or certificates."""
import importlib
import importlib.metadata
from contextlib import contextmanager
import json
import os
from pathlib import Path
import re
import shutil
import stat
import subprocess
import sys
import uuid
import venv

ROOT = Path(__file__).resolve().parent
MAX_ROOT = 80   # 이 폴더의 경로 글자 수 한도. 넘으면 설치하다 Windows의 경로 길이 한도(259자)에 걸린다
IDENTITY = 'edi-auto isolated Python runtime v1\n'
MIN_CHROME = (152, 0, 7977, 82)
INSTALL_TIMEOUT = 900
CHECK_TIMEOUT = 120


HELP = {
    'chrome_not_found': '크롬이 없습니다. https://www.google.com/chrome/ 에서 크롬을 설치한 뒤 setup.bat을 다시 실행하세요.',
    'chrome_security_update_required': '크롬이 오래됐습니다. 크롬을 최신으로 고친 뒤 setup.bat을 다시 실행하세요.',
    'unsupported_python_platform': 'Windows와 Python 3.12가 필요합니다. 안내문 2번의 주소에서 받아 설치하세요.',
    'path_too_long': '폴더 경로가 깁니다. C:\\EDI-app 처럼 짧은 곳에 풀고 다시 실행하세요.',
    'CalledProcessError': '위에 WinError 206이 보이면 폴더 경로가 긴 것입니다. C:\\EDI-app 처럼 짧은 곳에 풀고 다시 실행하세요. '
                          '다른 오류면 인터넷 연결을 보고 다시 실행하세요.',
    'runtime_busy': '이 프로그램이나 다른 설치가 실행 중입니다. 닫은 뒤 다시 실행하세요.',
}


class RuntimeSetupError(ValueError):
    """A stable diagnostic code without environment or credential values."""


def _root():
    root = Path(ROOT).absolute()
    if root.resolve() != root or root.is_symlink():
        raise RuntimeSetupError('redirected_runtime_root')
    return root


def _checked(path, root):
    path = Path(path)
    if not path.is_relative_to(root) or path.resolve() != path or path.is_symlink():
        raise RuntimeSetupError('redirected_runtime_path')
    if path.exists():
        info = path.lstat()
        if getattr(info, 'st_file_attributes', 0) & 0x400:
            raise RuntimeSetupError('redirected_runtime_path')
        if stat.S_ISREG(info.st_mode) and info.st_nlink != 1:
            raise RuntimeSetupError('linked_runtime_file')
    return path


def _owned(path):
    root = _root()
    path = _checked(path, root)
    if path.parent != root or not re.fullmatch(r'\.venv(?:-(?:stage|rollback)-[a-f0-9]{32})?', path.name):
        raise RuntimeSetupError('invalid_runtime_target')
    marker = _checked(path / '.edi-runtime', root)
    if not path.is_dir() or not marker.is_file() or marker.read_text(encoding='utf-8') != IDENTITY:
        raise RuntimeSetupError('unowned_runtime_directory')
    for parent, folders, files in os.walk(path, followlinks=False):
        for name in folders + files:
            _checked(Path(parent) / name, root)
    return path


def _remove_owned(path):
    # Validate the complete tree immediately before recursive cleanup.
    shutil.rmtree(_owned(path))


@contextmanager
def installation_lock():
    root = _root()
    path = _checked(root / '.workflow.lock', root)
    stream = path.open('a+b')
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
            raise RuntimeSetupError('runtime_busy') from exc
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


def _journal_path():
    return _checked(_root() / '.runtime-transaction.json', _root())


def _write_transaction(transaction):
    path = _journal_path()
    temporary = _checked(path.with_name('.runtime-transaction-' + uuid.uuid4().hex + '.tmp'), _root())
    try:
        with temporary.open('x', encoding='utf-8') as stream:
            json.dump(transaction, stream)
            stream.flush()
            os.fsync(stream.fileno())
        temporary.replace(path)
    finally:
        _checked(temporary, _root()).unlink(missing_ok=True)


def _transaction_paths(transaction):
    if (transaction.get('schema') != 1 or transaction.get('owner') != IDENTITY
            or type(transaction.get('had_target')) is not bool
            or transaction.get('phase') not in ('preparing', 'swapping', 'validated')
            or not re.fullmatch(r'[a-f0-9]{32}', str(transaction.get('id', '')))):
        raise RuntimeSetupError('invalid_runtime_transaction')
    root = _root()
    token = transaction['id']
    return tuple(_checked(root / name, root) for name in
                 ('.venv', '.venv-stage-' + token, '.venv-rollback-' + token))


def recover_transaction():
    """Restore a pre-commit runtime, or finish cleanup after a verified commit."""
    journal = _journal_path()
    if not journal.exists():
        return
    transaction = json.loads(journal.read_text(encoding='utf-8'))
    target, stage, backup = _transaction_paths(transaction)
    if transaction['phase'] == 'validated':
        _owned(target)
        if backup.exists():
            _remove_owned(backup)
    elif backup.exists():
        _owned(backup)
        if target.exists():
            _remove_owned(target)
        backup.rename(target)
    elif transaction['phase'] == 'swapping':
        if transaction['had_target']:
            # A crash may precede the first rename; an absent original is never guessed away.
            _owned(target)
            if not stage.exists():
                raise RuntimeSetupError('runtime_backup_missing')
        elif target.exists():
            _remove_owned(target)
    if stage.exists():
        _remove_owned(stage)
    journal.unlink()


def _run(python, args, *, timeout=CHECK_TIMEOUT):
    env = {key: value for key, value in os.environ.items() if key != 'CERT_PW'}
    subprocess.run([str(python), *args], cwd=_root(), env=env, check=True, timeout=timeout)


def repair_entry_points():
    """Regenerate launchers after moving a staged venv; never reinstall packages."""
    target = _owned(_root() / '.venv')
    journal = json.loads(_journal_path().read_text(encoding='utf-8'))
    _transaction_paths(journal)
    if journal['phase'] != 'swapping' or Path(sys.prefix).resolve() != target:
        raise RuntimeSetupError('runtime_relocation_not_authorized')
    from pip._vendor.distlib.scripts import ScriptMaker
    maker = ScriptMaker(None, str(target / 'Scripts'))
    maker.executable = str(target / 'Scripts' / 'python.exe')
    maker.clobber = True
    maker.variants = {''}
    for distribution in importlib.metadata.distributions():
        for entry in distribution.entry_points:
            if entry.group in ('console_scripts', 'gui_scripts'):
                if not re.fullmatch(r'[A-Za-z0-9_.-]+', entry.name):
                    raise RuntimeSetupError('invalid_runtime_entry_point')
                names = {entry.name}
                # pip's wheel installer also creates versioned launchers not present in entry_points.
                if entry.name == 'pip' and entry.group == 'console_scripts':
                    names.update(('pip3', f'pip{sys.version_info.major}.{sys.version_info.minor}'))
                for name in sorted(names):
                    maker.make(f'{name} = {entry.value}', options={'gui': entry.group == 'gui_scripts'})


def check_environment(*, browser=True):
    if os.name != 'nt' or sys.version_info < (3, 12):
        raise RuntimeSetupError('unsupported_python_platform')
    for line in (ROOT / 'requirements.txt').read_text(encoding='utf-8').splitlines():
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        match = re.fullmatch(r'([A-Za-z0-9_-]+)==([0-9.]+)', line)
        if not match:
            raise RuntimeSetupError('invalid_requirements')
        try:
            actual = importlib.metadata.version(match[1])
        except importlib.metadata.PackageNotFoundError as exc:
            raise RuntimeSetupError('missing_dependency:' + match[1]) from exc
        if actual != match[2]:
            raise RuntimeSetupError('dependency_version_mismatch:' + match[1])
    for name in ('playwright.sync_api', 'pywinauto', 'win32com.client', 'openpyxl', 'tkinter'):
        importlib.import_module(name)
    for unused in ('pypinksign', 'pyasn1'):
        try:
            importlib.metadata.version(unused)
        except importlib.metadata.PackageNotFoundError:
            continue
        raise RuntimeSetupError('legacy_dependency:' + unused)
    if browser:
        from playwright.sync_api import sync_playwright
        env = {key: value for key, value in os.environ.items() if key != 'CERT_PW'}
        with sync_playwright() as pw:
            try:
                instance = pw.chromium.launch(channel='chrome', headless=True, chromium_sandbox=True, env=env)
            except Exception as exc:
                if "distribution 'chrome' is not found" in str(exc):
                    raise RuntimeSetupError('chrome_not_found') from exc
                raise
            try:
                version = tuple(int(part) for part in instance.version.split('.'))
                if version < MIN_CHROME:
                    raise RuntimeSetupError('chrome_security_update_required')
                print('CHROME_VERSION=' + instance.version, flush=True)
            finally:
                instance.close()
    return True


def main():
    os.environ.pop('CERT_PW', None)
    if os.name != 'nt' or sys.version_info < (3, 12):
        raise RuntimeSetupError('unsupported_python_platform')
    root = _root()
    if len(str(root)) > MAX_ROOT:
        raise RuntimeSetupError('path_too_long')
    if Path(sys.executable).resolve().is_relative_to(root / '.venv'):
        raise RuntimeSetupError('installer_requires_external_python')
    with installation_lock():
        recover_transaction()
        transaction = dict(schema=1, owner=IDENTITY, id=uuid.uuid4().hex,
                           had_target=(root / '.venv').exists(), phase='preparing')
        target, stage, backup = _transaction_paths(transaction)
        if target.exists():
            _owned(target)
        _write_transaction(transaction)
        try:
            stage.mkdir()
            (stage / '.edi-runtime').write_text(IDENTITY, encoding='utf-8')
            venv.EnvBuilder(with_pip=True, clear=False, symlinks=False,
                            system_site_packages=False).create(stage)
            python = stage / 'Scripts' / 'python.exe'
            for args in (['-m', 'pip', 'install', '--disable-pip-version-check', '--only-binary=:all:', 'pip==26.2.1'],
                         ['-m', 'pip', 'install', '--disable-pip-version-check', '--only-binary=:all:',
                          '-r', str(root / 'requirements.txt')]):
                _run(python, args, timeout=INSTALL_TIMEOUT)
            _run(python, ['-m', 'pip', 'check'])
            _run(python, [str(root / 'setup_runtime.py'), '--check'])
            _owned(stage)
            transaction['phase'] = 'swapping'
            _write_transaction(transaction)
            if target.exists():
                _owned(target).rename(backup)
            stage.rename(target)
            # Only the candidate is adjusted here; the original remains in backup.
            venv.EnvBuilder(with_pip=False, clear=False, symlinks=False,
                            system_site_packages=False).create(target)
            python = target / 'Scripts' / 'python.exe'
            _run(python, [str(root / 'setup_runtime.py'), '--repair-entry-points'])
            _run(python, ['-m', 'pip', 'check'])
            _run(python, [str(root / 'setup_runtime.py'), '--check'])
            transaction['phase'] = 'validated'
            _write_transaction(transaction)
        except BaseException:
            try:
                recover_transaction()
            except Exception as exc:
                raise RuntimeSetupError('runtime_rollback_failed') from exc
            raise
        recover_transaction()
    print('RUNTIME_READY', flush=True)
    return 0


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    try:
        if sys.argv[1:] in (['--check'], ['--check-packages']):
            check_environment(browser=sys.argv[1:] == ['--check'])
            print('RUNTIME_CHECK_OK', flush=True)
        elif not sys.argv[1:]:
            sys.exit(main())
        elif sys.argv[1:] == ['--repair-entry-points']:
            repair_entry_points()
        else:
            raise ValueError('Unsupported setup arguments')
    except Exception as exc:
        reason = str(exc) if isinstance(exc, RuntimeSetupError) else type(exc).__name__
        if getattr(exc, 'winerror', None) == 206:
            reason = 'path_too_long'
        help_text = HELP.get(reason)
        if help_text:
            print('>> ' + help_text, flush=True)
        print('RUNTIME_NOT_READY: ' + reason + '. Run setup.bat again, or show this line to Claude Code.', flush=True)
        sys.exit(1)
