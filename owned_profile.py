"""Owned EDI profiles and a guarded Chrome 152 download-history workaround."""
import os
from pathlib import Path
import sqlite3
import subprocess

MARKER = '.edi-workflow-profile'
IDENTITY = b'edi-auto workflow browser profile v1\n'
TABLES = ('downloads_url_chains', 'downloads_slices', 'downloads')


def _inside(path, root):
    if path.is_symlink() or path.resolve() != path or not path.is_relative_to(root):
        raise ValueError('Redirected browser profile')
    if path.is_file() and path.stat().st_nlink != 1:
        raise ValueError('Linked browser profile file')
    return path


def _ensure_closed(profile):
    if os.name != 'nt':
        raise ValueError('Workflow browser profiles require Windows')
    env = os.environ.copy()
    env.pop('CERT_PW', None)
    env['EDI_PROFILE_CHECK'] = str(profile)
    # Output only a boolean; browser command lines and URLs are never logged.
    command = ("$ErrorActionPreference='Stop'; $p=$env:EDI_PROFILE_CHECK; "
               "$busy=@(Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | "
               "Where-Object { $_.CommandLine -and "
               "$_.CommandLine.IndexOf($p,[StringComparison]::OrdinalIgnoreCase) -ge 0 }); "
               "if($busy.Count){'BUSY'}else{'CLOSED'}")
    result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', command],
                            check=True, capture_output=True, text=True, env=env, timeout=20,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    if result.stdout.strip() != 'CLOSED':
        raise ValueError('Browser profile is in use')


def prepare(root, site):
    if site not in ('nps', 'health', 'comwel'):
        raise ValueError('Unknown insurance site')
    root = Path(root).resolve()
    profile = _inside(root / ('chrome-profile-workflow-' + site), root)
    marker = _inside(profile / MARKER, root)
    if not profile.exists():
        profile.mkdir()
        with marker.open('xb') as stream:
            stream.write(IDENTITY)
    elif not marker.is_file() or marker.read_bytes() != IDENTITY:
        raise ValueError('Unowned browser profile')
    _ensure_closed(profile)
    default = _inside(profile / 'Default', profile)
    history = _inside(default / 'History', profile)
    if not history.exists():
        return profile
    for suffix in ('-journal', '-wal', '-shm'):
        _inside(history.with_name(history.name + suffix), profile)
    # Do not create a replacement DB or migrate an unknown Chromium schema.
    connection = sqlite3.connect(history.as_uri() + '?mode=rw', uri=True, timeout=0.2)
    try:
        connection.execute('BEGIN IMMEDIATE')
        if connection.execute('PRAGMA quick_check').fetchall() != [('ok',)]:
            raise ValueError('Invalid browser history database')
        schema = {row[0]: row[1] for row in connection.execute('SELECT name,type FROM sqlite_master')}
        if any(schema.get(table) != 'table' for table in TABLES):
            raise ValueError('Unsupported download history schema')
        if 'trigger' in schema.values():
            raise ValueError('Unexpected browser history triggers')
        # Chromium issue 42506: preserve visits, cookies, certificates and permissions.
        for table in TABLES:
            connection.execute('DELETE FROM ' + table)
        connection.commit()
    except BaseException:
        connection.rollback()
        raise
    finally:
        connection.close()
    return profile
