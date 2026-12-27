"""Read-only local PFX checks. Never persist or report passwords or private keys."""
from datetime import datetime, timezone
from pathlib import Path

from cryptography.exceptions import UnsupportedAlgorithm
from cryptography.hazmat.primitives.serialization import pkcs12


def check_pfx(path, password):
    if not password:
        return 'empty_password'
    if not path:
        return 'missing_file'
    try:
        data = Path(path).read_bytes()
    except FileNotFoundError:
        return 'missing_file'
    except OSError:
        return 'unreadable_file'
    try:
        key, cert, _ = pkcs12.load_key_and_certificates(data, password.encode('utf-8'))
    except UnsupportedAlgorithm:
        return 'unsupported_encryption'
    except (ValueError, TypeError):
        return 'password_or_file_mismatch'
    if key is None or cert is None:
        return 'missing_key_or_certificate'
    now = datetime.now(timezone.utc)
    if now < cert.not_valid_before_utc:
        return 'not_yet_valid'
    if now > cert.not_valid_after_utc:
        return 'expired'
    return 'ok'


MESSAGES = {
    'empty_password': '인증서 비밀번호가 비어 있습니다.',
    'missing_file': '설정된 인증서 파일을 찾지 못했습니다.',
    'unreadable_file': '설정된 인증서 파일을 읽지 못했습니다.',
    'unsupported_encryption': '인증서 암호화 형식을 로컬 검사기가 지원하지 않습니다. 비밀번호 오류로 판정하지 않습니다.',
    'password_or_file_mismatch': '입력 비밀번호로 설정된 PFX 파일을 열지 못했습니다. 비밀번호 또는 인증서 파일을 확인해야 합니다.',
    'missing_key_or_certificate': 'PFX에 인증서와 개인키가 모두 들어 있지 않습니다.',
    'not_yet_valid': '인증서 유효기간이 아직 시작되지 않았습니다.',
    'expired': '인증서 유효기간이 지났습니다.',
}
