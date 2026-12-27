"""NHIS's official browser-certificate flow; never bypass protected input."""
from pathlib import Path
from urllib.parse import urlsplit

import common as C
from auth_preparation import stopped

URL = 'https://edi.nhis.or.kr/homeapp/wep/m/retrieveMain.xx'
PASSWORDS = ('#xwup_inputpasswd_tek_input1', '#xwup_inputpasswd_lite_input1')
OPTIONAL_KEYBOARD_NOTICE = (
    '키보드보안이 적용되지 않았습니다. '
    '보다편리한 업무를 위해 사용을 권장합니다. '
    '[확인]버튼을 클릭하시면 키보드보안 적용을 진행합니다.'
)


def wait_for(page, probe, stage, timeout):
    for tick in range(timeout * 2 + 1):
        if stopped():
            C.LOGIN_STAGE = 'stopped'
            return None
        if C.browser_closed(page):
            C.LOGIN_STAGE = 'browser_closed'
            return None
        result = probe()
        if result:
            return result
        if tick % 60 == 0 and callable(C.LOGIN_PROGRESS):
            C.LOGIN_PROGRESS(stage)
        if tick == timeout * 2:
            break
        page.wait_for_timeout(500)
    C.LOGIN_STAGE = stage
    return None


def visible_frame(page, selector):
    for frame in page.frames:
        try:
            node = frame.locator(selector).first
            if node.count() and node.is_visible():
                return frame
        except Exception:
            pass
    return None


def editable_password(frame):
    for selector in PASSWORDS:
        node = frame.locator(selector).first
        if node.count() and node.is_visible() and node.is_editable():
            return node
    return None


def authenticated(page):
    for frame in page.frames:
        try:
            logout = frame.get_by_text('로그아웃', exact=True)
            if logout.count() and logout.first.is_visible():
                return True
            if frame.locator('[onclick*="retrieveFirmList"]:visible').count():
                return True
        except Exception:
            pass
    return False


def optional_keyboard_recommendation(dialog):
    """Recognize only the login-page recommendation whose Cancel preserves preferences."""
    try:
        if dialog.type != 'confirm' or ' '.join(dialog.message.split()) != OPTIONAL_KEYBOARD_NOTICE:
            return False
        location = urlsplit(dialog.page.url)
        return (location.scheme == 'https' and location.hostname == 'edi.nhis.or.kr'
                and location.port in (None, 443) and location.username is None and location.password is None
                and location.path == '/homeapp/wep/m/retrieveMain.xx')
    except Exception:
        return False


def user_security_dialog(dialog):
    if optional_keyboard_recommendation(dialog):
        try:
            # Decline this optional opt-in only; do not install, grant access, or write security settings.
            dialog.dismiss()
            print('NHIS_OPTIONAL_NOTICE=declined', flush=True)
            print('>> 건강보험 선택 적용 권장 안내를 취소했습니다. 기존 설정으로 인증을 계속합니다.', flush=True)
            return
        except Exception:
            print('>> 선택 적용 권장 안내를 닫지 못했습니다. 사용자 확인을 기다립니다.', flush=True)
    if any(word in (dialog.message or '') for word in ('키보드', '보안 프로그램', '보안프로그램', 'AnySign', 'TouchEn')):
        print('>> 건강보험 보안 설정 확인창은 사용자가 직접 선택할 때까지 유지합니다.', flush=True)
        C.LOGIN_STAGE = 'waiting_for_security_confirmation'
        if callable(C.LOGIN_PROGRESS):
            C.LOGIN_PROGRESS(C.LOGIN_STAGE)
        return
    C.on_dialog(dialog)


def login(page, pfx, password):
    C.LOGIN_STAGE = 'preparing'
    if not pfx or not Path(pfx).is_file():
        C.LOGIN_STAGE = 'certificate_file_missing'
        return False
    page.goto(URL, wait_until='domcontentloaded')
    if urlsplit(page.url).hostname != 'edi.nhis.or.kr':
        C.LOGIN_STAGE = 'unexpected_login_origin'
        return False
    page.locator("a[onclick='enableAnySignLite(true);']:visible").click(timeout=15000)
    frame = wait_for(page, lambda: visible_frame(page, '#xwup_media_memorystorage'),
                     'waiting_for_browser_certificate', 300)
    if frame is None:
        return False
    if urlsplit(page.url).hostname != 'edi.nhis.or.kr' or urlsplit(frame.url).hostname != 'edi.nhis.or.kr':
        C.LOGIN_STAGE = 'unexpected_login_origin'
        return False
    frame.locator('#xwup_media_memorystorage').click(timeout=15000)
    frame.locator('#xwup_openFile').set_input_files(pfx, timeout=15000)
    frame = wait_for(page, lambda: next((f for s in PASSWORDS if (f := visible_frame(page, s))), None),
                     'waiting_for_certificate_input', 30)
    if frame is None:
        return False
    print('>> 건강보험 인증서 파일 선택 완료. 보안 입력 준비를 확인합니다. 비밀번호 미전송', flush=True)
    box = wait_for(page, lambda: editable_password(frame), 'security_input_required', 300)
    if box is None:
        print('>> 보안 암호칸이 입력 가능 상태가 아닙니다. 보호 속성을 변경하거나 암호를 제출하지 않습니다.', flush=True)
        return False
    C.LOGIN_STAGE = 'password_entered'
    box.click()
    box.press_sequentially(password, delay=40)
    C.LOGIN_STAGE = 'password_submitted'
    frame.locator('#xwup_ok').click(timeout=5000)
    if wait_for(page, lambda: authenticated(page), 'password_submitted', 60):
        C.LOGIN_STAGE = 'authenticated'
        return True
    return False
