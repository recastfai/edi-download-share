# common.py — 모든 EDI 사이트 공통 (로그인/다이얼로그/다운로드/파일명).
import ctypes, ctypes.wintypes as wt, re, time, sys
from contextlib import contextmanager
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass
from pywinauto import Desktop
from edi_util import load_env, sanitize_filename  # 공통 유틸 재노출(중복 제거 — C.load_env/C.sanitize_filename 유지)

user32 = ctypes.windll.user32

LOGIN_FAILED = False
LOGIN_STAGE = None
LOGIN_PROGRESS = None


def preparation_progress(stage, permission, elapsed):
    globals()["LOGIN_STAGE"] = stage
    print(f">> 보안프로그램 응답 대기 {elapsed}초 · 로컬 연결 권한={permission} · 비밀번호 미전송", flush=True)
    if elapsed == 0:
        print(">> 브라우저가 로컬 연결 권한을 요청하면 해당 공단 사이트인지 확인하고 직접 처리해 주세요. 같은 창을 유지합니다.", flush=True)
    if callable(LOGIN_PROGRESS):
        LOGIN_PROGRESS(stage)


def browser_closed(pg):
    return pg.is_closed() or not pg.context.browser.is_connected()


def observe_browser(pg):
    pg.on("crash", lambda _: print("BROWSER_EVENT=page_crashed", flush=True))
    pg.context.browser.on("disconnected", lambda _: print("BROWSER_EVENT=disconnected", flush=True))


@contextmanager
def browser_profile():
    """실행별 프로필: Chrome 152에서 프로필 재사용 후 다운로드 시 충돌이 재현된다.
    브라우저가 닫힌 뒤 임시 프로필을 정리한다. 인증서는 매 실행 기존 로그인 코드가 등록한다.
    """
    with TemporaryDirectory(prefix="edi-chrome-", ignore_cleanup_errors=True) as profile:
        yield profile


# 이 도구는 '조회·다운로드' 전용이다. 사이트 개편으로 동선이 어긋나 제출·신고·삭제 확인창이 뜨면
# 자동 수락은 수임처에 직접 영향이 가므로 절대 승인하지 않는다.
_DLG_NEVER  = ("제출", "신고", "삭제", "전송", "납부", "승인", "수정", "해지", "등록하시겠", "취소하시겠")
_DLG_ALERT  = ("없습니다", "없음", "실패", "오류", "조회되지", "확인해 주", "확인하여 주")
_READ_ONLY_CONFIRMS = {
    '선택한 사업장으로 전환하시겠습니까?': {'edi.nhis.or.kr', 'edi.nps.or.kr'},
    '미확인 문서가 없습니다. 전환하시겠습니까?': {'edi.nhis.or.kr'},
}

# 마지막으로 뜬 '실패성' 알림. 엔진이 조회 직전 clear_alert() 하고 조회 직후 이 값을 보면,
# '조회는 실패했는데 화면은 직전 회사 그대로'인 상황을 잡을 수 있다.
LAST_ALERT = None
LAST_DIALOG_CLASS = None


def clear_alert():
    """조회 등 단계 진입 직전에 호출 — 이전 단계의 알림이 오판을 만들지 않게 비운다."""
    globals()["LAST_ALERT"] = None
    globals()["LAST_DIALOG_CLASS"] = None


def _read_only_confirm(d, message):
    try:
        location = urlsplit(d.page.url)
        return (d.type == 'confirm' and LOGIN_STAGE == 'authenticated'
                and location.scheme == 'https'
                and location.hostname in _READ_ONLY_CONFIRMS.get(message, ())
                and location.port in (None, 443)
                and location.username is None and location.password is None)
    except (AttributeError, TypeError, ValueError):
        return False


def on_dialog(d):
    """Allow reviewed company switches only; persist classifications, not page text."""
    try:
        msg = ' '.join((d.message or '').split())
        dtype = d.type
        action = d.dismiss
        if any(word in msg for word in ('키보드', '보안 프로그램', '보안프로그램', 'AnySign', 'TouchEn')):
            category = 'security_installation' if '설치' in msg else 'security_confirmation'
            globals()['LAST_ALERT'] = category
            print('>> 보안 설정 안내는 직접 공식 출처에서 확인해야 합니다.', flush=True)
        elif dtype == 'alert':
            # Preserve COMWEL's not-enrolled guard without retaining identities.
            not_enrolled = any(word in msg for word in (
                '사업장 정보를 찾을 수 없', '사업장정보를 찾을 수 없', '사업장이 존재하지 않'))
            category = 'not_enrolled' if not_enrolled else (
                'query_failed' if any(word in msg for word in _DLG_ALERT) else 'notice')
            if category != 'notice':
                globals()['LAST_ALERT'] = '사업장 정보를 찾을 수 없습니다' if not_enrolled else 'query_failed'
        elif _read_only_confirm(d, msg):
            category = 'company_switch'
            action = d.accept
            if any(word in msg for word in _DLG_ALERT):
                globals()['LAST_ALERT'] = 'company_switch_notice'
        else:
            category = 'modifying_blocked' if any(word in msg for word in _DLG_NEVER) else 'unknown_blocked'
            globals()['LAST_ALERT'] = category
        globals()['LAST_DIALOG_CLASS'] = category
        print('DIALOG_CLASS=' + category, flush=True)
        action()
    except Exception:
        globals()['LAST_DIALOG_CLASS'] = 'dialog_error'
        globals()['LAST_ALERT'] = 'dialog_error'
        print('DIALOG_CLASS=dialog_error', flush=True)


def browser_env():
    """브라우저에 넘길 환경변수 — 인증서 비번은 제거한다.
    크롬은 원격 콘텐츠를 렌더링하는 프로세스이고 크래시덤프에 환경블록이 실릴 수 있다."""
    import os
    return {k: v for k, v in os.environ.items() if k != "CERT_PW"}


def _gclass(h):
    b = ctypes.create_unicode_buffer(256); user32.GetClassNameW(h, b, 256); return b.value
def _gtext(h):
    n = user32.GetWindowTextLengthW(h); b = ctypes.create_unicode_buffer(n+1); user32.GetWindowTextW(h, b, n+1); return b.value


def click_allow():
    """Legacy callers never enumerate windows or grant browser permissions."""
    if not getattr(click_allow, '_notice_shown', False):
        print('>> 브라우저 권한 자동승인은 비활성화되어 있습니다. 공식 사이트 출처를 확인하고 직접 결정하세요.', flush=True)
        click_allow._notice_shown = True
    return False


# 공동인증서 dialog 활성화(하드디스크 enabled + 비번칸 보임) 판정
_READY_JS = (r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);"""
             r"""const pw=document.querySelector('#xwup_certselect_tek_input1');"""
             r"""const hdd=document.querySelector('#xwup_media_hdd');"""
             r"""return !!(pw&&v(pw)&&hdd&&hdd.getAttribute('aria-disabled')==='false');}""")


def prepare_anysign(pg, url):
    """비밀번호를 건드리지 않고 인증서 선택창만 준비한다."""
    globals()["LOGIN_STAGE"] = "preparing"
    tf = None
    # 아직 비밀번호를 입력하지 않은 준비 단계만 1회 재시도한다.
    # 실제 인증을 제출한 뒤에는 재시도하지 않아 비밀번호 오류 누적을 막는다.
    for attempt in (1, 2):
        if browser_closed(pg):
            break
        try:
            pg.goto(url, wait_until="domcontentloaded")
            try: pg.wait_for_load_state("networkidle", timeout=15000)
            except Exception: pass
            pg.wait_for_timeout(2500)
            for x in list(pg.context.pages):
                if x is not pg and x.url.startswith(('https://', 'http://')):
                    try: x.close()
                    except Exception: pass
            pg.locator("a[onclick='enableAnySignLite(false);']:visible").first.click(timeout=8000)
        except Exception as exc:
            print(f">> 인증 준비 실패(비밀번호 입력 전): {type(exc).__name__}")
            continue
        def find_ready_frame():
            for fr in pg.frames:
                if "notice" in fr.url or "BBS" in fr.url:
                    continue
                try:
                    if fr.evaluate(_READY_JS):
                        return fr
                except Exception:
                    pass
            return None

        from auth_preparation import wait_ready
        tf, stage = wait_ready(pg, find_ready_frame, notify=preparation_progress)
        if tf:
            break
        globals()["LOGIN_FAILED"] = True
        globals()["LOGIN_STAGE"] = stage
        print(f">> 인증 준비 중단: {stage}. 비밀번호는 입력·전송하지 않았습니다", flush=True)
        return None
    if not tf:
        global LOGIN_FAILED
        LOGIN_FAILED = True
        globals()["LOGIN_STAGE"] = "browser_closed" if browser_closed(pg) else "dialog_not_ready"
        print(">> 인증서창을 열지 못했습니다. 비밀번호는 입력·전송하지 않았습니다")
        return None
    return tf


def _pick_certificate(tf, cert_name, tries=10):
    """EDI용 인증서 행을 고른다. 목록이 늦게 뜰 수 있어 기다리고, 끝까지 비어 있으면 False."""
    # 이름을 적었으면 그 이름의 줄만, 비웠으면 EDI용(SignGATE) 줄만 본다. 하나로 정해지지 않으면 고르지 않는다.
    edi = re.compile("signgate|건강보험" if cert_name else "signgate", re.I)
    found = tf.locator("tr", has_text=cert_name or edi).filter(has_not=tf.locator("tr"))
    for attempt in range(tries):
        try:
            if cert_name and found.count() > 1:
                found = found.filter(has_text=edi)
                if found.count() != 1:
                    return False
            if found.count() > 1:
                return False
            if found.count() == 1:
                if not cert_name:
                    time.sleep(0.5)   # 목록이 차는 중일 수 있어 한 번 더 센다
                    if found.count() != 1:
                        return False
                found.click(timeout=2000)
                return True
        except Exception:
            pass
        if attempt + 1 < tries:
            time.sleep(1)
    return False


def login_anysign(pg, password, url, cert_name=None):
    """공동인증서 로그인. 암호를 입력한 뒤에는 재시도하지 않는다."""
    tf = prepare_anysign(pg, url)
    if tf is None:
        return False
    # 인증서가 하나로 정해지지 않으면 암호를 넣지 않고 멈춘다.
    if not _pick_certificate(tf, cert_name):
        globals()["LOGIN_FAILED"] = True
        globals()["LOGIN_STAGE"] = "browser_closed" if browser_closed(pg) else "certificate_missing"
        print(">> 인증서를 하나로 정하지 못했습니다. 「인증 설정」의 인증서 이름에 선택 창 목록에 보이는 이름을 적어 주세요. 같은 이름이 여러 줄이어도 멈춥니다. "
              "비밀번호는 입력·전송하지 않았습니다", flush=True)
        return False
    time.sleep(0.8)   # 행 선택 직후 바로 입력하면 AnySign이 아직 준비 안 돼 암호가 씹힌다
    box = tf.locator("#xwup_certselect_tek_input1")
    globals()["LOGIN_STAGE"] = "password_entered"
    box.click(); box.press_sequentially(password, delay=40)

    try:
        n = tf.evaluate("()=>{const e=document.querySelector('#xwup_certselect_tek_input1');"
                        "return e?(e.value||'').length:-1;}")
        if n == 0:
            print(">> 참고: 암호가 DOM에 안 잡힘 (키보드보안 설치 PC면 정상. 로그인 실패 시 이 줄을 근거로 볼 것)")
    except Exception:
        pass

    globals()["LOGIN_STAGE"] = "password_submitted"
    tf.locator("#xwup_OkButton").click(timeout=3000)
    time.sleep(2)
    try: pg.wait_for_load_state("networkidle", timeout=15000)
    except Exception: pass

    ok_js = (r"""()=>{const t=document.body?document.body.innerText:'';"""
             r"""return t.includes('로그아웃')||!!document.querySelector('[onclick*="retrieveFirmList"]');}""")
    for _ in range(40):
        click_allow()
        for fr in pg.frames:
            try:
                if fr.evaluate(ok_js):
                    globals()["LOGIN_STAGE"] = "authenticated"
                    return True
            except Exception:
                pass
        time.sleep(1)
    print(">> 로그인 성공을 확인하지 못했습니다. 인증서창이 사라진 것만으로 성공 처리하지 않습니다")
    globals()["LOGIN_FAILED"] = True
    return False
