import time, sys, os, re
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass
from playwright.sync_api import sync_playwright
import common as C
import edi_util
from auth_preparation import wait_ready

URL = "https://total.comwel.or.kr/"
ROOT = os.path.dirname(os.path.abspath(__file__))
PROFILE = os.path.join(ROOT, 'chrome-profile')
SAVE = os.environ.get("EDI_SAVE_DIR") or edi_util.DEF_SAVE
env = C.load_env(os.path.join(ROOT, '.env'))
BIZ_NO = re.sub(r"\D", "", env.get("OFFICE_BIZ_NO", ""))  # 사무소 사업자번호(인증 설정에서 입력)
PW = env.get("CERT_PW", ""); PFX = env.get("PFX_PATH", "")  # 비번은 GUI 입력(환경변수), .env 평문 미사용
# ⚠️ 여기서 os.makedirs(SAVE) 를 하지 않는다 — 저장 폴더가 NAS·네트워크 드라이브이고 연결이
#    끊겨 있으면 import 단계에서 예외가 나 run_all 이 '고용·산재 EDI 오류'로 뭉뚱그린다.
#    폴더는 실제 저장 직전(edi_util.month_dir)에 만들고, 접근 가능 여부는 run() 초입에서 확인한다.


def log(*a): print(*a, flush=True)


def norm_mgmt(s):
    """입력값 → 관리번호 11자리. 사업자번호 10자리면 +0, 11자리면 그대로(숫자만)."""
    d = re.sub(r"\D", "", s)
    return d + "0" if len(d) == 10 else d


def load_clients(path=None):
    """회사명=사업자번호(10자리) 또는 관리번호(11자리) 매핑. 주석/빈줄 무시."""
    path = path or os.path.join(ROOT, 'clients_comwel.txt')
    m = {}
    try:
        for line in open(path, encoding="utf-8"):
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                k, v = k.strip(), v.strip().strip('"').strip("'")
                if not (k and v): continue
                mv = norm_mgmt(v)
                if len(mv) != 11:
                    log(f"   ⚠️ '{k}' 관리번호 자릿수 이상({mv}) — 사업자번호 10자리/관리번호 11자리 권장")
                m[k] = mv
    except FileNotFoundError:
        log(f"   매핑파일 없음: {path}")
    return m


def confirmed(company, path=None):
    """명단 줄 끝에 「확인」이 있는 회사인가. 건강보험 고지서의 번호와 달라도 적은 번호로 받는다."""
    try:
        with open(path or os.path.join(ROOT, 'clients_comwel.txt'), encoding='utf-8') as lines:
            return any(line.split('=', 1)[0].strip() == company and line.rstrip().endswith('확인')
                       for line in lines if '=' in line and not line.lstrip().startswith('#'))
    except OSError:
        return False


def poll(fn, timeout=30, interval=0.5, allow=True, desc=""):
    """fn()이 truthy 반환할 때까지 폴링. allow=크롬 권한창 자동 Allow."""
    t0 = time.time()
    while time.time() - t0 < timeout:
        if allow: C.click_allow()
        try:
            r = fn()
            if r: return r
        except Exception: pass
        time.sleep(interval)
    if desc: log(f"   [poll timeout {timeout}s] {desc}")
    return None


def click_any(pg, sels, timeout=2500, force=False):
    for sel in sels:
        try:
            pg.locator(sel).first.click(timeout=timeout, force=force); return sel
        except Exception: pass
    return None


def body_text(pg):
    try: return pg.evaluate("()=>document.body?document.body.innerText:''")
    except Exception: return ""


POPUP_BOX = '[id*=Popup],[id*=popup],[class*=w2window],[class*=w2modal],[class*=popup],[class*=Popup],[class*=message]'
POPUP_WORD = '제출|신고|삭제|전송|납부|승인|수정|해지|등록|취소'
POPUP_ASK = '시겠습니까|시겠어요|할까요|하겠습니까'


class PopupBlocked(RuntimeError):
    """제출·신고·삭제를 묻는 팝업이 떠서 아무것도 누르지 않고 멈춤."""
    code = 'popup_blocked'


def stop_if_risky(pg):
    """이 프로그램은 조회와 내려받기만 한다. 자료를 바꾸는 일을 묻는 웹 팝업이 보이면 누르지 않고 멈춘다.
    짧은 팝업은 낱말과 묻는 말이 함께 있으면, 긴 공지는 한 문장에 함께 있으면 멈춘다."""
    try:
        hit = pg.evaluate(r"""([box, word, ask])=>{
          const seen=e=>e.getClientRects().length>0&&getComputedStyle(e).visibility!=='hidden';
          const w=new RegExp(word), a=new RegExp(ask), s=new RegExp('('+word+')[^.?!\n]{0,40}?('+ask+')');
          return [...document.querySelectorAll(box)].some(e=>{ if(!seen(e))return false;
            const t=(e.innerText||'').replace(/[ \t]+/g,' '); return t.length<200?(w.test(t)&&a.test(t)):s.test(t);});}""",
          [POPUP_BOX, POPUP_WORD, POPUP_ASK])
    except Exception:
        return
    if hit:
        log("   ✗ 제출·신고·삭제를 묻는 팝업이 떠서 멈춥니다. 아무것도 누르지 않았습니다.")
        raise PopupBlocked('popup_blocked')


def close_popups(pg, where=""):
    """공지·안내 팝업 닫기. 첫 화면 공지가 로그인 버튼을 가리는 경우가 있어
    로그인 '전'에도 호출한다(과거엔 로그인 성공 후에만 닫아 첫 화면 공지에 걸릴 수 있었음).
    WebSquare 팝업 = [id*=Popup] 계열 + w2window_close 클래스."""
    n = 0
    stop_if_risky(pg)
    try:
        cb = pg.evaluate(r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);
          return [...document.querySelectorAll('[id*=Popup] [class*=close], [id*=Popup] [class*=btn], [id*=samuInfoPopup] button, [id*=mainPopup] button, [id*=notice] [class*=close]')].filter(v)
            .map(e=>({id:(e.id||'').slice(0,50),txt:(e.textContent||e.value||'').replace(/\s+/g,' ').trim().slice(0,20),cls:(e.className||'').toString().slice(0,20)})).slice(0,14);}""")
        for x in cb:
            if x.get("id") and (x.get("txt") in ("닫기", "확인") or x.get("txt", "").startswith("오늘 하루") or "close" in (x.get("cls", "") + x.get("id", "")).lower()):
                try: pg.locator("#" + x["id"]).click(timeout=1500); n += 1; time.sleep(0.4)
                except Exception: pass
    except Exception: pass
    # id 없는 WebSquare 공통 닫기(x 버튼) — 위 루프는 id 있는 것만 잡으므로 보완
    try:
        n += pg.evaluate(r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);
          const c=[...document.querySelectorAll('[class*=w2window_close],[class*=w2modal_close]')].filter(v);
          c.forEach(e=>{try{e.click()}catch(x){}}); return c.length;}""") or 0
    except Exception: pass
    if n: log(f"   공지 팝업 {n}개 닫음{where}")
    return n


# ─────────────────────────── 로그인 (완전자동) ───────────────────────────
def login(pg):
    """공동인증서(AnySign, pfx 직접로드) 무인 로그인. 성공 True / 불일치·실패 False."""
    C.LOGIN_STAGE = "preparing"
    if len(BIZ_NO) != 10:
        log("   ✗ 사무소 사업자번호가 없습니다. 「인증 설정」에서 숫자 10자리를 입력하세요. 비밀번호는 입력하지 않았습니다.")
        return False
    pg.goto(URL, wait_until="domcontentloaded"); pg.wait_for_timeout(2500)
    for x in list(pg.context.pages):
        if x is not pg and x.url.startswith(('https://', 'http://')):
            try: x.close()
            except Exception: pass

    t = body_text(pg)

    # 사이트 점검/중단 페이지 감지 — 이때 WebSquare 앱이 아예 안 뜨므로 로그인 요소 부재로 판별.
    # (안 걸러내면 '로그인 성공신호 미확인'으로 뭉개져 우리 코드 문제로 오인함)
    if any(k in t for k in ("서비스 점검", "일시 중단", "서비스 이용 불가")) and \
       not pg.locator("#mf_wfm_content_btnLogin, #mf_wfm_header_btn_login").count():
        log("   ✗ 토탈서비스 접속 불가 — 도구 문제가 아닙니다. 원인은 아래 둘 중 하나입니다.")
        log("     ① 해외 IP 차단(가장 흔함): 근로복지공단은 보안정책상 해외 IP를 원천 차단합니다.")
        log("        건강(nhis)·연금(nps)은 차단하지 않아 그쪽만 되는 경우가 이 케이스입니다.")
        log("        해외/VPN 회선이면 국내 회선으로 바꿔 실행하세요.")
        log("        해외에서 꼭 써야 하면 공단 보안담당자 승인: 052-704-7173 / 02-2670-0406")
        log("     ② 공단 측 점검·장애: 아래 안내 날짜가 현재와 가까우면 이쪽입니다.")
        for line in t.splitlines():
            if re.search(r"\d{4}\.\s*\d{1,2}\.\s*\d{1,2}", line):
                log("     사이트 안내:", line.strip()[:80], "(차단 시 표시되는 고정 페이지라 날짜가 낡아 있을 수 있음)")
        log("     업무문의 1588-0075 / 전산문의 1833-6000")
        return False

    # 이미 로그인된 세션이면 스킵
    if any(k in t for k in ("로그아웃", "정보조회")):
        C.LOGIN_STAGE = "authenticated"
        log("   이미 로그인 상태"); return True

    close_popups(pg, " (첫 화면)")   # 공지 레이어가 로그인 버튼을 가리는 경우 대비

    log(">> 로그인 버튼")
    if not click_any(pg, ["#mf_wfm_content_btnLogin", "#mf_wfm_header_btn_login"]):
        # 못 눌렀으면 뒤늦게 뜬 팝업이 가린 것일 수 있음 → 한 번 더 닫고 재시도
        close_popups(pg, " (로그인 버튼 재시도)")
        if not click_any(pg, ["#mf_wfm_content_btnLogin", "#mf_wfm_header_btn_login"]):
            try: pg.get_by_text("로그인", exact=True).first.click(timeout=3000)
            except Exception: pass
    poll(lambda: pg.locator("#mf_wfm_content_drno1_1").count() or
                 pg.locator("#mf_wfm_content_tabControl1_tab_tabs2").count(),
         timeout=10, desc="로그인 화면")

    log(">> 사업자 탭")
    if not click_any(pg, ["#mf_wfm_content_tabControl1_tab_tabs2_t",
                          "#mf_wfm_content_tabControl1_tab_tabs2"], force=True):
        try:
            pg.evaluate(r"""()=>{for(const id of ['mf_wfm_content_tabControl1_tab_tabs2_t','mf_wfm_content_tabControl1_tab_tabs2']){const e=document.getElementById(id); if(e){e.click(); return;}}}""")
        except Exception: pass
    poll(lambda: pg.locator("#mf_wfm_content_drno1_1").is_visible(), timeout=8, desc="사업자번호칸")

    log(">> 사무대행 라디오")
    try:
        pg.evaluate(r"""()=>{const r=document.getElementById('mf_wfm_content_u_group_fg'); if(!r)return;
          for(const l of r.querySelectorAll('label')){ if(/사무대행/.test(l.textContent||'')){
            const inp=l.htmlFor?document.getElementById(l.htmlFor):l.querySelector('input');
            if(inp)inp.click(); else l.click(); return;}}
          const ins=[...r.querySelectorAll('input[type=radio]')]; if(ins[1])ins[1].click();}""")
    except Exception: pass

    log(">> 사무소 사업자번호 입력")
    for sel, val in [("#mf_wfm_content_drno1_1", BIZ_NO[:3]), ("#mf_wfm_content_drno1_2", BIZ_NO[3:5]), ("#mf_wfm_content_drno1_3", BIZ_NO[5:])]:
        try: pg.fill(sel, val)
        except Exception: pass

    log(">> 공동인증서")
    try: pg.get_by_text("[사업자] 공동인증서", exact=True).first.click(timeout=4000)
    except Exception as e: log("   공동인증서 실패:", str(e)[:50])

    log(">> 보안프로그램 로딩 대기")
    poll(lambda: pg.evaluate(r"""()=>{const t=document.body?document.body.innerText:'';
        const loading=/보안프로그램\s*로딩|로딩\s*중/.test(t);
        const find=[...document.querySelectorAll('*')].some(e=>e.offsetParent!==null&&/^인증서찾기$/.test((e.textContent||'').trim()));
        const tab=document.querySelector('#xwup_location_2');
        return (!loading)&&(find||(tab&&tab.offsetParent!==null));}"""),
        timeout=70, interval=1, desc="인증서팝업 로딩")

    log(">> pfx 로드:", PFX)
    pwd_field = None
    for attempt in range(2):
        click_any(pg, ["#xwup_location_2"], timeout=3000)
        time.sleep(1.2)
        try:
            fi = pg.locator("input[type=file]")
            if fi.count(): fi.first.set_input_files(PFX)
        except Exception as e: log("   set_files 실패:", str(e)[:50])
        pwd_field = poll(lambda: next((s for s in
            ["#xwup_inputpasswd_tek_input1", "#xwup_inputpasswd_lite_input1"]
            if pg.locator(s).count() and pg.locator(s).first.is_visible()), None),
            timeout=12, desc="pfx 비번칸")
        if pwd_field: break
        log(f"   pfx 비번칸 재시도 {attempt+1}")
    if not pwd_field:
        C.LOGIN_FAILED = True
        C.LOGIN_STAGE = "browser_closed" if C.browser_closed(pg) else "dialog_not_ready"
        log("   ✗ pfx 비번칸 못 찾음 — 로그인 실패"); return False
    b = pg.locator(pwd_field).first
    ready, stage = wait_ready(pg, b.is_editable, timeout=60,
        notify=lambda *_: C.LOGIN_PROGRESS('security_input_required')
        if callable(C.LOGIN_PROGRESS) else None)
    if not ready:
        C.LOGIN_STAGE = 'security_input_required' if stage == 'security_bridge_timeout' else stage
        log('>> 고용·산재 보안 암호칸 준비 실패. 비밀번호를 입력하거나 제출하지 않았습니다.')
        return False
    C.LOGIN_STAGE = "password_entered"
    b.click(); b.press_sequentially(PW, delay=40); time.sleep(0.4)
    C.LOGIN_STAGE = "password_submitted"
    if not click_any(pg, ["#xwup_ok", "#xwup_OkButton"], timeout=2500):
        try:
            pg.evaluate(r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);
              const e=[...document.querySelectorAll('button,a,input[type=button],input[type=submit]')].find(e=>v(e)&&/^확인$/.test((e.textContent||e.value||'').trim())); if(e)e.click();}""")
        except Exception: pass
    for _ in range(4): C.click_allow(); time.sleep(0.3)

    log(">> 로그인 완료 대기")
    ok = poll(lambda: pg.evaluate(r"""()=>{const t=document.body?document.body.innerText:'';
        if(/일치하지\s*않|사업자번호.*불일치/.test(t))return 'MISMATCH';
        return (t.includes('로그아웃')||t.includes('정보조회')||t.includes('보험사무대행')||t.includes('사용자 정보 확인')||document.querySelector('[id*=samuInfoPopup]'))?true:false;}"""),
        timeout=60, interval=1, desc="로그인 성공신호")
    if ok == "MISMATCH":
        # 인증서 관련 실패 → 남은 보험도 같은 인증서를 쓰므로 오류 누적을 막는다
        C.LOGIN_FAILED = True
        log("   ✗ 인증서 불일치(VID) — pfx 원본 경로 확인"); return False
    if not ok:
        C.LOGIN_FAILED = True
        log("   ✗ 로그인 성공신호 미확인"); return False

    close_popups(pg, " (로그인 후)")   # 공지/대행기관 안내 팝업
    log("   로그인 성공")
    C.LOGIN_STAGE = "authenticated"
    return True


# ─────────────────────── 부과고지 조회화면 보장 ───────────────────────
def ensure_search_screen(pg):
    """관리번호칸이 살아있으면 재사용, 아니면 부과고지 보험료 조회 재진입."""
    if pg.locator("#mf_wfm_content_maeGwanriNo").count() and pg.locator("#mf_wfm_content_maeGwanriNo").first.is_visible():
        return True
    from auth_preparation import stopped
    for i in range(8):
        if stopped() or C.browser_closed(pg): return False
        try:
            pg.get_by_text("부과고지 보험료 조회", exact=True).first.click(timeout=4000)
            if i: log(f"   부과고지 메뉴 {i + 1}회차에 진입")
            break
        except Exception as e:
            err = str(e).splitlines()[0][:60] if str(e) else type(e).__name__
        close_popups(pg, " (메뉴 대기 중)")   # 공지가 메뉴를 가린 경우
        try: pg.wait_for_timeout(500)
        except Exception: return False
    else:
        log("   부과고지 진입 실패(8회):", err); return False
    return bool(poll(lambda: pg.locator("#mf_wfm_content_maeGwanriNo").is_visible(), timeout=12, desc="관리번호칸"))


def read_period(pg, ym):
    """파일명용 조회월. 화면의 실제 부과년월을 읽어 요청값과 대조한다.
    ⚠️ 예전엔 ym을 그대로 반환해서, 부과년월 선택이 실패해 최신월이 조회돼도
       파일명·폴더가 요청월로 찍혔다(다른 달 자료를 그 달 이름으로 저장). 불일치면 None."""
    try:
        v = pg.evaluate(r"""()=>{const y=document.querySelector('#mf_wfm_content_comYear_input_0');
          const m=document.querySelector('#mf_wfm_content_comMM_input_0');
          const yy=(y&&(y.value||y.textContent)||'').replace(/\D/g,'').slice(0,4);
          const mm=(m&&(m.value||m.textContent)||'').replace(/\D/g,'').slice(-2).padStart(2,'0');
          return yy?yy+mm:'';}""")
    except Exception:
        v = ""
    if ym and v and v != ym:
        log(f"   ✗ 화면 부과년월({v}) ≠ 요청({ym}) — 다른 달 자료를 {ym}으로 저장하지 않습니다")
        return None
    return v or ym or ""


def set_period(pg, ym):
    """ym(YYYYMM) 지정. 부과년월은 네이티브 select(w2selectbox_native).
    옵션 값 형식이 '2026 년'/'04 월'(공백+단위 포함)이라 그 형식으로 select_option."""
    if not ym or len(ym) != 6: return False
    yy, mm = ym[:4], ym[4:]
    ok = True
    for sel, label in [("#mf_wfm_content_comYear_input_0", f"{yy} 년"),
                       ("#mf_wfm_content_comMM_input_0", f"{mm} 월")]:
        try:
            pg.select_option(sel, label=label, timeout=3000)
        except Exception as e:
            log(f"   부과년월 지정 실패({label}, 최신값 사용):", str(e)[:40]); ok = False
    # 변경 이벤트 보장 (WebSquare onchange)
    try:
        pg.evaluate(r"""()=>{for(const id of ['mf_wfm_content_comYear_input_0','mf_wfm_content_comMM_input_0']){
          const e=document.getElementById(id); if(e)e.dispatchEvent(new Event('change',{bubbles:true}));}}""")
    except Exception: pass
    return ok


# ─────────────────────────── 수임처 1건 다운로드 ───────────────────────────
# 보험종류별: (표시명, 탭 셀렉터, 파일명 라벨). 산재 기본탭, 고용은 전환 필요.
KIND = {
    "gy": ("고용", ["#mf_wfm_content_tabcont_tab_btnTabGy_tabH", "#mf_wfm_content_tabcont_tab_btnTabGy"], "고용보험가입자내역"),
    "sj": ("산재", ["#mf_wfm_content_tabcont_tab_btnTabSj_tabH", "#mf_wfm_content_tabcont_tab_btnTabSj"], "산재보험가입자내역"),
}


def _close_query_popup(pg):
    """간편조회 팝업 닫기. 열린 채로 다음 단계에 넘어가면 다음 보험종류의 로케이터가
    이 팝업의 컨트롤에 걸려 고용 그리드가 산재 파일명으로 저장될 수 있다 — 반드시 finally에서 호출."""
    try:
        pg.evaluate(r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);
          const c=[...document.querySelectorAll('[class*=w2window_close]')].filter(v);
          if(c.length)c[c.length-1].click();}""")
    except Exception: pass
    time.sleep(1)


def _grab(pg, name, period, ym, kind, fp_seen, tainted, poisoned, run_names=None):
    """kind='gy'(고용)/'sj'(산재): 탭 클릭 → 간편조회 → 엑셀(비적용) → 다운로드. 고용·산재 공통.
    fp_seen: {시트지문: (회사, 보험, 경로)} — 회사 간 데이터 동일이면 오염.
    tainted: 오염으로 판정된 회사명 집합(run이 done→fail로 되돌리는 데 사용)."""
    knm, tab_sels, label = KIND[kind]
    # 탭 선택 — ⚠️ 실패를 무시하면 안 된다. 고용 탭 클릭이 실패하면 활성 상태인 산재 탭에서
    #   조회가 돌아 산재 데이터가 '고용보험가입자내역' 이름으로 저장된다(같은 회사라 오염 검사도 면제됨).
    if not click_any(pg, tab_sels[:1], timeout=3000) and not click_any(pg, tab_sels[1:], timeout=2000, force=True):
        log(f"   ✗ [{knm}] 탭 클릭 실패 — 다른 보험 자료를 {knm}으로 저장할 위험이라 중단")
        return False
    time.sleep(1.2)
    try:
        return _grab_inner(pg, name, period, kind, knm, label, fp_seen, tainted, poisoned, run_names)
    finally:
        _close_query_popup(pg)


def _grab_inner(pg, name, period, kind, knm, label, fp_seen, tainted, poisoned, run_names=None):
    # 간편조회 → 팝업
    C.clear_alert()   # 이 단계에서 뜨는 '자료 없음' 알림을 이전 단계 것과 구분하기 위해 비운다
    try: pg.locator("input[value*='당월보험료 부과내역조회']").first.click(timeout=3000)
    except Exception:
        try: pg.get_by_role("button", name="당월보험료 부과내역조회").click(timeout=2500)
        except Exception as e: log(f"   [{knm}] 간편조회 실패:", str(e)[:40]); return False
    pg.wait_for_timeout(2500)
    # ⚠️ 이 루프의 대기도 Playwright 여야 한다. click_allow 는 ctypes라 이벤트 루프를 돌리지 않아,
    #    sleep 이면 이 0.6초 사이에 뜬 알림이 아래 검사에서 안 보이고 나중에야 처리된다.
    for _ in range(2): C.click_allow(); pg.wait_for_timeout(300)
    if C.LAST_ALERT:
        log(f"   ✗ [{knm}] 조회 알림 발생 — 직전 화면을 받을 위험이라 중단: {str(C.LAST_ALERT)[:60]}")
        return False

    # 엑셀저장
    try: pg.get_by_text("엑셀저장", exact=True).first.click(timeout=3000)
    except Exception as e: log(f"   [{knm}] 엑셀저장 실패:", str(e)[:40]); return False

    # 암호 팝업(비적용) 등장 대기 — 그 전 단순경고는 확인
    def pwd_popup_seen():
        t = body_text(pg)
        return ("비적용" in t and ("암호" in t or "적용" in t))
    for _ in range(30):
        C.click_allow()
        if pwd_popup_seen(): break
        stop_if_risky(pg)
        try:
            pg.evaluate(r"""()=>{const v=e=>!!(e&&e.offsetParent!==null);
              const t=document.body?document.body.innerText:''; if(/비적용/.test(t))return;
              const ok=[...document.querySelectorAll('a,button,input[type=button]')].find(e=>v(e)&&/^확인$/.test((e.textContent||e.value||'').trim())&&e.closest('[class*=w2window],[class*=popup],[class*=Popup],[class*=message]'));
              if(ok)ok.click();}""")
        except Exception: pass
        time.sleep(0.5)

    # 비적용 선택 (검증된 방법: 텍스트 "비적용" 직접 클릭 = input_1)
    picked = False
    try:
        el = pg.get_by_text("비적용", exact=True)
        for i in range(el.count()):
            if el.nth(i).is_visible(): el.nth(i).click(timeout=1500); picked = True; break
    except Exception: pass
    if not picked:
        try:
            pg.locator("label[for$='excelPwd_popup_wframe_password_enabled_input_1']").first.click(timeout=1500)
        except Exception: pass
    chk = pg.evaluate(r"""()=>{for(const e of document.querySelectorAll('input[type=radio]')){const l=document.querySelector('label[for="'+e.id+'"]'); if(e.checked&&l&&/비적용/.test(l.textContent||''))return true;}return false;}""")
    if not chk: log(f"   [{knm}] ⚠️ 비적용 선택 확인 안 됨(계속 진행)")

    # 확인 + 다운로드
    stop_if_risky(pg)
    fpath = None
    try:
        with pg.expect_download(timeout=20000) as dl:
            if not click_any(pg, ["#mf_wfm_content_WL0502_P04_wframe_excelPwd_popup_wframe_btn_confirm"], timeout=3000):
                try: pg.get_by_text("확인", exact=True).first.click(timeout=2000)
                except Exception: pass
        fn = C.sanitize_filename(f"{name}_{label}_{period or 'NA'}") + ".xlsx"
        fpath = os.path.join(edi_util.month_dir(SAVE, period), fn)
        dl.value.save_as(fpath)
        vok, vreason = edi_util.verify_xlsx(fpath)
        if not vok:
            _remove(fpath); log(f"   ✗ [{knm}] 파일 검증 실패: {vreason}")
            return False
        if not _check_contamination(fpath, name, knm, kind, period, fp_seen, tainted, poisoned, run_names):
            return False   # 오염/0명/지문불가 — _check_contamination이 격리·로그 처리
        log(f"   ★ [{knm}] 다운로드:", fn)
        return True
    except Exception as e:
        # ⚠️ 저장 후에 난 예외라면 검사받지 않은 파일이 남는다 — 실패로 보고하면서 파일만 남기면
        #    정상본과 구분이 안 된다. 격리해서 흔적을 남긴다.
        if fpath and os.path.exists(fpath):
            log(f"   ✗ [{knm}] 저장 후 오류 — 검사받지 않은 파일을 격리합니다")
            _quarantine(fpath)
        log(f"   ✗ [{knm}] 다운로드 실패:", str(e)[:60])
        return False


QUARANTINE = os.path.join(SAVE, "_오염격리")

_NOT_ENROLLED = ("사업장 정보를 찾을 수 없", "사업장정보를 찾을 수 없", "사업장이 존재하지 않")


EMPTY, FAILED = {}, {}   # (회사, 달) → 가입자 0명으로 나온 보험 / 실패한 보험


def only_empty(name, period):
    """이번 실패가 모두 「가입자 0명」 때문인가. 하나라도 다른 이유면 False."""
    failed = FAILED.get((name, period))
    return bool(failed) and failed <= EMPTY.get((name, period), set())


def _is_not_enrolled(msg):
    return any(k in str(msg or "") for k in _NOT_ENROLLED)


def _remove(path):
    """삭제. 실패하면 반드시 알린다 — 조용히 삼키면 '삭제했다'는 로그와 함께 파일이 남는다."""
    try:
        os.remove(path); return True
    except Exception as e:
        log(f"      ⚠️ 삭제 실패({str(e)[:40]}) — 파일이 남아 있습니다: {path}")
        return False


def _quarantine(path):
    """오염 의심 파일을 격리 폴더로 이동. 삭제보다 이동을 쓴다 — 감사 흔적이 남고,
    어느 쪽이 오염본인지 나중에 사람이 판정할 수 있다."""
    try:
        os.makedirs(QUARANTINE, exist_ok=True)
        dst = os.path.join(QUARANTINE, os.path.basename(path))
        if os.path.exists(dst):
            b, e = os.path.splitext(dst)
            dst = f"{b}_{time.strftime('%m%d%H%M%S')}{e}"
        os.replace(path, dst)
        log(f"      격리됨: {dst}")
        return True
    except Exception as e:
        log(f"      ⚠️ 격리 실패({str(e)[:40]}) — 파일이 제자리에 남아 있습니다: {path}")
        return False


def _check_contamination(fpath, name, knm, kind, period, fp_seen, tainted, poisoned=None, run_names=None):
    """받은 파일이 이 회사 것인지 검증. 통과하면 True, 아니면 격리·기록 후 False."""
    n = edi_util.count_persons(fpath, header_rows=2 if kind == "gy" else 1)

    # ① 인원 판정 불가(구조가 예상과 다름) — 검사를 못 한 것이므로 성공으로 보고하지 않는다.
    if n is None:
        log(f"   ✗ [{knm}] 인원 판정 불가(시트 구조가 예상과 다름) — 사이트 개편 가능성. 성공으로 보고하지 않습니다")
        return False
    # ② 빈 그리드 — 조회 실패로 받은 빈 화면인지 실제 0명인지 파일로는 구분할 수 없다.
    #    신고 자료이므로 '성공'으로 보고하지 않는다(실패보다 잘못된 성공이 위험).
    if n == 0:
        EMPTY.setdefault((name, period), set()).add(knm)
        log(f"   ✗ [{knm}] 가입자 0명 — 조회 실패인지 실제 0명인지 구분 불가. 성공으로 보고하지 않습니다")
        log(f"      실제로 가입자가 없는 사업장이면 사이트에서 직접 확인하세요: {fpath}")
        return False

    # ② 지문 대조. 계산 실패(None)를 통과시키면 가드가 꺼진 줄도 모르고 정상 로그가 나간다.
    fp = edi_util.sheet_fingerprint(fpath)
    if fp is None:
        log(f"   ✗ [{knm}] 시트 지문 계산 실패 — 오염 검사를 못 했으므로 성공으로 보고하지 않습니다")
        return False
    if poisoned is not None and fp in poisoned:
        log(f"   ✗ [{knm}] 이미 오염으로 판정된 데이터와 동일 — 격리하고 실패 처리합니다")
        _quarantine(fpath); tainted.add(name)
        return False
    key = C.sanitize_filename(name)
    prev = fp_seen.get(fp)
    # ⚠️ 회사명만 비교하면 '같은 회사 안에서 고용↔산재가 뒤바뀐' 오염이 검사에서 면제된다.
    #    탭 클릭은 성공했는데 그리드가 안 바뀌면 산재 데이터가 고용 파일명으로 저장되고,
    #    회사명이 같아 통과해버린다 → 보험 종류까지 함께 비교한다.
    if prev and (C.sanitize_filename(prev[0]) != key or prev[1] != knm):
        pname, pknm, ppath = prev
        if pname == name:
            log(f"   ✗ [{knm}] 오염 감지 — 같은 회사의 {pknm} 데이터와 완전 동일")
            log(f"      탭이 실제로 전환되지 않아 {pknm} 자료를 {knm} 자리에 받은 것입니다 → 양쪽 격리")
        else:
            log(f"   ✗ [{knm}] 오염 감지 — '{pname}' {pknm} 데이터와 완전 동일")
            log(f"      어느 쪽이 오염본인지 파일로는 판정 불가 → 양쪽 모두 격리하고 두 수임처를 실패 처리합니다")
        _quarantine(fpath)
        # ⚠️ 이전 파일이 이번 실행 대상이 아니면(지난 실행 산출물) 함부로 옮기지 않는다 —
        #    이미 신고에 쓴 파일이 조용히 사라지고, 매트릭스에도 안 나와 추적이 안 된다.
        if ppath and os.path.exists(ppath):
            if run_names is None or C.sanitize_filename(pname) in run_names:
                _quarantine(ppath)
            else:
                log(f"      ⚠️ '{pname}'은 이번 실행 대상이 아니라 옮기지 않았습니다 — 직접 확인하세요: {ppath}")
        if poisoned is not None: poisoned.add(fp)
        tainted.add(name)
        if run_names is None or C.sanitize_filename(pname) in run_names:
            tainted.add(pname)
        return False
    fp_seen[fp] = (name, knm, fpath)

    # ③ 같은 월 건강 가입자 수와 대조 — 고용·산재가 건강보다 많으면 다른 회사 자료 의심(경고만.
    #    확정 판정은 ②가 담당 — 건강만 가입하는 임원, 고용만 가입하는 초단시간 근로자 등 정상 편차 있음)
    mdir = os.path.join(SAVE, period) if re.fullmatch(r"\d{6}", str(period or "")) else None
    hpath = edi_util.find_health_notice(mdir, name, recursive=False) if mdir and os.path.isdir(mdir) else None
    if hpath:
        hn = edi_util.count_persons(hpath, header_rows=1)
        if hn is not None and n is not None and hn > 0 and n > hn:
            log(f"   ⚠️ [{knm}] 인원 이상 — {knm} {n}명 > 건강 {hn}명. 다른 회사 자료일 수 있음, 신고 전 반드시 확인")
    else:
        log(f"   (참고) [{knm}] 같은 월 건강 고지서가 없어 인원 대조는 건너뜁니다")
    return True


def _prefill_fingerprints(period, poisoned_pre):
    """같은 월 폴더에 이미 있는 고용·산재 파일 지문을 미리 등록.
    fp_seen이 실행 단위로만 살아 있으면 '실패한 회사만 다시 돌리기'에서 비교 대상이 없어
    가드가 통째로 무력해진다.
    poisoned_pre: 폴더에 이미 오염쌍이 있으면 그 지문을 여기 담아 이번 실행에서도 계속 차단한다."""
    seen = {}
    if not re.fullmatch(r"\d{6}", str(period or "")):
        return seen
    d = os.path.join(SAVE, period)
    if not os.path.isdir(d):
        return seen
    import glob as _g
    for p in sorted(_g.glob(os.path.join(d, "*.xlsx"))):   # glob 순서는 임의 — 정렬해 결정론적으로
        b = os.path.basename(p)
        for k, (knm, _sels, label) in KIND.items():
            if ("_" + label) in b:
                fp = edi_util.sheet_fingerprint(p)
                if fp:
                    prev = seen.get(fp)
                    cur = (b.split("_" + label)[0], knm, p)
                    if prev and (prev[0] != cur[0] or prev[1] != cur[1]):
                        # ⚠️ setdefault로 조용히 넘기면, 지난 실행에서 생긴 오염쌍이 폴더에 남아 있어도
                        #    아무도 모른다. 이미 있는 오염은 알리고 지문을 오염으로 등록한다.
                        log(f"   ⚠️ 기존 파일에서 오염 의심 — '{prev[0]}' {prev[1]} 와 '{cur[0]}' {cur[1]} 의 내용이 동일합니다")
                        log(f"      두 파일 모두 신고에 쓰지 마세요: {prev[2]} / {p}")
                        # 지문은 '정상 대조표(seen)' 또는 '오염(poisoned)' 중 한쪽에만 있어야 한다.
                        # 양쪽에 남으면 이후 판정이 어느 쪽 경로를 타는지 코드만 보고 알 수 없다.
                        seen.pop(fp, None)
                        poisoned_pre.add(fp)
                    else:
                        seen[fp] = cur
                break
    if seen:
        log(f">> 기존 파일 {len(seen)}건의 지문을 대조 목록에 미리 등록했습니다")
    return seen


def download_one(pg, name, mgmt, ym="", kinds=("gy", "sj"), per_kind=None, fp_seen=None, tainted=None, poisoned=None, run_names=None):
    """관리번호 조회 1회 → kinds(고용/산재) 각각 간편조회 다운로드.
    per_kind: dict를 넘기면 {'고용': True/False, '산재': ...} 로 채워준다(요약표용)."""
    if fp_seen is None: fp_seen = {}
    if tainted is None: tainted = set()
    if poisoned is None: poisoned = set()
    log(f"== {name} (관리번호 {mgmt}) ==")
    if not ensure_search_screen(pg):
        log("   ✗ 조회화면 진입 실패"); return False
    try: pg.locator("#mf_wfm_content_maeGwanriNo").fill(mgmt)
    except Exception as e: log("   관리번호 입력 실패:", str(e)[:40]); return False
    if ym and len(ym) == 6 and not set_period(pg, ym):
        log(f"   ✗ [{name}] {ym} 부과년월 선택 불가 — 최신월을 {ym} 이름으로 저장하지 않기 위해 건너뜁니다")
        return False
    time.sleep(0.3)
    C.clear_alert()
    if not click_any(pg, ["#mf_wfm_content_btnSearch"], timeout=3000):
        log(f"   ✗ [{name}] 조회 버튼 클릭 실패 — 직전 화면을 받을 위험이라 중단")
        return False
    pg.wait_for_timeout(2500)
    # ⚠️ 이 루프의 대기도 Playwright 여야 한다. click_allow 는 ctypes라 이벤트 루프를 돌리지 않아,
    #    sleep 이면 이 0.6초 사이에 뜬 알림이 아래 검사에서 안 보이고 나중에야 처리된다.
    for _ in range(2): C.click_allow(); pg.wait_for_timeout(300)
    if C.LAST_ALERT:
        if _is_not_enrolled(C.LAST_ALERT):
            log(f"   ⏭ [{name}] 근로복지공단에 사업장 없음 — 미가입·수임대리(위임) 누락·관리번호 오류가 모두 같은 메시지입니다.")
            log(f"      ① 관리번호를 건강 고지서와 대조 ② 근로복지공단 수임대리 등록 확인 ③ 미가입이거나 수임대리가 필요 없으면")
            log(f"      comwel_not_enrolled.txt 에 등록(등록 회사는 화면에 '미'로 표시되고 비교표에서 고용·산재가 빠집니다)")
            return "NOT_ENROLLED"
        log(f"   ✗ [{name}] 조회 알림 발생 — 화면이 직전 회사일 수 있어 중단: {str(C.LAST_ALERT)[:70]}")
        return False
    period = read_period(pg, ym)
    if period is None:
        return False

    results = [(k, _grab(pg, name, period, ym, k, fp_seen, tainted, poisoned, run_names)) for k in kinds]
    if per_kind is not None:
        for k, r in results:
            per_kind[KIND[k][0]] = bool(r)
    oks = [r for _, r in results]
    FAILED[name, period] = {KIND[k][0] for k, r in results if not r}
    if oks and not all(oks):
        got = [KIND[k][0] for k, r in results if r] or ["없음"]
        bad = [KIND[k][0] for k, r in results if not r]
        log(f"   ⚠️ [{name}] 부분 성공 — 받음: {got} / 실패: {bad} (신고 전 확인)")
    return all(oks) if oks else False


COMWEL_ENABLED = True
COMWEL_LOCK_MSG = "고용·산재 다운로드가 꺼져 있습니다(edi_comwel.py의 COMWEL_ENABLED)."


def run(names, ym="", kinds=("gy", "sj"), detail=None):
    if not COMWEL_ENABLED:
        log(">> ⛔ " + COMWEL_LOCK_MSG)
        if detail is not None:
            for n in names:
                detail[n] = {KIND[k][0]: False for k in kinds}
        return [], list(names)
    if not PW:
        log(">> ✗ 인증서 비번 없음 — GUI에서 비번 입력 후 실행하세요(.env 평문 비번 미사용)")
        return [], list(names)
    _ok, _why = edi_util.check_writable(SAVE)
    if not _ok:
        log(f">> ✗ 저장 폴더에 쓸 수 없습니다: {SAVE}")
        log(f"     사유: {_why}")
        log(f"     NAS·네트워크 드라이브면 연결(로그인) 상태를 확인하세요. 로그인 전에 중단합니다.")
        return [], list(names)
    clients = load_clients()
    if not names:
        names = list(clients.keys())
    targets = []
    skipped = []  # 매핑·고지서 둘 다 없어 관리번호를 못 구한 수임처 → 시도조차 못 하므로 '실패'로 집계
    for n in names:
        if n in clients:
            targets.append((n, clients[n])); continue
        # 폴백: 이번에 받은 건강 고지서에서 관리번호 자동추출 (관리번호는 회사 불변)
        # ⚠️ loose=False — 관리번호를 틀리게 잡으면 다른 회사 자료를 이 회사 이름으로 받는다.
        notice = edi_util.find_health_notice(SAVE, n, loose=False)
        mgmt = edi_util.extract_mgmt(notice) if notice else None
        if mgmt:
            targets.append((n, mgmt))
            log(f"   ✔ '{n}' 관리번호 = {mgmt} (건강 고지서에서 자동확보)")
        else:
            log(f"   ✗ '{n}' 매핑 없음 + 건강 고지서 없음 — 건너뜀(실패 집계) (건강 먼저 받거나 clients_comwel.txt에 입력)")
            skipped.append(n)
    if not targets:
        # 요청한 수임처를 전부 건너뛴 것 → '성공 0'이 아니라 '전부 실패'로 집계(거짓 ✅ 방지).
        log("✗ 대상 없음 — 건강을 먼저 받거나 clients_comwel.txt에 회사명=사업자번호 추가."); return [], list(names)
    log(f">> 보험종류: {[KIND[k][0] for k in kinds]}")

    with C.browser_profile() as profile, sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            profile, channel="chrome", headless=False, env=C.browser_env(),
            viewport={"width": 1280, "height": 1024},
            accept_downloads=True)
        # ⚠️ downloads_path=SAVE 를 쓰지 않는다 — 크롬이 저장 폴더로 '직접' 받게 하면
        #    NAS·네트워크 드라이브에서 실패하거나 느려진다. 기본 임시폴더로 받은 뒤
        #    save_as() 로 옮기는 편이 안전하다(건강·연금 엔진과 동일한 방식).
        pg = ctx.pages[0] if ctx.pages else ctx.new_page()
        try: pg.set_viewport_size({"width": 1280, "height": 1024})
        except Exception: pass
        pg.on("dialog", C.on_dialog)

        if not login(pg):
            log("로그인 실패 — 중단"); ctx.close(); return [], [n for n, _ in targets] + skipped

        done, fail = [], list(skipped)   # 관리번호 못 구해 건너뛴 수임처는 처음부터 실패로 집계
        # 시트 지문 대조표. 같은 월 폴더의 기존 파일까지 미리 담아, '실패분만 재실행'에서도 가드가 산다.
        poisoned = set()  # 오염 확정 지문. 세 번째·네 번째로 같은 지문이 와도 전부 격리한다
        fp_seen = _prefill_fingerprints(ym, poisoned)
        tainted = set()   # 오염 충돌로 격리된 회사 — 이미 done에 들어갔어도 아래에서 되돌린다
        if detail is not None:
            for n in skipped:
                detail[n] = {KIND[k][0]: False for k in kinds}
        run_names = {C.sanitize_filename(n) for n, _ in targets}   # 이번 실행 대상(파일명 기준)
        skipped_ne = []   # 고용·산재 미가입 사업장 — 실패가 아니라 '해당없음'으로 집계한다
        for name, mgmt in targets:
            t0 = time.time()
            pk = {}
            try:
                _r = download_one(pg, name, mgmt, ym, kinds, pk, fp_seen, tainted, poisoned, run_names)
                if _r == "NOT_ENROLLED":
                    skipped_ne.append(name)          # 실패 아님 — 매트릭스에 '-'로 표시된다
                else:
                    (done if _r else fail).append(name)
            except Exception as e:
                log(f"   ✗ {name} 예외:", str(e)[:60]); fail.append(name)
            if detail is not None:
                detail[name] = pk or {KIND[k][0]: False for k in kinds}
            log(f"   ⏱ {name} {time.time() - t0:.0f}초")

        # 뒤늦게 오염이 드러난 회사(먼저 성공 보고된 쪽)를 실패로 되돌린다.
        # 이게 없으면 '오염본이 먼저 받아진' 경우 그 회사가 성공으로 남는다.
        if tainted:
            log(f"\n⚠️ 오염 충돌로 격리된 수임처: {sorted(tainted)} — 전부 실패로 집계합니다")
            done = [n for n in done if n not in tainted]
            for n in sorted(tainted):
                if n not in fail: fail.append(n)
                if detail is not None:
                    detail[n] = {KIND[k][0]: False for k in kinds}

        if skipped_ne:
            log(f"\n⏭ 근로복지공단에 사업장 없음으로 건너뜀: {skipped_ne}  (조회 제외 등록 회사만 '미', 나머지는 실패로 집계)")
            if detail is not None:
                for n in skipped_ne:
                    detail[n] = {KIND[k][0]: None for k in kinds}   # None = 해당없음('-')
        log(f"\n완료 {len(done)}/{len(done)+len(fail)}: {done}" + (f" | 실패: {fail}" if fail else ""))
        time.sleep(3)
        ctx.close()
        return done, fail


if __name__ == "__main__":
    args = sys.argv[1:]
    ym = ""
    if "--ym" in args:
        i = args.index("--ym")
        ym = args[i + 1] if i + 1 < len(args) else ""
        args = args[:i] + args[i + 2:]
    sel = []
    if "--gy" in args: sel.append("gy"); args.remove("--gy")
    if "--sj" in args: sel.append("sj"); args.remove("--sj")
    kinds = tuple(sel) if sel else ("gy", "sj")  # 기본 고용+산재 둘 다
    run(args, ym, kinds)
