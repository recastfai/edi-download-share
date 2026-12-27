# edi_nps.py — 연금 EDI 반자동(로그인 인증서만 사람) 수임처 루프 다운로드.
#   실행: python edi_nps.py [회사명 ...] [--ym YYYYMM]
#   동선: 반자동로그인 → for 회사: 사업장전환(btnChangeBusi+검색) → 결정내역 → 최신2차 통보서
#         → 가입자내역 탭 → 엑셀저장 → 일부표출 확인 → 다운로드.
import time, sys, re, os
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass
from playwright.sync_api import sync_playwright
import common as C
import edi_util

URL = "https://edi.nps.or.kr/"
ROOT = os.path.dirname(os.path.abspath(__file__))
PROFILE = os.path.join(ROOT, 'chrome-profile')
ENV = os.path.join(ROOT, '.env')
SAVE = os.environ.get("EDI_SAVE_DIR") or edi_util.DEF_SAVE

env = C.load_env(ENV)
MNG = env.get("NPS_MGMT_NO", "")
NOTICE_NOT_ISSUED = "NOTICE_NOT_ISSUED"

SIGN_PW      = "#certpwd"      # 메인 인증서 암호칸(프레임 식별에도 사용)
SIGN_DROP    = "#container"    # 드롭 영역
SIGN_POP_PW  = "#pop_cert"     # pfx 등록 시 뜨는 암호 팝업 입력칸
SIGN_SAVE_CB = "#save_sign"    # '인증서를 브라우저에 저장합니다'
SIGN_GRID    = "#grid"         # 인증서 목록

# 공통 JS 헬퍼: nexacro app / frames 순회 find / dsName 가진 owner폼 역추적 / root
H = r"""
  const app=(typeof application!=='undefined'&&application.mainframe)?application:nexacro.getApplication();
  const find=(f,nm,d)=>{if(!f||d>12)return null;
    if(f.frames)for(let i=0;i<f.frames.length;i++){const cf=f.frames[i];if(cf){if(cf.name===nm)return cf;if(cf.form){const r=find(cf.form,nm,d+1);if(r)return r;}}}
    const cs=f.components;if(cs)for(let i=0;i<cs.length;i++){const c=cs[i];if(!c)continue;if(c.name===nm)return c;
      if(c.frames)for(let j=0;j<c.frames.length;j++){const cf=c.frames[j];if(cf){if(cf.name===nm)return cf;if(cf.form){const r=find(cf.form,nm,d+1);if(r)return r;}}}
      if(c.form){const r=find(c.form,nm,d+1);if(r)return r;}}
    return null;};
  const owner=(comp,dsName)=>{for(let f=comp;f;f=(f.parent||f._pParent||f._parent)){if(f&&f[dsName])return f;}return null;};
  const root=app.mainframe.VFrameSet.FrameSdi.form;
"""

def get_appfr(pg):
    for fr in pg.frames:
        try:
            if fr.evaluate("()=>typeof nexacro!=='undefined'&&!!(nexacro.getApplication&&nexacro.getApplication()&&nexacro.getApplication().mainframe)"):
                return fr
        except Exception: pass
    return None

def click_visible(appfr, text, timeout=3000, tries=3):
    """보이는 요소 클릭. Nexacro 화면 전환 중이면 요소가 보여도 클릭이 타임아웃되므로 재시도한다.
    예외를 밖으로 던지지 않는다. 여기서 난 Timeout이 run()까지 올라가면 그 회사 전체를 건너뛰게 된다."""
    for a in range(tries):
        try:
            loc = appfr.get_by_text(text, exact=True)
            for i in range(loc.count()):
                if loc.nth(i).is_visible():
                    loc.nth(i).click(timeout=timeout)
                    if a: print(f">> '{text}' 클릭 성공(재시도 {a+1}회차)")
                    return True
        except Exception:
            pass
        time.sleep(1.5)
    return False

def _diag_shot(page, tag, *, approved=False, directory=None, clip=None):
    return edi_util.capture_diagnostic(page, tag, approved=approved, directory=directory, clip=clip)


_CLOSE_SITE_NOTICE_JS = r"""()=>{
  let app=null;
  try{ app=nexacro.getApplication(); }catch(e){ return {app:false}; }
  if(!app||!app.mainframe) return {app:false};
  const base=(app.mainframe.VFrameSet||{}).FrameSdi||app.mainframe;
  const list=()=>{let p=null; try{p=nexacro.getPopupFrames(base);}catch(e){}
    const a=[]; if(p)for(let i=0;i<p.length;i++)if(p[i])a.push(p[i]); return a;};
  const skippable=(f,d)=>{const cs=f&&f.components; if(!cs||d>6)return false;
    for(let i=0;i<cs.length;i++){const c=cs[i]; if(!c)continue;
      if(/그만\s*보기|다시\s*보지\s*않/.test(''+(c.text||'')))return true;
      if(c.form&&skippable(c.form,d+1))return true;}
    return false;};
  const notice=p=>(''+((p.arguments||{}).pgmUrl||'')).includes('comm_pop12')||skippable(p.form,0);
  const before=list().filter(notice);
  for(const p of before){try{p.form.close();}catch(e){}}
  const after=list();
  return {app:true, closed:before.filter(p=>!after.includes(p)).length,
          stuck:after.filter(notice).length, open:after.map(p=>''+(p.titletext||p.name||''))};
}"""


def _close_site_notice(fr):
    """Nexacro 공지를 정식으로 닫는다. Nexacro 화면이 아니면 None, 맞으면 결과 dict."""
    try:
        r = fr.evaluate(_CLOSE_SITE_NOTICE_JS)
    except Exception:
        return None
    if not isinstance(r, dict) or not r.get("app"):
        return None
    if r.get("closed"):
        print(f">> 사이트 공지 닫음 {r['closed']}건")
    if r.get("stuck"):
        print(f">> ⚠️ 닫히지 않은 사이트 공지 {r['stuck']}건 — 버튼이 눌리지 않을 수 있습니다")
    return r


def close_notice(pg, ctx=None):
    """공지 팝업 정리. 안내 공지가 화면을 덮으면 탭·버튼 클릭이 전부 막힌다
    (202611 '가입자내역 탭 실패'의 실제 원인). 별도 창으로도, DOM 레이어로도 뜨므로 둘 다 처리한다.
    '오늘 하루 그만보기'를 먼저 체크해 다음 실행부터는 아예 안 뜨게 한다."""
    n = 0
    if ctx is not None:
        for x in list(ctx.pages):
            if x is not pg:
                try: x.close(); n += 1
                except Exception: pass
    for fr in pg.frames:
        site = _close_site_notice(fr)
        if site is not None:
            n += site.get("closed") or 0
            continue   # Nexacro 화면에는 아래 '숨기기'를 쓰지 않는다(모달 상태가 남아 클릭이 막힌다)
        try:
            n += fr.evaluate(r"""()=>{
              const vis=e=>{const r=e.getBoundingClientRect();return r.width>2&&r.height>2;};
              let n=0;
              // '그만보기'류 문구를 가진 큰 레이어 = 공지 팝업으로 간주(업무 화면 오클릭 방지)
              const layers=[...document.querySelectorAll('div')].filter(e=>{
                if(!vis(e))return false;
                if(!/그만보기|다시\s*보지\s*않|하루\s*동안/.test(e.innerText||''))return false;
                const r=e.getBoundingClientRect();
                return r.width>250&&r.height>150;});
              // ⚠️ innerText는 자손 텍스트를 포함하므로 공지의 '조상'(=업무화면 컨테이너)까지 후보에 들어온다.
              //    다른 후보를 품고 있는 것은 컨테이너이므로 제외하고 최내곽만 손댄다.
              //    (이 가드가 없으면 아래 display:none이 업무화면 전체를 숨겨, 증상이 '탭 클릭 실패'로 나타난다)
              const inner=layers.filter(L=>!layers.some(o=>o!==L&&L.contains(o)));
              inner.sort((a,b)=>a.getBoundingClientRect().width-b.getBoundingClientRect().width);
              for(const L of inner.slice(0,3)){
                for(const cb of L.querySelectorAll('input[type=checkbox]')){
                  if(vis(cb)&&!cb.checked){try{cb.click(); n++;}catch(x){}}
                }
                const btn=[...L.querySelectorAll('a,button,span,img,i,div')].find(e=>{
                  if(!vis(e))return false;
                  const t=(e.innerText||e.getAttribute('alt')||e.getAttribute('title')||'').trim();
                  const c=((e.className||'')+' '+(e.id||'')).toString();
                  return /^(닫기|확인|X|×|✕)$/.test(t)||/close|btn_x|pop_close/i.test(c);});
                if(btn){try{btn.click(); n++;}catch(x){}}
                // 닫기 버튼을 못 찾거나 클릭이 안 먹으면 강제로 숨긴다.
                // 이 레이어는 업무화면을 덮는 '공지'로만 특정했으므로 숨겨도 기능 손실이 없다.
                if(vis(L)){
                  const box=L.closest('[class*=pop],[class*=layer],[class*=modal]')||L;
                  try{box.style.display='none'; n++;}catch(x){}
                }
              }
              return n;}""") or 0
        except Exception:
            pass
    if n:
        print(f">> 공지 팝업 정리 {n}건")
    return n


def _sign_frame(pg, timeout=40):
    """전자서명 UI 프레임(#certpwd 보유). 못 찾으면 None."""
    t0 = time.time()
    while time.time() - t0 < timeout:
        if C.browser_closed(pg):
            C.LOGIN_STAGE = "browser_closed"
            return None
        C.click_allow()
        for fr in pg.frames:
            try:
                if fr.locator(SIGN_PW).count() and fr.locator(SIGN_PW).first.is_visible(): return fr
            except Exception:
                pass
        try: pg.wait_for_timeout(500)
        except Exception:
            C.LOGIN_STAGE = "browser_closed"
            return None
    return None


def pg_of(fr):
    """Frame → 소속 Page. 버전차 방어."""
    try: return fr.page
    except Exception: return None


def _cert_rows(fr):
    """인증서 목록 행(헤더 제외). 등록된 브라우저 인증서가 있으면 여기에 뜬다."""
    try:
        return fr.evaluate(r"""()=>{const g=document.querySelector('#grid'); if(!g)return [];
          return [...g.querySelectorAll('tr')].map(r=>(r.innerText||'').replace(/\s+/g,' ').trim())
                 .filter(t=>t && !/구분\s*사용자/.test(t));}""")
    except Exception:
        return []


def _wait_cert_rows(fr, pg, timeout=15):
    """목록이 뜰 때까지 기다린다. 암호칸이 먼저 보이고 목록은 늦게 차는 경우가 있어, 한 번만 읽으면
    등록된 인증서가 있는데도 '없음'으로 보고 재등록으로 빠진다."""
    from auth_preparation import stopped
    for i in range(timeout * 2):
        rows = _cert_rows(fr)
        if rows:
            if i: print(f">> 인증서 목록 표시까지 {i * 0.5:.1f}초 대기")
            return rows
        if stopped() or C.browser_closed(pg):
            return []
        try: pg.wait_for_timeout(500)
        except Exception: return []
    return []


def _click_near(fr, anchor_sel, text="확인"):
    """anchor에서 가장 가까운 조상부터 한 단계씩 올라가며 해당 버튼을 찾아 클릭.
    화면에 같은 '확인'이 둘(팝업용/메인용) 있어서, 가까운 쪽을 먼저 잡아야 엉뚱한 걸 안 누른다.
    ⚠️ 클래스명으로 조상을 특정하면 안 된다 — 실제 구조가
       #pop_cert > div.input_box > div.pw_input_box > form#popCertFrm > div.pop_cont(확인 위치)
       라서 'pop' 매칭이 form에서 먼저 걸려 버튼을 못 찾았다."""
    try:
        return fr.evaluate(r"""([a,t])=>{
          const el=document.querySelector(a); if(!el)return false;
          const vis=e=>{const r=e.getBoundingClientRect();return r.width>2&&r.height>2;};
          let p=el.parentElement;
          while(p&&p!==document.documentElement){
            const b=[...p.querySelectorAll('a,button,input[type=button],input[type=submit]')]
              .find(e=>vis(e)&&((e.innerText||e.value||'').trim())===t);
            if(b){b.click(); return true;}
            p=p.parentElement;
          }
          return false;}""", [anchor_sel, text])
    except Exception:
        return False


_REGISTRATION_TRACE_JS = r"""()=>{
  if(window.__ediRegistrationTrace) return;
  const state = window.__ediRegistrationTrace = {};
  const inc = key => state[key] = (state[key] || 0) + 1;
  const watch = (owner, key, label, callbackIndex) => {
    if(!owner || typeof owner[key] !== 'function') return;
    const original = owner[key];
    owner[key] = function(...args) {
      inc(label + '_started');
      if(callbackIndex >= 0 && typeof args[callbackIndex] === 'function') {
        const callback = args[callbackIndex];
        args[callbackIndex] = function(...result) {
          inc(label + '_finished');
          if(result[0]) inc(label + '_ok');
          if(result[1]) inc(label + '_error');
          return callback.apply(this, result);
        };
      }
      return original.apply(this, args);
    };
  };
  watch(window.browserCtrl, 'importCert', 'import', 4);
  watch(window.ui, 'signCert', 'sign', -1);
  watch(window.KeySharpBiz, 'isInstall', 'bridge', 1);
  watch(window.browserCtrl, 'signCert', 'browser_sign', -1);
  watch(window.clientCtrl, 'signCert', 'native_sign', -1);
  watch(window.uiCtrl, 'callbackClose', 'complete', -1);
  watch(window.uiCtrl, 'errorAlert', 'error', -1);
}"""


def _registration_trace(fr):
    """Only fixed counter keys leave the page; never arguments, errors, or credentials."""
    try:
        return fr.evaluate("""()=>{
          const s=window.__ediRegistrationTrace||{}, out={};
          for(const label of ['import','sign','bridge','browser_sign','native_sign','complete','error'])
            for(const suffix of ['started','finished','ok','error']) {
              const key=label+'_'+suffix;
              if(Number.isInteger(s[key]) && s[key]>=0 && s[key]<10000) out[key]=s[key];
            }
          return out;
        }""") or {}
    except Exception:
        return {}


def _register_cert(fr, pfx, pw):
    """pfx를 '브라우저 인증서'로 1회 등록. 성공하면 이후 실행부터는 목록 선택만으로 로그인된다."""
    import os as _o
    if not pfx or not _o.path.exists(pfx):
        print(f">> 인증서 파일 없음 — 자동 등록 불가: {pfx}"); return False
    try: fr.evaluate(_REGISTRATION_TRACE_JS)
    except Exception: pass
    buf = open(pfx, "rb").read()
    time.sleep(1.5)   # 공동인증 클릭 직후 바로 던지면 UI 초기화 전이라 드롭이 무시된다

    def _popup_up():
        try:
            return bool(fr.locator(SIGN_POP_PW).count() and fr.locator(SIGN_POP_PW).first.is_visible())
        except Exception:
            return False

    # 드롭 타겟은 환경에 따라 다를 수 있어 순차 시도(진단상 #container가 정답이었음)
    for target in ("#container", "#grid", "body"):
        try:
            fr.evaluate(r"""([name,bytes,tsel])=>{
              const f=new File([new Uint8Array(bytes)], name, {type:'application/x-pkcs12'});
              const dt=new DataTransfer(); dt.items.add(f);
              const tgt=document.querySelector(tsel)||document.body;
              for(const t of ['dragenter','dragover','drop'])
                tgt.dispatchEvent(new DragEvent(t,{bubbles:true,cancelable:true,dataTransfer:dt}));}""",
              [_o.path.basename(pfx), list(buf), target])
        except Exception as e:
            print(f">> 드롭 실패({target}):", str(e)[:60]); continue
        for _ in range(24):          # 타겟당 최대 12초 대기
            C.click_allow()
            if _popup_up(): break
            time.sleep(0.5)
        if _popup_up():
            print(f">> 인증서 암호 팝업 등장 (drop target={target})")
            break
    else:
        print(">> 인증서 암호 팝업 미등장 — 자동 등록 실패")
        _diag_shot(fr.page, "nps_register_nopopup")
        return False

    try:
        # '브라우저에 저장'은 기본 ON. 꺼져 있으면 켜야 다음 실행부터 무인이 된다.
        if not fr.locator(SIGN_SAVE_CB).is_checked():
            fr.locator(SIGN_SAVE_CB).check(timeout=2000)
    except Exception:
        pass
    try:
        b = fr.locator(SIGN_POP_PW).first
        C.LOGIN_STAGE = "password_entered"
        b.click(); b.press_sequentially(pw, delay=40)
    except Exception as e:
        print(">> 팝업 암호 입력 실패:", str(e)[:60]); return False
    C.LOGIN_STAGE = "password_submitted"
    if not _click_near(fr, SIGN_POP_PW, "확인"):
        print(">> 팝업 확인 클릭 실패"); return False

    # 등록 확인을 누르면 그대로 로그인까지 진행되는 경우가 있다. 이때 전자서명 프레임이 detach돼
    # 목록(#grid)을 못 읽으므로, 목록이 비었다고 곧바로 실패로 보면 안 된다 — 로그인 여부를 같이 본다.
    from auth_preparation import stopped
    last_trace = None
    for _ in range(600):
        if stopped() or C.browser_closed(pg_of(fr)):
            return False
        C.click_allow()
        if _cert_rows(fr): return True
        try:
            if pg_of(fr).evaluate("()=>(document.body?document.body.innerText:'').includes('로그아웃')"):
                return True
        except Exception:
            pass
        trace = _registration_trace(fr)
        if trace != last_trace:
            import json
            print('NPS_REGISTER_PHASE=' + json.dumps(trace, sort_keys=True), flush=True)
            last_trace = trace
        if trace.get('import_ok') and trace.get('bridge_started', 0) > trace.get('bridge_finished', 0) and _ % 60 == 0:
            print('>> 인증서 등록 완료 · 사이트 보안프로그램 확인 응답 대기', flush=True)
            if callable(C.LOGIN_PROGRESS):
                C.LOGIN_PROGRESS('waiting_for_security_bridge')
        if trace.get('error_started') or trace.get('import_error'):
            print('>> 인증서 등록/서명 오류 응답을 받았습니다. 자동 재시도하지 않습니다', flush=True)
            return False
        try: pg_of(fr).wait_for_timeout(500)
        except Exception: return False
    print(">> 등록 후 로그인 완료 또는 인증서 목록을 확인하지 못했습니다. 암호 오류로 단정하지 않습니다")
    return False


def _prepare_security_bridge(pg, fr):
    """The site's drag/import path checks its native bridge before signing."""
    from auth_preparation import wait_ready
    try:
        fr.evaluate("""()=>{
          if (window.__ediSecurityPreparation) return;
          window.__ediSecurityPreparation = {finished:false};
          KeySharpBiz.isInstall(false, installed=>{
            window.__ediSecurityPreparation = {finished:true, installed:!!installed};
          });
        }""")
    except Exception:
        C.LOGIN_STAGE = "security_bridge_unavailable"
        print(">> 보안프로그램 확인 기능을 시작하지 못했습니다. 비밀번호 미전송", flush=True)
        return False
    ready, stage = wait_ready(pg, lambda: fr.evaluate(
        "()=>!!(window.__ediSecurityPreparation&&window.__ediSecurityPreparation.finished)"),
        notify=C.preparation_progress)
    if not ready:
        C.LOGIN_STAGE = stage
        print(f">> 보안프로그램 확인 중단: {stage}. 비밀번호 미전송", flush=True)
        return False
    C.LOGIN_STAGE = "prepared"
    print(">> 보안프로그램 확인 응답 수신. 인증서 입력을 진행합니다", flush=True)
    return True


def auto_login(pg, pfx, pw):
    """공동인증 무인 로그인. 성공 True / 실패 False(→ 호출부가 반자동으로 폴백).
    ⚠️ 암호 재시도 없음 — 인증서 잠금 방지."""
    fr = _sign_frame(pg)
    if not fr:
        C.LOGIN_STAGE = "browser_closed" if C.browser_closed(pg) else "dialog_not_ready"
        print(">> 전자서명 창 미검출 — 비밀번호는 입력·전송하지 않았습니다")
        return False

    rows = _wait_cert_rows(fr, pg)
    if not rows:
        from auth_preparation import stopped
        if stopped():
            return False
        if C.browser_closed(pg):
            C.LOGIN_STAGE = "browser_closed"
            return False
        # The site's importSign already checks its bridge after importing the PFX.
        # Running that check here too doubles the wait and can queue another check.
        print(">> 브라우저에 등록된 인증서 없음 → pfx 자동 등록 시도")
        if not _register_cert(fr, pfx, pw):
            return False
        # 등록 확인만으로 로그인까지 진행되는 경우가 있다(이때 전자서명 프레임이 detach된다).
        for _ in range(20):
            C.click_allow()
            try:
                if pg.evaluate("()=>(document.body?document.body.innerText:'').includes('로그아웃')"):
                    print(">> 무인 로그인 성공 (인증서 등록과 동시에 로그인)")
                    return True
            except Exception:
                pass
            time.sleep(1)
        fr = _sign_frame(pg, timeout=15)   # 아직이면 프레임을 다시 잡는다
        if not fr:
            print(">> 등록 후 전자서명 프레임 소실"); return False
        rows = _wait_cert_rows(fr, pg)
    if not rows:
        return False
    print(f">> 인증서 목록 {len(rows)}건 — 첫 행 선택")

    try:
        fr.evaluate(r"""()=>{const g=document.querySelector('#grid'); if(!g)return;
          const tr=[...g.querySelectorAll('tr')].filter(r=>(r.innerText||'').trim()&&!/구분\s*사용자/.test(r.innerText||''))[0];
          if(tr){const c=tr.querySelector('td')||tr; c.click();
            tr.dispatchEvent(new MouseEvent('click',{bubbles:true}));}}""")
        time.sleep(0.6)
    except Exception:
        pass

    try:
        b = fr.locator(SIGN_PW).first
        C.LOGIN_STAGE = "password_entered"
        b.click(); b.press_sequentially(pw, delay=40)
    except Exception as e:
        print(">> 인증서 암호 입력 실패:", str(e)[:60]); return False

    C.LOGIN_STAGE = "password_submitted"
    if not _click_near(fr, SIGN_PW, "확인"):
        try: fr.locator("a.btn_org.lang").last.click(timeout=2500)
        except Exception:
            print(">> 확인 클릭 실패"); return False

    for _ in range(50):
        C.click_allow()
        try:
            if pg.evaluate("()=>(document.body?document.body.innerText:'').includes('로그아웃')"):
                print(">> 무인 로그인 성공"); return True
        except Exception:
            pass
        time.sleep(1)
    print(">> 무인 로그인 성공신호 미확인")
    return False


def _prepare_login(pg):
    """관리번호와 로그인 유형을 선택한다. 인증서 암호는 건드리지 않는다."""
    try: pg.locator("#txtBplcMngNo").fill(MNG); print(">> 관리번호 입력")
    except Exception as e: print("관리번호 실패:", str(e)[:50])
    try: pg.locator("button:has-text('로그인'), [onclick*='btnLoginClick']").first.click(timeout=4000); print(">> 로그인 클릭")
    except Exception as e: print("로그인 실패:", str(e)[:50])
    pg.wait_for_timeout(2500)
    try:
        oks = pg.get_by_text("확인", exact=True)
        for i in range(oks.count()):
            if oks.nth(i).is_visible(): oks.nth(i).click(timeout=2000); break
    except Exception: pass
    pg.wait_for_timeout(1000)
    for _ in range(3):
        try:
            if pg.locator("#termsAllAgreement").is_checked(): break
        except Exception: pass
        try: pg.get_by_text("전체동의", exact=True).first.click(timeout=2500)
        except Exception:
            try: pg.locator("label[for=termsAllAgreement], #termsAllAgreement").first.click(timeout=2000)
            except Exception: pass
        pg.wait_for_timeout(700)
    try: pg.get_by_text("공동인증", exact=True).first.click(timeout=4000); print(">> 공동인증 클릭")
    except Exception as e: print("공동인증 실패:", str(e)[:50])
    for _ in range(4): C.click_allow(); time.sleep(0.3)


def semi_login(pg):
    """자동 인증 실패 후 수동 재입력을 유도하지 않는다. 준비 실패만 1회 재시도."""
    if "nexacro/index" in (pg.url or ""):
        print(">> 세션 재사용 — 이미 로그인"); return True
    C.LOGIN_STAGE = "preparing"
    pw_env = env.get("CERT_PW", "")
    for attempt in (1, 2):
        try:
            if C.browser_closed(pg):
                C.LOGIN_STAGE = "browser_closed"
                break
            _prepare_login(pg)
            if not pw_env:
                break
            if auto_login(pg, env.get("PFX_PATH", ""), pw_env):
                C.LOGIN_STAGE = "authenticated"
                return True
        except Exception as e:
            print(f">> 인증 처리 예외: {type(e).__name__}, 단계={C.LOGIN_STAGE}")
            if C.LOGIN_STAGE == "preparing":
                C.LOGIN_STAGE = "browser_closed" if C.browser_closed(pg) else "dialog_not_ready"
        if C.LOGIN_STAGE != "dialog_not_ready" or attempt == 2:
            break
        print(">> 비밀번호 입력 전 인증서창 준비만 1회 재시도합니다")
        try: pg.goto(URL, wait_until="domcontentloaded")
        except Exception:
            C.LOGIN_STAGE = "browser_closed" if C.browser_closed(pg) else "dialog_not_ready"
            break
    if pw_env:
        C.LOGIN_FAILED = True
        print(f">> 인증 중단: {C.LOGIN_STAGE}. 자동 재입력이나 수동 인증 대기로 넘어가지 않습니다")
        _diag_shot(pg, "nps_login_fail")
        return False

    print("=" * 56)
    print(">> 인증서 창에서 직접: 매체선택 → 인증서 → 비번 → 확인")
    print(">> 로그인 완료 자동 감지 중... (최대 3분)")
    print("=" * 56)
    waited = 0
    while waited < 180:
        if C.browser_closed(pg):
            C.LOGIN_STAGE = "browser_closed"
            return False
        C.click_allow()
        try:
            if pg.evaluate("()=>(document.body?document.body.innerText:'').includes('로그아웃')"):
                print(f">> 로그인 감지! ({waited}초)"); return True
        except Exception: pass
        time.sleep(2); waited += 2
    return False

def change_busi(appfr, name, pg=None, ctx=None):
    """헤더 사업장전환 → ChangeBusi 팝업 → 회사명 검색 → 정확일치 행 더블클릭 전환."""
    # 0. 공지 팝업 정리 — 화면이 바뀔 때마다 다시 뜨고, 떠 있으면 전환 클릭이 먹지 않는다.
    #    (로그인 직후 한 번 치워도 소용없다. '그만보기' 체크는 닫기를 눌러야 저장된다)
    if pg is not None:
        close_notice(pg, ctx)   # ctx 를 함께 넘겨야 '별도 창'으로 뜬 공지까지 닫힌다
    # 1. 사업장전환 버튼
    appfr.evaluate("()=>{" + H + " const b=find(root,'btnChangeBusi',0); if(b&&b.click)b.click(); }")
    time.sleep(2.5)
    # 2. 검색어 입력 + 검색
    appfr.evaluate("(name)=>{" + H + r"""
      const pop=app.mainframe.VFrameSet.FrameSdi.ChangeBusi.form.divPopBg.form.divPopWork.form;
      const edt=find(pop,'edt08',0); const btn=find(pop,'btn00',0);
      if(edt){try{edt.set_value(name);}catch(e){try{edt.value=name;}catch(e2){}}}
      if(btn&&btn.click)btn.click();
    }""", edi_util.company_search_term(name))
    time.sleep(2.5)
    r = appfr.evaluate("(name)=>{" + H + r"""
      const pop=app.mainframe.VFrameSet.FrameSdi.ChangeBusi.form.divPopBg.form.divPopWork.form;
      const g=find(pop,'grdList',0); if(!g)return {err:'grdList없음'};
      const ds=g.getBindDataset(); const n=ds.getRowCount();
      if(n<1)return {err:'검색결과0'};
      // ⚠️ 0행 하드코딩 금지 — '가나상사'로 검색해 '가나상사물류'가 0행이면 엉뚱한 회사를 받고도 성공으로 보고된다.
      const key=(name||'').replace(/\s+/g,'');
      const names=[]; const matches=[];
      for(let r=0;r<n;r++){ const t=''+ds.getColumn(r,'rprsBplcNm'); names.push(t);
        if(key&&t.replace(/\s+/g,'')===key){ matches.push(r); } }
      const pick=matches.length===1?matches[0]:-1;
      // ⚠️ 정확일치가 없으면 절대 채택하지 않는다. 예전엔 후보가 1건이면 pick=0으로 받아들였는데,
      //    '가나상사'로 검색해 '가나상사물류' 1건만 나오면 엉뚱한 회사를 받고도 성공으로 보고됐다.
      //    (전환 검증은 사이트가 준 이름끼리 비교하므로 이 구멍을 메워주지 못한다)
      if(pick<0){ return {err:'정확일치 없음 — 후보 '+n+'건: '+names.slice(0,5).join(' / ')+' (정식 상호로 입력하세요)'}; }
      const nm=''+ds.getColumn(pick,'rprsBplcNm');
      const ow=owner(g,'dsList1')||pop;
      ds.set_rowposition(pick);
      try{ g.oncelldblclick._user_handlers[0].handler.call(ow,g,{row:pick,col:1}); return {ok:1, found:nm}; }
      catch(e){ return {err:''+e, found:nm}; }
    }""", name)
    time.sleep(3.5)
    for _ in range(3): C.click_allow(); time.sleep(0.3)
    return r

def _norm(s):
    """상호 비교용 정규화 — 모든 공백류(전각 공백·개행 포함) 제거. JS의 /\\s+/g 와 맞춘다.
    ⚠️ str.replace(' ','')만 쓰면 '주식회사\\u3000가나상사'(전각 공백, 공공 DB에 흔함)를 못 지운다."""
    return re.sub(r"\s+", "", str(s or ""))


def _confirm_switch(appfr, requested_name, timeout=10):
    """사업장 전환이 '요청한 회사'로 반영됐는지 확인. (확인됨, 현재상호) 반환.
    확인 불가(데이터셋을 못 읽음)와 불일치를 구분해서 돌려준다 — 셀렉터 부식과 실제 오전환은
    대응이 다르다(전자는 도구 수리, 후자는 즉시 중단).

    ⚠️ 비교 대상은 반드시 '사용자가 요청한 상호'다. change_busi 가 돌려준 found 와 비교하면
       사이트가 준 답을 사이트가 준 답과 대조하는 동어반복이라, 막으려던 '엉뚱한 회사 전환'을
       그대로 통과시킨다.
    ⚠️ innerText 검사는 쓰지 않는다 — Nexacro 캔버스라 화면에 보여도 안 잡힌다(항상 실패).
       app.gdsUser 의 rprsBplcNm·bplcMngNm 이 전환 후
       2초 내 갱신되고 화면 이동에도 유지된다(ftstBplcMngNm=최초 사업장이라 불변, 쓰지 말 것)."""
    key = _norm(requested_name)
    if not key:
        return False, "요청 상호 없음"
    last = None
    read_ok = False
    t0 = time.time()
    while time.time() - t0 < timeout:
        try:
            cur = appfr.evaluate("()=>{" + H + r"""
              const ds=app.gdsUser; if(!ds||!ds.getColumn) return null;
              const a=''+(ds.getColumn(0,'rprsBplcNm')||'');
              const b=''+(ds.getColumn(0,'bplcMngNm')||'');
              return {rprs:a, mng:b}; }""")
        except Exception:
            cur = None
        if isinstance(cur, dict):
            read_ok = True
            last = cur.get("rprs") or cur.get("mng") or ""
            # 두 컬럼 중 하나라도 요청 상호와 일치하면 전환된 것으로 본다
            if _norm(cur.get("rprs")) == key or _norm(cur.get("mng")) == key:
                return True, last
        time.sleep(1)
    if not read_ok:
        return False, "gdsUser 판독 불가(셀렉터 부식 의심)"
    return False, (last or "(빈 값)")


def _wait_notice_tab(appfr, pg, timeout=30):
    from auth_preparation import stopped
    for _ in range(timeout * 2):
        if stopped() or C.browser_closed(pg):
            return False
        _close_site_notice(appfr)   # 공지는 화면 전환 뒤 늦게 뜨기도 한다
        try:
            tabs = appfr.get_by_text('가입자내역', exact=True)
            for index in range(tabs.count()):
                tab = tabs.nth(index)
                if tab.is_visible():
                    tab.click(timeout=3000)
                    return True
            pg.wait_for_timeout(500)
        except Exception:
            if C.browser_closed(pg):
                return False
    return False


_CLICK_COMPONENT_JS = r"""([text,popup])=>{
  let S=null;
  try{ S=nexacro.getApplication().mainframe.VFrameSet.FrameSdi; }catch(e){ return false; }
  if(!S) return false;
  const forms=[];
  if(popup){ let p=null; try{p=nexacro.getPopupFrames(S);}catch(e){}
    for(let i=(p?p.length:0)-1;i>=0;i--) if(p[i]&&p[i].form) forms.push(p[i].form); }
  else if(S.form) forms.push(S.form);
  const pick=(f,d)=>{ const cs=f&&f.components; if(!cs||d>14) return null;
    for(let i=0;i<cs.length;i++){ const c=cs[i]; if(!c||c.visible===false) continue;
      if((''+(c.text||'')).replace(/\s/g,'')===text&&typeof c.click==='function'&&c.enable!==false) return c;
      const r=c.form?pick(c.form,d+1):null; if(r) return r; }
    return null; };
  for(const f of forms){ const c=pick(f,0); if(c){ c.click(); return true; } }
  return false;
}"""


def _click_component(appfr, text, popup=False):
    """Nexacro 버튼을 컴포넌트로 실행한다. 마우스 클릭은 예외 없이 끝나도 화면이 반응하지 않는다
    (버튼이 화면 안에 있고 가려지지 않아도 같음). popup=True면 떠 있는 팝업 안에서만 찾는다."""
    try:
        return appfr.evaluate(_CLICK_COMPONENT_JS, [text, popup]) is True
    except Exception:
        return False


def _settle_notice(appfr, pg, timeout=6):
    """회사 전환 뒤 늦게 뜨는 공지를 통보서를 열기 전에 닫는다. Nexacro 화면이 아니면 바로 돌아간다."""
    closed = 0
    for tick in range(timeout * 2):
        site = _close_site_notice(appfr)
        if site is None or C.browser_closed(pg):
            break
        closed += site.get("closed") or 0
        if closed and tick >= 7:
            break
        pg.wait_for_timeout(500)
    return closed


def _wait_confirm(appfr, pg, timeout=15):
    """엑셀저장 뒤 표출옵션 창의 '확인'이 보일 때까지. 기다리는 중 공지가 닫혔으면 앞 클릭이 무시된 것이라
    바로 False를 돌려 다시 누르게 한다."""
    from auth_preparation import stopped
    for _ in range(timeout * 2):
        if stopped() or C.browser_closed(pg):
            return False
        site = _close_site_notice(appfr)
        if site and site.get("closed"):
            return False
        try:
            oks = appfr.get_by_text("확인", exact=True)
            if any(oks.nth(i).is_visible() for i in range(oks.count())):
                return True
            pg.wait_for_timeout(500)
        except Exception:
            if C.browser_closed(pg):
                return False
    return False


def _open_excel_option(appfr, pg, name, attempts=3):
    """가입자내역 탭 → 엑셀저장 → 표출옵션 창 표시까지. '확인'이 보인 것을 성공으로 본다.
    탭·버튼 클릭이 예외 없이 끝나도 실제로는 무시됐을 수 있어 결과 화면으로 판정한다."""
    from auth_preparation import stopped
    step = ""
    for attempt in range(1, attempts + 1):
        if stopped() or C.browser_closed(pg):
            return False
        if not _wait_notice_tab(appfr, pg):
            print(f">> ✗ [{name}] 가입자내역 탭 실패 — 이후 단계 생략")
            _diag_shot(pg, "nps_tab_fail")
            return False
        time.sleep(1.5)
        _close_site_notice(appfr)
        if not (_click_component(appfr, "엑셀저장") or click_visible(appfr, "엑셀저장")):
            step = "엑셀저장 버튼 실패"
        elif _wait_confirm(appfr, pg):
            return True
        else:
            step = "표출옵션 창 미표시"
        site = _close_site_notice(appfr) or {}
        print(f">> [{name}] {step} ({attempt}/{attempts}) · 열린 창: {site.get('open') or '없음'}")
    print(f">> ✗ [{name}] {step} — 즉시 중단")
    _diag_shot(pg, "nps_excel_fail")
    return False


def download_one(appfr, pg, name, ym=None):
    """결정내역 메뉴 → 타겟행(ym & 최신차수) 통보서 → 가입자내역 → 엑셀저장 → 다운로드."""
    _settle_notice(appfr, pg)
    # 결정내역 메뉴 진입
    appfr.evaluate("()=>{" + H + " const b=find(root,'btn2D_M08010000',0); if(b&&b.click)b.click(); }")
    time.sleep(4.0)
    for _ in range(3): C.click_allow(); time.sleep(0.3)
    # 타겟행 클릭(통보서 열기)
    r = appfr.evaluate("(ym)=>{" + H + r"""
      const wf=find(root,'divWork_M08010000',0); if(!wf)return {err:'결정내역화면없음'};
      const wform=wf.form||wf; const g=find(wform,'grdList',0); if(!g)return {err:'grdList없음'};
      const ds=g.getBindDataset();
      // Receipt count is not the issue printed on the notice; applications share this grid.
      let best=-1, bestYm='', bestNo=-1, ambiguous=false;
      const candidates=[];
      // 목록 자체가 0행이면 로딩 지연·화면 이상일 수 있다 → '미발행'으로 단정하지 않는다(사이트 단위 실패로 남김).
      if(ds.getRowCount()<1) return {err:'결정내역목록0'};
      for(let r=0;r<ds.getRowCount();r++){
        const is=''+ds.getColumn(r,'issym');
        if(ym && is!==ym) continue;
        const template=''+(ds.getColumn(r,'wediTmpltNm')||'');
        const label=template.replace(/\s+/g,'');
        if(!label.includes('국민연금보험료결정내역통보서')) continue;
        const match=label.match(/^\((20\d{2})\.(0[1-9]|1[0-2])월\)국민연금보험료결정내역통보서\(([1-9]\d*)차\)$/);
        if(!match || match[1]+match[2]!==is) return {err:'통보서제목과고지월확인실패'};
        const no=Number(match[3]);
        if(!Number.isSafeInteger(no)) return {err:'통보서차수확인실패'};
        candidates.push({month:is, issue:no, receipt:''+ds.getColumn(r,'rcptnNocs'), template});
        if(is>bestYm || (is===bestYm && no>bestNo)){
          bestYm=is; bestNo=no; best=r; ambiguous=false;
        }else if(is===bestYm && no===bestNo){ambiguous=true;}
      }
      if(best<0)return {err:'통보서없음(ym='+ym+')'};
      if(ambiguous)return {err:'최신통보서중복선택불가'};
      const ow=owner(g,'dsList1'); if(!ow)return {err:'owner없음'};
      const handler=g.oncellclick&&g.oncellclick._user_handlers&&g.oncellclick._user_handlers[0];
      if(!handler||typeof handler.handler!=='function') return {err:'통보서열기동작없음'};
      const selected={ok:1, issym:bestYm, issue:bestNo,
                      nocs:''+ds.getColumn(best,'rcptnNocs'),
                      template:''+(ds.getColumn(best,'wediTmpltNm')||''), candidates};
      ds.set_rowposition(best);
      try{ handler.handler.call(ow,g,{row:best,cell:0}); return selected; }
      catch(e){ return {err:''+e}; }
    }""", ym)
    if r and str(r.get("err", "")).startswith("통보서없음"):
        print(f">> ⏳ [{name}] {ym or '최신'} 통보서 미발행 — 공단 발행 후 다시 받으세요"); return NOTICE_NOT_ISSUED
    if not r or r.get("err"):
        print(f">> ✗ [{name}] 통보서 열기 실패:", r); return None
    print(f">> [{name}] 통보서: {r.get('issym')} {r.get('issue')}차")
    import json
    print('NPS_NOTICE_SELECTION=' + json.dumps(r, ensure_ascii=False), flush=True)
    time.sleep(6.0)   # 통보서 화면 전환. 4초로는 '가입자내역' 탭이 아직 안 그려지는 경우가 있었다
    for _ in range(2): C.click_allow(); time.sleep(0.3)
    close_notice(pg)  # 공지 팝업이 탭을 덮는다 — 클릭 전에 반드시 치운다
    # 가입자내역 탭 → 엑셀저장 — 여기서 막히면 뒤 단계가 연쇄 실패하므로 즉시 중단하고 원인을 남긴다
    if not _open_excel_option(appfr, pg, name):
        return None
    for _ in range(2): C.click_allow(); time.sleep(0.3)
    # 표출옵션 일부표출(기본) → 확인 = 다운로드
    issym = r.get("issym") or (ym or "")
    safe = C.sanitize_filename(name)  # 공통 규칙(중복 제거)
    path = os.path.join(edi_util.month_dir(SAVE, issym), f"{safe}_국민연금가입자내역_{issym}.xlsx")
    try:
        with pg.expect_download(timeout=25000) as dl_info:
            if not (_click_component(appfr, "확인", popup=True) or click_visible(appfr, "확인")):
                # 못 눌렀다는 걸 이미 아는데 25초를 더 기다리면 원인이 'Timeout'으로 뒤바뀐다
                print(f">> ✗ [{name}] 표출옵션 확인 클릭 실패 — 즉시 중단")
                _diag_shot(pg, "nps_confirm_fail")
                raise RuntimeError("표출옵션 확인 클릭 실패")
        dl_info.value.save_as(path)
        vok, vreason = edi_util.verify_xlsx(path)
        if not vok:
            try: os.remove(path)
            except Exception: pass
            print(f">> ✗ [{name}] 파일 검증 실패: {vreason}"); return None
        print(f">> ★ [{name}] 다운로드 완료: {path}")
        return path
    except Exception as e:
        print(f">> ✗ [{name}] 다운로드 오류:", str(e)[:80]); return None

def run(names, ym=None):
    if not MNG:
        print(">> ✗ 연금 관리번호 없음 — 「인증 설정」에서 숫자 11자리를 입력하세요")
        return [], list(names)
    _ok, _why = edi_util.check_writable(SAVE)
    if not _ok:
        print(f">> ✗ 저장 폴더에 쓸 수 없습니다: {SAVE}\n     사유: {_why}")
        print(">>    NAS·네트워크 드라이브면 연결 상태를 확인하세요. 로그인 전에 중단합니다.")
        return [], list(names)
    with C.browser_profile() as profile, sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(profile, channel="chrome", headless=False, env=C.browser_env(),
                                                   accept_downloads=True,
                                                   viewport={"width": 1280, "height": 1024})
        pg = ctx.pages[0] if ctx.pages else ctx.new_page()
        C.observe_browser(pg)
        try: pg.set_viewport_size({"width": 1280, "height": 1024})
        except Exception: pass
        pg.on("dialog", C.on_dialog)
        pg.goto(URL, wait_until="domcontentloaded"); pg.wait_for_timeout(2500)
        for x in list(ctx.pages):
            if x is not pg:
                try: x.close()
                except Exception: pass
        if not semi_login(pg):
            C.LOGIN_FAILED = True
            print(">> 로그인 미완료 — 종료"); ctx.close(); return [], list(names)
        close_notice(pg, ctx)   # 로그인 직후 뜨는 공지 팝업 정리
        appfr = get_appfr(pg)
        if not appfr:
            print(">> application 프레임 못찾음 — 종료"); ctx.close(); return [], list(names)
        done, fail = [], []
        for name in names:
            print(f"\n===== 수임처: {name} =====")
            _t0 = time.time()
            try:
                cb = change_busi(appfr, name, pg, ctx)
                print(f">> 전환:", cb)
                if not cb or cb.get("err"):
                    print(f">> ✗ [{name}] 전환 실패 — 스킵"); fail.append(name); continue
                # 전환이 실제로 반영됐는지 화면에서 확인. 미확인 상태로 진행하면 이전 사업장 자료를
                # 이 회사 이름으로 저장하게 된다(건강 엔진과 동일한 방어).
                found = cb.get("found") or name
                close_notice(pg, ctx)   # 전환 직후에도 공지가 덮으면 화면 확인이 어렵다
                # 사이트가 돌려준 상호가 요청과 다르면 즉시 중단 — change_busi 가 정확일치만
                # 채택하므로 정상 경로에서는 발생하지 않지만, 사이트가 다른 값을 주는 경우의 최종 방어.
                if _norm(found) != _norm(name):
                    print(f">> ✗ [{name}] 사이트가 돌려준 상호가 다릅니다: '{found}' — 중단")
                    fail.append(name); continue
                # 전환 반영을 gdsUser 데이터셋으로 확인. 비교 대상은 '요청 상호'다(동어반복 금지).
                switched, cur = _confirm_switch(appfr, name)
                if switched:
                    print(f">> 전환 확인: {cur} (요청 상호와 일치)")
                else:
                    # ⚠️ 미확인이면 이 수임처는 중단 — 그냥 진행하면 이전 사업장 자료를 이 회사
                    #    이름으로 저장한다(건강 엔진과 동일한 방어). 연금 파일에는 사업장명·관리번호가
                    #    없어 사후 검증이 불가능하므로, 받는 순간 막는 것이 유일한 방어다.
                    print(f">> ✗ [{name}] 전환 반영 미확인 — 현재 상호: {cur}")
                    print(f">>    다른 회사 자료를 받을 위험이라 이 수임처는 중단합니다.")
                    if "판독 불가" in str(cur):
                        print(f">>    ('판독 불가'는 사이트 화면 구조가 바뀐 신호입니다. 실행 로그를 Claude에게 보여 주세요)")
                    fail.append(name); continue
                # 정식 상호 검증 뒤 요청한 표기로 저장해 사이트별 띄어쓰기 차이를 없앤다.
                path = download_one(appfr, pg, name, ym)
                (done if path and path != NOTICE_NOT_ISSUED else fail).append(name)
            except Exception as e:
                # 한 수임처 예외가 나머지를 죽이지 않도록(건강·고용산재 엔진과 동일 패턴).
                print(f">> ✗ [{name}] 예외 — 스킵:", str(e)[:60]); fail.append(name)
            print(f">> ⏱ {name} {time.time() - _t0:.0f}초")
        print(f"\n===== 결과: {len(done)}/{len(names)} 성공" + (f" | 실패: {fail}" if fail else "") + " =====")
        time.sleep(5); ctx.close()
        return done, fail

if __name__ == "__main__":
    args = [a for a in sys.argv[1:]]
    ym = None
    if "--ym" in args:
        i = args.index("--ym"); ym = args[i+1]; args = args[:i] + args[i+2:]
    names = args
    if not names: sys.exit("사용법: python edi_nps.py 회사명 ... [--ym YYYYMM]")
    print(f">> 대상: {names}  조회월: {ym or '최신'}")
    run(names, ym)
