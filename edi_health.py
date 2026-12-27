# edi_health.py — 건강보험 EDI: 수임처별 개인별 산출내역(건강) xlsx 다운로드.
# 대행(사무소 인증서) 케이스. common.py 의 로그인/공통 사용.
import time, os, sys
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass
from playwright.sync_api import sync_playwright
import common as C
import edi_util

URL = "https://edi.nhis.or.kr/homeapp/wep/m/retrieveMain.xx"
ROOT = os.path.dirname(os.path.abspath(__file__))
PROFILE = os.path.join(ROOT, 'chrome-profile')
ENV = os.path.join(ROOT, '.env')
DL_DIR = os.environ.get("EDI_SAVE_DIR") or edi_util.DEF_SAVE

# 좌표(1024x768 받은문서 팝업 기준)
XY_INDI = (851, 237)   # 개인별내역 보기
XY_CONV = (44, 379)    # 파일변환
XY_XLSX = (530, 364)   # 엑셀(*.xlsx) 라디오
XY_OK   = (480, 518)   # 확인

DL_TIMEOUT = 45000
DIAG_DIR = os.path.join(ROOT, '_diag')


class CompanyNotSelected(RuntimeError):
    """위임사업장 목록에서 요청 상호를 고르지 못함(검색 0건·정확일치 없음). 전환 전이라 회사 단위로 건너뛴다.
    ⚠️ 전환을 시도한 뒤의 미확인은 여기 넣지 않는다 — 화면 상태를 장담할 수 없어 사이트를 멈춰야 한다."""
    code = 'company_not_selected'

    def __init__(self, message, detail_code):
        super().__init__(message)
        self.detail_code = detail_code


class NoticeNotFound(RuntimeError):
    """그 회사의 받은문서 목록에 그 달 고지서가 없음. 사업장 전환을 확인한 뒤라 이 회사만 건너뛴다."""
    code = 'notice_not_issued'


def _diag_shot(page, tag, *, approved=False, directory=None, clip=None):
    return edi_util.capture_diagnostic(page, tag, approved=approved, directory=directory, clip=clip)


def _close_notice(pg):
    """공지 레이어 정리. 건강도 전환 후 안내 팝업이 화면을 덮어 상호 확인이 실패할 수 있다.
    '그만보기' 문구를 가진 최내곽 레이어만 손대고, 조상(업무화면)은 건드리지 않는다."""
    n = 0
    for fr in pg.frames:
        try:
            n += fr.evaluate(r"""()=>{
              const vis=e=>{const r=e.getBoundingClientRect();return r.width>2&&r.height>2;};
              const layers=[...document.querySelectorAll('div')].filter(e=>{
                if(!vis(e))return false;
                if(!/그만보기|다시\s*보지\s*않|하루\s*동안/.test(e.innerText||''))return false;
                const r=e.getBoundingClientRect(); return r.width>250&&r.height>150;});
              const inner=layers.filter(L=>!layers.some(o=>o!==L&&L.contains(o)));
              let n=0;
              for(const L of inner.slice(0,3)){
                for(const cb of L.querySelectorAll('input[type=checkbox]')){
                  if(vis(cb)&&!cb.checked){try{cb.click(); n++;}catch(x){}}}
                const b=[...L.querySelectorAll('a,button,span,img,i,div')].find(e=>{
                  if(!vis(e))return false;
                  const t=(e.innerText||e.getAttribute('alt')||e.getAttribute('title')||'').trim();
                  const c=((e.className||'')+' '+(e.id||'')).toString();
                  return /^(닫기|확인|X|×|✕)$/.test(t)||/close|btn_x|pop_close/i.test(c);});
                if(b){try{b.click(); n++;}catch(x){}}
                if(vis(L)){try{(L.closest('[class*=pop],[class*=layer],[class*=modal]')||L)
                                 .style.display='none'; n++;}catch(x){}}
              }
              return n;}""") or 0
        except Exception:
            pass
    if n: print(f"   공지 팝업 정리 {n}건")
    return n


def _popup_count(pg):
    """Nexacro application.popupframes.length. 못 읽으면 None.
    (문서 뷰어가 뜨면 1, 파일변환 대화상자가 뜨면 2)"""
    for fr in pg.frames:
        try:
            n = fr.evaluate(r"""()=>{const app=(typeof application!=='undefined'&&application.mainframe)?application
                :(typeof nexacro!=='undefined'&&nexacro.getApplication?nexacro.getApplication():null);
                if(!app||!app.popupframes)return -1; return app.popupframes.length;}""")
            if isinstance(n, int) and n >= 0:
                return n
        except Exception:
            pass
    return None


def _wait_popup_grew(pg, before, timeout=12):
    """팝업 개수가 before보다 커질 때까지 대기. 성공 시 새 개수, 실패 시 None."""
    t0 = time.time()
    while time.time() - t0 < timeout:
        n = _popup_count(pg)
        if n is not None and n > before:
            return n
        time.sleep(0.2)
    return None


def _wait_tag_at(pg, xy, tag, timeout=12):
    """해당 좌표에 특정 태그 요소가 올 때까지 대기(= 그 버튼이 그려졌다).
    Nexacro는 버튼이 DOM으로 안 잡혀 좌표 클릭을 쓰는데, elementFromPoint 로는 확인이 된다."""
    t0 = time.time()
    while time.time() - t0 < timeout:
        try:
            t = pg.main_frame.evaluate(
                "([x,y])=>{const e=document.elementFromPoint(x,y);return e?e.tagName:'';}", list(xy))
            if t == tag:
                return True
        except Exception:
            pass
        time.sleep(0.2)
    return False


def _appframe(page):
    for fr in page.frames:
        try:
            if fr.evaluate("()=>typeof application!=='undefined'&&!!(application&&application.mainframe)"):
                return fr
        except Exception:
            pass
    return None


def _back_to_base(pg):
    """수임처 컨텍스트면 '로그인 사업장 돌아가기' 클릭해 사무소 화면으로 복귀."""
    for fr in pg.frames:
        try:
            done = fr.evaluate(r"""()=>{const els=[...document.querySelectorAll('a,img,area,[onclick]')];
              for(const e of els){const b=(e.innerText||'')+(e.getAttribute('alt')||'')+(e.getAttribute('onclick')||'')+(e.getAttribute('title')||'');
                const r=e.getBoundingClientRect();
                if(r.width>0&&r.height>0&&getComputedStyle(e).visibility!=='hidden'&&/돌아가기/.test(b)){e.click(); return true;}}return false;}""")
            if done:
                pg.wait_for_timeout(2500)
                try: pg.wait_for_load_state("networkidle", timeout=8000)
                except Exception: pass
                return True
        except Exception:
            pass
    return False


def _find_firmlist_frame(pg):
    for _ in range(20):
        for fr in pg.frames:
            try:
                if fr.locator('[onclick*="retrieveFirmList"]:visible').count():
                    return fr
            except Exception:
                pass
        time.sleep(1)
    return None


def download_one(pg, ctx, search, ym=None):
    """로그인된 pg에서 한 수임처의 개인별(건강) 산출내역 xlsx 다운로드 → 파일경로 반환."""
    # 0) 잔여 팝업 정리 + 수임처 컨텍스트면 베이스로 복귀
    for x in list(ctx.pages):
        if x is not pg:
            try: x.close()
            except Exception: pass
    pg.wait_for_timeout(1000)
    _back_to_base(pg)

    # 1) 위임사업장 선택 팝업 열기
    _close_notice(pg)   # 공지가 덮으면 버튼 클릭이 먹지 않는다
    fbtn = _find_firmlist_frame(pg)
    if not fbtn:
        print("   [진단] pg.url=", pg.url, " 프레임수=", len(pg.frames))
        for fr in pg.frames:
            print("      frame:", fr.url[:70])
        _diag_shot(pg, "health_firmlist_missing")
        raise RuntimeError("위임사업장 선택 버튼 없음")
    with ctx.expect_page(timeout=8000) as pi:
        fbtn.locator('[onclick*="retrieveFirmList"]:visible').first.click(timeout=4000)
    picker = pi.value; picker.on("dialog", C.on_dialog)
    picker.wait_for_load_state("domcontentloaded", timeout=8000)
    pfr = picker.main_frame

    pfr.locator("#srchText").fill(edi_util.company_search_term(search))
    pfr.locator("#srchText").press("Enter")
    time.sleep(2)
    firms = pfr.locator('a[onclick*="fn_firmChang"]:visible')
    cand = [(firms.nth(i).inner_text() or "").strip() for i in range(firms.count())]
    if not cand:
        try: picker.close()
        except Exception: pass
        raise CompanyNotSelected(f"'{search}' 검색결과 없음", 'no_result')
    idx = edi_util.exact_company_index(cand, search)
    if idx is None:
        try: picker.close()
        except Exception: pass
        raise CompanyNotSelected(f"'{search}' 유일한 정식 상호 일치 없음({cand[:5]}) — 다른 사업장 자료를 받지 않도록 중단",
                                 'no_exact_match')
    firm = firms.nth(idx); firm_name = cand[idx]
    firm.click(timeout=3000)   # 전환(확인창은 on_dialog accept)

    # 3) 전환 대기 (회사명 등장)
    _close_notice(pg)   # 전환 직후 안내 팝업이 상호를 가릴 수 있다
    for _ in range(15):
        time.sleep(1)
        try: pg.wait_for_load_state("networkidle", timeout=3000)
        except Exception: pass
        hit = False
        for fr in pg.frames:
            if "notice" in fr.url or "BBS" in fr.url:
                continue
            try:
                if firm_name and fr.evaluate("(s)=>{const t=document.body?document.body.innerText:'';return t.includes(s);}", firm_name):
                    hit = True; break
            except Exception:
                pass
        if hit:
            break

    if not hit:
        _diag_shot(pg, "health_switch_unconfirmed")
        raise RuntimeError(f"'{search}' 사업장 전환 미확인(선택 상호: {firm_name}) — 다른 회사 자료를 받을 위험이라 중단")

    # 4) 받은문서 전체보기 (pageLinkPopup1('201'))
    link = None
    for fr in pg.frames:
        try:
            l = fr.locator("a[href*=\"pageLinkPopup1('201')\"]")
            if l.count():
                link = l.first; break
        except Exception:
            pass
    if not link:
        raise RuntimeError("받은문서 전체보기 링크 없음")
    with ctx.expect_page(timeout=8000) as pi:
        link.click(timeout=4000)
    listpg = pi.value; listpg.on("dialog", C.on_dialog)
    try: listpg.set_viewport_size({"width": 1024, "height": 768})  # 좌표 클릭 대상 — 크기 고정 필수
    except Exception: pass
    try: listpg.wait_for_load_state("networkidle", timeout=10000)
    except Exception: pass
    time.sleep(3)

    appfr = _appframe(listpg)
    if not appfr:
        try: listpg.close()
        except Exception: pass
        raise RuntimeError("받은문서 xui app frame 없음")

    # 5) '전체' 필터
    try:
        appfr.get_by_text("전체", exact=True).first.click(timeout=3000); time.sleep(2)
    except Exception:
        pass

    # 6) 타겟행(BMBB_030 건강, 조회월/최신) → oncelldblclick 핸들러 직접 호출
    res = appfr.evaluate(r"""(ym)=>{
      const f=application.mainframe.childframe.form;
      const cands=[f,f.div_body,f.div_body&&f.div_body.form,
        f.div_body&&f.div_body.form&&f.div_body.form.div_body,
        f.div_body&&f.div_body.form&&f.div_body.form.div_body&&f.div_body.form.div_body.form].filter(Boolean);
      let owner=null,g=null,ds=null;
      for(const o of cands){try{if(o.ds_list&&o.ds_list.getColumn&&o.grid_list){owner=o;ds=o.ds_list;g=o.grid_list;break;}}catch(e){}}
      if(!owner)return{err:'owner없음'};
      let best=-1,key='';
      for(let r=0;r<ds.getRowCount();r++){
        if((''+ds.getColumn(r,'DOCID'))!=='BMBB_030')continue;
        const m=''+ds.getColumn(r,'GOJI_YYYYMM');
        if(ym&&m!==ym)continue;
        const k=m+'_'+(''+ds.getColumn(r,'CRE_DTTM'));
        if(k>key){key=k;best=r;}
      }
      if(best<0)return{none:true};
      const doc=''+ds.getColumn(best,'DOC_NM'); const gym=''+ds.getColumn(best,'GOJI_YYYYMM');
      try{ds.set_rowposition(best);}catch(e){}
      const h=g.oncelldblclick._user_handlers[0].handler;
      try{h.call(owner,g,{row:best,cell:3});return{ok:true,doc,ym:gym};}catch(e){return{err:''+e};}
    }""", ym)
    if not res.get("ok"):
        try: listpg.close()
        except Exception: pass
        if res.get("none"):
            raise NoticeNotFound(f"받은문서 목록에 {ym or '최근'} 건강보험 고지서가 없음")
        raise RuntimeError(f"타겟행/문서열기 실패: {res}")
    time.sleep(4)

    # 7) 개인별내역 보기 → 파일변환 → xlsx → 확인 + 다운로드 (좌표)
    #    Nexacro라 DOM 검증이 안 되므로 단계 로그를 남긴다 — 실패 시 어느 좌표에서 죽었는지 특정용.
    listpg.bring_to_front()
    n0 = _popup_count(listpg)

    print("   [7-1] 개인별내역 보기"); listpg.mouse.click(*XY_INDI)
    if _wait_tag_at(listpg, XY_CONV, "IMG", 12):
        time.sleep(2.5)          # 데이터 로드 여유
    else:
        print("      (파일변환 버튼 미확인 — 고정 대기로 폴백)"); time.sleep(6)

    print("   [7-2] 파일변환");       listpg.mouse.click(*XY_CONV)
    if n0 is None or _wait_popup_grew(listpg, n0, 12) is None:
        if not _wait_tag_at(listpg, XY_OK, "IMG", 6):
            print("      (변환 대화상자 미확인 — 고정 대기로 폴백)"); time.sleep(6)
    time.sleep(0.5)

    print("   [7-3] xlsx 선택");      listpg.mouse.click(*XY_XLSX); time.sleep(1)

    doctype = (res["doc"].split("고지년월")[0]).strip() or "고지내역서"
    base = C.sanitize_filename(f"{search}_{doctype}_{res['ym']}")
    save_to = edi_util.month_dir(DL_DIR, res['ym'])  # 조회월 하위폴더
    print("   [7-4] 확인 → 다운로드 대기")
    try:
        with listpg.expect_download(timeout=DL_TIMEOUT) as di:
            listpg.mouse.click(*XY_OK)
        dl = di.value
    except Exception:
        # 좌표 헛클릭(변환창 미등장)인지, 변환이 느린 건지 스샷으로만 구분 가능
        _diag_shot(listpg, "health_dl_timeout")
        try: listpg.close()
        except Exception: pass
        raise
    sug = dl.suggested_filename or ""
    ext = "." + sug.split(".")[-1] if "." in sug else ".xlsx"
    path = os.path.join(save_to, base + ext)
    dl.save_as(path)
    vok, vreason = edi_util.verify_xlsx(path)
    if not vok:
        try: os.remove(path)
        except Exception: pass
        try: listpg.close()
        except Exception: pass
        raise RuntimeError(f"파일 검증 실패: {vreason}")

    # 8) 정리 (다음 수임처 위해 팝업 닫기)
    try: listpg.close()
    except Exception: pass
    try:
        if not picker.is_closed(): picker.close()
    except Exception: pass
    return path


def run(search_list, ym=None):
    env = C.load_env(ENV); pw = env.get("CERT_PW", ""); cert_name = env.get("CERT_NAME") or None
    if not pw:
        print(">> ✗ 인증서 비번 없음 — GUI에서 비번 입력 후 실행하세요(.env 평문 비번 미사용)")
        return [], list(search_list)
    _ok, _why = edi_util.check_writable(DL_DIR)
    if not _ok:
        print(f">> ✗ 저장 폴더에 쓸 수 없습니다: {DL_DIR}\n     사유: {_why}")
        print(">>    NAS·네트워크 드라이브면 연결 상태를 확인하세요. 로그인 전에 중단합니다.")
        return [], list(search_list)
    with C.browser_profile() as profile, sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(profile, channel="chrome", headless=False, env=C.browser_env(),
                                                   viewport={"width": 1024, "height": 768})
        pg = ctx.pages[0] if ctx.pages else ctx.new_page()
        C.observe_browser(pg)
        pg.on("dialog", C.on_dialog)
        print(">> 로그인 중...")
        if not C.login_anysign(pg, pw, URL, cert_name):
            print("!! 로그인 실패")
            _diag_shot(pg, "health_login_fail")
            ctx.close(); return [], list(search_list)
        print(">> 로그인 성공. 수임처 루프 시작")
        done, fail = [], []
        for s in search_list:
            _t0 = time.time()
            # 1회 재시도: 첫 수임처는 뷰어 최초 로딩이 느려 실패하는 사례가 있음.
            # 재진입 시 download_one이 잔여 팝업 정리 + _back_to_base로 상태를 복구하므로 안전.
            ok = False
            for attempt in (1, 2):
                try:
                    path = download_one(pg, ctx, s, ym)
                    print(f"   ✅ {s} → {os.path.basename(path)}" + (" (재시도 성공)" if attempt == 2 else ""))
                    done.append(s); ok = True; break
                except Exception as e:
                    if attempt == 1:
                        print(f"   ⚠️ {s} 1차 실패, 재시도: {str(e)[:90]}")
                        time.sleep(3)
                    else:
                        print(f"   ❌ {s} 실패: {str(e)[:90]}")
            if not ok:
                fail.append(s)
            print(f"   ⏱ {s} {time.time() - _t0:.0f}초")
            time.sleep(2)
        print(f">> 완료: {len(done)}/{len(search_list)} 건" + (f" | 실패: {fail}" if fail else ""))
        time.sleep(2)
        ctx.close()
        return done, fail


if __name__ == "__main__":
    env = C.load_env(ENV)
    # 테스트: .env FIRM_SEARCH 또는 인자
    targets = sys.argv[1:] or [env.get("FIRM_SEARCH", "")]
    targets = [t for t in targets if t]
    print("대상 수임처:", targets, " 조회월:", "최신자동")
    run(targets, ym=None)
