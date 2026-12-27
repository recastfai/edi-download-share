# run_all.py — 4대보험 EDI 통합 실행 (건강·연금·고용산재).
#   python run_all.py 회사1 회사2 ... [--ym YYYYMM] [--health] [--nps] [--comwel] [--all]
#   플래그 없으면 전체. 세 사이트 모두 완전자동(연금도 인증서 무인 처리). 순차 실행.
#   고용산재는 회사명→관리번호 매핑(clients_comwel.txt) 필요.
import sys, time, unicodedata
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass

FLAGS = [("--health", "health"), ("--nps", "nps"), ("--comwel", "comwel")]


def _w(t):
    """한글은 두 칸 폭으로 계산(콘솔 정렬용)."""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(t))


def _pad(t, width):
    return str(t) + " " * max(0, width - _w(t))


def _mmss(sec):
    m, s2 = divmod(int(sec), 60)
    return f"{m}분 {s2}초" if m else f"{s2}초"


def _print_matrix(names, selected, summary, comwel_detail):
    """수임처 × 보험 성공 체크표. 미실행 보험은 '-'."""
    res = {ko: (set(d), set(f)) for ko, d, f in summary}
    cols = [("연금", "nps"), ("건강", "health"), ("고용", "comwel"), ("산재", "comwel")]
    w0 = max([_w("수임처")] + [_w(n) for n in names]) + 2

    print()
    print("  " + _pad("수임처", w0) + "".join(_pad(c, 6) for c, _ in cols))
    print("  " + "-" * (w0 + 6 * len(cols)))
    for n in names:
        row = "  " + _pad(n, w0)
        for ko, key in cols:
            if key not in selected:
                cell = "-"
            elif key == "comwel":
                d = comwel_detail.get(n)
                if d is None:
                    # 엔진이 회사 단위로만 실패를 낸 경우(로그인 실패 등)
                    ok = n in res.get("고용·산재", (set(), set()))[0]
                    cell = "O" if ok else "X"
                else:
                    v = d.get(ko)
                    # None = 근로복지공단에 사업장 없음(미가입 또는 수임대리 안 함). 이 표에서는 '해당없음'으로 본다 —
                    # X로 찍으면 정상인데도 매달 ❌가 떠서 배너를 믿지 않게 된다.
                    cell = "-" if v is None else ("O" if v else "X")
            else:
                label = {"nps": "연금", "health": "건강"}[key]
                done, fail = res.get(label, (set(), set()))
                cell = "O" if n in done else ("X" if n in fail else "-")
            row += _pad(cell, 6)
        print(row)
    print("  " + "-" * (w0 + 6 * len(cols)))
    print("  O=받음  X=실패  -=실행 안 함 / 해당없음(근로복지공단 사업장 없음)")


def banner(t): return "\n" + "#" * 22 + f" {t} " + "#" * 22


def _login_blocked():
    """인증서 로그인이 이미 실패했으면 남은 보험을 시도하지 않는다.
    비번 오타 1회가 사이트 3곳에 오류 3회로 누적되면 인증서가 잠기고, 그날 업무 전체가 멈춘다."""
    try:
        import common as C
        if getattr(C, "LOGIN_STAGE", None) in ("password_entered", "password_submitted"):
            C.LOGIN_FAILED = True
        if getattr(C, "LOGIN_FAILED", False):
            print(banner("남은 보험 중단"))
            if getattr(C, "LOGIN_STAGE", None) in ("dialog_not_ready", "browser_closed"):
                print(">> 인증서창 준비 실패로 중단했습니다. 비밀번호는 입력·전송하지 않았습니다.")
                print(">> 비밀번호 오류로 단정하지 않습니다. 브라우저·인증창 진단 로그를 확인하세요.")
                return True
            print(">> ✗ 인증서 로그인이 실패했습니다. 남은 보험은 실행하지 않습니다.")
            print(">>    암호 제출 후 성공을 확인하지 못했습니다. 비밀번호 오류라고 단정할 수는 없습니다.")
            print(">>    ⚠️ 확인 없이 재실행하지 마세요. 오류가 누적되면 인증서가 잠깁니다.")
            return True
    except Exception:
        pass
    return False


def main():
    args = sys.argv[1:]
    ym = None
    if "--ym" in args:
        i = args.index("--ym")
        ym = args[i + 1] if i + 1 < len(args) else None   # --ym 이 마지막이면 IndexError 나던 것
        args = args[:i] + args[i + 2:]

    selected = [v for f, v in FLAGS if f in args]
    for f, _ in FLAGS:
        if f in args: args.remove(f)
    if "--all" in args:
        selected = ["health", "nps", "comwel"]; args.remove("--all")
    if not selected:
        selected = ["health", "nps", "comwel"]

    names = args
    if not names:
        print("사용법: python run_all.py 회사1 회사2 ... [--ym YYYYMM] [--health] [--nps] [--comwel] [--all]")
        return

    import getpass, os
    from pathlib import Path
    from employee_setup import ensure_setup
    if not ensure_setup(Path(__file__).resolve().parent, sites=selected):
        print(">> 설정을 저장하지 않아 실행하지 않았습니다."); return
    if not os.environ.get("CERT_PW"):
        os.environ["CERT_PW"] = getpass.getpass("인증서 비밀번호(화면에 보이지 않습니다. 저장하지 않습니다): ")
    if not os.environ["CERT_PW"]:
        print(">> 비밀번호가 없어 실행하지 않았습니다."); return
    print(f">> 대상 {names}  조회월 {ym or '최신'}  보험 {selected}")
    print(">> 순서: 연금 → 건강 → 고용·산재. 인증 실패 시 재입력 없이 중단합니다.")
    # 연금을 맨 앞: 인증서 처리가 필요한 단계라 먼저 끝낸다(자동 실패 시 여기서만 사람이 개입).
    summary = []          # (보험명, 성공목록, 실패목록)
    elapsed = {}          # 보험명 → 소요(초)
    comwel_detail = {}    # 회사 → {'고용': bool, '산재': bool}
    t_all = time.time()
    print(f">> 시작 {time.strftime('%H:%M:%S')}")
    if "nps" in selected:
        print(banner("연금 EDI (자동)"))
        try:
            import edi_nps
            _t = time.time()
            done, fail = edi_nps.run(names, ym) or ([], [])
            elapsed["연금"] = time.time() - _t
            summary.append(("연금", done, fail))
        except Exception as e:
            print(">> 연금 EDI 오류:", str(e)[:120]); summary.append(("연금", [], list(names)))
    # ⚠️ _login_blocked()를 조건식 뒤에 두면 파이썬 단축평가 때문에 해당 보험을 선택하지 않았을 때
    #    호출조차 안 된다 → 연금만 켜고 비번을 틀리면 '재실행하지 마세요(인증서 잠김)' 경고가
    #    한 번도 안 나온다. 선택 여부와 무관하게 먼저 1회 평가한다.
    blocked = _login_blocked()
    if "health" in selected and not blocked:
        print(banner("건강 EDI (자동)"))
        try:
            import edi_health
            _t = time.time()
            done, fail = edi_health.run(names, ym) or ([], [])
            elapsed["건강"] = time.time() - _t
            summary.append(("건강", done, fail))
        except Exception as e:
            print(">> 건강 EDI 오류:", str(e)[:120]); summary.append(("건강", [], list(names)))
    blocked = blocked or _login_blocked()
    if "comwel" in selected and not blocked:
        print(banner("고용·산재 EDI (자동)"))
        try:
            import edi_comwel
            _t = time.time()
            done, fail = edi_comwel.run(names, ym or "", detail=comwel_detail) or ([], [])
            elapsed["고용·산재"] = time.time() - _t
            summary.append(("고용·산재", done, fail))
        except Exception as e:
            print(">> 고용·산재 EDI 오류:", str(e)[:120]); summary.append(("고용·산재", [], list(names)))

    # ── 최종 요약 ──
    print(banner("결과 요약"))
    total_fail = 0
    for label, done, fail in summary:
        n = len(done) + len(fail)
        mark = "✅" if not fail else "❌"
        line = f"{mark} {label}: {len(done)}/{n} 성공"
        if fail:
            line += f"  — 실패: {', '.join(fail)}"; total_fail += len(fail)
        if label in elapsed:
            line += f"   ({_mmss(elapsed[label])})"
        print(line)

    # ── 수임처 × 보험 체크표 ──
    # 보험별 건수만 보면 '어느 회사의 어느 보험이 빠졌는지'를 눈으로 세어야 한다.
    # 수임처가 늘수록 그게 불가능해지므로 표로 보여준다.
    _print_matrix(names, selected, summary, comwel_detail)
    # 선택하지 않아 '실행조차 안 한' 보험을 명시한다.
    # 이게 없으면 고용·산재를 끈 실행에서 '모두 성공'만 보이고, 폴더에 그 파일이 없다는 걸 놓친다.
    ALL = [("nps", "연금"), ("health", "건강"), ("comwel", "고용·산재")]
    skipped = [ko for k, ko in ALL if k not in selected]
    if skipped:
        print(f"⏭  실행 안 함: {', '.join(skipped)}  ← 이 보험 파일은 폴더에 없습니다")

    import os, edi_util
    save = os.environ.get("EDI_SAVE_DIR") or edi_util.DEF_SAVE
    print(f">> 저장 폴더: {os.path.join(save, ym) if ym else save}")

    if total_fail:
        print(f"\n>> 전체 완료 (실패 {total_fail}건 — 위 ❌ 확인)")
    elif skipped:
        print(f"\n>> 선택한 보험만 완료 (미실행 {len(skipped)}종 — 위 ⏭ 확인)")
    else:
        print("\n>> 전체 완료 (모두 성공)")
    print(f"RESULT_FAIL={total_fail}")
    # GUI가 수임처 입력칸 각 줄에 성공여부를 그리기 위한 머신리더블 출력
    _res = {ko: (set(d), set(f)) for ko, d, f in summary}
    for n in names:
        cells = []
        for ko, key in (("연금", "nps"), ("건강", "health"), ("고용", "comwel"), ("산재", "comwel")):
            if key not in selected:
                cells.append("-")
            elif key == "comwel":
                d = comwel_detail.get(n)
                if d is None:
                    cells.append("O" if n in _res.get("고용·산재", (set(), set()))[0] else "X")
                else:
                    v = d.get(ko)
                    cells.append("-" if v is None else ("O" if v else "X"))
            else:
                lab = {"nps": "연금", "health": "건강"}[key]
                dn, fl = _res.get(lab, (set(), set()))
                cells.append("O" if n in dn else ("X" if n in fl else "-"))
        print("RESULT_ROW=" + n + "|" + "|".join(cells))

    print(f">> 총 소요 {_mmss(time.time() - t_all)}  (종료 {time.strftime('%H:%M:%S')})")
    print(f"RESULT_SKIP={len(skipped)}")  # GUI 배너 최종판정용(머신리더블 — 로그색칠과 분리)


if __name__ == "__main__":
    main()
