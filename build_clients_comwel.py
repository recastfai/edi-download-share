# build_clients_comwel.py — 건강 고지서(사업장고지내역서(건강)) xlsx에서
#   (정식회사명, 사업장관리번호=comwel 관리번호)를 추출해 clients_comwel.txt 자동생성.
#   건강 사업장관리번호 = comwel 관리번호 동일(검증됨). → comwel 사업자번호 손입력 불필요.
#   사용: python build_clients_comwel.py [--dir <폴더>]          (미리보기 dry-run)
#         python build_clients_comwel.py [--dir <폴더>] --write   (백업 후 병합 적용)
#   다운로드 폴더 출처 우선순위: --dir > EDI_SAVE_DIR > gui_config.json(save) > 기본.
#   월별 하위폴더까지 재귀 스캔. ⚠️ '사업장관리번호' 컬럼만 판독(개인정보 미판독).
import sys, os, glob, json
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass
import edi_util

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "clients_comwel.txt")
GUI_CONFIG = os.path.join(ROOT, "gui_config.json")


def save_dir():
    """다운로드 폴더 결정: --dir > EDI_SAVE_DIR > gui_config.json save > 기본."""
    args = sys.argv[1:]
    if "--dir" in args:
        i = args.index("--dir")
        if i + 1 < len(args): return args[i + 1]
    if os.environ.get("EDI_SAVE_DIR"):
        return os.environ["EDI_SAVE_DIR"]
    try:
        with open(GUI_CONFIG, encoding="utf-8") as f:
            s = json.load(f).get("save")
            if s: return s
    except Exception: pass
    return edi_util.DEF_SAVE


def load_existing(path):
    m = {}
    try:
        for line in open(path, encoding="utf-8"):
            s = line.strip()
            if s and not s.startswith("#") and "=" in s:
                k, v = s.split("=", 1)
                m[k.strip()] = v.strip()
    except FileNotFoundError: pass
    return m


def main():
    write = "--write" in sys.argv
    base = save_dir()
    # 월별 하위폴더까지 재귀 스캔
    files = sorted(glob.glob(os.path.join(base, "**", "*사업장고지내역서(건강)*.xls*"), recursive=True))
    print(f">> 건강 고지서 {len(files)}건 스캔 ({base}, 하위폴더 포함)")
    found = {}
    for f in files:
        name = os.path.basename(f).split("_사업장고지내역서")[0].strip()
        mgmt = edi_util.extract_mgmt(f)
        if mgmt:
            found[name] = mgmt; print(f"   ✔ {name} = {mgmt}")
        else:
            print(f"   ⚠️ {name}: 사업장관리번호 추출 실패")
    if not found:
        print(">> 추출된 매핑 없음. 건강 고지서를 먼저 다운로드하세요."); return

    existing = load_existing(OUT)
    merged = dict(existing); merged.update(found)  # 건강 고지서 정식명이 우선/추가
    print(f"\n>> 기존 {len(existing)}건 + 신규/갱신 {len(found)}건 → 병합 {len(merged)}건")
    if not write:
        print(">> [미리보기] 병합 결과:")
        for k, v in merged.items(): print(f"     {k}={v}")
        print(">> 적용하려면: python build_clients_comwel.py --write")
        return

    # 백업 후 쓰기
    if os.path.exists(OUT):
        bak = OUT + ".bak"
        with open(OUT, encoding="utf-8") as a, open(bak, "w", encoding="utf-8") as b:
            b.write(a.read())
        print(f">> 기존 파일 백업: {bak}")
    with open(OUT, "w", encoding="utf-8") as f:
        f.write("# 고용·산재(comwel) 수임처 매핑 — 회사명=관리번호/사업자번호\n")
        f.write("# build_clients_comwel.py로 건강 고지서에서 자동생성(정식명=사업장관리번호).\n")
        for k, v in merged.items(): f.write(f"{k}={v}\n")
    print(f">> ✅ {OUT} 작성 ({len(merged)}건). 중복(별칭+정식명)은 수동 정리.")


if __name__ == "__main__":
    main()
