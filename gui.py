import os, sys, json, subprocess, threading, queue, time, re
# 공단 엔진이 불러오는 pywinauto는 COM을 MTA로 초기화한다. MTA에서는 Windows 파일·폴더 선택 창이
# 뜨지 않고 GUI가 '응답 없음'이 된다(찾기·인증서 선택). GUI는 화면 조작을 안 하므로 먼저 STA로 고정한다.
sys.coinit_flags = 2  # COINIT_APARTMENTTHREADED
from pathlib import Path
import uuid
import tkinter as tk
from tkinter import scrolledtext, filedialog, messagebox, ttk
from tkinter import font as tkfont
import tkinter.messagebox
from certificate_check import MESSAGES as CERTIFICATE_MESSAGES
from edi_util import DEF_SAVE, cloud_folder

APP_ROOT = Path(__file__).resolve().parent
CONFIG_PATH = str(APP_ROOT / 'gui_config.json')  # 설정 영속(비번 제외 — 보안)
LOG_PATH = str(APP_ROOT / 'log.txt')             # 실행 로그(누적). 비번은 env로만 넘겨 기록되지 않음


# 수임처 줄 오른쪽에 그릴 보험 4종과 색
ST_LABELS = ("연금", "건강", "고용", "산재")
ST_COLORS = {"O": "#22aa55",   # 받음
             "X": "#ff4444",   # 실패
             "?": "#aa7700",   # 진행 중 또는 결과 미확인
             "N": "#3b6fb6",   # 고용·산재 조회 제외 등록 회사(미가입 또는 수임대리 불필요, 공단 사업장 없음) — 정상
             "-": "#bbbbbb"}   # 선택 안 함
ST_TEXT = {"N": "미"}   # 칸에 보이는 글자(내부 값과 다를 때만)
MODES = {'download_compare': '다운로드+비교', 'download': '다운로드만', 'compare': '비교만'}
REASONS = {
    'missing_baseline': '전월 원본 없음: 해당 회사 전월 자료 확인',
    'missing_or_invalid_original': '당월 원본 누락/검증 실패: 원본 자료 확인',
    'partial_completion': '일부 작업 보류/실패: 회사별 결과 확인',
    'cancelled': '사용자 중지: 완료한 자료 확인 후 재시도 계획 선택',
    'authentication_failed': '인증 실패: 원인 확인 후 재시도',
    'certificate_check_failed': '인증서 준비 확인 필요',
    'storage_busy': '저장 폴더 사용 중: 기존 작업 종료 확인',
    'missing_password': '인증서 비밀번호 미입력',
    'unwritable_directory': '저장 폴더에 쓸 수 없음: 폴더·권한·NAS 연결 확인',
    'existing_originals': '이미 받은 파일이 있어 멈춤: 받을 회사·보험만 체크하거나 새 저장 폴더를 고르세요',
    'download_step_mismatch': '수집 단계 기록 불일치: 실행 로그를 Claude에게 보여 주고 확인',
    'cleanup_failed': '브라우저 정리 실패: 실행 로그를 Claude에게 보여 주고 확인',
    'status_write_failed': '실행 기록 저장 실패: 저장 폴더 확인',
    'original_changed': '원본 변경 감지: 실행 로그를 Claude에게 보여 주고 확인',
    'site_failed': '사이트 처리 실패: 실행 로그 확인',
}


COMWEL_LABELS = ("고용", "산재")
AREA_LABELS = {'nps': '연금', 'health': '건강', 'comwel': '고용·산재', 'compare': '비교표'}
SITE_FAILURE = '사이트 처리 중단(이후 회사는 시도 안 함) → 실행 로그 확인 후 다시 실행'
# 조치 필요 항목의 사유 코드 → 화면 문장(다음 행동까지). 원문 대신 고정 문장만 보여준다.
ACTION_TEXT = {
    'company_not_selected': '위임사업장 목록에서 상호를 못 찾음 → 상호 표기(공백·법인표기)와 사무대행 위임 여부 확인',
    'company_switch_unconfirmed': '사업장 전환 확인 실패(다른 회사 자료 방지로 중단) → 실행 로그를 Claude에게 보여 주고 확인',
    'notice_not_issued': '그 달 통보서·고지서가 목록에 없음(이 회사만 건너뜀) → 공단 화면에서 직접 확인',
    'no_subscribers': '가입자 0명으로 나옴(이 회사만 건너뜀) → 공단 화면에서 직접 확인',
    'management_number_conflict': 'clients_comwel.txt의 번호와 건강보험 고지서의 사업장관리번호가 다름(이 회사만 멈춤) → 맞는 번호로 고치기. 적은 번호가 맞으면 그 줄 끝에 「확인」 붙이기',
    'popup_blocked': '제출·신고·삭제를 묻는 팝업이 떠서 멈춤(누르지 않음) → 공단 사이트에 직접 들어가 확인',
    'not_enrolled_unverified': '근로복지공단에 사업장 없음 → ① 관리번호 확인 ② 수임대리(위임) 등록 확인 '
                               '③ 미가입이거나 수임대리가 필요 없는 회사(직접 확인)면 comwel_not_enrolled.txt에 등록',
    'management_number_missing': '고용·산재 관리번호 없음 → 건강을 함께 받거나 clients_comwel.txt에 관리번호 추가',
    'declared_unenrolled_but_received': '조회 제외 등록 회사인데 자료가 받아짐 → comwel_not_enrolled.txt에서 삭제',
    'missing_or_invalid_original': '원본 누락·검증 실패 → 해당 자료 다시 받기',
    'unclassified_download_failure': SITE_FAILURE,
    'missing_baseline': '전월 원본 없음 → 전월 자료를 받은 뒤 "비교만" 실행',
    'no_comparable_insurance': '비교할 보험 없음(선택한 보험이 모두 조회 제외 등록)',
    'incomplete_comparison': '비교표 일부 보험 생성 실패 → 실행 로그를 Claude에게 보여 주고 확인',
    'authentication_failed': '인증 실패 → 비밀번호·인증서 확인(자동 재시도 안 함)',
    'cancelled': '사용자 중지 → 남은 자료 다시 받기',
    'comwel_registry_unreadable': '조회 제외 등록부를 읽지 못함(UTF-8·파일 잠금 확인) → 이번 실행은 모두 실패로 표시',
    'invalid_baseline': '전월 파일 확인 실패 → 전월 자료 확인 후 "비교만" 실행',
    'comparison_publish_failed': '비교표 저장 실패 → 실행 로그를 Claude에게 보여 주고 확인',
    'invalidated': '원본 변경 감지로 비교표 무효 → 실행 로그를 Claude에게 보여 주고 확인',
    'original_changed': '원본 변경 감지 → 실행 로그를 Claude에게 보여 주고 확인',
    'cleanup_timeout': '브라우저 정리 실패 → 실행 로그를 Claude에게 보여 주고 확인',
    'cleanup_failed': '브라우저 정리 실패 → 실행 로그를 Claude에게 보여 주고 확인',
    'permission_denied': '파일 접근 권한 없음 → 저장 폴더·열린 엑셀 파일 확인',
}
for _code in ('original_total_mismatch', 'duplicate_original_key', 'invalid_original_amount',
              'invalid_original_structure', 'original_context_mismatch', 'parse_error',
              'xlsx_limit_exceeded', 'invalid_xlsx_package'):
    ACTION_TEXT[_code] = '원본 내용 검증 실패 → 다시 받기, 반복되면 실행 로그를 Claude에게 보여 주고 확인'
for _code in ('deferred', 'skipped', 'blocked', 'failed', 'unpublished'):
    ACTION_TEXT.setdefault(_code, '비교 보류·실패 → 위 원본 사유 확인 후 "비교만" 실행')
for _code in ('session_expired', 'authentication_required', 'site_structure_changed', 'browser_closed',
              'site_timeout', 'unexpected_site_error', 'site_disabled', 'site_unavailable'):
    ACTION_TEXT[_code] = SITE_FAILURE
DETAIL_TEXT = {'no_result': '검색결과 0건', 'no_exact_match': '정확히 같은 상호 없음',
               'mapping': '관리번호 출처 clients_comwel.txt', 'health_notice': '관리번호 출처 건강 고지서'}


def action_lines(report):
    """실행기록의 조치 필요 항목·고용·산재 조회 제외를 화면/로그용 문장으로."""
    lines = []
    items = report.get('action_items') if isinstance(report.get('action_items'), list) else []
    for item in items:
        if not isinstance(item, dict):
            continue
        reason = str(item.get('reason', ''))
        details = [DETAIL_TEXT[code] for code in item.get('details', []) if code in DETAIL_TEXT]
        months = '·'.join(str(month) for month in item.get('months', []))
        lines.append(f"✗ {item.get('company', '?')} · {AREA_LABELS.get(item.get('area'), item.get('area', '?'))}"
                     f"{' · ' + months if months else ''} · {ACTION_TEXT.get(reason, reason + ' → 실행 로그 확인')}"
                     + (f" ({', '.join(details)})" if details else ''))
    unenrolled = report.get('unenrolled_excluded') if isinstance(report.get('unenrolled_excluded'), list) else []
    checked = report.get('declared_unenrolled_checked') if isinstance(report.get('declared_unenrolled_checked'), dict) else {}
    if unenrolled:
        lines.append('해당 없음(고용·산재 조회 제외 등록, 정상): ' + ', '.join(
            f"{name}(확인 {checked[name]})" if checked.get(name) else str(name) for name in unenrolled))
    return lines


def workflow_reason(report):
    reason = report.get('reason', '')
    if reason == 'certificate_check_failed':
        code = report.get('certificate_status')
        if isinstance(code, str):
            return CERTIFICATE_MESSAGES.get(code, REASONS[reason])
        return REASONS[reason]
    return REASONS.get(reason, reason) if isinstance(reason, str) else '실행 기록 확인 필요'


class NumberedText(tk.Frame):
    """왼쪽에 줄번호, 오른쪽에 보험별 성공여부를 그리는 멀티라인 입력칸."""
    def __init__(self, master, height=9, initial="", on_change=None):
        super().__init__(master, bd=1, relief="solid")
        self.on_change = on_change
        self.excluded = set()
        self._locked = False
        self._redraw_after = None
        self.status = {}      # 회사명 → ['O','X','-','-'] (연금·건강·고용·산재)
        bar = tk.Frame(self)
        bar.pack(side='top', fill='x')
        self.count = tk.Label(bar, anchor='w', text='등록 0개사 · 선택 0개사')
        self.count.pack(side='left', padx=4)
        self.select_buttons = []
        for label, selected in (('전체 선택', True), ('선택 해제', False)):
            button = ttk.Button(bar, text=label, command=lambda value=selected: self.select_all(value))
            button.pack(side='right', padx=2)
            self.select_buttons.append(button)
        self.full_name = tk.StringVar()
        detail = tk.Frame(self)
        detail.pack(side='bottom', fill='x')
        ttk.Button(detail, text='상호 보기', command=self.show_company).pack(side='right')
        tk.Entry(detail, textvariable=self.full_name, state='readonly', relief='flat',
                 exportselection=False).pack(side='left', fill='x', expand=True)
        xsb = tk.Scrollbar(self, orient='horizontal')
        xsb.pack(side='bottom', fill='x')
        self.ln = tk.Canvas(self, width=64, height=1, bg="#f0f0f0", highlightthickness=0)
        self.ln.pack(side="left", fill="y")
        ysb = tk.Scrollbar(self); ysb.pack(side="right", fill="y")
        self.status_font = tkfont.Font(self, family="", size=8, weight="bold")
        self.status_width = max(self.status_font.measure(label + value)
                                for label in ST_LABELS for value in ST_COLORS) + 12
        self.st = tk.Canvas(self, width=self.status_width * 4, height=1, bg="#fafafa", highlightthickness=0)
        self.st.pack(side="right", fill="y")
        self.text = tk.Text(self, height=height, width=1, wrap="none", bd=0,
                            font=("", 10), yscrollcommand=lambda *args: self._yview_changed(ysb, *args),
                            xscrollcommand=xsb.set, undo=True, exportselection=False)
        self.text.pack(side="left", fill="both", expand=True)
        ysb.config(command=self._on_scroll)
        xsb.config(command=self.text.xview)
        self.ln.bind('<Button-1>', self._toggle_row)
        self.ln.bind('<MouseWheel>', self._wheel)
        self.st.bind('<MouseWheel>', self._wheel)
        self.text.bind('<<Modified>>', self._modified)
        self.text.bind('<Motion>', self._inspect_row)
        if initial:
            self.text.insert("1.0", initial)
        for ev in ("<KeyRelease>", "<MouseWheel>", "<Button-1>", "<Configure>", "<Return>"):
            self.text.bind(ev, lambda e: self._schedule_redraw(), add='+')
        self._changed()

    def _on_scroll(self, *a):
        self.text.yview(*a); self._schedule_redraw()

    def _yview_changed(self, scrollbar, *args):
        scrollbar.set(*args)
        self._schedule_redraw()

    def _wheel(self, event):
        self.text.yview_scroll(-int(event.delta / 120), 'units')
        self._schedule_redraw()
        return 'break'

    def _schedule_redraw(self):
        if self._redraw_after is None:
            self._redraw_after = self.after_idle(self._redraw)

    def _modified(self, event=None):
        if self.text.edit_modified():
            self.text.edit_modified(False)
            self._changed()

    def _changed(self):
        names = self.lines()
        self.excluded.intersection_update(names)
        self.count.config(text=f'등록 {len(names)}개사 · 선택 {len(self.selected_lines())}개사')
        self._schedule_redraw()
        if self.on_change:
            self.on_change()

    def _inspect_row(self, event):
        row = self.text.index(f'@0,{event.y}').split('.')[0]
        self.full_name.set(self.text.get(f'{row}.0', f'{row}.end').strip())

    def _toggle_row(self, event):
        if self._locked:
            return
        self._inspect_row(event)
        name = self.full_name.get()
        if name:
            if name in self.excluded:
                self.excluded.remove(name)
            else:
                self.excluded.add(name)
            self._changed()

    def show_company(self):
        name = self.full_name.get()
        if not name:
            row = self.text.index('insert').split('.')[0]
            name = self.text.get(f'{row}.0', f'{row}.end').strip()
        if name:
            messagebox.showinfo('수임처 정식 상호', name, parent=self.winfo_toplevel())

    def select_all(self, selected=True):
        if not self._locked:
            self.excluded = set() if selected else set(self.lines())
            self._changed()

    def set_selected(self, names):
        if not self._locked:
            self.excluded = set(self.lines()) - set(names)
            self._changed()

    def selected_lines(self):
        return [name for name in self.lines() if name not in self.excluded]

    def set_locked(self, locked):
        self._locked = locked
        self.text.config(state='disabled' if locked else 'normal')
        for button in self.select_buttons:
            button.config(state='disabled' if locked else 'normal')

    def _redraw(self):
        if self._redraw_after is not None:
            self.after_cancel(self._redraw_after)
            self._redraw_after = None
        width = max(self.status_font.measure(label + ST_TEXT.get(value, value))
                    for label in ST_LABELS for value in ST_COLORS) + 12
        if width != self.status_width:
            self.status_width = width
            self.st.config(width=width * 4)
        self.ln.delete("all"); self.st.delete("all")
        i = self.text.index("@0,0")
        while True:
            d = self.text.dlineinfo(i)
            if d is None:
                break
            no = i.split(".")[0]
            self.ln.create_text(60, d[1], anchor="ne", text=no,
                                fill="#999", font=("Consolas", 9))
            # 그 줄의 회사명에 해당하는 실행 결과를 오른쪽에 표시
            name = self.text.get(f"{no}.0", f"{no}.end").strip()
            if name:
                self.ln.create_text(15, d[1], anchor='nw',
                                    text='☐' if name in self.excluded else '☑', fill='#333', font=('', 10))
            cells = self.status.get(name, ['?'] * 4) if name and name not in self.excluded else None
            if cells:
                for k, v in enumerate(cells[:4]):
                    self.st.create_text(6 + k * self.status_width, d[1], anchor="nw",
                                        text=f"{ST_LABELS[k]}{ST_TEXT.get(v, v)}",
                                        fill=ST_COLORS.get(v, "#bbbbbb"),
                                        font=self.status_font)
            i = self.text.index(f"{i}+1line")

    def set_status(self, name, cells):
        """실행 결과 1행 반영(회사명 → 보험 4종)."""
        self.status[name] = list(cells); self._redraw()

    def clear_status(self):
        self.status = {}; self._redraw()

    def lines(self):
        return [x.strip() for x in self.text.get("1.0", "end").splitlines() if x.strip()]

    def set_text(self, s):
        self.text.delete("1.0", "end"); self.text.insert("1.0", s)
        self.text.edit_modified(False)
        self._changed()


class App:
    def __init__(self, root):
        self.root = root
        self._loading = True
        self._syncing_mode = False
        self._stop_requested = False
        self._plan = None
        self._request_key = None
        self._inputs = []
        root.title("4대보험 EDI")
        h = max(620, min(860, root.winfo_screenheight() - 60))
        root.geometry(f"800x{h}")
        root.minsize(640, 600)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1, minsize=145)

        heading = tk.Frame(root)
        heading.grid(row=0, column=0, sticky='ew', padx=10, pady=(6, 2))
        tk.Label(heading, text="수임처 명단 · 이번 실행 선택", font=("", 10, "bold")).pack(side='left')
        tk.Label(heading, text="받은 파일", font=("", 10, "bold")).pack(side='right')
        self.agency = NumberedText(root, height=9, on_change=self._input_changed)
        self.agency.grid(row=1, column=0, sticky="nsew", padx=10)

        opt = tk.Frame(root)
        opt.grid(row=2, column=0, sticky="ew", padx=10, pady=3)
        opt.columnconfigure(1, weight=1)
        self.run_mode = tk.StringVar(value="download_compare")
        self.chain = tk.BooleanVar(value=True)
        mode_bar = tk.Frame(opt)
        mode_bar.grid(row=0, column=0, columnspan=3, sticky="w")
        self.mode_buttons = []
        for key, label in MODES.items():
            button = ttk.Radiobutton(mode_bar, text=label, value=key, variable=self.run_mode)
            button.pack(side="left", padx=(0, 12))
            self.mode_buttons.append(button)
        self._inputs.extend(self.mode_buttons)

        tk.Label(opt, text="시작월 (YYYYMM)").grid(row=1, column=0, sticky="w")
        self.ym_var = tk.StringVar(value=time.strftime("%Y%m"))
        self.end_ym_var = tk.StringVar(value=time.strftime("%Y%m"))
        self.save_var = tk.StringVar(value=DEF_SAVE)
        self.ym = tk.Entry(opt, width=12, textvariable=self.ym_var)
        self.ym.grid(row=1, column=1, sticky="w", padx=4)
        period = tk.Frame(opt)
        period.grid(row=1, column=2, sticky="w")
        tk.Label(period, text="종료월").pack(side="left")
        self.end_ym = tk.Entry(period, width=8, textvariable=self.end_ym_var)
        self.end_ym.pack(side="left")
        tk.Label(opt, text="저장 폴더").grid(row=2, column=0, sticky="w", pady=3)
        self.save = tk.Entry(opt, textvariable=self.save_var)
        self.save.grid(row=2, column=1, sticky="we", padx=4)
        self.pick_button = ttk.Button(opt, text="찾기", command=self.pick_save, width=7)
        self.pick_button.grid(row=2, column=2, sticky="w")

        mfrm = tk.Frame(opt)
        mfrm.grid(row=3, column=0, columnspan=3, sticky="ew")
        self.nps = tk.BooleanVar(value=True)
        self.health = tk.BooleanVar(value=True)
        self.comwel = tk.BooleanVar(value=True)
        self.insurance_buttons = []
        for label, variable in (("연금", self.nps), ("건강", self.health), ("고용·산재", self.comwel)):
            button = tk.Checkbutton(mfrm, text=label, variable=variable)
            button.pack(side="left")
            self.insurance_buttons.append(button)
        tk.Label(mfrm, text="비밀번호").pack(side="left", padx=(8, 0))
        self.pw = tk.Entry(mfrm, show="*", width=12)
        self.pw.pack(side="left", fill="x", expand=True)
        self.show_pw = tk.BooleanVar(value=False)
        self.show_pw_button = tk.Checkbutton(mfrm, text="표시", variable=self.show_pw,
                                             command=lambda: self.pw.config(show="" if self.show_pw.get() else "*"))
        self.show_pw_button.pack(side="left")
        self._inputs.extend([self.ym, self.end_ym, self.save, self.pick_button, self.pw,
                             self.show_pw_button, *self.insurance_buttons])
        try:
            import edi_comwel as _cw
            _cw_ok = bool(getattr(_cw, "COMWEL_ENABLED", True))
        except Exception:
            _cw_ok = False
        self._comwel_locked = not _cw_ok
        if not _cw_ok:
            self.comwel.set(False)
            self.insurance_buttons[-1].config(state="disabled", text="고용·산재 (잠김)")

        self.plan_text = scrolledtext.ScrolledText(root, height=3, wrap="word", state="disabled",
                                                   font=("", 9), relief="flat", bg="#f3f4f4")
        self.plan_text.grid(row=3, column=0, sticky="ew", padx=10, pady=3)
        actions = tk.Frame(root)
        actions.grid(row=4, column=0, sticky="ew", padx=10, pady=3)
        self.btn = tk.Button(actions, text="실행", command=self.start, bg="#22834b", fg="white",
                             font=("", 11, "bold"))
        self.btn.pack(side="left", fill="x", expand=True)
        self.btn2 = self.btn  # Compatibility alias; one visible execution button.
        self.stop_btn = ttk.Button(actions, text="중지", command=self.request_stop, state="disabled", width=8)
        self.stop_btn.pack(side="left", padx=6)
        self.folder_button = ttk.Button(actions, text="결과 폴더", command=self.open_result_folder)
        self.folder_button.pack(side="left")
        self.auth_button = ttk.Button(actions, text="인증 설정", command=self.configure_auth)
        self.auth_button.pack(side="left", padx=(6, 0))
        self._inputs.append(self.auth_button)

        self.status = tk.Label(root, text="대기 · 미실행", font=("", 11, "bold"), fg="#888",
                               anchor="w", justify="left", wraplength=620, height=3)
        self.status.grid(row=5, column=0, sticky="ew", padx=10)
        self.last_label = tk.Label(root, text="마지막 실행 없음", anchor="w", justify='left',
                                   wraplength=620, height=2, font=("", 9), fg="#555")
        self.last_label.grid(row=6, column=0, sticky="ew", padx=10)
        self.log_open = tk.BooleanVar(value=False)
        ttk.Checkbutton(root, text="실행 로그", variable=self.log_open, command=self.toggle_log).grid(
            row=7, column=0, sticky="w", padx=10, pady=3)
        self.log = scrolledtext.ScrolledText(root, height=4, state="disabled",
                                             bg="#111", fg="#888", font=("Consolas", 9))
        self.log.grid(row=8, column=0, sticky="nsew", padx=10, pady=(0, 6))
        self.log.grid_remove()
        for tag, color in (("err", "#ff5555"), ("ok", "#44dd77"), ("warn", "#ffaa33"), ("dim", "#888")):
            self.log.tag_config(tag, foreground=color)

        self.err_count = 0
        self.result_ok = 0
        self.result_skip = 0
        self.last_run = None
        self.result_fail = None
        self.ok_names = []
        self.compare_result = None
        self.process_exit_code = None
        self.result_rows = {}
        self.result_invalid = False
        self._active_names = ()
        self._workflow_job = None
        self._workflow_result = None
        self._workflow_invalid = False
        self._workflow_run_id = None
        self._stop_file = None
        self._closing = False
        self.mode = ""
        self.running = False
        self.stage = ""
        self.q = queue.Queue()
        self.load_config()
        self._loading = False
        for variable in (self.ym_var, self.end_ym_var, self.save_var, self.nps, self.health, self.comwel):
            variable.trace_add("write", self._input_changed)
        self.run_mode.trace_add("write", self._mode_changed)
        self.chain.trace_add("write", self._chain_changed)
        self._input_changed()
        root.bind("<Configure>", self._resize, add="+")
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self.drain)

    def _resize(self, event):
        if event.widget is self.root:
            self.status.config(wraplength=max(200, event.width - 24))
            self.last_label.config(wraplength=max(200, event.width - 24))

    def toggle_log(self):
        if self.log_open.get():
            self.log.grid()
        else:
            self.log.grid_remove()

    def _set_inputs_locked(self, locked):
        self.agency.set_locked(locked)
        for widget in self._inputs:
            widget.config(state='disabled' if locked else 'normal')
        if self._comwel_locked:
            self.insurance_buttons[-1].config(state='disabled')
        if not locked and self.run_mode.get() == 'compare':
            self.pw.config(state='disabled')
            self.show_pw_button.config(state='disabled')

    def _mode_changed(self, *args):
        if self._syncing_mode:
            return
        self._syncing_mode = True
        try:
            if self.run_mode.get() not in MODES:
                self.run_mode.set('download_compare')
            self.chain.set(self.run_mode.get() != 'download')
        finally:
            self._syncing_mode = False
        if not self.running:
            self._set_inputs_locked(False)
        self._input_changed()

    def _chain_changed(self, *args):
        if not self._syncing_mode:
            self.run_mode.set('download_compare' if self.chain.get() else 'download')

    def _input_changed(self, *args):
        if self._loading or self.running:
            return
        key = (tuple(self.agency.lines()), tuple(self.agency.selected_lines()), self.ym.get(),
               self.end_ym.get(), self.save.get(), self.run_mode.get(),
               self.nps.get(), self.health.get(), self.comwel.get())
        if key == self._request_key:
            return
        self._request_key = key
        self.agency.clear_status()
        self._plan = None
        self.status.config(text='대기 · 현재 선택은 미실행', fg='#666')
        self._show_last_run()
        self._refresh_plan()

    def _show_last_run(self):
        lr = self.last_run
        if isinstance(lr, dict):
            outcome = lr.get('state') or str(lr.get('result', '?')).split(' · ')[0]
            self.last_label.config(text=f"마지막 실행 {lr.get('at', '?')} · {lr.get('ym', '?')} · {outcome}")

    def open_result_folder(self):
        path = self.last_run.get('directory') if isinstance(self.last_run, dict) else None
        if path:
            self._open(path)
        else:
            messagebox.showinfo('결과 폴더', '확인된 실행 결과가 없습니다.', parent=self.root)

    def _set_plan_text(self, lines):
        self.plan_text.config(state='normal')
        self.plan_text.delete('1.0', 'end')
        self.plan_text.insert('1.0', '\n'.join(lines))
        self.plan_text.config(state='disabled')

    def _show_plan(self, job, plan):
        pairs = plan.get('comparison_pairs', [])
        pair_text = ', '.join(f"{pair['previous']}→{pair['current']}" for pair in pairs)
        mode = 'compare' if job.compare_only else 'download_compare' if job.compare else 'download'
        lines = [f"{MODES[mode]} · {len(job.companies)}개사 · {job.months[0]}~{job.months[-1]} · {', '.join(job.kinds)}",
                 f"원본 {plan.get('expected_originals', job.expected)}개 · 비교 {plan.get('expected_comparisons', 0)}개"
                 + (f" · {pair_text}" if pair_text else ''),
                 f"저장 폴더: {job.directory}"]
        missing = plan.get('missing_baselines', [])
        if missing:
            details = {}
            for item in missing:
                details.setdefault((item['company'], item['month']), []).append(item['kind'])
            lines.insert(0, f'전월 원본 부족 · {len({c for c, m in details})}개사 비교 보류 예정 (당월 다운로드 가능)')
            lines.extend(f"비교 보류: {company} / {month} / {', '.join(kinds)}"
                         for (company, month), kinds in details.items())
        existing = plan.get('existing_originals', [])
        if existing and not job.compare_only:
            lines.insert(0, f'기존 당월/요청 원본 {len(existing)}개 · 이미 받은 파일이 있어 멈춤, 받을 회사·보험만 체크하거나 새 저장 폴더')
            lines.extend(str(path) for path in existing)
        self._set_plan_text(lines)

    def _refresh_plan(self, job=None):
        was_locked = self.agency._locked
        self._set_inputs_locked(True)
        try:
            import workflow
            if job is None:
                job = workflow.make_job(self.agency.selected_lines(), self.ym.get().strip(),
                                        self.end_ym.get().strip(), self.save.get().strip(),
                                        [site for site in ('nps', 'health', 'comwel') if getattr(self, site).get()],
                                        compare=self.run_mode.get() != 'download',
                                        compare_only=self.run_mode.get() == 'compare')
            planner = getattr(workflow, 'plan_job', None)
            if planner is None:
                self._set_plan_text([f'{MODES[self.run_mode.get()]} · {len(job.companies)}개사 · '
                                     f'{job.months[0]}~{job.months[-1]}',
                                     f'저장 폴더: {job.directory}', '전월 계획 API 연결 대기'])
                return None
            plan = planner(job)
            self._show_plan(job, plan)
            self._plan = plan
            return plan
        except (ValueError, OSError) as exc:
            self._set_plan_text([f'실행 계획: {exc}'])
            return None
        finally:
            if not was_locked:
                self._set_inputs_locked(False)

    @staticmethod
    def _open(path):
        """폴더·파일 열기. 없으면 조용히 무시하지 말고 알린다."""
        try:
            if os.path.exists(path): os.startfile(path)
            else: tk.messagebox.showinfo("없음", f"아직 없습니다:\n{path}")
        except Exception as e:
            print("열기 실패:", e)

    def pick_save(self):
        d = filedialog.askdirectory(title="다운로드 폴더 선택")
        if d:
            self.save.delete(0, "end"); self.save.insert(0, d.replace("/", "\\"))

    def save_config(self):
        """설정 영속(비번·조회월 제외). 조회월 기본값은 실행 시점의 이번 달."""
        c = {"agency": self.agency.lines(),
             "schema": 2, "selected_companies": self.agency.selected_lines(),
             "mode": self.run_mode.get(),
             "save": self.save.get().strip(),
             "nps": self.nps.get(), "health": self.health.get(),
             "comwel": self.comwel.get(),
             "chain": self.chain.get(),
             "last_run": getattr(self, "last_run", None)}
        target = Path(CONFIG_PATH)
        temporary = target.with_name('.gui-' + uuid.uuid4().hex + '.tmp')
        try:
            temporary.write_text(json.dumps(c, ensure_ascii=False, indent=2), encoding='utf-8')
            temporary.replace(target)
        except OSError:
            self.write('>> 설정 저장 실패 · 기존 설정은 유지됩니다.\n')
        finally:
            temporary.unlink(missing_ok=True)

    def load_config(self):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                c = json.load(f)
        except Exception:
            return  # 없으면 기본값 유지
        if not isinstance(c, dict):
            return
        loading = self._loading
        self._loading = True
        names = c.get('agency')
        if isinstance(names, list) and all(isinstance(name, str) for name in names):
            self.agency.set_text("\n".join(names))
        selected = c.get('selected_companies')
        if isinstance(selected, list) and all(isinstance(name, str) for name in selected):
            self.agency.set_selected(selected)
        else:
            self.agency.select_all()
        if isinstance(c.get("save"), str) and c['save']:
            self.save.delete(0, "end"); self.save.insert(0, c["save"])
        self.nps.set(c.get("nps", True) is True)
        legacy = c.get("auto", True) is True
        self.health.set(c.get("health", legacy) is True)
        self.comwel.set(c.get("comwel", legacy) is True)
        mode = c.get('mode')
        if not isinstance(mode, str) or mode not in MODES:
            mode = 'download' if c.get('chain') is False else 'download_compare'
        self._syncing_mode = True
        self.run_mode.set(mode)
        self.chain.set(mode != 'download')
        self._syncing_mode = False
        if getattr(self, "_comwel_locked", False):
            self.comwel.set(False)   # 잠금 중에는 저장된 설정으로도 켜지지 않게
        lr = c.get("last_run")
        if isinstance(lr, dict):
            self.last_run = {key: value for key, value in lr.items()
                             if key in ('at', 'ym', 'result', 'state', 'directory', 'run_id', 'mode')
                             and isinstance(value, str)}
            self._show_last_run()
        self._loading = loading
        self._set_inputs_locked(False)
        self._input_changed()
        # 지난 실행의 기간은 복원하지 않고 이번 달을 기본값으로 사용한다.

    def on_close(self):
        if self.running:
            if messagebox.askyesno('실행 중', '진행 중인 작업을 중지하고 창을 닫을까요?'):
                self._closing = True
                self.request_stop()
            return
        self.save_config(); self.root.destroy()

    def request_stop(self):
        if self.running and self._stop_file:
            try:
                self._stop_file.touch(exist_ok=True)
                self._stop_requested = True
                self.stop_btn.config(state='disabled')
                self.status.config(text='중지 요청됨 · 현재 작업 정리 중', fg='#dd8800')
            except OSError:
                self.write('>> 중지 요청 파일을 만들지 못했습니다.\n')

    def write(self, s):
        self.q.put(s)
        # 실행 로그를 파일로도 남긴다 — 화면에만 있으면 문제 생겼을 때 복붙해야 해서.
        # ⚠️ 엔진 로그에는 개인정보(실명·주민번호)를 찍지 않으므로 회사명/파일명 수준만 기록된다.
        try:
            with open(LOG_PATH, "a", encoding="utf-8") as f:
                f.write(s if s.endswith("\n") else s + "\n")
        except Exception:
            pass

    @staticmethod
    def _line_tag(s):
        # 치명 에러만(엔진의 ✗ 표시/예외/run_all 오류). "...실패→재시도"류·"다운로드 오류:" 등 중간 로그는 제외.
        # ("오류:" 부분일치는 정상 진단 로그를 오탐하므로 제외 — 실행 예외는 ✗로 표기됨)
        if any(k in s for k in ("✗", "❌", "Traceback", "Exception", "EDI 오류")):
            return "err"
        if any(k in s for k in ("✅", "★", "모두 성공", "다운로드:", "다운로드 완료")):
            return "ok"
        if "⚠️" in s or "⏭" in s or "⛔" in s:
            return "warn"      # 사람이 조치해야 하는 줄 — 회색에 묻히면 안 된다
        return "dim"

    def _display_workflow_progress(self, data):
        if not isinstance(data, dict):
            return
        job = getattr(self, '_workflow_job', None)
        if job is not None and (data.get('job_id') != job.job_id or data.get('expected') != job.expected):
            return
        run_id = data.get('run_id')
        if job is not None and not self._valid_run_id(run_id):
            return
        if run_id is not None:
            if not self._valid_run_id(run_id):
                return
            current = getattr(self, '_workflow_run_id', None)
            if current is not None and current != run_id:
                return
        values = [data.get(key) for key in ('received', 'expected', 'comparisons')]
        if any(type(value) is not int or value < 0 for value in values):
            return
        received, expected, comparisons = values
        failures = data.get('failed_steps', 0)
        if received > expected or type(failures) is not int or not 0 <= failures <= expected:
            return
        states = {
            'starting': '실행 준비', 'waiting_for_login': '인증 준비',
            'waiting_for_security_bridge': '인증 연결 대기 · 크롬이 권한을 물으면 주소가 공단인지 보고 허용',
            'waiting_for_security_confirmation': '크롬 확인 대기 · 주소가 공단인지 보고 허용',
            'downloading': '원본 수집 중', 'comparing': '비교표 생성 중',
            'verifying': '검증 중', 'complete': '최종 결과 확인',
            'failed': '실패', 'partial': '부분 완료 · 비교 보류/실패 있음', 'stopped': '중지됨',
            'authentication_failed': '인증 미완료', 'login_not_started': '인증 준비 미완료',
        }
        state, site = data.get('state'), data.get('site', '')
        if not isinstance(state, str) or not isinstance(site, str):
            return
        if run_id is not None:
            self._workflow_run_id = run_id
        audited_data = self._load_run_report(job, run_id) if job is not None and run_id else None
        self._display_company_status(audited_data or dict(data, originals=[]))
        label = states.get(state, '상태 확인 중')
        site = {'nps': '연금 ', 'health': '건강 ', 'comwel': '고용·산재 '}.get(site, '')
        if self.running:
            if getattr(self, '_stop_requested', False):
                label = '중지 요청됨 · 현재 작업 정리 중'
            self.status.config(text=f'{site}{label}\n원본 {received}/{expected} · 비교 생성 {comparisons} · 실패 {failures}',
                               fg='#dd8800')

    def _display_company_status(self, data):
        job = getattr(self, '_workflow_job', None)
        rows = data.get('company_status')
        if (self.mode != 'workflow' or job is None or data.get('job_id') != job.job_id
                or data.get('expected') != job.expected or not isinstance(rows, dict)
                or set(rows) != set(job.companies)):
            return
        for cells in rows.values():
            if not isinstance(cells, list) or len(cells) != 4:
                return
            for kind, value in zip(ST_LABELS, cells):
                if not isinstance(value, str) or value not in ST_COLORS:
                    return
                if (kind not in job.kinds) != (value == '-') or (value == 'N' and kind not in COMWEL_LABELS):
                    return
        # A download step or a filename alone is never proof of audited originals.
        from run_periods import expected
        from workflow import KINDS
        originals = data.get('originals', [])
        audited = {record.get('path') for record in originals if isinstance(record, dict)} if isinstance(originals, list) else set()
        for company, cells in rows.items():
            shown = list(cells)
            declared = data.get('declared_unenrolled') if isinstance(data.get('declared_unenrolled'), list) else []
            for site, kinds in KINDS.items():
                for index, kind in enumerate(kinds):
                    cell = ST_LABELS.index(kind)
                    paths = {str(expected(job.collection_job(), company, month, site)[index].relative_to(job.directory))
                             for month in job.months}
                    if shown[cell] == 'O' and not paths.issubset(audited):
                        shown[cell] = '?'
                    # '미'는 이 실행의 등록부 스냅샷에 있고 원본이 검증되지 않은 경우만 믿는다.
                    if shown[cell] == 'N' and (company not in declared or paths & audited):
                        shown[cell] = '?'
            self.agency.set_status(company, shown)

    def drain(self, reschedule=True):
        try:
            while True:
                s = self.q.get_nowait()
                if s.startswith('WORKFLOW_RESULT='):
                    try:
                        if self._workflow_result is not None:
                            self._workflow_invalid = True
                        self._workflow_result = json.loads(s.split('=', 1)[1])
                    except (TypeError, ValueError):
                        self._workflow_invalid = True
                    continue
                if s.startswith('WORKFLOW_PROGRESS='):
                    try:
                        data = json.loads(s.split('=', 1)[1])
                        self._display_workflow_progress(data)
                    except (TypeError, ValueError, KeyError):
                        pass
                    continue
                if s.startswith("RESULT_ROW="):
                    if self.mode == 'workflow':
                        continue
                    # 회사별 보험 성공여부 → 입력칸 우측에 표시(로그에는 안 남김)
                    try:
                        parts = s.strip()[len("RESULT_ROW="):].split("|")
                        if (len(parts) == 5 and all(value in ("O", "X", "-") for value in parts[1:])
                                and parts[0] not in self.result_rows):
                            self.result_rows[parts[0]] = parts[1:]
                            self.agency.set_status(parts[0], parts[1:])
                            self.result_ok += sum(1 for c in parts[1:] if c == "O")
                            # 이어서 모드는 '한 종류라도 받은' 회사만 비교표로 넘긴다.
                            # 전부 실패한 회사를 넘기면 비교표가 그 회사만 또 실패로 보고한다.
                            if any(c == "O" for c in parts[1:]) and parts[0] not in self.ok_names:
                                self.ok_names.append(parts[0])
                        else:
                            self.result_invalid = True
                    except Exception:
                        self.result_invalid = True
                    continue
                if s.startswith("RESULT_SKIP="):
                    try: self.result_skip = int(s.strip().split("=", 1)[1])
                    except Exception: pass
                    continue
                if s.startswith("RESULT_FAIL="):
                    try: self.result_fail = int(s.strip().split("=", 1)[1])
                    except Exception: pass
                    continue  # 판정용 라인 — 로그에는 표시 안 함
                if s.startswith("COMPARE_RESULT="):
                    try: self.compare_result = [int(x) for x in s.strip().split("=", 1)[1].split("|")]
                    except Exception: pass
                    continue
                tag = self._line_tag(s)
                if tag == "err":
                    self.err_count += 1
                # 진행 단계 감지 (run_all 의 보험 배너)
                if "비교표 생성 시작" in s: self.stage = "비교표"
                elif "연금 EDI" in s: self.stage = "연금"
                elif "건강 EDI" in s: self.stage = "건강"
                elif "고용·산재 EDI" in s or "고용산재 EDI" in s: self.stage = "고용·산재"
                self.log.config(state="normal")
                self.log.insert("end", s, tag); self.log.see("end")
                self.log.config(state="disabled")
                if self.running and self.mode != 'workflow':
                    # 진행 중엔 '현재 단계'만. 실패 여부/건수는 최종(_finish)에 결과요약(RESULT_FAIL) 기준으로.
                    # 이전 단계(연금) 실패가 현재 단계(건강) 표시에 붙어 "건강에서 문제"로 오해되는 것 방지.
                    label = f"{self.stage} 받는 중..." if self.stage else "실행 중..."
                    self.status.config(text=f"● {label}", fg="#dd8800")
        except queue.Empty:
            pass
        if reschedule:
            self.root.after(100, self.drain)

    def _validate(self, need_pw):
        """두 실행 경로가 공유하는 검사. 비교표 전용 경로는 인증서 비번을 요구하지 않는다
           — 인터넷도 인증서도 쓰지 않고 저장 폴더의 파일만 읽기 때문이다."""
        names = self.agency.selected_lines()
        if not names:
            self.write(">> 실행할 수임처를 입력하고 선택하세요\n"); return None
        master_names = self.agency.lines()
        if len(master_names) != len(set(master_names)):
            self.write(">> 중복 수임처가 있습니다. 정식 상호를 한 번씩 입력하세요\n"); return None
        # 고지·부과년월은 필수. 빈칸이면 세 사이트가 각자 최신월을 골라 서로 다른 달이 섞이고,
        # 고용·산재는 화면값 파싱이 실패하면 '미분류' 폴더에 _NA 이름으로 떨어진다.
        ym = self.ym.get().strip()
        if not ym:
            self.write(">> ✗ 고지·부과년월을 입력하세요 (예: 202611)\n"); return None
        if not re.fullmatch(r"20\d{4}", ym):
            self.write(">> ✗ 고지·부과년월은 202611 형식(6자리)으로 입력하세요\n"); return None
        if not ("01" <= ym[4:] <= "12"):
            self.write(">> ✗ 월이 01~12 범위가 아닙니다\n"); return None
        from workflow import month_range
        try:
            month_range(ym, self.end_ym.get().strip())
        except ValueError as exc:
            self.write(f'>> 실행하지 않았습니다: {exc}\n')
            self.status.config(text=str(exc), fg='#ff4444')
            return None
        if need_pw and not self.pw.get():
            self.write(">> ✗ 인증서 비번을 입력하세요 — 세 보험 모두 필요합니다\n"); return None
        sd = self.save.get().strip()
        if not sd:
            self.write(">> ✗ 다운로드 폴더를 지정하세요\n"); return None
        # NAS·네트워크 드라이브가 끊긴 채 시작하면 마지막 저장에서야 실패해 헛돈다.
        try:
            import edi_util as _eu
            _ok, _why = _eu.check_writable(sd)
        except Exception as e:
            _ok, _why = False, str(e)[:80]
        if not _ok:
            self.write(f">> ✗ 다운로드 폴더에 쓸 수 없습니다: {sd}\n")
            self.write(f">>    사유: {_why}\n")
            self.write(">>    NAS·네트워크 드라이브면 탐색기에서 그 폴더가 열리는지 먼저 확인하세요.\n")
            self.status.config(text="❌ 다운로드 폴더에 쓸 수 없습니다 — 로그를 확인하세요", fg="#ff4444")
            return None
        return names, ym, sd

    def _python(self):
        """⚠️ "python"을 그대로 쓰면 PATH에서 인터프리터를 다시 찾는다 — PATH 미등록·Windows Store
           스텁·playwright 미설치 버전이 잡히면 GUI는 정상적으로 뜨는데 실행만 실패한다. GUI를 띄운 바로 그 인터프리터를 쓴다."""
        exe = sys.executable or "python"
        b = os.path.basename(exe).lower()
        if b.startswith("pythonw"):   # pythonw는 콘솔이 없다 → 콘솔용 python.exe로 교체
            cand = os.path.join(os.path.dirname(exe), b.replace("pythonw", "python", 1))
            if os.path.exists(cand): exe = cand
        return exe

    def start_compare(self):
        """받아둔 파일로 비교표만 만든다 — 인증서 비번도 인터넷도 필요 없다."""
        if not self.running:
            self.run_mode.set('compare')
        self._start_workflow(compare_only=True)

    def _begin(self, mode, banner):
        self.mode = mode
        self.btn.config(state="disabled", text='실행 중...')
        self._set_inputs_locked(True)
        if mode == "download":
            self.agency.clear_status()   # 이전 실행 결과 지우고 시작
        self.err_count = 0; self.result_ok = 0; self.result_fail = None
        self.result_skip = 0
        self.process_exit_code = None
        self.result_rows = {}
        self.result_invalid = False
        self._active_names = tuple(self.agency.selected_lines())
        self.compare_result = None; self.running = True; self.stage = ""
        if mode == "download": self.ok_names = []
        self.status.config(text="● 시작 중...", fg="#dd8800")
        self.write(f"\n{'='*18} 실행 {time.strftime('%Y-%m-%d %H:%M:%S')} {'='*18}\n")
        self.write(banner)

    def start(self):
        self._start_workflow(compare_only=self.run_mode.get() == 'compare')

    def configure_auth(self):
        if not self.running:
            from employee_setup import ensure_setup
            sites = [name for name in ('nps', 'health', 'comwel') if getattr(self, name).get()]
            ensure_setup(APP_ROOT, parent=self.root, force=True, sites=sites)

    def _start_workflow(self, *, compare_only):
        if self.running:
            return
        if not compare_only:
            from employee_setup import ensure_setup
            sites = [name for name in ('nps', 'health', 'comwel') if getattr(self, name).get()]
            if not ensure_setup(APP_ROOT, parent=self.root, sites=sites):
                self.status.config(text='미실행 · 인증 설정 취소', fg='#666')
                return
        self._set_inputs_locked(True)
        self.status.config(text='실행 계획 확인 중', fg='#666')
        try:
            v = self._validate(need_pw=not compare_only)
            if not v:
                if self.status.cget('text') == '실행 계획 확인 중':
                    self.status.config(text='미실행 · 입력과 실행 로그 확인 필요', fg='#bb3333')
                self.log_open.set(True)
                self.toggle_log()
                return
            names, ym, sd = v
            from workflow import make_job, preflight
            sites = [name for name in ('nps', 'health', 'comwel') if getattr(self, name).get()]
            job = make_job(names, ym, self.end_ym.get().strip(), sd, sites,
                           compare=self.chain.get(), compare_only=compare_only)
            self._refresh_plan(job)
            if compare_only:
                cur = Path(sd) / job.months[-1]
                if not cur.is_dir() or not any(cur.glob('*.xlsx')):
                    self.write('>> 자료가 없습니다. 먼저 다운로드하세요\n')
                    self.status.config(text='비교표 미실행 · 원본 자료 없음', fg='#bb3333')
                    return
            plan = preflight(job)
            cloud = cloud_folder(job.directory)
            if cloud and not compare_only and not messagebox.askyesno(
                    '저장 폴더 확인', f'저장 폴더가 {cloud} 안에 있습니다. 주민등록번호가 든 파일이 인터넷에 올라갑니다.\n'
                    '그대로 받을까요?', default='no', parent=self.root):
                self.status.config(text='미실행 · 저장 폴더를 바꿔 주세요', fg='#bb3333')
                return
            if isinstance(plan, dict):
                self._plan = plan
                self._show_plan(job, plan)
            cmd = [self._python(), str(Path(__file__).with_name('workflow.py')),
                   '--ym', job.months[0], '--end-ym', job.months[-1], '--save-dir', job.directory]
            cmd += ['--' + site for site in job.sites]
            if compare_only:
                cmd.append('--compare-only')
            elif not job.compare:
                cmd.append('--no-compare')
            cmd += ['--', *job.companies]
            env = dict(os.environ)
            env.pop('CERT_PW', None)
            if not compare_only:
                env['CERT_PW'] = self.pw.get()
            self._workflow_job = job
            self._workflow_result = None
            self._workflow_invalid = False
            self._workflow_run_id = None
            self._stop_requested = False
            self._stop_file = Path(__file__).with_name('.workflow-stop-' + uuid.uuid4().hex)
            env['EDI_STOP_FILE'] = str(self._stop_file)
            env['EDI_SAVE_DIR'] = job.directory
            self.save_config()
            self.agency.clear_status()
            for company in job.companies:
                self.agency.set_status(company, ['?' if kind in job.kinds else '-' for kind in ST_LABELS])
            self._begin('workflow', f'>> {job.months[0]}~{job.months[-1]} · {len(job.companies)}개사 · 원본 {job.expected}개\n')
            self.stop_btn.config(state='normal')
            self.pw.config(state='normal')
            self.pw.delete(0, 'end')
            self.pw.config(state='disabled')
            try:
                threading.Thread(target=self.runproc, args=(cmd, env), daemon=True).start()
            except RuntimeError:
                env.pop('CERT_PW', None)
                self.process_exit_code = -1
                self.write('>> 작업 프로세스를 시작하지 못했습니다.\n')
                self._finish_workflow()
        except (ValueError, OSError) as exc:
            reason = ('이미 받은 파일이 있어 멈췄습니다. 받을 회사·보험만 체크하거나 새 저장 폴더를 고르세요.'
                      if str(exc) == 'existing_originals' else str(exc))
            self.write('>> 실행하지 않았습니다: ' + reason + '\n')
            self.status.config(text='미실행 · ' + reason, fg='#bb3333')
        finally:
            if not self.running:
                self._set_inputs_locked(False)

    def runproc(self, cmd, env):
        password = env.get("CERT_PW", "")
        self.process_exit_code = None
        p = None

        def redact(value):
            return value.replace(password, "[REDACTED]") if password else value

        try:
            p = subprocess.Popen(cmd, cwd=str(Path(__file__).resolve().parent), env=env,
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 text=True, encoding="utf-8", errors="replace", bufsize=1,
                                 creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            env.pop("CERT_PW", None)
            for line in p.stdout:
                self.write(redact(line))
            self.process_exit_code = p.wait()
        except Exception as e:
            self.process_exit_code = -1
            self.write(redact(f">> ✗ 실행 오류: {type(e).__name__}: {e}\n"))
            if p is not None and p.poll() is None:
                p.terminate()
                try:
                    p.wait(timeout=10)
                except subprocess.TimeoutExpired:
                    p.kill()
                    p.wait()
        finally:
            env.pop("CERT_PW", None)
            password = None
            self.write(">> 종료\n")
            self.root.after(500, self._finish)  # 남은 로그 drain 후 배너 확정

    def _finish(self):
        if self.mode == 'workflow':
            return self._finish_workflow()
        if self.mode == "compare":
            return self._finish_compare()
        self.btn.config(state="normal", text="위임대행 다운로드 실행")
        self.btn2.config(state="normal", text="비교표만 만들기  (받아둔 파일로 — 비번 불필요)")
        # A clean exit and terminal result are both required; quiet crashes are not success.
        uncertain = (self.process_exit_code != 0 or self.result_fail is None
                     or (self.result_ok == 0 and self.result_skip == 0)
                     or self.result_invalid
                     or set(self.result_rows) != set(self._active_names))
        fail_n = self.result_fail if self.result_fail is not None else self.err_count
        if any("X" in values for values in self.result_rows.values()):
            fail_n = max(fail_n, 1)
        if uncertain:
            fail_n = max(fail_n, 1)
            self.status.config(text="❌ 다운로드 미완료 — 정상 종료 또는 결과 요약을 확인하지 못했습니다",
                               fg="#ff4444")
            res = "미완료"
        elif fail_n:
            txt = (f"❌ 전부 실패 — 받은 파일이 없습니다 (로그 맨 아래 '결과 요약')"
                   if self.result_ok == 0 else
                   f"❌ 실패 {fail_n}건 (수임처×보험 기준) — 로그 맨 아래 '결과 요약' 확인")
            self.status.config(text=txt, fg="#ff4444")
            res = f"실패 {fail_n}건"
        elif self.result_skip:
            self.status.config(text=f"⚠️ 선택한 보험만 완료 (미실행 {self.result_skip}종 — 로그의 ⏭ 확인)",
                               fg="#dd8800")
            res = f"성공(미실행 {self.result_skip}종)"
        else:
            self.status.config(text="✅ 4대보험 전체 완료 (모두 성공)", fg="#22aa55")
            res = "모두 성공"
        # 다음에 열었을 때 "지난번에 뭘 받았더라"를 알 수 있게 남긴다(월 1회 도구라 기억이 안 난다)
        self.last_run = {"at": time.strftime("%m-%d %H:%M"),
                         "ym": self.ym.get().strip() or "최신", "result": res}
        self.save_config()

        # Download failures must remain visible; partial comparison cannot replace their status.
        if self.chain.get():
            if fail_n:
                self.write(">> 다운로드 미완료 — 자동 비교표 생성을 시작하지 않았습니다.\n")
                return
            if not self.ok_names:
                self.write(">> ⏭ 받은 파일이 없어 비교표는 건너뜁니다\n")
                return
            skipped = [n for n in self.agency.lines() if n not in self.ok_names]
            if skipped:
                self.write(f">> ⚠️ 다운로드 실패한 수임처는 비교표에서 제외합니다: {skipped}\n")
            ym = self.ym.get().strip(); sd = self.save.get().strip()
            self._begin("compare", f">> 이어서 비교표: {self.ok_names} ({ym})\n")
            cmd = [self._python(), "run_compare.py"] + self.ok_names + ["--ym", ym]
            env = dict(os.environ); env["EDI_SAVE_DIR"] = sd
            threading.Thread(target=self.runproc, args=(cmd, env), daemon=True).start()

    @staticmethod
    def _valid_run_id(run_id):
        return isinstance(run_id, str) and re.fullmatch(r'[A-Za-z0-9_-]{1,64}', run_id) is not None

    def _load_run_report(self, job, run_id):
        if not self._valid_run_id(run_id):
            return None
        try:
            root = Path(job.directory).resolve()
            path = (root / '실행기록' / run_id / 'workflow-status.json').resolve()
            if not path.is_relative_to(root):
                return None
            report = json.loads(path.read_text(encoding='utf-8'))
        except (OSError, ValueError):
            return None
        if (not isinstance(report, dict) or type(report.get('schema')) is not int
                or report['schema'] != 2 or report.get('run_id') != run_id
                or report.get('job_id') != job.job_id):
            return None
        return report

    def _verified_terminal(self, job, result):
        if (self._workflow_invalid or not isinstance(result, dict)
                or type(result.get('schema')) is not int or result['schema'] != 2
                or result.get('job_id') != job.job_id or not self._valid_run_id(result.get('run_id'))):
            return None
        if self._workflow_run_id is not None and result['run_id'] != self._workflow_run_id:
            return None
        state = result.get('state')
        if state not in ('complete', 'partial', 'failed', 'stopped'):
            return None
        if self.process_exit_code != (0 if state == 'complete' else 1):
            return None
        count = getattr(job, 'comparisons_expected', len(job.companies) * max(1, len(job.months) - 1) if job.compare else 0)
        for key, limit in (('received', job.expected), ('expected', job.expected),
                           ('comparisons', count), ('comparisons_expected', count)):
            if type(result.get(key)) is not int or not 0 <= result[key] <= limit:
                return None
        if result['expected'] != job.expected or result['comparisons_expected'] != count:
            return None
        report = self._load_run_report(job, result['run_id'])
        if report is None or any(report.get(key) != result.get(key) for key in
                                 ('state', 'received', 'expected', 'comparisons', 'comparisons_expected')):
            return None
        if report.get('reason', '') != result.get('reason', ''):
            return None
        if (report.get('companies') != list(job.companies) or report.get('months') != list(job.months)
                or report.get('sites') != list(job.sites)):
            return None
        rows = report.get('company_status')
        if not isinstance(rows, dict) or set(rows) != set(job.companies):
            return None
        for cells in rows.values():
            if not isinstance(cells, list) or len(cells) != 4:
                return None
            if any(not isinstance(value, str) or value not in ST_COLORS
                   or ((kind not in job.kinds) != (value == '-')) or (value == 'N' and kind not in COMWEL_LABELS)
                   for kind, value in zip(ST_LABELS, cells)):
                return None
        if state == 'complete':
            if any(cells != ['O' if kind in job.kinds else '-' for kind in ST_LABELS] for cells in rows.values()):
                return None
            originals, outputs = report.get('originals'), report.get('outputs')
            if (result['received'] != job.expected or result['comparisons'] != count
                    or not isinstance(originals, list) or len(originals) != job.expected
                    or not isinstance(outputs, list) or len(outputs) != count):
                return None
            from workflow import original_paths
            expected = {str(path.relative_to(job.directory)) for path in original_paths(job)}
            if {record.get('path') for record in originals if isinstance(record, dict)} != expected:
                return None
        return report

    def _finish_workflow(self):
        self.drain(reschedule=False)
        job, result = self._workflow_job, self._workflow_result
        report = self._verified_terminal(job, result)
        if report is None:
            for company in job.companies:
                self.agency.set_status(company, ['?' if kind in job.kinds else '-' for kind in ST_LABELS])
            text = '미완료 · 이번 실행의 종료 결과/실행 기록을 확인하지 못했습니다'
            self.status.config(text=text, fg='#bb3333')
            self.write('>> 결과 검증 실패: 현재 프로세스의 run_id, 실행 기록, 종료 코드를 확인하세요.\n')
        else:
            self._workflow_run_id = report['run_id']
            self._display_company_status(report)
            state = report['state']
            labels = {'complete': '완료', 'partial': '부분 완료', 'failed': '실패', 'stopped': '사용자 중지됨'}
            results = report.get('comparison_results', [])
            pending = sum(item.get('state') in ('deferred', 'skipped', 'blocked') for item in results if isinstance(item, dict))
            failed = sum(item.get('state') == 'failed' for item in results if isinstance(item, dict))
            comparison = ('비교 미요청' if not job.compare else
                          f"비교 생성 {report['comparisons']}/{report['comparisons_expected']}"
                          + (f' · 보류 {pending}' if pending else '') + (f' · 실패 {failed}' if failed else ''))
            actions = report.get('action_items') if isinstance(report.get('action_items'), list) else []
            unenrolled = report.get('unenrolled_excluded') if isinstance(report.get('unenrolled_excluded'), list) else []
            text = (f"{labels[state]} · 받은 파일 {report['received']}/{job.expected} · 조치 필요 {len(actions)}건"
                    + (f" (고용·산재 조회 제외 {len(unenrolled)}곳)" if unenrolled else '') + f"\n{comparison}")
            if state == 'partial':
                text += ' · 전체 완료 아님'
            if report.get('reason') == 'certificate_check_failed' or (state in ('failed', 'stopped') and not actions):
                text += '\n' + workflow_reason(report)   # 실행 전체 실패는 step이 없어 조치 항목 대신 사유를 보인다
            # 조회 제외만 남은 부분 완료는 중립색 — 상태어는 실행기록과 같게 둔다(OPERATION_CONTRACT).
            color = ('#22aa55' if state == 'complete' else '#3b6fb6' if state == 'partial' and not actions
                     else '#a36400' if state in ('partial', 'stopped') else '#bb3333')
            self.status.config(text=text, fg=color)
            details = self.plan_text.get('1.0', 'end').rstrip().splitlines()
            details.append(f"실행 ID: {report['run_id']}")
            reasons = action_lines(report)
            if reasons:
                # 실행 직후 보이도록 맨 위에 둔다(계획 칸은 3줄 스크롤).
                details = ['[조치 필요·해당 없음]', *reasons, ''] + details
                for line in reasons:
                    self.write(f'>> {line}\n')
            state_labels = {'complete': '비교 생성', 'blocked': '비교 보류', 'failed': '비교 실패', 'reference': '참고 비교'}
            for item in results:
                if isinstance(item, dict):
                    reason = item.get('reason', '')
                    details.append(f"{item.get('company', '?')} · {item.get('previous', '?')}→{item.get('current', '?')}"
                                   f" · {state_labels.get(item.get('state'), '미확인')} · {REASONS.get(reason, reason)}")
            self._set_plan_text(details)
            reason = report.get('reason', '')
            final_reason = ('조치 필요 없음 · 고용·산재 조회 제외 등록만 남음' if state == 'partial' and not actions
                            and unenrolled else workflow_reason(report))
            self.write(f">> 최종 상태: {labels[state]} · 사유: {final_reason}\n")
        self.last_run = {'at': time.strftime('%m-%d %H:%M'),
                         'ym': f'{job.months[0]}~{job.months[-1]}', 'result': text.replace('\n', ' · '),
                         'directory': job.directory, 'companies': list(job.companies),
                         'sites': list(job.sites), 'mode': self.run_mode.get(),
                         'state': labels[report['state']] if report else '종료 확인 실패',
                         'run_id': report['run_id'] if report else None}
        self._show_last_run()
        self.running = False
        self.save_config()
        self.write(f'>> 결과 폴더: {job.directory}\n')
        self.btn.config(state='normal', text='실행')
        self.stop_btn.config(state='disabled')
        self._set_inputs_locked(False)
        self.mode = ''
        if self._stop_file:
            try:
                self._stop_file.unlink(missing_ok=True)
            except OSError:
                self.write('>> 중지 요청 파일 정리 실패 · 실행 로그를 Claude에게 보여 주고 확인\n')
        if self._closing:
            self.root.destroy()

    def _finish_compare(self):
        self.btn.config(state="normal", text="위임대행 다운로드 실행")
        self.btn2.config(state="normal", text="비교표만 만들기  (받아둔 파일로 — 비번 불필요)")
        self.mode = ""
        cr = self.compare_result
        if (not isinstance(cr, (list, tuple)) or len(cr) != 3
                or any(not isinstance(value, int) or value < 0 for value in cr)):
            self.status.config(text="❌ 비교표 미완료 — 유효한 결과 요약을 확인하지 못했습니다", fg="#ff4444")
            return
        made, skip, fail = cr
        if self.process_exit_code != 0 and not fail:
            self.status.config(text="❌ 비교표 미완료 — 작업이 정상 종료되지 않았습니다", fg="#ff4444")
            return
        if fail:
            self.status.config(text=f"❌ 비교표 실패 {fail}건 (생성 {made} / 비교불가 {skip}) — 로그 확인",
                               fg="#ff4444")
        elif skip:
            # 직전월 자료가 없는 것은 정상이다. 실패로 읽히지 않게 문구를 가른다.
            self.status.config(text=f"⚠️ 비교표 {made}건 생성 / 비교불가 {skip}건 — 직전월 자료 없음",
                               fg="#dd8800")
        else:
            self.status.config(text=f"✅ 비교표 {made}건 생성 완료", fg="#22aa55")
        sd = self.save.get().strip() or DEF_SAVE
        ym = self.ym.get().strip()
        self.write(f">> 결과 폴더: {os.path.join(sd, '비교표', ym)}\n")


if __name__ == "__main__":
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            from ctypes import windll
            windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()
