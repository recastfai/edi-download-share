"""Scoped multi-month GUI with an explicitly session-only credential."""
import argparse
import json
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading
import tkinter as tk
import uuid

import gui as G
from session_secret import SessionSecret


class PeriodsApp(G.App):
    def __init__(self, root, job, job_path, state_dir):
        self.secret = SessionSecret()
        self.job = job
        self.job_path = Path(job_path)
        self.state_dir = Path(state_dir)
        self.state_dir.mkdir(parents=True, exist_ok=True)
        G.CONFIG_PATH = str(self.state_dir / 'edi-batch-gui-config.json')
        G.LOG_PATH = str(self.state_dir / 'edi-batch-gui.log')
        self.session_id = str(uuid.uuid4())
        self.session_path = self.state_dir / 'edi-session-state.json'
        self.command_path = self.state_dir / 'edi-session-command.json'
        self.stop_path = self.state_dir / 'edi-periods-stop'
        self.events = queue.Queue()
        self.process = None
        self.closing = False
        self.review_required = False
        self.last_state = 'waiting_for_password'
        self.progress_label = None
        super().__init__(root)
        root.title(f'EDI {len(job["companies"])}개사 · 이번 작업만 비밀번호 유지')
        self.agency.set_text('\n'.join(job['companies']))
        self.ym.delete(0, 'end')
        self.ym.insert(0, job['months'][0])
        self.save.delete(0, 'end')
        self.save.insert(0, job['directory'])
        self.nps.set(True)
        self.health.set(True)
        self.comwel.set(True)
        self.chain.set(False)
        self.btn.config(text='누락분 이어받기', command=self.start)
        self.btn2.config(text='비밀번호 폐기', command=self.forget, state='disabled')
        self.status.config(text='● 비밀번호 입력 대기 · 이번 작업 종료 시 폐기')
        self.persist()
        root.after(150, self.poll_session)

    def write(self, text):
        super().write(self.secret.redact(text))

    def persist(self):
        data = {'session_id': self.session_id, 'running': self.running,
                'credential_available': self.secret.present,
                'review_required': self.review_required, 'state': self.last_state,
                'companies': self.job['companies'], 'months': self.job['months']}
        temporary = self.session_path.with_suffix('.tmp')
        temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        temporary.replace(self.session_path)

    def start(self, reviewed=False):
        if self.running or self.closing:
            return False
        valid = self._validate(False)
        if not valid:
            return False
        names, month, directory = valid
        if names != self.job['companies'] or month != self.job['months'][0] or directory != self.job['directory']:
            self.write('>> 지정된 회사·조회월·저장 폴더가 달라 실행하지 않았습니다.\n')
            return False
        entered = self.pw.get()
        if self.review_required and not reviewed and not entered:
            self.write('>> 인증 실패 원인 검토 전 재시도를 차단했습니다. 저장된 비밀번호는 이번 창에만 유지됩니다.\n')
            return False
        if entered:
            self.secret.replace(entered)
            self.pw.delete(0, 'end')
        entered = None
        if not self.secret.present:
            self.write('>> 인증서 비밀번호를 입력해 주세요. 채팅이나 파일에는 저장하지 않습니다.\n')
            return False
        self.review_required = False
        self.progress_label = None
        self.pw.config(state='disabled')
        self._begin('batch', f'>> {len(names)}개사 · {", ".join(self.job["months"])} · 세션 메모리로 이어받기\n')
        self.last_state = 'starting'
        self.persist()
        env = os.environ.copy()
        env.update(CERT_PW=self.secret.reveal_for_worker(), PYTHONUTF8='1', PYTHONIOENCODING='utf-8',
                   EDI_STOP_FILE=str(self.stop_path), EDI_SESSION_OWNER='gui')
        if self.stop_path.exists():
            self.stop_path.unlink()
        threading.Thread(target=self.worker, args=(env,), daemon=True).start()
        return True

    def worker(self, env):
        code = 1
        password = env.get('CERT_PW', '')
        try:
            cmd = [self._python(), '-u', '-B', str(Path(__file__).with_name('run_periods.py')),
                   '--job', str(self.job_path)]
            self.process = subprocess.Popen(cmd, cwd=Path(__file__).resolve().parent, env=env,
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                encoding='utf-8', errors='replace', bufsize=1,
                creationflags=subprocess.CREATE_NO_WINDOW)
            env.pop('CERT_PW', None)
            for line in self.process.stdout:
                if line.startswith('PERIODS_PROGRESS='):
                    self.events.put(json.loads(line.split('=', 1)[1]))
                if password:
                    line = line.replace(password, '[REDACTED]')
                self.write(line)
            code = self.process.wait()
        except Exception as exc:
            self.write(f'>> 실행 오류: {type(exc).__name__}\n')
        finally:
            env.pop('CERT_PW', None)
            password = None
            self.events.put(code)

    def finish(self, code):
        self.running = False
        self.process = None
        self.progress_label = None
        self.pw.config(state='normal')
        self.pw.delete(0, 'end')
        self.review_required = code == 2
        if code in (0, 3) or self.closing:
            self.secret.clear()
        if self.closing:
            self.last_state = 'closed'
            self.persist()
            self.root.destroy()
            return
        self.last_state = ('downloads_complete' if code == 0 else
                           'authentication_review' if code == 2 else
                           'waiting_for_password' if code == 3 else 'paused')
        self.btn.config(state='disabled' if code == 0 else 'normal', text='누락분 이어받기')
        self.btn2.config(state='normal' if self.secret.present else 'disabled')
        labels = {'downloads_complete':'수집 완료 · 비밀번호 폐기',
                  'authentication_review':'인증 실패 · 검토 후 재개 · 비밀번호 유지',
                  'waiting_for_password':'로컬 인증서 검사 실패 · 비밀번호 폐기',
                  'paused':'실행 중지 · 이번 창에 비밀번호 유지'}
        self.status.config(text='● ' + labels[self.last_state], fg='#228844' if code == 0 else '#bb3333')
        self.persist()

    def handle_command(self, command):
        if command.get('session_id') != self.session_id:
            return False
        action = command.get('action')
        if action == 'resume':
            return self.start()
        if action == 'resume_after_review':
            if not self.review_required:
                return False
            self.write('>> 인증 실패 원인 검토 후 단일 재개 요청을 받았습니다.\n')
            return self.start(reviewed=True)
        if action == 'release' and not self.running:
            self.forget()
            return True
        return False

    def poll_session(self):
        try:
            while True:
                event = self.events.get_nowait()
                if not isinstance(event, dict):
                    self.finish(event)
                    if self.closing:
                        return
                else:
                    self.last_state = event['state']
                    labels = {'waiting_for_login':'로그인 준비',
                              'waiting_for_security_bridge':'보안프로그램 응답 대기 · 권한창 확인',
                              'downloading':'다운로드 중'}
                    self.progress_label = f"● {labels.get(event['state'], event['state'])} · {event['received']}/{event['expected']}개"
                    self.persist()
        except queue.Empty:
            pass
        if self.command_path.exists():
            try:
                command = json.loads(self.command_path.read_text(encoding='utf-8'))
            except (OSError, ValueError):
                command = None
            if isinstance(command, dict):
                self.command_path.unlink()
                self.handle_command(command)
        if self.running and self.progress_label and not self.closing:
            self.status.config(text=self.progress_label)
        self.root.after(150, self.poll_session)

    def drain(self):
        super().drain()
        if self.running and self.progress_label and not self.closing:
            self.status.config(text=self.progress_label)

    def forget(self):
        if self.running:
            return
        self.secret.clear()
        self.pw.delete(0, 'end')
        self.review_required = False
        self.last_state = 'waiting_for_password'
        self.btn2.config(state='disabled')
        self.status.config(text='● 비밀번호 폐기됨 · 새 입력 대기')
        self.persist()

    def on_close(self):
        self.closing = True
        self.pw.config(state='normal')
        self.pw.delete(0, 'end')
        self.secret.clear()
        if self.running:
            self.stop_path.write_text('stop', encoding='utf-8')
            self.last_state = 'stopping'
            self.status.config(text='● 종료 요청 · 현재 단계 중단 대기')
            self.persist()
            return
        self.last_state = 'closed'
        self.persist()
        self.root.destroy()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--job', required=True)
    parser.add_argument('--state-dir', required=True)
    args = parser.parse_args()
    from run_periods import load_job
    root = tk.Tk()
    PeriodsApp(root, load_job(args.job), args.job, args.state_dir)
    root.mainloop()


if __name__ == '__main__':
    main()
