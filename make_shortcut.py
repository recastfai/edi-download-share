# make_shortcut.py — 바탕화면에 GUI 실행 바로가기(.lnk) 생성 (한 번만 실행).
import os, sys
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass
import win32com.client

ws = win32com.client.Dispatch("WScript.Shell")
desktop = ws.SpecialFolders("Desktop")
path = os.path.join(desktop, "EDI.lnk")
sc = ws.CreateShortcut(path)
root = os.path.dirname(os.path.abspath(__file__))
sc.TargetPath = os.path.join(root, "start-edi.bat")
sc.WorkingDirectory = root
sc.Save()
print("바탕화면 바로가기 생성:", path)
