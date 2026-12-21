"""Stub the Windows / screen modules so screenshot.py imports on any machine."""
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def _stub(name, **attrs):
    mod = types.ModuleType(name)
    for k, v in attrs.items():
        setattr(mod, k, v)
    sys.modules.setdefault(name, mod)
    return sys.modules[name]


_stub("pyautogui", FAILSAFE=True, hotkey=lambda *a, **k: None, press=lambda *a, **k: None,
      typewrite=lambda *a, **k: None, click=lambda *a, **k: None, scroll=lambda *a, **k: None,
      size=lambda: (1920, 1080), screenshot=lambda **k: None)
_stub("win32gui", IsWindowVisible=lambda h: True, GetWindowText=lambda h: "",
      EnumWindows=lambda cb, x: None, IsIconic=lambda h: False, ShowWindow=lambda h, c: None,
      SetForegroundWindow=lambda h: None, GetForegroundWindow=lambda: 0)
_stub("win32con", SW_RESTORE=9, CF_UNICODETEXT=13)
