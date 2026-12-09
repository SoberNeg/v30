import ctypes
from ctypes import wintypes
import json
from pathlib import Path
import subprocess
import tempfile
import time
from openpyxl import Workbook
from PIL import ImageGrab

exe = Path('dist/LED_Screen_Designer_v50_14_UNIFIED/LED_Screen_Designer_v50_14_UNIFIED.exe').resolve()
with tempfile.TemporaryDirectory() as d:
    d=Path(d)
    wb=Workbook(); ws=wb.active
    ws.append(['Наименование', 'Количество'])
    ws.append(['LED-модуль', 2]); wb.save(d/'sample.xlsx')
    subprocess.run([str(exe), '--invoice-worker', str(d/'sample.xlsx'), str(d/'result.json')], check=True, timeout=90)
    r=json.loads((d/'result.json').read_text(encoding='utf-8'))
    assert r['status']=='ok' and len(r['rows'])==1 and r['rows'][0]['qty']=='2', r
    print('Frozen XLSX worker: OK')
    p=subprocess.Popen([str(exe)],cwd=d)
    user32=ctypes.windll.user32
    callback_type=ctypes.WINFUNCTYPE(wintypes.BOOL,wintypes.HWND,wintypes.LPARAM)
    user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    user32.IsWindowVisible.argtypes = [wintypes.HWND]
    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.EnumWindows.argtypes = [callback_type, wintypes.LPARAM]
    try:
        until=time.monotonic()+120
        while time.monotonic()<until:
            if p.poll() is not None:
                raise RuntimeError(f'App exited before startup dialog: {p.returncode}')
            titles=[]
            @callback_type
            def enum(hwnd,lparam):
                pid=wintypes.DWORD()
                user32.GetWindowThreadProcessId(hwnd,ctypes.byref(pid))
                if pid.value==p.pid and user32.IsWindowVisible(hwnd):
                    buf=ctypes.create_unicode_buffer(512)
                    user32.GetWindowTextW(hwnd,buf,512)
                    titles.append(buf.value)
                return True
            user32.EnumWindows(enum,0)
            if 'Выбор проекта' in titles:
                print('Visible startup dialog: OK')
                try: ImageGrab.grab().save('smoke-startup.png')
                except Exception as e: print('Screenshot unavailable:',e)
                break
            time.sleep(1)
        else: raise RuntimeError(f'Startup dialog not visible; last titles: {titles}')
    finally:
        if p.poll() is None: p.terminate(); p.wait(timeout=15)
