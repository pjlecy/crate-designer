# usage: shot_sw.py <out.png>  - captures only the main SolidWorks window via PrintWindow
import sys, ctypes, subprocess, win32gui, win32ui, win32process
from PIL import Image
out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq sldworks.exe", "/FO", "CSV", "/NH"], capture_output=True, text=True).stdout
pids = {int(l.split(",")[1].strip('"')) for l in out.splitlines() if l.lower().startswith('"sldworks')}
best = None
def cb(h, _):
    global best
    if win32gui.IsWindowVisible(h) and win32process.GetWindowThreadProcessId(h)[1] in pids and win32gui.GetWindowText(h).startswith("SOLIDWORKS"):
        l, t, r, b = win32gui.GetWindowRect(h)
        if best is None or (r - l) * (b - t) > best[1]: best = (h, (r - l) * (b - t))
win32gui.EnumWindows(cb, None)
h = best[0]; l, t, r, b = win32gui.GetWindowRect(h); w, hh = r - l, b - t
hdc = win32gui.GetWindowDC(h); dc = win32ui.CreateDCFromHandle(hdc); m = dc.CreateCompatibleDC()
bm = win32ui.CreateBitmap(); bm.CreateCompatibleBitmap(dc, w, hh); m.SelectObject(bm)
ctypes.windll.user32.PrintWindow(h, m.GetSafeHdc(), 2)
i = bm.GetInfo(); Image.frombuffer("RGB", (i["bmWidth"], i["bmHeight"]), bm.GetBitmapBits(True), "raw", "BGRX", 0, 1).save(sys.argv[1])
print("saved", sys.argv[1], w, hh, win32gui.GetWindowText(h)[:90])
