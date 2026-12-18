"""
Video mirror for PhoneBox (prototype, Windows): shows the window that plays a video (YouTube, Netflix, VLC...) on the
phone, while you work in other windows.

It copies one window of this computer about ten times a second (PrintWindow, the way the Alt+Tab previews are made),
cuts it down to the part that moves (the video) and serves it as a stream on the local network. A "Web page" widget
(Custom HTML with an address) shows it on the phone.

    python video-mirror.py            serves http://<this PC>:8790/<token>/ ; the address is printed at start
    python video-mirror.py --list     lists the windows it can show

Only the address with the token in it shows anything. Pictures travel unencrypted on the local network: use it on a
network you trust. Python with Pillow and NumPy; nothing else is installed.
"""
import argparse
import ctypes
import ctypes.wintypes as wt
import io
import json
import os
import re
import secrets
import socket
import sys
import threading
import time
from collections import deque
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import numpy as np
from PIL import Image

# Windows whose title looks like a video, best first, for when no window has been picked.
VIDEO_TITLES = re.compile(r"YouTube|Netflix|Prime Video|Disney\+|Max\b|HBO|Twitch|Vimeo|Crunchyroll|Plex|Jellyfin|"
                          r"VLC|mpv|Media Player|Películas y TV|Movies & TV|Kick\b|Star\+|Paramount|"
                          # the browsers' floating video window, which keeps playing whatever tab is shown
                          r"Picture.in.[Pp]icture|Imagen en imagen|Pantalla en pantalla|Imagen dentro de imagen", re.I)
PIP_TITLE = re.compile(r"^(Picture.in.[Pp]icture|Imagen en imagen|Pantalla en pantalla|Imagen dentro de imagen)$", re.I)

user32, gdi32, dwmapi, kernel32 = ctypes.windll.user32, ctypes.windll.gdi32, ctypes.windll.dwmapi, ctypes.windll.kernel32
# handles are pointer-sized: without these, ctypes would cut them to 32 bits
for fn, res, args in [
    (user32.GetWindowDC, wt.HDC, [wt.HWND]), (user32.ReleaseDC, ctypes.c_int, [wt.HWND, wt.HDC]),
    (user32.PrintWindow, wt.BOOL, [wt.HWND, wt.HDC, wt.UINT]), (user32.GetClientRect, wt.BOOL, [wt.HWND, ctypes.c_void_p]),
    (user32.IsWindow, wt.BOOL, [wt.HWND]), (user32.IsIconic, wt.BOOL, [wt.HWND]),
    (user32.IsWindowVisible, wt.BOOL, [wt.HWND]), (user32.GetWindow, wt.HWND, [wt.HWND, wt.UINT]),
    (user32.GetWindowTextLengthW, ctypes.c_int, [wt.HWND]),
    (user32.GetWindowTextW, ctypes.c_int, [wt.HWND, wt.LPWSTR, ctypes.c_int]),
    (gdi32.CreateCompatibleDC, wt.HDC, [wt.HDC]), (gdi32.CreateCompatibleBitmap, wt.HBITMAP, [wt.HDC, ctypes.c_int, ctypes.c_int]),
    (gdi32.SelectObject, wt.HGDIOBJ, [wt.HDC, wt.HGDIOBJ]), (gdi32.DeleteObject, wt.BOOL, [wt.HGDIOBJ]),
    (gdi32.DeleteDC, wt.BOOL, [wt.HDC]),
    (gdi32.GetDIBits, ctypes.c_int, [wt.HDC, wt.HBITMAP, wt.UINT, wt.UINT, ctypes.c_void_p, ctypes.c_void_p, wt.UINT]),
    (dwmapi.DwmGetWindowAttribute, ctypes.c_long, [wt.HWND, wt.DWORD, ctypes.c_void_p, wt.DWORD]),
    (kernel32.GetConsoleWindow, wt.HWND, []),
]:
    fn.restype, fn.argtypes = res, args
try:
    user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))  # per-monitor v2: real pixels, not scaled ones
except Exception:
    pass
# Windows rounds short sleeps up to its 15.6 ms tick by default: at 30 pictures a second that alone lost a third of
# them. 1 ms ticks while this runs.
ctypes.windll.winmm.timeBeginPeriod(1)

PW_CLIENTONLY, PW_RENDERFULLCONTENT = 1, 2
IDLE_FPS = 2  # pictures a second while the page is off the phone's screen
DWMWA_CLOAKED = 14


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [("biSize", wt.DWORD), ("biWidth", wt.LONG), ("biHeight", wt.LONG), ("biPlanes", wt.WORD),
                ("biBitCount", wt.WORD), ("biCompression", wt.DWORD), ("biSizeImage", wt.DWORD),
                ("biXPelsPerMeter", wt.LONG), ("biYPelsPerMeter", wt.LONG), ("biClrUsed", wt.DWORD),
                ("biClrImportant", wt.DWORD)]


def title_of(hwnd):
    n = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value


def windows():
    """Visible top-level windows with a title, front to back (minimized ones included)."""
    found = []

    @ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    def each(hwnd, _):
        if not user32.IsWindowVisible(hwnd):
            return True
        title = title_of(hwnd)
        # an owned window is a dialog or a tool window, except a browser's picture-in-picture window
        if user32.GetWindow(hwnd, 4) and not PIP_TITLE.match(title.strip()):  # GW_OWNER
            return True
        cloaked = wt.DWORD()
        dwmapi.DwmGetWindowAttribute(hwnd, DWMWA_CLOAKED, ctypes.byref(cloaked), ctypes.sizeof(cloaked))
        if cloaked.value or not title.strip() or title in ("Program Manager",):
            return True
        found.append({"hwnd": int(hwnd), "title": title, "minimized": bool(user32.IsIconic(hwnd))})
        return True

    user32.EnumWindows(each, 0)
    return found


def guess_video_window():
    found = [w for w in windows() if VIDEO_TITLES.search(w["title"])]
    # a picture-in-picture window first: it plays on while the browser shows another tab
    for w in found:
        if PIP_TITLE.match(w["title"].strip()):
            return w["hwnd"]
    return found[0]["hwnd"] if found else None


def grab(hwnd):
    """The window's client area as an RGB image, also while it is behind other windows. None when it can't be read."""
    rect = wt.RECT()
    if not user32.GetClientRect(hwnd, ctypes.byref(rect)):
        return None
    w, h = rect.right, rect.bottom
    if w < 16 or h < 16:
        return None
    wdc = user32.GetWindowDC(hwnd)
    mdc = gdi32.CreateCompatibleDC(wdc)
    bmp = gdi32.CreateCompatibleBitmap(wdc, w, h)
    old = gdi32.SelectObject(mdc, bmp)
    try:
        if not user32.PrintWindow(hwnd, mdc, PW_CLIENTONLY | PW_RENDERFULLCONTENT):
            return None
        bi = BITMAPINFOHEADER(ctypes.sizeof(BITMAPINFOHEADER), w, -h, 1, 32, 0, 0, 0, 0, 0, 0)
        buf = ctypes.create_string_buffer(w * h * 4)
        if not gdi32.GetDIBits(mdc, bmp, 0, h, buf, ctypes.byref(bi), 0):
            return None
        return Image.frombuffer("RGB", (w, h), buf, "raw", "BGRX", 0, 1)
    finally:
        gdi32.SelectObject(mdc, old)
        gdi32.DeleteObject(bmp)
        gdi32.DeleteDC(mdc)
        user32.ReleaseDC(hwnd, wdc)


class MotionCrop:
    """Finds the part of the window that moves (the video) and keeps the crop steady: a browser shows the page around
    it, and only the video is wanted. While nothing moves (a paused video) the last crop stays."""
    CELL = 16

    def __init__(self):
        self.prev = None
        self.heat = None
        self.box = None  # (left, top, right, bottom) in window pixels
        self.size = None

    def update(self, img):
        small = np.asarray(img.convert("L").resize((max(1, img.width // self.CELL), max(1, img.height // self.CELL)),
                                                   Image.BILINEAR), dtype=np.float32)
        if self.size != img.size or self.prev is None or self.prev.shape != small.shape:
            self.size, self.prev, self.heat, self.box = img.size, small, np.zeros_like(small), None
            return
        moved = np.abs(small - self.prev) > 4
        self.prev = small
        self.heat = self.heat * 0.97 + moved
        hot = self.heat > 4  # moved on several recent frames: a video, not a single scroll or hover
        if moved.sum() < 6 or hot.sum() < 6:
            return
        rows, cols = np.where(hot.any(axis=1))[0], np.where(hot.any(axis=0))[0]
        box = (int(cols[0]) * self.CELL, int(rows[0]) * self.CELL,
               min(img.width, (int(cols[-1]) + 1) * self.CELL), min(img.height, (int(rows[-1]) + 1) * self.CELL))
        # it only grows: in a video with a still background (someone talking) only part of it moves at a time. A new
        # window or a resize starts over (see Mirror.run).
        if self.box:
            box = (min(box[0], self.box[0]), min(box[1], self.box[1]), max(box[2], self.box[2]), max(box[3], self.box[3]))
        if (box[2] - box[0]) * (box[3] - box[1]) >= 0.04 * img.width * img.height:
            self.box = box

    def apply(self, img):
        return img.crop(self.box) if self.box else img


class Mirror:
    def __init__(self, fps, width, quality):
        self.fps, self.width, self.quality = fps, width, quality
        self.hwnd = None          # picked on the phone; None = the first window that looks like a video
        self.last_seen = None     # the last window shown
        self.crop = True
        self.cropper = MotionCrop()
        self.frame = None         # latest JPEG
        self.seq = 0
        self.status = "starting"
        self.title = ""
        self.viewers = 0
        self.made = deque(maxlen=120)   # when the last pictures were made, and sent: pictures a second for /state
        self.sent = deque(maxlen=120)
        self.active = set()             # the streams open now, by the "t" the page opened them with
        self.idle = set()               # those whose page is off the phone's screen
        self.wake = threading.Event()
        self.cond = threading.Condition()
        threading.Thread(target=self.run, daemon=True).start()

    @staticmethod
    def rate(times):
        now = time.monotonic()
        return round(sum(1 for t in list(times) if now - t <= 2) / 2, 1)

    def target(self):
        if self.hwnd and user32.IsWindow(self.hwnd):
            return self.hwnd
        self.hwnd = None
        return guess_video_window()

    def run(self):
        last_target = None
        due = time.perf_counter()  # when the next picture is due: a steady beat, not "wait after each one"
        while True:
            started = time.perf_counter()
            if self.viewers == 0:
                time.sleep(0.3)
                continue
            hwnd = self.target()
            if hwnd != last_target:
                self.cropper = MotionCrop()
                last_target = hwnd
            jpeg, status, title = None, "ok", ""
            if hwnd:
                self.last_seen = hwnd
            if not hwnd:
                # the window that showed the video is still there, its title no longer says so: the browser shows
                # another tab, and it draws only the tab that is shown
                gone = not (self.last_seen and user32.IsWindow(self.last_seen))
                status = "no-window" if gone else "other-tab"
                title = "" if gone else title_of(self.last_seen)
            else:
                title = title_of(hwnd)
                if user32.IsIconic(hwnd):
                    status = "minimized"
                else:
                    img = grab(hwnd)
                    if img is None:
                        status = "unreadable"
                    else:
                        self.cropper.update(img)
                        if self.crop:
                            img = self.cropper.apply(img)
                        if img.width > self.width:
                            img = img.resize((self.width, max(1, round(img.height * self.width / img.width))),
                                             Image.BILINEAR)
                        out = io.BytesIO()
                        # 4:4:4: full colour detail (the default halves it, which smears reds and blues)
                        img.save(out, "JPEG", quality=self.quality, subsampling=0)
                        jpeg = out.getvalue()
            with self.cond:
                self.status, self.title = status, title
                if jpeg:
                    self.frame = jpeg
                    self.seq += 1
                    self.made.append(time.monotonic())
                self.cond.notify_all()
            # full speed while some page shows the picture, a couple a second while every one is off screen; a page
            # coming back wakes it at once
            fps = self.fps if self.on_screen() else min(self.fps, IDLE_FPS)
            now = time.perf_counter()
            # a picture that took long moves the beat on rather than rushing the next ones out to catch up
            due = max(due + 1 / fps, now) if due >= started - 1 / fps else now + 1 / fps
            if self.wake.wait(max(0.0, due - now)):
                due = time.perf_counter()
            self.wake.clear()

    def on_screen(self):
        with self.cond:
            return any(s not in self.idle for s in self.active)


PAGE = r"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Video mirror</title>
<style>
  html, body { margin: 0; height: 100%; background: #000; color: #e5e7eb; font: 500 15px system-ui, sans-serif;
               overflow: hidden; user-select: none; -webkit-user-select: none; }
  #v { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: contain; }
  #msg { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; text-align: center;
         padding: 20px; color: #9ca3af; font-size: 18px; }
  #bar { position: absolute; left: 0; right: 0; bottom: 0; display: flex; gap: 8px; align-items: center; padding: 8px;
         background: linear-gradient(transparent, rgba(0,0,0,.85)); transition: opacity .3s; }
  #bar.hide { opacity: 0; pointer-events: none; }
  #title { flex: 1; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; font-size: 13px; color: #cbd5e1; }
  button { border: 0; border-radius: 10px; padding: 8px 12px; background: rgba(255,255,255,.14); color: inherit;
           font: inherit; }
  button.on { background: #2563eb; }
  #list { position: absolute; inset: 0; background: rgba(0,0,0,.92); overflow: auto; display: none; padding: 10px; }
  #list.open { display: block; }
  #list div { padding: 12px; border-bottom: 1px solid #222; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  #list div.cur { color: #60a5fa; }
</style>
<img id="v" alt=""><div id="msg"></div>
<div id="bar"><span id="title"></span><button id="crop"></button><button id="pick"></button></div>
<div id="list"></div>
<script>
  const es = /^es\b/i.test(navigator.language || '');
  const T = es ? { crop: 'Solo el video', pick: 'Ventana', auto: 'Automática (la que parezca un video)',
                   none: 'No encuentro una ventana con un video. Tocá «Ventana» para elegir una.',
                   minimized: 'La ventana está minimizada: restaurala (puede quedar detrás de otras).',
                   unreadable: 'No se puede leer esa ventana.', off: 'No llego a la PC…',
                   otherTab: 'El navegador está mostrando otra pestaña, y solo dibuja la que está a la vista. ' +
                             'Volvé a la pestaña del video, pasala a una ventana propia (arrastrala afuera) ' +
                             'o usá «Imagen en imagen».' }
               : { crop: 'Video only', pick: 'Window', auto: 'Automatic (whichever looks like a video)',
                   none: 'No window with a video found. Tap “Window” to pick one.',
                   minimized: 'The window is minimized: restore it (it may stay behind others).',
                   unreadable: 'That window cannot be read.', off: 'Cannot reach the PC…',
                   otherTab: 'The browser shows another tab, and it draws only the one that is shown. ' +
                             'Go back to the video\'s tab, drag it out into a window of its own, ' +
                             'or use Picture-in-Picture.' };
  const $ = (id) => document.getElementById(id);
  let state = {}, hideTimer = 0, streamAt = 0, onScreen = true;
  $('crop').textContent = T.crop; $('pick').textContent = T.pick;
  // the stream's id ("t"): the page tells the mirror by it whether it is on the screen
  const tellRate = () => fetch('rate?t=' + streamAt + '&on=' + (onScreen ? 1 : 0), { cache: 'no-store' }).catch(() => {});
  function startStream() { streamAt = Date.now(); $('v').src = 'stream?t=' + streamAt; if (!onScreen) tellRate(); }
  $('v').onerror = () => setTimeout(startStream, 2000);
  // The panel keeps the other pages' widgets loaded. While this one is off the phone's screen the mirror slows down to
  // a couple of pictures a second, so the computer and the Wi-Fi rest; it is not stopped, so a page that comes back
  // shows a picture at once.
  // After a swipe the IntersectionObserver tells at once. After a jump to a far page (the page dots, /api/goto) the
  // WebView tells a frame that comes back on screen up to ten seconds late, so it shows two pictures a second until then.
  // Animation frames are no better: they keep running on the pages next to the one shown.
  new IntersectionObserver((entries) => {
    const now = entries[entries.length - 1].isIntersecting;
    if (now !== onScreen) { onScreen = now; tellRate(); }
  }).observe(document.documentElement);
  startStream();
  function showBar() { $('bar').classList.remove('hide'); clearTimeout(hideTimer); hideTimer = setTimeout(() => $('bar').classList.add('hide'), 4000); }
  document.addEventListener('pointerdown', (e) => { if (!$('list').contains(e.target)) showBar(); });
  showBar();
  async function call(path) { const r = await fetch(path, { cache: 'no-store' }); return r.json(); }
  async function poll() {
    try { state = await call('state'); } catch (_) { state = { status: 'off' }; }
    // a stream that ended (the mirror restarted, the Wi-Fi dropped) leaves the last picture without an error:
    // when the mirror counts no viewer, this page isn't getting pictures, so ask again
    if (state.viewers === 0 && Date.now() - streamAt > 3000) startStream();
    $('title').textContent = state.title || '';
    $('crop').classList.toggle('on', !!state.crop);
    const m = { 'no-window': T.none, minimized: T.minimized, unreadable: T.unreadable, off: T.off,
                'other-tab': T.otherTab }[state.status];
    $('msg').textContent = m || '';
    $('v').style.opacity = m ? '.25' : '1';
  }
  setInterval(poll, 1500); poll();
  $('crop').onclick = async () => { await call('crop?on=' + (state.crop ? 0 : 1)); poll(); showBar(); };
  $('pick').onclick = async () => {
    const list = $('list'), ws = await call('windows');
    list.replaceChildren();
    const add = (text, hwnd, cur) => {
      const d = document.createElement('div'); d.textContent = text; if (cur) d.className = 'cur';
      d.onclick = async () => { await call('pick?hwnd=' + hwnd); list.classList.remove('open'); poll(); };
      list.append(d);
    };
    add('✨ ' + T.auto, 0, !state.picked);
    for (const w of ws) add((w.minimized ? '🗕 ' : '') + w.title, w.hwnd, w.hwnd === state.hwnd);
    list.classList.add('open');
  };
</script>
"""


def make_handler(mirror, token):
    prefix = "/" + token + "/"

    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, *args):
            pass

        def send(self, code, body, ctype):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def json(self, obj):
            self.send(200, json.dumps(obj).encode(), "application/json")

        def do_GET(self):
            url = urlparse(self.path)
            if not url.path.startswith(prefix):
                return self.send(404, b"not found", "text/plain")
            route, q = url.path[len(prefix):], parse_qs(url.query)
            if route == "":
                return self.send(200, PAGE.encode(), "text/html; charset=utf-8")
            if route == "state":
                hwnd = mirror.target()
                return self.json({"status": mirror.status, "title": mirror.title, "crop": mirror.crop,
                                  "hwnd": hwnd or 0, "picked": bool(mirror.hwnd), "viewers": mirror.viewers,
                                  "fpsMade": Mirror.rate(mirror.made), "fpsSent": Mirror.rate(mirror.sent),
                                  "kb": len(mirror.frame or b"") // 1024, "onScreen": mirror.on_screen()})
            if route == "windows":
                console = kernel32.GetConsoleWindow() or 0
                return self.json([w for w in windows() if w["hwnd"] != console])
            if route == "pick":
                hwnd = int((q.get("hwnd") or ["0"])[0] or 0)
                mirror.hwnd = hwnd if hwnd and user32.IsWindow(hwnd) else None
                return self.json({"ok": True})
            if route == "crop":
                mirror.crop = (q.get("on") or ["1"])[0] == "1"
                mirror.cropper = MotionCrop()  # turning it on again finds the video afresh
                return self.json({"ok": True})
            if route == "frame.jpg":
                return self.send(200, mirror.frame or b"", "image/jpeg") if mirror.frame else self.send(204, b"", "image/jpeg")
            if route == "stream":
                return self.stream((q.get("t") or [""])[0])
            if route == "rate":
                sid, on = (q.get("t") or [""])[0], (q.get("on") or ["1"])[0] == "1"
                if sid:
                    with mirror.cond:
                        (mirror.idle.discard if on else mirror.idle.add)(sid)
                    mirror.wake.set()
                return self.json({"ok": True})
            return self.send(404, b"not found", "text/plain")

        def stream(self, sid):
            self.send_response(200)
            self.send_header("Content-Type", "multipart/x-mixed-replace; boundary=frame")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            self.end_headers()
            self.close_connection = True
            # A phone's Wi-Fi goes quiet for up to a second every so often (seen on 2.4 GHz). With Windows' large send
            # buffer the pictures made meanwhile then arrive late, in a rush; a small one holds the writer back
            # instead, so after the pause the phone gets the picture of now.
            self.wfile.flush()
            self.connection.setsockopt(socket.SOL_SOCKET, socket.SO_SNDBUF, 64 * 1024)
            sid = sid or secrets.token_hex(4)
            with mirror.cond:
                mirror.viewers += 1
                mirror.active.add(sid)
            mirror.wake.set()
            seen = -1
            try:
                while True:
                    with mirror.cond:
                        mirror.cond.wait_for(lambda: mirror.seq != seen, timeout=5)
                        jpeg, seen = mirror.frame, mirror.seq
                    if not jpeg:
                        continue
                    self.wfile.write(b"--frame\r\nContent-Type: image/jpeg\r\nContent-Length: " +
                                     str(len(jpeg)).encode() + b"\r\n\r\n" + jpeg + b"\r\n")
                    self.wfile.flush()
                    mirror.sent.append(time.monotonic())
            except (BrokenPipeError, ConnectionError, OSError):
                pass
            finally:
                with mirror.cond:
                    mirror.viewers -= 1
                    mirror.active.discard(sid)
                    mirror.idle.discard(sid)

    return Handler


def local_addresses():
    found = []
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if not ip.startswith("127.") and ip not in found:
                found.append(ip)
    except OSError:
        pass
    return found


def token_file():
    d = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "PhoneBox" / "video-mirror"
    d.mkdir(parents=True, exist_ok=True)
    return d / "token"


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--port", type=int, default=8790)
    ap.add_argument("--fps", type=float, default=30, help="pictures a second, 1 to 60")
    ap.add_argument("--width", type=int, default=960, help="largest width sent to the phone, in pixels")
    ap.add_argument("--quality", type=int, default=85, help="JPEG quality, 30 to 95")
    ap.add_argument("--list", action="store_true", help="list the windows it can show and exit")
    args = ap.parse_args()
    if args.list:
        for w in windows():
            mark = "*" if VIDEO_TITLES.search(w["title"]) else " "
            print(f"{mark} {w['hwnd']:>10}  {'(minimized) ' if w['minimized'] else ''}{w['title']}")
        return
    tf = token_file()
    token = tf.read_text().strip() if tf.exists() else ""
    if not re.fullmatch(r"[A-Za-z0-9_-]{16,}", token):
        token = secrets.token_urlsafe(16)
        tf.write_text(token)
    mirror = Mirror(max(1.0, min(args.fps, 60.0)), max(160, args.width), max(30, min(args.quality, 95)))
    server = ThreadingHTTPServer(("0.0.0.0", args.port), make_handler(mirror, token))
    server.daemon_threads = True
    print("Video mirror: open on the phone (Web page widget):")
    for ip in local_addresses() or ["<this PC's address>"]:
        print(f"  http://{ip}:{args.port}/{token}/")
    sys.stdout.flush()
    server.serve_forever()


if __name__ == "__main__":
    main()
