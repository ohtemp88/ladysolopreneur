#!/usr/bin/env python3
"""Private screening video server (runs on the Mac mini).

Serves ONE video file, only to links signed by the Google Apps Script
(HMAC-SHA256 with the shared secret), and opens a free Cloudflare quick
tunnel so the page can reach it over https. Each time it starts it tells
the Apps Script its new tunnel address, so nothing needs editing by hand.

Config: config.json next to this file:
  { "video": "/Users/<you>/ScreeningServer/video.mp4",
    "secret": "<same value as VIDEO_SECRET in Code.gs>",
    "script_url": "https://script.google.com/macros/s/.../exec",
    "port": 8787 }
Needs: python3 (standard library only) and cloudflared on the PATH.
"""
import base64, hashlib, hmac, json, os, re, subprocess, sys, threading, time, urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

HERE = os.path.dirname(os.path.abspath(__file__))
CFG = json.load(open(os.path.join(HERE, 'config.json')))
VIDEO = CFG['video']
SECRET = CFG['secret'].encode()
PORT = int(CFG.get('port', 8787))
CHUNK = 1024 * 1024


def log(*a):
    print(time.strftime('%Y-%m-%d %H:%M:%S'), *a, flush=True)


def sign(text):
    return hmac.new(SECRET, text.encode(), hashlib.sha256).hexdigest()


def valid(token):
    try:
        payload, sig = token.split('.', 1)
        if not hmac.compare_digest(sign(payload), sig):
            return None
        data = json.loads(base64.urlsafe_b64decode(payload + '=' * (-len(payload) % 4)))
        return data if data.get('x', 0) > time.time() else None
    except Exception:
        return None


class Handler(BaseHTTPRequestHandler):
    server_version = 'screening'
    sys_version = ''

    def log_message(self, *a):
        pass

    def _deny(self, code=403):
        self.send_response(code)
        self.send_header('Content-Length', '0')
        self.end_headers()

    def do_HEAD(self):
        self.do_GET(head=True)

    def do_GET(self, head=False):
        u = urlparse(self.path)
        if u.path == '/health':
            body = b'ok'
            self.send_response(200)
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            if not head:
                self.wfile.write(body)
            return
        if u.path != '/video':
            return self._deny(404)
        who = valid(parse_qs(u.query).get('t', [''])[0])
        if not who:
            return self._deny(403)

        size = os.path.getsize(VIDEO)
        start, end = 0, size - 1
        m = re.match(r'bytes=(\d*)-(\d*)', self.headers.get('Range', ''))
        if m:
            if m.group(1):
                start = int(m.group(1))
                if m.group(2):
                    end = min(int(m.group(2)), size - 1)
            elif m.group(2):
                start = max(0, size - int(m.group(2)))
            if start > end:
                self.send_response(416)
                self.send_header('Content-Range', f'bytes */{size}')
                self.end_headers()
                return
            self.send_response(206)
            self.send_header('Content-Range', f'bytes {start}-{end}/{size}')
        else:
            self.send_response(200)
            log('stream start', who.get('e'))
        self.send_header('Content-Type', 'video/mp4')
        self.send_header('Accept-Ranges', 'bytes')
        self.send_header('Content-Length', str(end - start + 1))
        self.send_header('Cache-Control', 'private, no-store')
        self.send_header('Content-Disposition', 'inline')
        self.end_headers()
        if head:
            return
        try:
            with open(VIDEO, 'rb') as f:
                f.seek(start)
                left = end - start + 1
                while left > 0:
                    buf = f.read(min(CHUNK, left))
                    if not buf:
                        break
                    self.wfile.write(buf)
                    left -= len(buf)
        except (BrokenPipeError, ConnectionResetError):
            pass


def register(url):
    body = json.dumps({'action': 'setServer', 'url': url, 'sig': sign(url)}).encode()
    for attempt in range(10):
        try:
            req = urllib.request.Request(CFG['script_url'], data=body,
                                         headers={'Content-Type': 'text/plain;charset=utf-8'})
            res = json.loads(urllib.request.urlopen(req, timeout=30).read())
            log('registered tunnel with the Google script:', url, res)
            if res.get('ok'):
                return
        except Exception as e:
            log('register failed, retrying:', e)
        time.sleep(15)


CURRENT = {'url': None}


def keep_registered():
    # Re-send the address every 30 minutes, in case the script was redeployed or the sheet edited.
    while True:
        time.sleep(1800)
        if CURRENT['url']:
            register(CURRENT['url'])


def tunnel():
    threading.Thread(target=keep_registered, daemon=True).start()
    while True:
        p = subprocess.Popen([CFG.get('cloudflared', 'cloudflared'), 'tunnel', '--no-autoupdate', '--url', f'http://127.0.0.1:{PORT}'],
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
        for line in p.stdout:
            m = re.search(r'https://[a-z0-9-]+\.trycloudflare\.com', line)
            if m and m.group(0) != CURRENT['url']:
                CURRENT['url'] = m.group(0)
                threading.Thread(target=register, args=(m.group(0),), daemon=True).start()
        log('cloudflared exited, restarting in 10s')
        time.sleep(10)


if __name__ == '__main__':
    if not os.path.isfile(VIDEO):
        sys.exit(f'video not found: {VIDEO}')
    threading.Thread(target=tunnel, daemon=True).start()
    log(f'serving {VIDEO} on 127.0.0.1:{PORT}')
    ThreadingHTTPServer(('127.0.0.1', PORT), Handler).serve_forever()
