# -*- coding: utf-8 -*-
r"""动态乐谱生成器 - B站动态乐谱视频 -> 完整乐谱 Word(.docx) + PDF 自动生成

用法:
  python drumscore.py --gui                     打开小窗口
  python drumscore.py --url "<B站链接>"         命令行模式
  python drumscore.py --video "<本地视频>"      命令行模式（离线）
选项:
  --out DIR        输出目录（默认 桌面\动态乐谱输出）
  --name NAME      输出文件名（默认用视频标题）
  --fps 10         抽帧帧率
  --format FORMAT  输出格式：both（默认，Word+PDF）、docx（仅 Word）、pdf（仅 PDF）
支持两种动态乐谱视频：
  1) 纵向翻页：整页或大幅谱面向上下滚动/翻页
  2) 底部横向滚谱：上方是演奏画面，底部谱条换行时横向滚动
版式：每页所有谱面无缝拼成一整张图，自动分页；每页无视页边距、
      在整页范围内等比放大到顶住边界即停并居中（铺满全页）。
"""
import os, sys, re, json, time, glob, shutil, subprocess, tempfile, threading, queue
import socket, base64, struct, traceback
import urllib.request, urllib.parse, http.cookiejar

if sys.stdout is None:      # 窗口模式（pythonw / PyInstaller --windowed）下没有控制台
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')

UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36')
DEFAULT_OUT = os.path.join(os.path.expanduser('~'), 'Desktop', '动态乐谱输出')
# 打包后的窗口程序调用 ffmpeg 时不弹出黑色控制台窗口
_NO_WINDOW = {'creationflags': subprocess.CREATE_NO_WINDOW} if os.name == 'nt' else {}

# ---------------- B 站登录状态（Chrome 独立配置，登录一次即可下载 1080P） ----------------
APP_DIR = os.path.join(os.environ.get('LOCALAPPDATA') or os.path.expanduser('~'), 'drumscore')
BILI_PROFILE = os.path.join(APP_DIR, 'bili_profile')
COOKIE_FILE = os.path.join(APP_DIR, 'bili_cookies.json')
LOGIN_PORT = 9222


def record_error():
    """把未捕获异常写入本机日志，便于窗口版 exe 排查。"""
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        with open(os.path.join(APP_DIR, 'error.log'), 'a', encoding='utf-8') as f:
            f.write('\n==== %s ====\n' % time.strftime('%Y-%m-%d %H:%M:%S'))
            f.write(traceback.format_exc())
    except Exception:
        pass


def find_browser():
    cands = [
        os.path.join(os.environ.get('PROGRAMFILES', r'C:\Program Files'),
                     r'Google\Chrome\Application\chrome.exe'),
        os.path.join(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)'),
                     r'Google\Chrome\Application\chrome.exe'),
        os.path.join(os.environ.get('LOCALAPPDATA', ''),
                     r'Google\Chrome\Application\chrome.exe'),
        os.path.join(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)'),
                     r'Microsoft\Edge\Application\msedge.exe'),
        os.path.join(os.environ.get('PROGRAMFILES', r'C:\Program Files'),
                     r'Microsoft\Edge\Application\msedge.exe'),
    ]
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def load_cookies():
    try:
        with open(COOKIE_FILE, 'r', encoding='utf-8') as f:
            d = json.load(f)
        if isinstance(d, dict) and isinstance(d.get('cookies'), dict):
            return d['cookies']
    except Exception:
        pass
    return {}


def save_cookies(cookies):
    os.makedirs(APP_DIR, exist_ok=True)
    with open(COOKIE_FILE, 'w', encoding='utf-8') as f:
        json.dump({'saved_at': time.strftime('%Y-%m-%d %H:%M:%S'),
                   'cookies': cookies}, f, ensure_ascii=False, indent=1)


def has_login():
    return bool(load_cookies().get('SESSDATA'))


def cookie_header():
    c = load_cookies()
    if not c:
        return ''
    return '; '.join('%s=%s' % (k, v) for k, v in c.items())


def _http_json(port, path):
    with urllib.request.urlopen('http://127.0.0.1:%d%s' % (port, path), timeout=3) as r:
        return json.loads(r.read().decode('utf-8'))


class _WS(object):
    """极简 WebSocket 客户端，仅用于读取 Chrome 调试端口里的 Cookie。"""
    def __init__(self, url, timeout=8):
        m = re.match(r'ws://([^/:]+)(?::(\d+))?(/.*)?$', url)
        if not m:
            raise RuntimeError('未知的调试地址：' + url)
        host, port, path = m.group(1), int(m.group(2) or 80), m.group(3) or '/'
        self.sock = socket.create_connection((host, port), timeout=timeout)
        key = base64.b64encode(os.urandom(16)).decode('ascii')
        req = ('GET %s HTTP/1.1\r\nHost: %s:%d\r\nUpgrade: websocket\r\n'
               'Connection: Upgrade\r\nSec-WebSocket-Key: %s\r\n'
               'Sec-WebSocket-Version: 13\r\n\r\n' % (path, host, port, key))
        self.sock.sendall(req.encode('ascii'))
        self.buf = b''
        while b'\r\n\r\n' not in self.buf:
            ch = self.sock.recv(4096)
            if not ch:
                raise RuntimeError('WebSocket 连接失败')
            self.buf += ch
        self.buf = self.buf.split(b'\r\n\r\n', 1)[1]

    def send(self, text):
        data = text.encode('utf-8')
        mask = os.urandom(4)
        head = bytearray([0x81])
        n = len(data)
        if n < 126:
            head.append(0x80 | n)
        elif n < 65536:
            head.append(0x80 | 126)
            head += struct.pack('>H', n)
        else:
            head.append(0x80 | 127)
            head += struct.pack('>Q', n)
        head += mask
        self.sock.sendall(bytes(head) + bytes(b ^ mask[i % 4] for i, b in enumerate(data)))

    def _read(self, n):
        while len(self.buf) < n:
            ch = self.sock.recv(65536)
            if not ch:
                raise RuntimeError('WebSocket 已断开')
            self.buf += ch
        d, self.buf = self.buf[:n], self.buf[n:]
        return d

    def recv(self):
        while True:
            h = self._read(2)
            op = h[0] & 0x0F
            ln = h[1] & 0x7F
            if ln == 126:
                ln = struct.unpack('>H', self._read(2))[0]
            elif ln == 127:
                ln = struct.unpack('>Q', self._read(8))[0]
            if h[1] & 0x80:
                mk = self._read(4)
                data = bytes(b ^ mk[i % 4] for i, b in enumerate(self._read(ln)))
            else:
                data = self._read(ln)
            if op == 9:  # ping -> pong
                mask = os.urandom(4)
                self.sock.sendall(bytes([0x8A, 0x80 | len(data)]) + mask +
                                  bytes(b ^ mask[i % 4] for i, b in enumerate(data)))
                continue
            if op in (1, 2):
                return data.decode('utf-8', 'replace')
            if op == 8:
                raise RuntimeError('WebSocket 已关闭')

    def close(self):
        try:
            self.sock.close()
        except Exception:
            pass


def _fetch_bili_cookies(port):
    for t in _http_json(port, '/json/list'):
        if t.get('type') != 'page' or not t.get('webSocketDebuggerUrl'):
            continue
        ws = _WS(t['webSocketDebuggerUrl'])
        try:
            ws.send(json.dumps({'id': 1, 'method': 'Network.getAllCookies'}))
            deadline = time.time() + 8
            while time.time() < deadline:
                msg = json.loads(ws.recv())
                if msg.get('id') == 1:
                    out = {}
                    for c in (msg.get('result') or {}).get('cookies') or []:
                        if 'bilibili.com' in (c.get('domain') or '') and c.get('name') and c.get('value'):
                            out[c['name']] = c['value']
                    return out
        finally:
            ws.close()
    return {}


def login_bili(log=print, wait_seconds=600):
    """打开 Chrome 独立登录窗口，等用户登录 B 站后保存 Cookie。"""
    browser = find_browser()
    if not browser:
        log('没有找到 Chrome / Edge，请先安装')
        return False
    os.makedirs(BILI_PROFILE, exist_ok=True)
    opened = False
    try:
        _http_json(LOGIN_PORT, '/json/version')
        opened = True
    except Exception:
        pass
    if not opened:
        args = [browser, '--user-data-dir=' + BILI_PROFILE,
                '--remote-debugging-port=%d' % LOGIN_PORT,
                '--remote-allow-origins=*', '--no-first-run',
                '--no-default-browser-check', '--window-size=1100,820',
                'https://passport.bilibili.com/login']
        subprocess.Popen(args)
    log('已打开浏览器登录窗口（%s），请扫码或账号登录 B 站…'
        % os.path.basename(browser))
    t0 = time.time()
    while time.time() - t0 < wait_seconds:
        try:
            ck = _fetch_bili_cookies(LOGIN_PORT)
            if ck.get('SESSDATA'):
                save_cookies(ck)
                log('登录成功，已保存登录状态（下载 1080P 高清）')
                return True
        except Exception:
            pass
        time.sleep(2)
    log('等待登录超时，请重试')
    return False

# ---------------- Word/PDF 版式（与参考文档一致） ----------------
PAGE_W_PT, PAGE_H_PT = 595.28, 841.89   # A4
MARGIN_L, MARGIN_R = 90.0, 90.0
MARGIN_T, MARGIN_B = 73.0, 70.0
IMG_W_PT = 414.0
# 每页图片最大高度（版心高再留 6pt 余量，防止 Word 行高把图挤到下一页）
PAGE_FIT_H_PT = PAGE_H_PT - MARGIN_T - MARGIN_B - 6.0


def find_ffmpeg():
    # 打包后的 exe：优先用内置的 ffmpeg（PyInstaller 解包目录 _MEIPASS/ffmpeg）
    base = getattr(sys, '_MEIPASS', None)
    cands = []
    if base:
        cands += [os.path.join(base, 'ffmpeg', 'ffmpeg.exe'),
                  os.path.join(base, 'ffmpeg.exe')]
    # 源码运行：脚本同级的 ffmpeg_bin / ffmpeg 目录
    here = os.path.dirname(os.path.abspath(__file__))
    cands += [os.path.join(here, 'ffmpeg_bin', 'ffmpeg.exe'),
              os.path.join(here, 'ffmpeg', 'ffmpeg.exe')]
    for c in cands:
        if os.path.isfile(c):
            return c
    c = shutil.which('ffmpeg')
    if c:
        return c
    pats = [
        r'C:\Program Files\ffmpeg*\bin\ffmpeg.exe',
        r'C:\ffmpeg\bin\ffmpeg.exe',
        os.path.expanduser(r'~\AppData\Local\Microsoft\WinGet\Packages\*\**\ffmpeg.exe'),
    ]
    for p in pats:
        g = glob.glob(p, recursive=True)
        if g:
            return g[0]
    return None


# ---------------- B 站下载 ----------------
def _open_view(url, opener, hdr):
    req = urllib.request.Request(url, headers=hdr)
    with opener.open(req, timeout=30) as r:
        return json.loads(r.read().decode('utf-8'))


def bili_resolve(url, log=print):
    """返回 (bvid, title, cid, page_title, video_url)。"""
    m = re.search(r'(BV[0-9A-Za-z]{10})', url)
    if not m:
        # b23.tv 等短链接：先跟随跳转拿到真实地址
        try:
            req = urllib.request.Request(url, headers={'User-Agent': UA})
            with urllib.request.urlopen(req, timeout=20) as r:
                final = r.geturl()
            m = re.search(r'(BV[0-9A-Za-z]{10})', final)
        except Exception:
            pass
    if not m:
        raise RuntimeError('链接里没有找到 BV 号：' + url)
    bvid = m.group(1)
    pidx = 1
    m2 = re.search(r'[?&]p=(\d+)', url)
    if m2:
        pidx = int(m2.group(1))
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    hdr = {'User-Agent': UA, 'Referer': 'https://www.bilibili.com/'}
    ck = cookie_header()
    if ck:
        hdr['Cookie'] = ck
    try:
        opener.open(urllib.request.Request('https://www.bilibili.com/', headers=hdr), timeout=20).read()
    except Exception:
        pass
    view = _open_view('https://api.bilibili.com/x/web-interface/view?bvid=' + bvid, opener, hdr)
    if view.get('code') != 0:
        raise RuntimeError('读取视频信息失败：%s' % view.get('message'))
    data = view['data']
    title = data.get('title') or bvid
    pages = data.get('pages') or []
    if not pages:
        raise RuntimeError('视频没有分P信息')
    pg = pages[min(max(pidx, 1), len(pages)) - 1]
    cid = pg['cid']
    q = ('https://api.bilibili.com/x/player/playurl?bvid=%s&cid=%s&qn=80&fnval=4048&fourk=1'
         % (bvid, cid))
    play = _open_view(q, opener, hdr)
    if play.get('code') != 0:
        raise RuntimeError('取播放地址失败：%s' % play.get('message'))
    d = play.get('data') or {}
    dash = d.get('dash') or {}
    vids = dash.get('video') or []
    if not vids:
        durl = d.get('durl') or []
        if durl:
            return bvid, title, cid, durl[0]['url'], True
        raise RuntimeError('没有可下载的视频流')
    vids.sort(key=lambda v: (v.get('height', 0), 1 if v.get('codecid') == 7 else 0), reverse=True)
    v = vids[0]
    log('视频流清晰度：%dp' % int(v.get('height') or 0))
    u = v.get('baseUrl') or v.get('base_url') or (v.get('backupUrl') or v.get('backup_url') or [None])[0]
    return bvid, title, cid, u, False


def http_download(url, dest, bvid, log=print, tries=3):
    hdr = {'User-Agent': UA, 'Referer': 'https://www.bilibili.com/video/' + (bvid or '')}
    ck = cookie_header()
    if ck:
        hdr['Cookie'] = ck
    for k in range(tries):
        try:
            req = urllib.request.Request(url, headers=hdr)
            with urllib.request.urlopen(req, timeout=120) as r, open(dest, 'wb') as f:
                total = 0
                while True:
                    chunk = r.read(1 << 16)
                    if not chunk:
                        break
                    f.write(chunk)
                    total += len(chunk)
            if total > 10000:
                return total
            log(' 下载得到 %d 字节，重试…' % total)
        except Exception as e:
            log(' 下载出错（%d/%d）：%s' % (k + 1, tries, e))
            time.sleep(2)
    raise RuntimeError('视频下载失败')


# ---------------- 抽帧 + 翻页检测 + 拼接 ----------------
# 提速要点：
# 1) 翻页检测只在 240x135 灰度缩略图上做（ffmpeg 直接输出 rawvideo 流到内存，不落盘）；
# 2) 全尺寸帧只抽取真正需要的：每次翻页的前后两帧 + 每个静止段的 8~10 张中值样本；
# 3) 位移先在缩略图上估，再在原图附近 ±6px 细化，避免原图上做上千次全尺寸比对。
THUMB_W, THUMB_H = 240, 135


def load_thumbnails(ffmpeg, video, fps=10, log=print):
    """ffmpeg 一次解码，输出 240x135 灰度帧流，Python 直接读进内存。"""
    import numpy as np
    log('抽帧检测（%s fps，%dx%d 缩略图）…' % (fps, THUMB_W, THUMB_H))
    cmd = [ffmpeg, '-hide_banner', '-loglevel', 'error', '-i', video,
           '-vf', 'fps=%s,scale=%d:%d' % (fps, THUMB_W, THUMB_H),
           '-pix_fmt', 'gray', '-f', 'rawvideo', 'pipe:1']
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            **_NO_WINDOW)
    fs = THUMB_W * THUMB_H
    frames = []
    try:
        while True:
            data = proc.stdout.read(fs)
            if len(data) < fs:
                break
            frames.append(np.frombuffer(data, dtype=np.uint8).reshape(THUMB_H, THUMB_W))
    finally:
        err = proc.stderr.read().decode('utf-8', 'ignore')
        rc = proc.wait()
    if rc != 0:
        raise RuntimeError('ffmpeg 抽帧失败：' + err[-400:])
    if len(frames) < 5:
        raise RuntimeError('抽到的帧太少（%d），视频可能太短' % len(frames))
    return np.stack(frames, axis=0)


def detect_jumps(thumbs, log=print):
    """在缩略图序列上找翻页点并估计粗略位移（返回 [(帧号, 缩略图位移px)]）。"""
    import numpy as np
    n = len(thumbs)
    diffs = np.zeros(n, dtype=np.float32)
    prev = thumbs[0].astype(np.int16)
    for i in range(1, n):
        cur = thumbs[i].astype(np.int16)
        diffs[i] = float(np.mean(np.abs(cur - prev)))
        prev = cur
    med = float(np.median(diffs))
    thr = max(2.0, med * 8.0)
    idx = np.where(diffs > thr)[0]
    if len(idx) == 0:
        raise RuntimeError('没有检测到翻页。这个视频可能是连续滚动，或页面根本没动')
    # 连续/间隔很近的若干帧变化属于同一次翻页动画的中间态，合并成一个事件：
    # 用动画前最后一帧 pre 和动画结束后第一帧 i（新稳态第一帧）估计整次位移。
    groups = []
    for i in idx.tolist():
        if groups and i - groups[-1][-1] <= 2:
            groups[-1].append(i)
        else:
            groups.append([i])

    def shift(a, b, lo=None, hi=None):
        h, w = a.shape
        x0, x1 = 12, w - 12
        lo = 2 if lo is None else max(2, int(lo))
        hi = h - 20 if hi is None else min(h - 20, int(hi))
        best = (1e18, 0)
        for dy in range(lo, max(lo + 1, hi)):
            aa = a[dy:h, x0:x1]
            bb = b[0:h - dy, x0:x1]
            d = float(np.mean(np.abs(aa - bb)))
            if d < best[0]:
                best = (d, dy)
        return best

    res = []
    for g in groups:
        pre = max(0, g[0] - 1)
        i = min(n - 1, g[-1] + 1)
        if i <= pre:
            continue
        a = thumbs[pre].astype(np.int16)
        b = thumbs[i].astype(np.int16)
        d, dy = shift(a, b)
        if dy < 2:
            log(' 第 %d 帧变化但未找到位移（err=%.1f），跳过' % (i, d))
            continue
        res.append((i, dy, pre, d))
    log('帧数 %d，翻页 %d 次（阈值 %.2f）' % (n, len(res), thr))
    if not res:
        raise RuntimeError('翻页位移估计失败')
    # 修正离群值：个别图案重复匹配到错误位置时，典型位移范围内也会有一个误差
    # 接近的低谷；只有典型范围内的误差不比全局最优差太多时才接受修正，
    # 避免把“翻页动画分成几步、总位移正好偏大”的真实位移改坏。
    if len(res) >= 3:
        med = float(np.median([r[1] for r in res]))
        fixed = []
        for i, dy, pre, d0 in res:
            if dy < 0.5 * med or dy > 1.5 * med:
                a = thumbs[pre].astype(np.int16)
                b = thumbs[i].astype(np.int16)
                d2, nd = shift(a, b, max(2, 0.5 * med),
                               min(a.shape[0] - 20, 1.5 * med))
                if (nd >= 2 and 0.5 * med <= nd <= 1.5 * med and
                        d2 <= d0 * 1.8 + 2.5):
                    log('  第 %d 帧（缩略图）位移 %d px 为离群值（err=%.2f），'
                        '修正为 %d px（err=%.2f）' % (i, dy, d0, nd, d2))
                    fixed.append((i, nd, pre, d2))
                    continue
            fixed.append((i, dy, pre, d0))
        res = fixed
    # (新状态第一帧, 缩略图位移, 旧状态最后一帧, 匹配误差)
    return res


def state_sample_indices(a, b):
    """稳态闭区间 [a, b] 内等距取 5 帧做中值（奇数个，稳健且省时）。"""
    a, b = int(a), int(b)
    if b <= a:
        return [a]
    step = max(1, (b - a) // 5)
    return [a + step * k for k in range(5) if a + step * k <= b]


def extract_selected_frames(ffmpeg, video, indices, out_dir, fps=10, log=print):
    """ffmpeg 一次解码，只导出指定帧号的原画 JPEG；返回 {帧号: 路径}。"""
    indices = sorted(set(int(i) for i in indices))
    os.makedirs(out_dir, exist_ok=True)
    expr = '+'.join('eq(n\\,%d)' % i for i in indices)
    pat = os.path.join(out_dir, 'sel_%05d.jpg')
    cmd = [ffmpeg, '-y', '-hide_banner', '-loglevel', 'error', '-i', video,
           '-vf', 'fps=%s,select=%s' % (fps, expr), '-vsync', '0', '-q:v', '2', pat]
    log('提取所需原画帧 %d 张…' % len(indices))
    p = subprocess.run(cmd, capture_output=True, text=True, **_NO_WINDOW)
    if p.returncode != 0:
        raise RuntimeError('ffmpeg 抽帧失败：' + (p.stderr or '')[-400:])
    fs = sorted(glob.glob(os.path.join(out_dir, 'sel_*.jpg')))
    if len(fs) != len(indices):
        raise RuntimeError('抽帧数不匹配：期望 %d，实际 %d' % (len(indices), len(fs)))
    return dict(zip(indices, fs))


def refine_jumps(full_map, coarse, log=print):
    """在缩略图位移附近，用原画帧逐像素细化，得到精确位移。"""
    import numpy as np
    from PIL import Image

    def load(i):
        return np.asarray(Image.open(full_map[i]).convert('L'), dtype=np.float32)

    first = sorted(full_map)[0]
    full_h = load(first).shape[0]
    scale = full_h / float(THUMB_H)

    def shift(a, b, lo, hi):
        h, w = a.shape
        x0, x1 = 40, w - 40
        lo = max(2, int(lo))
        hi = min(h - 20, int(hi))
        best = (1e18, 0)
        for dy in range(lo, max(lo + 1, hi)):
            aa = a[dy:h, x0:x1]
            bb = b[0:h - dy, x0:x1]
            d = float(np.mean(np.abs(aa - bb)))
            if d < best[0]:
                best = (d, dy)
        return best

    res = []
    for i, dyt, pre, _d in coarse:
        a = load(pre)
        b = load(i)
        est = int(round(dyt * scale))
        d, dy = shift(a, b, est - 6, est + 7)
        if dy < 2:
            log(' 第 %d 帧变化但未找到精确位移（err=%.1f），跳过' % (i, d))
            continue
        res.append((i, dy, pre))
    if not res:
        raise RuntimeError('翻页位移细化失败')
    log('位移合计 %d px，平均 %.1f px' % (sum(dy for _, dy, _ in res),
                                      sum(dy for _, dy, _ in res) / float(len(res))))
    return res


def stitch(full_map, n, jumps, out_png, log=print):
    """jumps: [(新状态第一帧, 精确位移, 旧状态最后一帧)]。"""
    import numpy as np
    from PIL import Image
    intervals = []
    for k in range(len(jumps) + 1):
        s = 0 if k == 0 else jumps[k - 1][0]
        e = jumps[k][2] if k < len(jumps) else n - 1
        intervals.append((s, max(s, e)))
    dys = [dy for _, dy, _ in jumps]

    def load(i):
        return np.asarray(Image.open(full_map[i]).convert('RGB'), dtype=np.uint8)

    states = []
    for s, e in intervals:
        sel = state_sample_indices(s, e)
        arr = np.stack([load(i) for i in sel], axis=0)
        arr.sort(axis=0)  # uint8 原地排序取中位，比 np.median 的 float64 转换快很多
        states.append(arr[len(arr) // 2])
    h = states[0].shape[0]
    canvas = [states[0]]
    for k in range(1, len(states)):
        dy = min(dys[k - 1], h - 1)
        canvas.append(states[k][h - dy:h])
    img = np.concatenate(canvas, axis=0)
    Image.fromarray(img).save(out_png)
    log('拼成长图：%dx%d' % (img.shape[1], img.shape[0]))
    return img


# ---------------- 底部横向滚动谱面模式（动态乐谱：上方演奏画面 + 底部谱条） ----------------
def is_bottom_strip_video(thumbs, log=print):
    """判断是否为「底部横向滚谱」视频：上方演奏画面持续变化，底部谱条大多静止、
    只在换行时横向跳一段。"""
    import numpy as np
    n, h, w = thumbs.shape
    if n < 10:
        return False
    g = thumbs.astype(np.int16)
    top = g[:, :int(h * 0.74), :]
    bot = g[:, int(h * 0.76):, :]
    dt = np.abs(np.diff(top, axis=0)).mean(axis=(1, 2))
    db = np.abs(np.diff(bot, axis=0)).mean(axis=(1, 2))
    top_move = float((dt > 0.6).mean())
    bot_still = float((db < 2.0).mean())
    res = (top_move > 0.45 and bot_still > 0.85 and
           float(dt.mean()) > float(db.mean()) * 1.5)
    if res:
        log('  识别为「底部横向滚谱」模式（上方画面持续变化、底部谱条换行时横向滚动）')
    return res


def _detect_strip_top(path):
    """在整帧里找底部白色谱条的上边界（从底向上扫，行均值 >150 的连续区域）。"""
    import numpy as np
    from PIL import Image
    arr = np.asarray(Image.open(path).convert('RGB'), dtype=np.uint8)
    rm = arr.mean(axis=2).mean(axis=1)
    y = len(rm) - 1
    while y >= 0 and rm[y] > 150:
        y -= 1
    top = y + 1
    if top < int(len(rm) * 0.35) or top > len(rm) - 30:
        return None
    return int(top)


def _strip_gray(path, top):
    """裁出底部谱条并去掉黄色高亮/青色播放线：用 max(R,G,B) 还原白底。"""
    import numpy as np
    from PIL import Image
    arr = np.asarray(Image.open(path).convert('RGB'), dtype=np.uint8)
    strip = arr[top:, :, :]
    return np.clip(np.max(strip, axis=2).astype(np.float32) * (255.0 / 240.0),
                   0, 255).astype(np.uint8)


def _tail_samples(a, b, k=5):
    a, b = int(a), int(b)
    if b <= a:
        return [a]
    return list(range(max(a, b - k + 1), b + 1))


def _horizontal_events(thumbs, log=print):
    """在缩略图底部带上找横向滚动事件；返回 [(pre, i, 估算缩略图位移)]。"""
    import numpy as np
    n, h, w = thumbs.shape
    y0 = int(round(h * 0.76))
    band = thumbs[:, y0:, :].astype(np.int16)
    diff = np.zeros(n, dtype=np.float32)
    for i in range(1, n):
        diff[i] = float(np.mean(np.abs(band[i] - band[i - 1])))
    med = float(np.median(diff))
    thr = max(1.5, med * 10.0)
    idx = np.where(diff > thr)[0]
    groups = []
    for i in idx.tolist():
        if groups and i - groups[-1][-1] <= 2:
            groups[-1].append(i)
        else:
            groups.append([i])

    def coarse_dx(a, b):
        pa = (a < 170).sum(axis=0).astype(np.float32)
        pb = (b < 170).sum(axis=0).astype(np.float32)
        best = (1e18, 0)
        for dx in range(max(2, int(w * 0.20)), int(w * 0.95)):
            d = float(np.mean(np.abs(pa[dx:] - pb[:w - dx])))
            if d < best[0]:
                best = (d, dx)
        return best[1]

    ev = []
    for g in groups:
        pre = max(0, g[0] - 1)
        i = min(n - 1, g[-1] + 1)
        if i <= pre:
            continue
        dx_t = coarse_dx(thumbs[pre, y0:, :], thumbs[i, y0:, :])
        ev.append((pre, i, dx_t))
    log('帧数 %d，底部谱条变化事件 %d 次（阈值 %.2f）' % (n, len(ev), thr))
    return ev


def _horizontal_strip_process(ffmpeg, video, thumbs, fps, work, log=print):
    """底部横向滚谱：检测横向跳行位移、按稳定段中值拼成横向长图、按小节线切行分页。"""
    import numpy as np
    from PIL import Image
    events = _horizontal_events(thumbs, log=log)
    if not events:
        raise RuntimeError('底部谱条没有检测到滚动事件')
    n, th, tw = thumbs.shape

    ev_pre_i = set()
    for pre, i, _dx in events:
        ev_pre_i.add(pre)
        ev_pre_i.add(i)
    t0 = time.time()
    full1 = extract_selected_frames(ffmpeg, video, ev_pre_i,
                                    os.path.join(work, 'strip_ev'), fps=fps, log=log)
    log('  事件原画帧提取完成 %.1fs' % (time.time() - t0))

    # 找到谱条上边界：在若干帧里试，跳过黑屏/片头
    first = sorted(full1)[len(full1) // 2]
    top = _detect_strip_top(full1[first])
    if top is None:
        for k in sorted(full1):
            top = _detect_strip_top(full1[k])
            if top is not None:
                break
    if top is None:
        raise RuntimeError('未找到底部白色谱条')
    log('  底部谱条上边界 y=%d' % top)

    cache = {}

    def strip(idx):
        if idx not in cache:
            cache[idx] = _strip_gray(full1[idx], top)
        return cache[idx]

    fw = strip(first).shape[1]
    scale = fw / float(tw)
    dx_guess = [int(round(dx_t * scale)) for _pre, _i, dx_t in events]
    valid_guess = [d for d in dx_guess if int(fw * 0.2) <= d <= int(fw * 0.95)]
    typical = int(np.median(valid_guess)) if valid_guess else int(fw * 0.65)

    def match_err(a, b, dx):
        if dx <= 0 or dx >= fw:
            return 1e18
        aa = a[:, dx:].astype(np.int16)
        bb = b[:, :fw - dx].astype(np.int16)
        return float(np.mean(np.abs(aa - bb)))

    def refine(center, radius, pre, i):
        a = strip(pre).astype(np.int16)
        b = strip(i).astype(np.int16)
        lo = max(1, center - radius)
        hi = min(fw - 1, center + radius)
        best = (1e18, center)
        for dx in range(lo, hi + 1):
            aa = a[:, dx:].astype(np.int16)
            bb = b[:, :fw - dx].astype(np.int16)
            d = float(np.mean(np.abs(aa - bb)))
            if d < best[0]:
                best = (d, dx)
        return best

    # 先围绕全片典型位移细化；误差大再围绕本事件粗估细化
    t0 = time.time()
    for k, e in enumerate(events):
        pre, i, dx_t = e
        d, dx = refine(typical, 80, pre, i)
        if d > 12.0:
            d2, dx2 = refine(dx_guess[k], 60, pre, i)
            if d2 < d:
                d, dx = d2, dx2
        ok = d <= 12.0
        events[k] = {'pre': pre, 'i': i, 'dx': dx, 'err': d, 'valid': ok}
        if ok:
            log('  第 %d 帧（pre=%d→i=%d）横向位移 %d px，误差 %.2f'
                % (i, pre, i, dx, d))
        else:
            log('  第 %d 帧变化很大但不是有效位移（误差 %.1f），跳过'
                % (i, d))
    log('  横向位移细化 %.1fs' % (time.time() - t0))

    valid = [k for k in range(len(events)) if events[k]['valid']]
    if not valid:
        raise RuntimeError('没有找到有效的横向位移（可能是渐变或动画，不是换行滚动）')
    j0, jL = valid[0], valid[-1]
    vj = [events[k] for k in valid]
    state_start = events[j0 - 1]['i'] if j0 > 0 else 0
    state_end = events[jL + 1]['pre'] if jL + 1 < len(events) else n - 1
    if state_end < state_start:
        state_end = n - 1

    intervals = [(state_start, max(state_start, vj[0]['pre']))]
    for k in range(1, len(vj)):
        intervals.append((vj[k - 1]['i'], max(vj[k - 1]['i'], vj[k]['pre'])))
    intervals.append((vj[-1]['i'], max(vj[-1]['i'], state_end)))

    # 每个稳定段取末尾 5 帧中值（避开过渡帧、去掉移动的青色播放线）
    needed = set()
    for s, e in intervals:
        needed.update(_tail_samples(s, e, 5))
    missing = sorted(needed - set(full1.keys()))
    if missing:
        t0 = time.time()
        full2 = extract_selected_frames(ffmpeg, video, missing,
                                        os.path.join(work, 'strip_states'), fps=fps, log=log)
        log('  稳定段原画帧提取完成 %.1fs' % (time.time() - t0))
        full1.update(full2)
        # 之前缓存的 strip 仍有效；新帧在 strip() 里按需加载

    states = []
    for s, e in intervals:
        sel = _tail_samples(s, e, 5)
        arr = np.stack([strip(idx) for idx in sel], axis=0)
        arr.sort(axis=0)
        states.append(arr[len(arr) // 2])

    canvas = [states[0]]
    for k in range(1, len(states)):
        dx = min(vj[k - 1]['dx'], states[k].shape[1] - 1)
        # 新状态中前 W-dx 列与旧状态右侧重叠，只追加它右边新进入的 dx 列
        canvas.append(states[k][:, states[k].shape[1] - dx:])
    strip_long = np.concatenate(canvas, axis=1)
    Image.fromarray(strip_long).save(os.path.join(work, 'strip_long.png'))
    log('横向拼成长图：%dx%d（%d 个稳定段）'
        % (strip_long.shape[1], strip_long.shape[0], len(states)))

    pages = _layout_strip_pages(strip_long, work, frame_w=fw, log=log)
    return pages, strip_long.shape


def _layout_strip_pages(strip_long, work, frame_w=1920, log=print):
    """把横向长图按小节线切成若干行，再整块排成填满 A4 的页面（不缩放、行间无缝）。"""
    import math
    import numpy as np
    from PIL import Image
    a = np.asarray(strip_long)
    if a.ndim == 3:
        a = a[:, :, 0]
    H, W = a.shape
    ink = a < 220
    # 1) 找五线谱/六线谱横线并聚成谱表纵向范围
    rowfrac = ink.mean(axis=1)
    line_rows = np.where(rowfrac > 0.35)[0].tolist()
    groups = []
    for y in line_rows:
        if groups and y - groups[-1][-1] <= 3:
            groups[-1].append(y)
        else:
            groups.append([y])
    lines = [(g[0], g[-1]) for g in groups]
    staves = []
    for ln in lines:
        if staves and ln[0] - staves[-1][1] <= 25:
            staves[-1] = (staves[-1][0], ln[1])
        else:
            staves.append((ln[0], ln[1]))
    if not staves:
        staves = [(0, H - 1)]
    # 2) 小节线：所有谱表高度内几乎满列都是墨迹的列（符干只覆盖单个谱表，会排除）
    mask = np.ones(W, dtype=bool)
    for s, e in staves:
        mask &= (ink[s:e + 1].mean(axis=0) > 0.85)
    groups = []
    for x in np.where(mask)[0].tolist():
        if groups and x - groups[-1][-1] <= 3:
            groups[-1].append(x)
        else:
            groups.append([x])
    centers = [int(round(sum(g) / float(len(g)))) for g in groups]
    top = staves[0][0]
    text = a[max(0, top - 25):max(1, top - 2)] < 200
    bars = []
    for c in centers:
        if c <= 5:
            continue
        if int(text[:, max(0, c - 2):min(W, c + 45)].sum()) > 10:
            bars.append(c)
    if centers and centers[-1] > W - 80:
        bars.append(centers[-1])
    bars = sorted(set(bars))
    log('  长图 %d px 高、%d px 宽，检出谱线 %d 条、小节线 %d 条'
        % (H, W, len(lines), len(bars)))
    # 3) 贪心切行：目标行宽约 0.625 帧宽，吸附到小节线，避免切在小节中间
    T = int(round(frame_w * 0.625))
    tol = int(round(T * 0.125))
    min_span = int(round(frame_w * 0.42))
    cuts = [0]
    c = 0
    while W - c > T * 1.5:
        t = c + T
        cand = [b for b in bars if abs(b - t) <= tol and b - c >= min_span]
        if not cand:
            cand = [b for b in bars if T - tol <= b - c <= T + tol]
        if not cand:
            # 极端情况：没有小节线可吸附，直接按目标宽度切
            cuts.append(c + T)
            c += T
            continue
        b = min(cand, key=lambda q: abs(q - t))
        cuts.append(b)
        c = b
    cuts.append(W)
    M = 12  # 行内左右各留 12px，包含完整小节线和小节号
    rows = []
    for k in range(len(cuts) - 1):
        x0 = max(0, cuts[k] - M) if k > 0 else 0
        x1 = min(W, cuts[k + 1] + M) if k < len(cuts) - 2 else W
        if x1 - x0 < 20:
            continue
        rows.append(a[:, x0:x1].copy())
    PW = max(r.shape[1] for r in rows)
    PH = int(round(PW * PAGE_H_PT / PAGE_W_PT))
    n = len(rows)
    kmax = max(1, min(8, int(PW / (H * (PAGE_W_PT / PAGE_H_PT)))))
    n_pages = max(1, int(math.ceil(n / float(kmax))))
    base, extra = n // n_pages, n % n_pages
    per_page = [base + (1 if i < extra else 0) for i in range(n_pages)]
    scale = min(1.0, PH / float(max(per_page) * H))
    pages = []
    idx = 0
    for pi, k in enumerate(per_page):
        block = rows[idx:idx + k]
        idx += k
        canvas = Image.new('L', (PW, PH), 255)
        row_h = int(round(H * scale))
        y = (PH - row_h * k) // 2
        for r in block:
            rw = int(round(r.shape[1] * scale))
            rr = Image.fromarray(r)
            if rw != r.shape[1] or row_h != r.shape[0]:
                rr = rr.resize((rw, row_h), Image.LANCZOS)
            canvas.paste(rr, ((PW - rw) // 2, y))
            y += row_h
        pp = os.path.join(work, 'page_%02d.png' % (pi + 1))
        canvas.save(pp)
        pages.append(pp)
    log('  横向谱面共 %d 行，分 %d 页（%s），页面 %dx%d，缩放 %.2f'
        % (n, len(pages), per_page, PW, PH, scale))
    return pages


# ---------------- 每页填满分页（页界落在五线谱间的空白带） ----------------
def compute_page_slices(img, log=print):
    """把拼接好的长图按“每页填满版心”分成若干页。
    返回页边界（像素行号）列表 [0, y1, ..., end]。"""
    import math
    import numpy as np
    a = np.asarray(img.convert('L'), dtype=np.float32)
    h, w = a.shape
    x0, x1 = 40, max(60, w - 20)
    p = (a[:, x0:x1] < 170).sum(axis=1)
    W = float(x1 - x0)
    nz = np.where(p > 0.005 * W)[0]
    end = int(nz[-1]) + 3 if len(nz) else h
    end = min(end, h)
    # 判断“空白带”只看中间 70% 宽度：避开左侧小节号和页面边缘，
    # 同时把行间空隙（只有少数竖线穿过）和真正的谱行间空白区分开，
    # 避免切在谱行中间把一行谱裁成两半。
    xm0, xm1 = int(w * 0.15), max(int(w * 0.15) + 20, int(w * 0.85))
    pm = (a[:, xm0:xm1] < 170).sum(axis=1)
    Wm = float(xm1 - xm0)
    white = pm < 0.003 * Wm
    min_band = max(6, int(round(w * 0.004)))
    bands = []
    s = None
    for y in range(h):
        if white[y] and s is None:
            s = y
        if (not white[y]) and s is not None:
            if y - s >= min_band:
                bands.append((s, y))
            s = None
    if s is not None and h - s >= min_band:
        bands.append((s, h))
    cands = [(s + e) / 2.0 for s, e in bands if 10 < (s + e) / 2.0 < end - 10]
    # 一页能容纳的像素高度：版心高按图片宽度 414pt 等比折算
    cap = PAGE_FIT_H_PT / IMG_W_PT * w
    total = end
    n_pages = max(1, int(math.ceil(total / cap)))
    # 只超出一点点时少排一页（每页缩小不到 8%），避免最后一页几乎空着
    if n_pages > 1 and total / float(n_pages - 1) <= cap * 1.08:
        n_pages -= 1
    target = total / float(n_pages)
    cuts = [0]
    for k in range(1, n_pages):
        t = k * target
        # 页界吸附到五线谱间的空白带（允许 12% 偏移，保持各页高度接近）
        tol = max(24.0, 0.12 * target)
        near = [c for c in cands if t - tol <= c <= t + tol]
        if near:
            c = min(near, key=lambda c: abs(c - t))
        else:
            lo, hi = max(0, int(t - 25)), min(end - 1, int(t + 25))
            if hi <= lo:
                hi = lo + 1
            c = lo + int(np.argmin(pm[lo:hi]))
        c = int(round(c))
        if cuts and c <= cuts[-1]:
            c = min(end - 1, cuts[-1] + 1)
        cuts.append(c)
    cuts.append(end)
    out = [0]
    for c in cuts[1:]:
        if c > out[-1]:
            out.append(c)
    if out[-1] < end:
        out.append(end)
    log('长图 %d px，每页版心可放 %.0f px，共排 %d 页（每页填满、无缝拼接）'
        % (end, cap, len(out) - 1))
    return out


# ---------------- 生成 docx / pdf ----------------
def _fit_size(p, max_w, max_h):
    from PIL import Image
    w, h = Image.open(p).size
    wp = max_w
    hp = wp * h / float(w)
    if hp > max_h:
        hp = max_h
        wp = max_h * w / float(h)
    return wp, hp


def build_docx(pages, out_path, log=print):
    """pages: 每页一张整图的路径列表；一张图一页。
    无视页边距（四边为 0），整页范围内等比放大到顶住上/下或左/右边界即停，
    不超出页面、不裁剪，水平与垂直居中。"""
    from docx import Document
    from docx.shared import Pt, Mm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    # Word 中图片若正好等于页面尺寸，行高取整可能把图挤到下一页；留 0.3pt 余量
    usable_w = PAGE_W_PT - 0.6
    usable_h = PAGE_H_PT - 0.6
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Pt(0)
    sec.right_margin = Pt(0)
    sec.top_margin = Pt(0)
    sec.bottom_margin = Pt(0)
    sec.header_distance = Pt(0)
    sec.footer_distance = Pt(0)
    vAlign = OxmlElement('w:vAlign')  # 整节垂直居中
    vAlign.set(qn('w:val'), 'center')
    sec._sectPr.append(vAlign)
    st = doc.styles['Normal']
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.0
    for i, p in enumerate(pages):
        wp, hp = _fit_size(p, usable_w, usable_h)
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0
        if i > 0:
            para.paragraph_format.page_break_before = True
        para.add_run().add_picture(p, width=Pt(wp), height=Pt(hp))
    doc.save(out_path)
    log('Word 已生成：%s' % out_path)
    return out_path


def build_pdf(pages, out_path, log=print):
    """pages: 每页一张整图的路径列表；一张图一页。
    无视页边距，整页范围内等比放大到顶住上/下或左/右边界即停，
    不超出页面、不裁剪，水平与垂直居中。"""
    try:
        import pymupdf as fitz
    except Exception:
        import fitz  # PyMuPDF
    doc = fitz.open()
    for p in pages:
        wp, hp = _fit_size(p, PAGE_W_PT, PAGE_H_PT)
        x = (PAGE_W_PT - wp) / 2.0
        y = (PAGE_H_PT - hp) / 2.0
        page = doc.new_page(width=PAGE_W_PT, height=PAGE_H_PT)
        rect = fitz.Rect(x, y, x + wp, y + hp)
        page.insert_image(rect, filename=p)
    doc.save(out_path, deflate=True, garbage=3)
    doc.close()
    log('PDF 已生成：%s' % out_path)
    return out_path


# ---------------- 主流程 ----------------
def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|]', ' ', s or '')
    s = re.sub(r'\s+', ' ', s).strip().rstrip('.')
    return (s or 'drumscore')[:120]


def run_pipeline(url=None, video=None, out_dir=DEFAULT_OUT, name=None, fps=10,
                 formats='both', log=print):
    from PIL import Image
    if not url and not video:
        raise RuntimeError('需要提供 --url 或 --video')
    if formats in (None, '', 'both', 'all'):
        fmts = set(['docx', 'pdf'])
    elif formats in ('docx', 'word'):
        fmts = set(['docx'])
    elif formats in ('pdf',):
        fmts = set(['pdf'])
    else:
        raise RuntimeError('不认识的输出格式：%s（可选 both / docx / pdf）' % formats)
    if not out_dir:
        out_dir = DEFAULT_OUT
    os.makedirs(out_dir, exist_ok=True)
    work = tempfile.mkdtemp(prefix='drumscore_')
    T0 = time.time()
    try:
        title = None
        video_path = video
        t = time.time()
        if url:
            log('解析 B 站链接…')
            if has_login():
                log('已读取 B 站登录状态（可下载 1080P 高清）')
            else:
                log('未登录：只能下载 480P；点「登录 B 站（高清）」后可下载 1080P')
            bvid, title, cid, vurl, is_durl = bili_resolve(url, log=log)
            log('《%s》 bvid=%s cid=%s' % (title, bvid, cid))
            video_path = os.path.join(work, 'video.mp4')
            log('下载视频流…')
            http_download(vurl, video_path, bvid, log=log)
            log(' 已下载 %.1f MB（%.1fs）' % (os.path.getsize(video_path) / 1048576.0,
                                            time.time() - t))
        if not title:
            title = os.path.splitext(os.path.basename(video_path))[0]
        ffmpeg = find_ffmpeg()
        if not ffmpeg:
            raise RuntimeError('找不到 ffmpeg，无法抽帧')

        t = time.time()
        thumbs = load_thumbnails(ffmpeg, video_path, fps=fps, log=log)
        log('  缩略图抽帧完成（%d 帧） %.1fs' % (len(thumbs), time.time() - t))

        pages = None
        img_shape = None
        if is_bottom_strip_video(thumbs, log=log):
            t = time.time()
            pages, img_shape = _horizontal_strip_process(
                ffmpeg, video_path, thumbs, fps, work, log=log)
            log('  底部横向谱面处理 %.1fs' % (time.time() - t))
        else:
            t = time.time()
            coarse = detect_jumps(thumbs, log=log)
            log('  翻页检测 %.1fs' % (time.time() - t))

            n = len(thumbs)
            needed = set()
            for k in range(len(coarse) + 1):
                s = 0 if k == 0 else coarse[k - 1][0]
                e = coarse[k][2] if k < len(coarse) else n - 1
                needed.update(state_sample_indices(s, max(s, e)))
            for i, _, pre, _d in coarse:
                needed.add(pre)
                needed.add(i)
            needed.add(0)
            t = time.time()
            full_map = extract_selected_frames(ffmpeg, video_path, needed,
                                               os.path.join(work, 'full'), fps=fps, log=log)
            log('  原画帧提取完成 %.1fs' % (time.time() - t))

            t = time.time()
            jumps = refine_jumps(full_map, coarse, log=log)
            log('  位移细化 %.1fs' % (time.time() - t))

            t = time.time()
            full_png = os.path.join(work, 'full.png')
            img = stitch(full_map, n, jumps, full_png, log=log)
            log('  拼接 %.1fs' % (time.time() - t))
            img_shape = img.shape

            t = time.time()
            ycuts = compute_page_slices(Image.fromarray(img), log=log)
            pages = []
            for i in range(len(ycuts) - 1):
                pp = os.path.join(work, 'page_%02d.png' % (i + 1))
                Image.fromarray(img[ycuts[i]:ycuts[i + 1]]).save(pp)
                pages.append(pp)
        fname = safe_name(name or title)
        docx_path = os.path.join(out_dir, fname + '.docx') if 'docx' in fmts else None
        pdf_path = os.path.join(out_dir, fname + '.pdf') if 'pdf' in fmts else None
        if docx_path:
            build_docx(pages, docx_path, log=log)
        if pdf_path:
            build_pdf(pages, pdf_path, log=log)
        log('  分页与 Word/PDF 生成 %.1fs' % (time.time() - t))
        log('总耗时 %.1fs' % (time.time() - T0))
        return {'title': title, 'name': fname, 'docx': docx_path, 'pdf': pdf_path,
                'pages': len(pages), 'size': img_shape}
    finally:
        shutil.rmtree(work, ignore_errors=True)


# ---------------- 小窗口 GUI ----------------
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title('动态乐谱生成器 — B站动态乐谱 → Word / PDF')
    try:
        base = getattr(sys, '_MEIPASS', None) or os.path.dirname(os.path.abspath(__file__))
        ico = os.path.join(base, 'app.ico')
        if os.path.isfile(ico):
            root.iconbitmap(ico)
    except Exception:
        pass
    root.geometry('640x470')
    root.configure(bg='#f4f4f4')

    tk.Label(root, text='B站视频链接（支持 BV 号 / 完整链接）', bg='#f4f4f4').place(x=14, y=10)
    url_var = tk.StringVar()
    url_entry = tk.Entry(root, textvariable=url_var, width=70)
    url_entry.place(x=14, y=34, width=470)
    btn_paste = tk.Button(root, text='粘贴', width=7, command=lambda: (url_var.set(root.clipboard_get()), None))
    btn_paste.place(x=492, y=30)

    tk.Label(root, text='输出目录', bg='#f4f4f4').place(x=14, y=68)
    out_var = tk.StringVar(value=DEFAULT_OUT)
    out_entry = tk.Entry(root, textvariable=out_var, width=60)
    out_entry.place(x=14, y=92, width=470)
    btn_dir = tk.Button(root, text='选择…', width=7, command=lambda: out_var.set(
        filedialog.askdirectory(initialdir=out_var.get() or DEFAULT_OUT) or out_var.get()))
    btn_dir.place(x=492, y=88)

    tk.Label(root, text='文件名（留空 = 用视频标题）', bg='#f4f4f4').place(x=14, y=126)
    name_var = tk.StringVar()
    tk.Entry(root, textvariable=name_var, width=70).place(x=14, y=150, width=470)
    tk.Label(root, text='每页自动填满', bg='#f4f4f4', fg='#666').place(x=492, y=152)

    tk.Label(root, text='输出格式', bg='#f4f4f4').place(x=14, y=176)
    format_var = tk.StringVar(value='both')
    for lbl, val, xx in (('Word + PDF', 'both', 90), ('仅 Word', 'docx', 210), ('仅 PDF', 'pdf', 310)):
        tk.Radiobutton(root, text=lbl, variable=format_var, value=val,
                       bg='#f4f4f4', activebackground='#f4f4f4').place(x=xx, y=174)

    def go_text():
        return {'both': '开始生成 Word + PDF', 'docx': '开始生成 Word',
                'pdf': '开始生成 PDF'}.get(format_var.get(), '开始生成')

    btn_go = tk.Button(root, text=go_text(), width=22, height=2,
                       bg='#2d7ff9', fg='white', activebackground='#1a5fd0',
                       font=('Microsoft YaHei', 10, 'bold'))
    btn_go.place(x=14, y=210, width=210, height=36)

    btn_open = tk.Button(root, text='打开输出文件夹', width=16, state='disabled',
                         command=lambda: os.startfile(out_var.get()))
    btn_open.place(x=236, y=210, width=140, height=36)

    btn_login = tk.Button(root, text='已登录 B 站（重登）' if has_login() else '登录 B 站（高清）',
                          width=18, height=2, command=lambda: None)
    btn_login.place(x=386, y=210, width=164, height=36)

    status_var = tk.StringVar(value='把链接粘进来，点「开始生成」')
    tk.Label(root, textvariable=status_var, bg='#f4f4f4', fg='#333').place(x=14, y=252)

    log_box = tk.Text(root, height=10, width=76, state='disabled', wrap='word',
                      font=('Consolas', 9))
    log_box.place(x=14, y=278, width=600, height=150)

    q = queue.Queue()

    def log(msg):
        q.put(str(msg))

    def pump():
        try:
            while True:
                msg = q.get_nowait()
                log_box.configure(state='normal')
                log_box.insert('end', msg + '\n')
                log_box.see('end')
                log_box.configure(state='disabled')
                status_var.set(msg[:80])
        except queue.Empty:
            pass
        root.after(120, pump)

    def do_run():
        url = url_var.get().strip()
        if not url:
            messagebox.showwarning('提示', '先把 B 站视频链接粘进来')
            return
        out_dir = out_var.get().strip() or DEFAULT_OUT
        nm = name_var.get().strip() or None
        fmt = format_var.get()
        btn_go.configure(state='disabled', text='生成中…')
        btn_open.configure(state='disabled')
        log_box.configure(state='normal')
        log_box.insert('end', '\n==== 开始：%s ====\n' % time.strftime('%H:%M:%S'))
        log_box.configure(state='disabled')
        status_var.set('生成中…')

        def worker():
            try:
                res = run_pipeline(url=url, out_dir=out_dir, name=nm,
                                   formats=fmt, log=log)
                log('完成！')
                q.put(('DONE', res))
            except Exception as e:
                log('出错：%s' % e)
                q.put(('ERROR', str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def do_login():
        btn_login.configure(state='disabled', text='请在浏览器登录…')
        status_var.set('已打开浏览器登录窗口')

        def worker():
            ok = login_bili(log=log)
            q.put(('LOGIN_DONE', ok))

        threading.Thread(target=worker, daemon=True).start()

    def poll_result():
        try:
            while True:
                item = q.get_nowait()
                if isinstance(item, tuple):
                    kind, payload = item
                    if kind == 'LOGIN_DONE':
                        btn_login.configure(
                            state='normal',
                            text='已登录 B 站（重登）' if payload else '登录 B 站（高清）')
                        status_var.set('登录成功，可下载高清' if payload else '登录未完成')
                    elif kind == 'DONE':
                        btn_go.configure(state='normal', text=go_text())
                        btn_open.configure(state='normal')
                        status_var.set('完成：%s' % payload['name'])
                        files = [x for x in (payload.get('docx'), payload.get('pdf')) if x]
                        messagebox.showinfo('完成', '已生成：\n' + '\n'.join(files))
                    elif kind == 'ERROR':
                        btn_go.configure(state='normal', text=go_text())
                        status_var.set('出错')
                        messagebox.showerror('出错', payload)
                else:
                    log_box.configure(state='normal')
                    log_box.insert('end', str(item) + '\n')
                    log_box.see('end')
                    log_box.configure(state='disabled')
                    status_var.set(str(item)[:80])
        except queue.Empty:
            pass
        root.after(120, poll_result)

    btn_go.configure(command=do_run)
    btn_login.configure(command=do_login)
    format_var.trace_add('write', lambda *_: btn_go.configure(text=go_text())
                         if str(btn_go.cget('state')) != 'disabled' else None)
    poll_result()
    root.mainloop()


# ---------------- 入口 ----------------
def main():
    args = sys.argv[1:]
    if '--login' in args:
        ok = login_bili()
        sys.exit(0 if ok else 1)
    if '--logout' in args:
        try:
            os.remove(COOKIE_FILE)
            print('已清除保存的 B 站登录状态')
        except FileNotFoundError:
            print('当前没有保存的登录状态')
        return
    if not args or '--gui' in args:
        run_gui()
        return
    opts = {'url': None, 'video': None, 'out': DEFAULT_OUT, 'name': None,
            'fps': 10, 'format': 'both'}
    i = 0
    while i < len(args):
        a = args[i]
        if a in ('--url', '--video', '--out', '--name', '--fps', '--format'):
            if i + 1 >= len(args):
                raise SystemExit('%s 缺少参数' % a)
            v = args[i + 1]
            if a == '--fps':
                v = int(v)
            opts[a[2:]] = v
            i += 2
        elif a in ('-h', '--help'):
            print(__doc__)
            return
        else:
            # 直接给链接也行
            if re.search(r'BV[0-9A-Za-z]{10}', a) and not opts['url']:
                opts['url'] = a
            elif os.path.isfile(a) and not opts['video']:
                opts['video'] = a
            else:
                raise SystemExit('不认识的参数：%s' % a)
            i += 1
    res = run_pipeline(url=opts['url'], video=opts['video'], out_dir=opts['out'],
                       name=opts['name'], fps=opts['fps'], formats=opts['format'])
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    try:
        main()
    except SystemExit:
        raise
    except BaseException:
        record_error()
        raise
