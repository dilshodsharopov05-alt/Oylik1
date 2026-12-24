"""Xamir sanagich: DVR kamerasidan ikkala qorg'ichdagi xamirlarni sanaydi.

  python sanagich.py --sozlash      kamera va botga ulanishni sozlash
  python sanagich.py                doimiy ishlash (kompyuter yonganda o'zi ishga tushadi)
  python sanagich.py --sex 2 --fayl v.mp4   tayyor videoda sinash

Qorg'ichning ikkita joyi ham tinmay o'zgarib tursa, u "aylanyapti" hisoblanadi.
Jami aylanish MIN_RUN ga yetganda bitta xamir sanaladi; qisqa yoqishlar yetmaydi.
"""
import argparse
import getpass
import json
import logging
import logging.handlers
import os
import re
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
from collections import deque
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote

import imageio_ffmpeg
import numpy as np

HERE = Path(__file__).resolve().parent
CONFIG = HERE / "sozlama.json"
STATE = HERE / "holat.json"
BOT_URL = "https://oylik1.onrender.com/api/dough"
UZ_TZ = timezone(timedelta(hours=5))

FPS = 5
SIZE = 480
# Har bir sex uchun: ikkala qorg'ich ko'rinadigan qism (x, y, eni, bo'yi - kadrga nisbatan
# ulush) va shu qism 480x480 qilinganda kuzatiladigan joylar (x0, y0, x1, y1, eng kam o'zgarish)
SITES = {
    1: {
        "crop": (1720 / 2560, 760 / 1440, 480 / 2560, 480 / 1440),
        "areas": {
            1: [(45, 200, 130, 290, 0.8), (60, 300, 130, 430, 0.5)],
            2: [(200, 25, 265, 75, 0.8), (178, 70, 215, 135, 0.5)],
        },
    },
    2: {
        "crop": (1680 / 1920, 430 / 1080, 240 / 1920, 340 / 1080),
        "areas": {
            1: [(120, 240, 290, 330, 2.0), (130, 346, 300, 395, 0.3)],
            2: [(210, 125, 262, 155, 1.0), (170, 85, 280, 120, 0.6)],
        },
    },
    3: {
        "crop": (1040 / 1920, 530 / 1080, 400 / 1920, 400 / 1080),
        "areas": {
            1: [(36, 354, 103, 422, 2.0), (72, 404, 136, 428, 2.0)],
            2: [(180, 144, 228, 188, 2.0), (254, 166, 295, 192, 2.0)],
        },
    },
}
MIXERS = {1: "oldingi", 2: "orqadagi"}
WINDOW = 10            # oxirgi shuncha soniyaning 80 foizida harakat bo'lsa, "aylanyapti"
MIN_RUN = 10 * 60      # shuncha soniya aylansa, bitta xamir
PAUSE_AFTER = 60       # sanalgandan keyin shuncha to'xtasa, xamir tugagan
MAX_GAP = 10 * 60      # tasvir bundan uzoq uzilsa, hisob noldan boshlanadi
STALL = 20             # shuncha soniya tasvir kelmasa, qayta ulanadi
SEND_EVERY = 60
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)

log = logging.getLogger("sanagich")


def now_uz():
    return datetime.now(UZ_TZ).replace(tzinfo=None)


def shift_start(moment):
    """Smena boshlanishi: 07:00 yoki 19:00."""
    if moment.hour < 7:
        moment -= timedelta(days=1)
        hour = 19
    else:
        hour = 7 if moment.hour < 19 else 19
    return moment.replace(hour=hour, minute=0, second=0, microsecond=0)


class MixerCounter:
    def __init__(self, run=0, idle=0, counted=False):
        self.run, self.idle, self.counted = run, idle, counted

    def second(self, running):
        """Bir soniyani hisobga oladi; xamir sanalsa True qaytaradi."""
        if running:
            self.run += 1
            self.idle = 0
            if not self.counted and self.run >= MIN_RUN:
                self.counted = True
                return True
        else:
            self.idle += 1
            if not self.counted:
                # Kamayib boradi: yonidan o'tgan odamlar yig'ilib xamir bo'lmaydi
                self.run = max(0, self.run - 1)
            elif self.idle >= PAUSE_AFTER:
                self.run = 0
                self.counted = False
        return False


def is_running(frames, areas):
    for x0, y0, x1, y1, limit in areas:
        part = frames[:, y0:y1, x0:x1].astype(np.int16)
        change = np.abs(np.diff(part, axis=0)).mean(axis=(1, 2))
        if np.median(change) < limit:
            return False
    return True


class Detector:
    """Qisqa harakatlarni (ishchi qo'li, yurib o'tish) aylanishdan ajratadi."""

    def __init__(self, areas):
        self.areas = areas
        self.recent = {m: deque(maxlen=WINDOW) for m in areas}

    def second(self, frames):
        result = {}
        for m, areas in self.areas.items():
            self.recent[m].append(is_running(frames, areas))
            result[m] = sum(self.recent[m]) >= 0.8 * WINDOW
        return result


def ffmpeg_input(source, level="error"):
    cmd = [imageio_ffmpeg.get_ffmpeg_exe(), "-hide_banner", "-v", level, "-nostdin"]
    if source.startswith("rtsp://"):
        cmd += ["-rtsp_transport", "tcp"]
    return cmd + ["-i", source]


def seconds(source, crop, secret=""):
    """Har soniya uchun kadrlar to'plami; tasvir uzilsa yoki qotsa tugaydi."""
    x, y, w, h = crop
    vf = (f"fps={FPS},crop=iw*{w:.6f}:ih*{h:.6f}:iw*{x:.6f}:ih*{y:.6f},"
          f"scale={SIZE}:{SIZE},format=gray")
    proc = subprocess.Popen(
        ffmpeg_input(source) + ["-an", "-vf", vf, "-f", "rawvideo", "-"],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, creationflags=NO_WINDOW,
    )
    alive = [time.monotonic()]
    done = threading.Event()

    def watchdog():
        while not done.wait(1):
            if time.monotonic() - alive[0] > STALL:
                log.warning("Tasvir %s soniya kelmadi, qayta ulanadi", STALL)
                proc.kill()
                return

    def errors():
        for n, line in enumerate(proc.stderr):
            if n < 20:
                text = line.decode("utf-8", "replace").strip()
                log.warning("ffmpeg: %s", text.replace(secret, "***") if secret else text)

    for target in (watchdog, errors):
        threading.Thread(target=target, daemon=True).start()
    size, last = SIZE * SIZE * FPS, None
    try:
        while True:
            data = proc.stdout.read(size)
            if len(data) < size:
                return
            alive[0] = time.monotonic()
            block = np.frombuffer(data, np.uint8).reshape(FPS, SIZE, SIZE)
            yield block if last is None else np.concatenate([last, block])
            alive[0] = time.monotonic()
            last = block[-1:]
    finally:
        done.set()
        proc.kill()
        proc.wait()


def post(key, body):
    req = urllib.request.Request(
        BOT_URL, json.dumps(body).encode(), {"Content-Type": "application/json", "X-Dough-Key": key}
    )
    with urllib.request.urlopen(req, timeout=60) as res:
        return json.load(res)


class Store:
    """Diskda saqlanadigan holat: svet yoki internet o'chsa ham son yo'qolmaydi."""

    def __init__(self, path=STATE):
        self.path = path
        self.lock = threading.Lock()
        self.pending, self.watched = [], {}
        self.counters = {m: MixerCounter() for m in MIXERS}
        self.last_frame = None
        try:
            data = json.loads(path.read_text("utf-8"))
            self.last_frame = datetime.fromisoformat(data["last_frame"]) if data["last_frame"] else None
            self.counters = {m: MixerCounter(*data["counters"][str(m)]) for m in MIXERS}
            self.pending, self.watched = data["pending"], data["watched"]
        except FileNotFoundError:
            pass
        except (ValueError, KeyError, TypeError) as e:
            log.error("holat.json o'qilmadi, noldan boshlanadi: %s", e)

    def save(self):
        with self.lock:
            data = {
                "last_frame": self.last_frame.isoformat() if self.last_frame else None,
                "counters": {m: [c.run, c.idle, c.counted] for m, c in self.counters.items()},
                "pending": self.pending,
                "watched": self.watched,
            }
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps(data), "utf-8")
            os.replace(tmp, self.path)

    def connected(self, now):
        """Uzoq uzilishdan keyin yarim qolgan hisob davom ettirilmaydi."""
        if self.last_frame and abs((now - self.last_frame).total_seconds()) > MAX_GAP:
            self.counters = {m: MixerCounter() for m in MIXERS}

    def second(self, now, running):
        """Bir soniyalik natija; sanalgan qorg'ichlar ro'yxatini qaytaradi."""
        start = str(shift_start(now))
        with self.lock:
            limit = int((now - shift_start(now)).total_seconds()) + 1
            self.watched[start] = min(self.watched.get(start, 0) + 1, limit)
            for old in sorted(self.watched)[:-3]:
                del self.watched[old]
            self.last_frame = now
            counted = [m for m, c in self.counters.items() if c.second(running[m])]
            self.pending += [{"mixer": m, "time": f"{now:%Y-%m-%d %H:%M:%S}"} for m in counted]
        return counted

    def send(self, key):
        with self.lock:
            batches, watched = self.pending[:100], dict(self.watched)
        if not batches and not watched:
            return
        post(key, {"batches": batches, "watched": watched})
        with self.lock:
            del self.pending[:len(batches)]


def sender(store, key, wake):
    while True:
        wake.wait(SEND_EVERY)
        wake.clear()
        try:
            store.send(key)
        except Exception as e:
            log.warning("Botga yuborilmadi, keyinroq qayta uriniladi: %s", e)


def camera_url(cfg):
    # Oqim 2 - yengil (past sifatli) tasvir: eski noutbukka ham og'irlik qilmaydi, sanashga yetadi
    return (f"rtsp://{quote(cfg['login'], safe='')}:{quote(cfg['parol'], safe='')}@{cfg['ip']}:554"
            f"/Streaming/channels/{cfg['kamera']}0{cfg.get('oqim', 2)}")


def run():
    handler = logging.handlers.RotatingFileHandler(
        HERE / "sanagich.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8")
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s", handlers=[handler])
    cfg = json.loads(CONFIG.read_text("utf-8"))
    site = SITES[cfg["sex"]]
    store, wake = Store(), threading.Event()
    threading.Thread(target=sender, args=(store, cfg["kalit"], wake), daemon=True).start()
    log.info("Sanagich ishga tushdi")
    while True:
        saved = time.monotonic()
        first = True
        detector = Detector(site["areas"])
        for frames in seconds(camera_url(cfg), site["crop"], quote(cfg["parol"], safe="")):
            now = now_uz()
            if first:
                log.info("Kameraga ulandi")
                store.connected(now)
                first = False
            counted = store.second(now, detector.second(frames))
            for m in counted:
                log.info("XAMIR: %s qorg'ich", MIXERS[m])
                wake.set()
            if counted or time.monotonic() - saved > 30:
                store.save()
                saved = time.monotonic()
        store.save()
        log.warning("Tasvir uzildi, 10 soniyadan keyin qayta ulanadi")
        time.sleep(10)


def take_picture(cfg, picture):
    """Kameradan bitta rasm oladi; (xato, tasvir haqida ma'lumot) qaytaradi."""
    try:
        res = subprocess.run(
            ffmpeg_input(camera_url(cfg), "info") + ["-frames:v", "1", "-y", str(picture)],
            capture_output=True, timeout=40, creationflags=NO_WINDOW)
    except subprocess.TimeoutExpired:
        return "javob kelmadi", ""
    info = res.stderr.decode("utf-8", "replace").replace(quote(cfg["parol"], safe=""), "***")
    return (info.strip()[-300:] if res.returncode else ""), info


def setup(site_number):
    print("Kamera va botga ulanishni sozlaymiz.\n")
    cfg = {"sex": site_number, "oqim": 2, "login": "", "parol": ""}
    picture = HERE / "kamera.jpg"
    while True:
        cfg["ip"] = input("Kamera yoki Hikvision blokining IP manzili: ").strip()
        cfg["kamera"] = int(input("Kamera raqami [1]: ").strip() or 1)
        if not cfg["login"]:
            cfg["login"] = input("Login [admin]: ").strip() or "admin"
            cfg["parol"] = getpass.getpass("Parol (yozganda ko'rinmaydi): ")
        print("Kameraga ulanmoqda...")
        error, info = take_picture(cfg, picture)
        if error:
            print("ULANMADI:", error, "\nQaytadan kiriting.\n")
            cfg["login"] = ""
            continue
        video = re.search(r"Video:.*?(\d{3,4}x\d{3,4}).*?([\d.]+) fps", info)
        print("Kamera ulandi.", f"Tasvir {video[1]}, {video[2]} kadr/s." if video else "")
        if video and float(video[2]) < 8:
            print("DIQQAT: kadrlar kam. Blok sozlamasida Sub Stream uchun Frame Rate ni 10 yoki undan ko'p qiling.")
        if hasattr(os, "startfile"):
            os.startfile(picture)
        if input("Ochilgan rasmda shu sexning qorg'ichlari ko'rinyaptimi? (ha/yo'q): ").strip().lower().startswith("h"):
            break
        print("Boshqa manzil yoki kamera raqamini kiriting.\n")
    while True:
        cfg["kalit"] = input("Kalit (botga /xamir_kalit deb yozing): ").strip()
        print("Botga ulanmoqda (1 daqiqagacha)...")
        try:
            post(cfg["kalit"], {})
            break
        except (urllib.error.URLError, OSError) as e:
            print("ULANMADI:", "kalit noto'g'ri" if getattr(e, "code", 0) == 401 else e)
    CONFIG.write_text(json.dumps(cfg), "utf-8")
    print("Bot ulandi. Sozlama saqlandi.")


def check_file(path, site):
    detector = Detector(site["areas"])
    counters = {m: MixerCounter() for m in MIXERS}
    totals, active, n = dict.fromkeys(MIXERS, 0), dict.fromkeys(MIXERS, 0), 0
    for n, frames in enumerate(seconds(path, site["crop"]), 1):
        for m, running in detector.second(frames).items():
            active[m] += running
            totals[m] += counters[m].second(running)
    if not n:
        sys.exit("Video ochilmadi")
    for m, name in MIXERS.items():
        print(f"{name}: {active[m]}/{n} soniya aylandi, {totals[m]} xamir")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--sozlash", action="store_true")
    ap.add_argument("--fayl")
    ap.add_argument("--sex", type=int, choices=SITES, default=1)
    args = ap.parse_args()
    if args.fayl:
        logging.basicConfig(level=logging.INFO)
        check_file(args.fayl, SITES[args.sex])
    elif args.sozlash:
        setup(args.sex)
    else:
        run()
