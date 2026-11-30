"""
updater.py
==========
ระบบเช็คอัปเดต + อัปเดตตัวเองจาก GitHub Releases (v0.4.0)

**เช็ค**: เรียก GitHub API หา release ล่าสุดของ repo แล้วเทียบ tag กับ APP_VERSION
ที่ฝังอยู่ในตัวโปรแกรม (version.py) — ไม่ต้องล็อกอินเพราะ repo เป็น public

**อัปเดตตัวเอง**: ไฟล์ .exe ที่กำลังรันอยู่เขียนทับตัวเองไม่ได้ (Windows lock ไว้)
ใช้เทคนิคมาตรฐานของโปรแกรม self-update ทั่วไป:
  1. ดาวน์โหลด .exe เวอร์ชันใหม่มาวางข้างๆ (ชื่อ .update.exe)
  2. เขียนสคริปต์ .bat เล็กๆ ที่วนพยายาม move ทับไฟล์เดิม (จะสำเร็จก็ต่อเมื่อ
     โปรแกรมเดิมปิดไปแล้วเท่านั้น — ใช้การ move ล้มเหลวเป็นตัวรอในตัว)
     แล้วเปิดโปรแกรมใหม่ให้เอง เสร็จแล้วลบตัวสคริปต์ทิ้ง
  3. spawn สคริปต์แบบ detached (ไม่ตายตามโปรแกรมแม่) แล้วปิดตัวเอง

**v1.5.0 — แบบติดตั้ง**: Release แนบ 2 ไฟล์ — ตัวติดตั้ง (SETUP_ASSET_NAME) และ .exe ไฟล์เดียว
(ASSET_NAME, ไว้ให้ตัวอัปเดตของ v1.4.x ที่หาไฟล์ชื่อนี้) ตั้งแต่ v1.5.0 อัปเดตผ่านตัวติดตั้งเสมอ:
ดาวน์โหลดตัวติดตั้ง -> รอโปรแกรมนี้ปิดสนิท -> รันตัวติดตั้งแบบเงียบ -> ตัวติดตั้งเปิดโปรแกรมใหม่ให้เอง
แบบไฟล์เดียวที่เจอตัวติดตั้งใน Release จะถูกเสนอให้ "เปลี่ยนเป็นแบบติดตั้ง" แม้เลขเวอร์ชันเท่ากัน
(migrate) และคัดลอกค่าตั้งไปให้ก่อนติดตั้ง
"""

from __future__ import annotations

import json
import logging
import os
import re
import subprocess
import sys
import threading
import urllib.request
from pathlib import Path

from version import APP_VERSION

logger = logging.getLogger("updater")

REPO = "phatwichpp-glitch/autoclickcropwat"
ASSET_NAME = "CropWatAutoRunner.exe"
SETUP_ASSET_NAME = "CropWatAutoRunner-Setup.exe"
API_LATEST = f"https://api.github.com/repos/{REPO}/releases/latest"


class UpdateError(Exception):
    """อัปเดตไม่ได้ด้วยเหตุที่อธิบายให้ผู้ใช้เข้าใจได้ (ไม่ใช่ bug)"""


def _version_tuple(v: str) -> tuple[int, ...]:
    nums = re.findall(r"\d+", v or "")
    return tuple(int(n) for n in nums[:3]) if nums else (0,)


def check_for_update() -> dict:
    """คืน dict สถานะเวอร์ชัน — ห้าม raise เด็ดขาด (frontend เรียกทุกครั้งที่เปิด
    โปรแกรม ถ้าออฟไลน์/GitHub ล่มก็แค่รายงานว่าเช็คไม่ได้ ไม่ใช่ error ของระบบ)"""
    result = {
        "current": APP_VERSION,
        "latest": None,
        "update_available": False,
        "notes": "",
        "asset_url": None,
        "error": None,
        # v1.5.0: True = แบบไฟล์เดียวที่จะเปลี่ยนเป็นแบบติดตั้ง (อาจเป็นเลขเวอร์ชันเดียวกัน)
        "migrate": False,
    }
    try:
        req = urllib.request.Request(
            API_LATEST,
            headers={"User-Agent": "CropWatAutoRunner", "Accept": "application/vnd.github+json"},
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.load(resp)
        latest_tag = (data.get("tag_name") or "").lstrip("v")
        assets = {a.get("name"): a.get("browser_download_url") for a in data.get("assets", [])}
        exe_url, setup_url = assets.get(ASSET_NAME), assets.get(SETUP_ASSET_NAME)
        result["notes"] = (data.get("body") or "")[:2000]
    except Exception as api_exc:  # noqa: BLE001
        # v1.1.1 — GitHub API แบบไม่ล็อกอินจำกัด 60 ครั้ง/ชั่วโมง "ต่อ IP" เครื่องที่อยู่ใน
        # เน็ตเดียวกัน (สำนักงาน/มหาวิทยาลัย) ใช้โควตาร่วมกันจนหมดเร็ว → ได้ 403 แล้วเช็ค
        # ไม่ได้ (อาการจริงจากผู้ใช้: บางเครื่องกดเช็คแล้วไม่ขึ้นเวอร์ชันใหม่) — ถอยไปอ่าน
        # tag ล่าสุดจากหน้าเว็บ Releases (redirect ไป /releases/tag/vX.Y.Z ไม่ติดโควตา API)
        # แล้วสร้างลิงก์ดาวน์โหลดจากชื่อ tag ตรงๆ (release ทุกตัวแนบไฟล์ชื่อเดียวกันเสมอ)
        logger.warning("เช็คอัปเดตผ่าน API ไม่สำเร็จ (%s) — ลองผ่านหน้า Releases แทน", api_exc)
        try:
            latest_tag = _latest_tag_from_web()
        except Exception as web_exc:  # noqa: BLE001 -- ออฟไลน์/GitHub ล่ม = เช็คไม่ได้เฉยๆ
            logger.warning("เช็คอัปเดตผ่านหน้า Releases ไม่สำเร็จ: %s", web_exc)
            result["error"] = f"เช็คอัปเดตไม่สำเร็จ (ดูอินเทอร์เน็ต): {api_exc}"
            return result
        base = f"https://github.com/{REPO}/releases/download/v{latest_tag}/"
        exe_url = base + ASSET_NAME
        # ตัวติดตั้งมีตั้งแต่ v1.5.0 — ก่อนหน้านั้นมีแต่ .exe
        setup_url = base + SETUP_ASSET_NAME if _version_tuple(latest_tag) >= (1, 5, 0) else None
        result["notes"] = "รายละเอียดการเปลี่ยนแปลงดูได้ที่หน้า Releases ของโปรแกรมบน GitHub"
    result["latest"] = latest_tag
    newer = _version_tuple(latest_tag) > _version_tuple(APP_VERSION)
    import app_paths

    if app_paths.is_installed():
        result["asset_url"] = setup_url
        result["update_available"] = setup_url is not None and newer
    elif setup_url and app_paths.is_frozen() and _version_tuple(latest_tag) >= _version_tuple(APP_VERSION):
        result["asset_url"] = setup_url
        result["update_available"] = True
        result["migrate"] = True
    else:
        result["asset_url"] = exe_url
        result["update_available"] = exe_url is not None and newer
    return result


_TAG_IN_URL_RE = re.compile(r"/releases/tag/v?([^/?#]+)")


def _latest_tag_from_web() -> str:
    """อ่านเลขเวอร์ชันล่าสุดจาก redirect ของ https://github.com/<repo>/releases/latest
    (HEAD ไม่โหลดตัวหน้า) — คืนเช่น "1.1.0" หรือ raise ถ้าอ่านไม่ได้"""
    req = urllib.request.Request(
        f"https://github.com/{REPO}/releases/latest",
        headers={"User-Agent": "CropWatAutoRunner"},
        method="HEAD",
    )
    with urllib.request.urlopen(req, timeout=10) as resp:
        final_url = resp.geturl()
    m = _TAG_IN_URL_RE.search(final_url)
    if not m:
        raise UpdateError(f"อ่านเวอร์ชันล่าสุดจากหน้า Releases ไม่ได้: {final_url}")
    return m.group(1)


# สคริปต์สลับไฟล์: วน move ทับจนกว่าจะสำเร็จ (สำเร็จได้ก็ต่อเมื่อโปรแกรมเดิมปิด
# แล้วเท่านั้น — Windows lock ไฟล์ .exe ที่กำลังรันไว้) แล้วเปิดตัวใหม่ ลบตัวเองทิ้ง
# ping 127.0.0.1 = วิธี sleep ~1 วินาทีแบบพกพาของ .bat (timeout ใช้ใน non-console
# ไม่ได้เสมอไป) — จำกัด 60 รอบ (~1 นาที) กันวนไม่รู้จบถ้ามีอะไรผิดปกติ
#
# สำคัญมาก (v0.4.2 + v0.5.3): ต้องล้าง env var ของ PyInstaller bootloader ให้ครบ
# ทุกตัวก่อนเปิดตัวใหม่ ไม่งั้นตัวใหม่สืบทอดค่าแล้วเข้าใจผิดว่าตัวเอง "แตกไฟล์ไป
# แล้ว" ที่โฟลเดอร์ temp ของตัวเก่า (ซึ่งถูกลบทิ้งแล้ว) → error "Failed to load
# Python DLL ..._MEIxxxx" — v0.4.2 ล้างแค่ _MEIPASS2 (ชื่อยุค PyInstaller 5) แต่
# เรา build ด้วย PyInstaller 6 ซึ่งใช้ _PYI_ARCHIVE_FILE/_PYI_PARENT_PROCESS_LEVEL
# เป็นหลัก (ยืนยันจากอาการจริง: relaunch ยังพังหลังล้างตัวเดียว) — ล้างหมดทุกยุค
_UPDATER_BAT = """@echo off
set "_MEIPASS2="
set "_PYI_APPLICATION_HOME_DIR="
set "_PYI_ARCHIVE_FILE="
set "_PYI_PARENT_PROCESS_LEVEL="
set "_PYI_SPLASH_IPC="
set RETRIES=0
:loop
ping -n 2 127.0.0.1 >nul
move /y "%CWAR_NEW_EXE%" "%CWAR_TARGET_EXE%" >nul 2>&1
if errorlevel 1 (
  set /a RETRIES+=1
  if %RETRIES% lss 60 goto loop
  exit /b 1
)
start "" "%CWAR_TARGET_EXE%" --updated
del "%~f0"
"""
# v1.3.2 — path ทั้งสองส่งผ่าน environment variable (CWAR_NEW_EXE / CWAR_TARGET_EXE) ไม่ได้
# ฝังลงในตัวสคริปต์: เดิมฝัง path แล้วเขียนไฟล์แบบ ascii → โปรแกรมที่วางในโฟลเดอร์ชื่อภาษาไทย
# อัปเดตไม่ได้เลย (UnicodeEncodeError) — ตัวสคริปต์จึงเป็น ASCII ล้วน ส่วน path เป็น Unicode
# เต็มรูปแบบไม่ขึ้นกับ code page ของ cmd
#
# หมายเหตุ "--updated": บอก launcher ว่านี่คือการเปิดหลังอัปเดต — ไม่ต้องเปิด
# หน้าต่างโปรแกรมใหม่ เพราะหน้าต่างเดิมของผู้ใช้ยังเปิดอยู่และจะ reload ตัวเอง
# เมื่อ backend กลับมา (ยืนยันจากผู้ใช้: ไม่ใส่ flag นี้จะได้ 2 หน้าต่างซ้อนกัน)


def apply_update() -> None:
    """ดาวน์โหลดเวอร์ชันใหม่ + วางสคริปต์สลับไฟล์ + ปิดโปรแกรม — เรียกจาก endpoint
    ที่เช็คแล้วว่าไม่มี run ค้างอยู่ ตัวโปรแกรมจะปิดเองใน ~1 วินาทีหลังฟังก์ชันนี้คืนค่า"""
    if not getattr(sys, "frozen", False):
        raise UpdateError(
            "รันอยู่ในโหมดนักพัฒนา (python ตรงๆ) อัปเดตอัตโนมัติไม่ได้ — ใช้ git pull แทน"
        )

    info = check_for_update()
    if info["error"]:
        raise UpdateError(info["error"])
    if not info["update_available"]:
        raise UpdateError(f"เป็นเวอร์ชันล่าสุดอยู่แล้ว (v{APP_VERSION})")

    if info["asset_url"].endswith("/" + SETUP_ASSET_NAME):
        _apply_via_setup(info)
        return

    target_exe = Path(sys.executable)
    new_exe = target_exe.with_name("CropWatAutoRunner.update.exe")

    logger.info("กำลังดาวน์โหลด v%s จาก %s", info["latest"], info["asset_url"])
    req = urllib.request.Request(info["asset_url"], headers={"User-Agent": "CropWatAutoRunner"})
    try:
        with urllib.request.urlopen(req, timeout=600) as resp, open(new_exe, "wb") as f:
            while True:
                chunk = resp.read(256 * 1024)
                if not chunk:
                    break
                f.write(chunk)
    except Exception as exc:  # noqa: BLE001
        new_exe.unlink(missing_ok=True)
        raise UpdateError(f"ดาวน์โหลดเวอร์ชันใหม่ไม่สำเร็จ: {exc}") from exc

    # กันไฟล์ครึ่งๆ กลางๆ/หน้า error แทนไฟล์จริง — .exe จริงใหญ่ระดับ 20+MB เสมอ
    if new_exe.stat().st_size < 5_000_000:
        new_exe.unlink(missing_ok=True)
        raise UpdateError("ไฟล์ที่ดาวน์โหลดมาเล็กผิดปกติ — ยกเลิกการอัปเดตไว้ก่อน")

    _spawn_swap_script(new_exe, target_exe)
    logger.info("วางสคริปต์อัปเดตแล้ว — ปิดโปรแกรมใน 1 วินาที ตัวใหม่จะเปิดเอง")
    # หน่วง 1 วิ ให้ HTTP response ของ endpoint ส่งกลับถึงหน้าจอก่อนค่อยปิดตัวเอง
    threading.Timer(1.0, os._exit, args=(0,)).start()


def _spawn_swap_script(new_exe: Path, target_exe: Path) -> subprocess.Popen:
    """วางสคริปต์สลับไฟล์ข้าง target_exe แล้วเปิดแบบ detached — คืน process ของสคริปต์"""
    bat_path = target_exe.with_name("cropwat_update.bat")
    bat_path.write_text(_UPDATER_BAT, encoding="ascii")

    DETACHED_PROCESS = 0x00000008
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    # ล้าง env ของ PyInstaller ก่อน spawn (ดูเหตุผลใน _UPDATER_BAT) — ทำทั้ง 2 ชั้น
    # (ที่นี่และในตัว .bat) กันพลาด เพราะ child สืบทอด env จาก Popen นี้โดยตรง
    child_env = os.environ.copy()
    for var in (
        "_MEIPASS2",
        "_PYI_APPLICATION_HOME_DIR",
        "_PYI_ARCHIVE_FILE",
        "_PYI_PARENT_PROCESS_LEVEL",
        "_PYI_SPLASH_IPC",
    ):
        child_env.pop(var, None)
    child_env["CWAR_NEW_EXE"] = str(new_exe)
    child_env["CWAR_TARGET_EXE"] = str(target_exe)
    return subprocess.Popen(
        ["cmd", "/c", str(bat_path)],
        creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
        cwd=str(target_exe.parent),
        env=child_env,
    )


# v1.5.0 — อัปเดต/เปลี่ยนเป็นแบบติดตั้งผ่านตัวติดตั้ง: รอ process นี้ปิดสนิทก่อน (ไฟล์ในโฟลเดอร์โปรแกรม
# ถูกใช้อยู่ ติดตั้งทับไม่ได้) แล้วรันตัวติดตั้งแบบเงียบ — ตัวติดตั้งเปิดโปรแกรมใหม่ให้เองในขั้น [Run]
# path ทั้งหมดส่งผ่าน environment variable (ไม่ฝังในคำสั่ง) ด้วยเหตุผลเดียวกับ _UPDATER_BAT (ชื่อโฟลเดอร์ไทย)
_SETUP_SWAP_PS = (
    "Wait-Process -Id ([int]$env:CWAR_PID) -Timeout 120 -ErrorAction SilentlyContinue; "
    "Start-Sleep -Seconds 1; "
    "Start-Process -FilePath $env:CWAR_SETUP_EXE "
    "-ArgumentList '/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART','/CLOSEAPPLICATIONS'"
)


def _clean_child_env() -> dict:
    """env ของ PyInstaller ต้องไม่ตกทอดไปถึงโปรแกรมตัวใหม่ (ดูเหตุผลที่ _UPDATER_BAT)"""
    return {k: v for k, v in os.environ.items() if not k.startswith(("_MEI", "_PYI"))}


def _download(url: str, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "CropWatAutoRunner"})
    try:
        with urllib.request.urlopen(req, timeout=600) as resp, open(dest, "wb") as f:
            while True:
                chunk = resp.read(256 * 1024)
                if not chunk:
                    break
                f.write(chunk)
    except Exception as exc:  # noqa: BLE001
        dest.unlink(missing_ok=True)
        raise UpdateError(f"ดาวน์โหลดเวอร์ชันใหม่ไม่สำเร็จ: {exc}") from exc
    if dest.stat().st_size < 5_000_000:
        dest.unlink(missing_ok=True)
        raise UpdateError("ไฟล์ที่ดาวน์โหลดมาเล็กผิดปกติ — ยกเลิกการอัปเดตไว้ก่อน")


def _apply_via_setup(info: dict) -> None:
    import app_paths

    updates_dir = app_paths.user_data_root() / "updates"
    if updates_dir.is_dir():  # ตัวติดตั้งของรอบก่อนๆ ไม่ใช้แล้ว
        for old in updates_dir.glob("*.exe"):
            old.unlink(missing_ok=True)
    setup = updates_dir / f"CropWatAutoRunner-Setup-{info['latest']}.exe"
    logger.info("กำลังดาวน์โหลดตัวติดตั้ง v%s จาก %s", info["latest"], info["asset_url"])
    _download(info["asset_url"], setup)

    if not app_paths.is_installed():
        # แบบไฟล์เดียว -> แบบติดตั้ง: พาค่าที่ตั้งไว้ไปด้วย (ไม่ทับถ้าแบบติดตั้งมีค่าตั้งของตัวเองแล้ว)
        copied = app_paths.copy_settings_to_installed(app_paths.exe_dir() / "data")
        logger.info("เปลี่ยนเป็นแบบติดตั้ง — คัดลอกค่าตั้งเดิม: %s", copied)

    _spawn_setup(setup)
    logger.info("สั่งตัวติดตั้งแล้ว — ปิดโปรแกรมใน 1 วินาที ตัวติดตั้งจะเปิดโปรแกรมใหม่ให้เอง")
    threading.Timer(1.0, os._exit, args=(0,)).start()


def _spawn_setup(setup: Path) -> subprocess.Popen:
    env = _clean_child_env()
    env["CWAR_PID"] = str(os.getpid())
    env["CWAR_SETUP_EXE"] = str(setup)
    # CREATE_NO_WINDOW ไม่ใช่ DETACHED_PROCESS: PowerShell ที่ไม่มี console เลย (DETACHED) ไม่ทำงานสักบรรทัด
    # (ทดสอบจริง 2026-11-30) — NO_WINDOW ได้ console ที่มองไม่เห็นและไม่ตายตามโปรแกรมนี้
    CREATE_NO_WINDOW = 0x08000000
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    return subprocess.Popen(
        ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", _SETUP_SWAP_PS],
        creationflags=CREATE_NO_WINDOW | CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
        cwd=str(setup.parent),
        env=env,
    )
