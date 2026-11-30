"""
app_paths.py
============
v1.5.0 — โปรแกรมมี 2 แบบ: "แบบติดตั้ง" (ตัวติดตั้ง Inno Setup, build แบบโฟลเดอร์) กับ "แบบไฟล์เดียว"
(.exe เดียวแบบเดิม ยังแนบใน Release ไว้ให้ตัวอัปเดตของเวอร์ชันเก่าใช้เปลี่ยนผ่าน) ทุกโมดูลที่ต้องรู้
ว่าเก็บค่าตั้ง/log ไว้ที่ไหน หรือจะอัปเดตด้วยวิธีไหน ถามจากที่นี่ที่เดียว

- แบบติดตั้ง: ตัวติดตั้งวางไฟล์ MARKER_NAME ข้างตัว .exe — ค่าตั้ง/log อยู่ที่ %LOCALAPPDATA%\\CropWatAutoRunner
  (ไม่อยู่ในโฟลเดอร์โปรแกรม: ติดตั้งทับ/ถอนการติดตั้งแล้วค่าที่ตั้งไว้ยังอยู่)
- แบบไฟล์เดียว: ค่าตั้ง/log อยู่ข้างตัว .exe เหมือนเดิมทุกอย่าง
- ตอน dev (python ตรงๆ): โฟลเดอร์ backend/
"""

from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import Optional

MARKER_NAME = "CropWatAutoRunner.installed"
# ต้องตรงกับ AppId ใน installer/CropWatAutoRunner.iss (Inno เติม "_is1" ท้าย key ใน registry เอง)
INNO_APP_ID = "{3BCBD881-DFDD-4C50-A523-045086680F0F}"
APP_EXE_NAME = "CropWatAutoRunner.exe"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def exe_dir() -> Path:
    return Path(sys.executable).parent if is_frozen() else Path(__file__).parent


def is_installed() -> bool:
    """True = รันจากโฟลเดอร์ที่ตัวติดตั้งวางไว้"""
    return is_frozen() and (exe_dir() / MARKER_NAME).is_file()


def user_data_root() -> Path:
    local = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(local) / "CropWatAutoRunner"


def base_dir() -> Path:
    """โฟลเดอร์ฐานของ data/ และไฟล์ log"""
    return user_data_root() if is_installed() else exe_dir()


def installed_exe() -> Optional[Path]:
    """ตำแหน่ง .exe ของแบบติดตั้งในเครื่องนี้ (อ่านจาก registry ของตัวติดตั้ง) — None ถ้ายังไม่ได้ติดตั้ง"""
    try:
        import winreg

        key_path = rf"Software\Microsoft\Windows\CurrentVersion\Uninstall\{INNO_APP_ID}_is1"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
            location, _ = winreg.QueryValueEx(key, "InstallLocation")
    except (OSError, ImportError):
        return None
    exe = Path(location) / APP_EXE_NAME
    return exe if exe.is_file() and (exe.parent / MARKER_NAME).is_file() else None


def copy_settings_to_installed(source_data_dir: Path) -> bool:
    """คัดลอก data/ ของแบบไฟล์เดียวไปให้แบบติดตั้ง — เฉพาะเมื่อฝั่งแบบติดตั้งยังไม่มี config.json
    (ไม่เขียนทับค่าที่ผู้ใช้ตั้งในแบบติดตั้งไปแล้วเด็ดขาด) คืน True ถ้าคัดลอก"""
    source = Path(source_data_dir)
    target = user_data_root() / "data"
    if not (source / "config.json").is_file() or (target / "config.json").exists():
        return False
    target.mkdir(parents=True, exist_ok=True)
    for item in source.iterdir():
        if item.is_file() and not item.name.endswith(".tmp"):
            shutil.copy2(item, target / item.name)
    return True
