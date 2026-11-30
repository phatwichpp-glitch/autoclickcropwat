"""
file_engine/txt_parser.py
==========================
Parse ไฟล์ .txt ที่ CropWat print ออกมา (โหมด "Daily soil moisture balance", ASCII
file) ให้เป็นข้อมูลที่ใช้เติมลง Excel Result sheet ได้โดยตรง

ยืนยันจากไฟล์ตัวอย่างจริง (01043.TXT) แล้วว่า: การ "ทดลองปลูกวันนี้จะเกิดอะไรขึ้น"
1 ครั้ง (1 คอลัมน์ใน Result sheet) อ่านได้จาก "Totals:" section ของไฟล์เดียวกันนี้
ครบทุกอย่าง — ไม่ต้องแตะตารางรายวันเลย (Rain/Ks/Eta/... เป็นแค่รายละเอียดประกอบ
ไม่ใช่ 5 ค่าหลักที่ Excel ต้องการ):
  - "ค่า % yield reduction"                <- บรรทัด "Yield red.: X %" ในหัวไฟล์
  - "Actual water use by crop (mm)"         <- Totals: Actual water use by crop
  - "Potential water use by crop (mm)"      <- Totals: Potential water use by crop
  - "Total rainfall (mm)"                   <- Totals: Total rainfall
  - "Effective rainfall (mm)"               <- Totals: Effective rainfall
  - "Moist deficit at harvest (mm)"         <- Totals: Moist deficit at harvest
  - "Actual irrigation requirement (mm)"    <- Totals: Actual irrigation requirement
  - "Reductions in Etc (%) -Stage A/B/C/D"  <- Yield reductions: Reductions in ETc
    (4 ค่าแรกของแถวนี้ ตรงกับ Stage A,B,C,D ตามลำดับ — Season ไม่ต้องใช้เพราะ
    ซ้ำกับ Yield red. ในหัวไฟล์อยู่แล้ว)
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Optional

_FLOAT_RE = r"-?\d+\.?\d*"


@dataclass(frozen=True)
class ParsedCandidateResult:
    """ผลลัพธ์ของ 1 ไฟล์ .txt = 1 วันปลูกที่ทดลอง = 1 คอลัมน์ใน Result sheet"""

    eto_station: str
    rain_station: str
    crop: str
    soil: str
    planting_date: str  # "dd/mm" ตามที่ CropWat พิมพ์ออกมา
    harvest_date: str
    yield_reduction_pct: float
    actual_water_use_mm: float
    potential_water_use_mm: float
    total_rainfall_mm: float
    effective_rainfall_mm: float
    moist_deficit_at_harvest_mm: float
    actual_irrigation_requirement_mm: float
    reduction_etc_stage_a: float
    reduction_etc_stage_b: float
    reduction_etc_stage_c: float
    reduction_etc_stage_d: float
    # ค่าที่ไม่ใช่ค่าเต็มจาก CropWat (CropWat ตัดทศนิยม — ดู _resolve_totals): ((ชื่อ field, หมายเหตุ), ...)
    inexact: tuple[tuple[str, str], ...] = ()


class TxtParseError(Exception):
    """ไฟล์ .txt ไม่มีรูปแบบที่คาดไว้ (อาจเป็นไฟล์เพี้ยน หรือ CropWat print แบบอื่น)"""


def _search(pattern: str, text: str, *, flags: int = 0) -> re.Match:
    m = re.search(pattern, text, flags)
    if not m:
        raise TxtParseError(f"หา pattern ไม่เจอในไฟล์: {pattern!r}")
    return m


def _numbers_after_label(label: str, text: str, count: int) -> list[float]:
    """หาบรรทัดที่ขึ้นต้นด้วย label แล้วดึงตัวเลข float ตัวแรกๆ ตามจำนวน count
    ที่ตามหลังมา (ใช้กับตาราง Yield reductions ที่คอลัมน์เป็น A/B/C/D/Season)"""
    line_match = _search(rf"^\s*{re.escape(label)}\s+(.+)$", text, flags=re.MULTILINE)
    numbers = re.findall(_FLOAT_RE, line_match.group(1))
    if len(numbers) < count:
        raise TxtParseError(
            f"บรรทัด {label!r} มีตัวเลขไม่ครบ {count} ตัว (เจอ {len(numbers)}): {line_match.group(0)!r}"
        )
    return [float(n) for n in numbers[:count]]


# ---------------------------------------------------------------------------
# ค่าใน "Totals:" ที่ CropWat ตัดทศนิยม
#
# CropWat พิมพ์ช่องตัวเลขใน Totals กว้างคงที่ 5 ตัวอักษร ค่าที่ต้องใช้มากกว่านั้นจะถูก "ตัดข้อความ"
# ทิ้งท้าย (ไม่ใช่ปัดเศษ): ฝนรวม 1019.1 -> "1019.", Actual irrigation requirement -145.5 -> "-145."
# (ยืนยันกับภาพหน้าต่าง CropWat ของวันปลูกเดียวกันที่แสดงค่าเต็ม 1019.1 / -145.5) ตัวเลขในหน้าต่าง
# เป็นข้อความที่วาดลงไป ไม่ใช่ช่องที่อ่านค่าได้ (ตรวจสด 2026-11-30) จึงต้องกู้จากค่าอื่นในไฟล์เดียวกัน:
#   - Total rainfall = Effective rainfall + Total rain loss  — ตรงเป๊ะ (ไฟล์จริง 5,744/5,744 ไฟล์)
#     ใช้แก้ตัวใดตัวหนึ่งในสามตัวนี้ได้แบบไม่คลาด
#   - Actual irrigation requirement = Potential water use - Effective rainfall — นิยามของ CropWat
#     แต่คำนวณจากค่าที่ปัดแล้ว ตรงเป๊ะ 4,395/5,728 ไฟล์ ที่เหลือคลาด 0.1 -> ทำเครื่องหมาย "ประมาณ"
#   - ค่าอื่น (Actual water use, Moist deficit) ไม่มีสูตรที่ใช้ได้ -> คงเลขจำนวนเต็มไว้ + ทำเครื่องหมาย
# ---------------------------------------------------------------------------

_TOTALS_LABELS = {
    "actual_water_use_mm": "Actual water use by crop",
    "potential_water_use_mm": "Potential water use by crop",
    "total_rainfall_mm": "Total rainfall",
    "effective_rainfall_mm": "Effective rainfall",
    "rain_loss_mm": "Total rain loss",
    "moist_deficit_at_harvest_mm": "Moist deficit at harvest",
    "actual_irrigation_requirement_mm": "Actual irrigation requirement",
}


def _has_decimals(raw: str) -> bool:
    return bool(re.search(r"\.\d", raw))


def _truncated_range(raw: str) -> tuple[float, float]:
    """ช่วงค่าจริงที่เป็นไปได้ของเลขที่ถูกตัด เช่น "1019." -> (1019.0, 1019.9), "-145." -> (-145.9, -145.0)"""
    whole = float(raw.rstrip("."))
    return (whole - 0.9, whole) if raw.startswith("-") else (whole, whole + 0.9)


def _fits(value: float, raw: str) -> bool:
    lo, hi = _truncated_range(raw)
    return lo - 1e-9 <= value <= hi + 1e-9


def _resolve_totals(raw: dict[str, Optional[str]]) -> tuple[dict[str, float], tuple[tuple[str, str], ...]]:
    """คืน (ค่าที่ใช้, หมายเหตุของค่าที่ไม่ใช่ค่าเต็มจาก CropWat) — หมายเหตุเป็น (ชื่อ field, ข้อความ)"""
    values = {k: float(v) for k, v in raw.items() if v is not None}
    exact = {k for k, v in raw.items() if v is not None and _has_decimals(v)}
    notes: dict[str, str] = {}

    # 1) กลุ่มฝน: TR = ER + RL ตรงเป๊ะ — แก้ได้ทีละตัวเมื่ออีกสองตัวมีทศนิยมครบ
    tr, er, rl = "total_rainfall_mm", "effective_rainfall_mm", "rain_loss_mm"
    missing = [k for k in (tr, er, rl) if k not in exact]
    if len(missing) == 1 and all(k in values for k in (tr, er, rl)):
        k = missing[0]
        rebuilt = round(
            {tr: values[er] + values[rl], er: values[tr] - values[rl], rl: values[tr] - values[er]}[k], 1
        )
        if _fits(rebuilt, raw[k]):
            values[k] = rebuilt
            exact.add(k)

    # 2) AIR = PWU - ER และกลับกัน PWU = AIR + ER — คลาดได้ 0.1 จากการปัดเศษ
    air, pwu, er = "actual_irrigation_requirement_mm", "potential_water_use_mm", "effective_rainfall_mm"
    for target, formula, note in (
        (air, lambda: values[pwu] - values[er], "Potential water use − Effective rainfall"),
        (pwu, lambda: values[air] + values[er], "Actual irrigation requirement + Effective rainfall"),
    ):
        deps = {air, pwu, er} - {target}
        if target in exact or raw.get(target) is None or not deps <= exact:
            continue
        lo, hi = _truncated_range(raw[target])
        values[target] = round(min(max(formula(), lo), hi), 1)
        notes[target] = (
            f"CropWat ตัดทศนิยมในไฟล์ ({raw[target]}) — ค่านี้คำนวณจาก {note} อาจคลาดจากหน้าจอ CropWat ได้ ±0.1"
        )
        exact.add(target)  # ใช้ต่อเป็นตัวตั้งได้ แต่ยังมีหมายเหตุกำกับ

    # 3) ที่เหลือกู้ไม่ได้ — คงเลขจำนวนเต็มไว้ บอกช่วงค่าจริง
    for k, v in raw.items():
        if v is not None and k not in exact:
            lo, hi = _truncated_range(v)
            notes[k] = f"CropWat ตัดทศนิยมในไฟล์ ({v}) — ค่าจริงอยู่ระหว่าง {lo:.1f} ถึง {hi:.1f}"
    return values, tuple(sorted(notes.items()))


def parse_txt(path: Path) -> ParsedCandidateResult:
    text = Path(path).read_text(encoding="cp1252", errors="replace")

    header = _search(
        r"ETo station:\s*(?P<eto>\S+)\s+Crop:\s*(?P<crop>.+?)\s{2,}Planting date:\s*(?P<planting>\d{1,2}/\d{1,2})",
        text,
    )
    header2 = _search(
        r"Rain station:\s*(?P<rain>\S+)\s+Soil:\s*(?P<soil>.+?)\s{2,}Harvest date:\s*(?P<harvest>\d{1,2}/\d{1,2})",
        text,
    )
    yield_red = _search(r"Yield red\.:\s*(?P<val>" + _FLOAT_RE + r")\s*%", text)

    def totals_raw(label: str) -> Optional[str]:
        m = re.search(rf"{re.escape(label)}\s+(?P<val>{_FLOAT_RE})\s*mm", text)
        return m.group("val") if m else None

    raw = {k: totals_raw(label) for k, label in _TOTALS_LABELS.items()}
    for k, v in raw.items():
        if v is None and k != "rain_loss_mm":  # rain loss ใช้แค่ช่วยกู้ค่า ไม่บังคับมี
            raise TxtParseError(f"หาค่า {_TOTALS_LABELS[k]!r} ในส่วน Totals ไม่เจอ")
    totals, inexact = _resolve_totals(raw)

    stage_a, stage_b, stage_c, stage_d = _numbers_after_label("Reductions in ETc", text, 4)

    return ParsedCandidateResult(
        eto_station=header.group("eto"),
        rain_station=header2.group("rain"),
        crop=header.group("crop").strip(),
        soil=header2.group("soil").strip(),
        planting_date=header.group("planting"),
        harvest_date=header2.group("harvest"),
        yield_reduction_pct=float(yield_red.group("val")),
        actual_water_use_mm=totals["actual_water_use_mm"],
        potential_water_use_mm=totals["potential_water_use_mm"],
        total_rainfall_mm=totals["total_rainfall_mm"],
        effective_rainfall_mm=totals["effective_rainfall_mm"],
        moist_deficit_at_harvest_mm=totals["moist_deficit_at_harvest_mm"],
        actual_irrigation_requirement_mm=totals["actual_irrigation_requirement_mm"],
        inexact=tuple((k, n) for k, n in inexact if k != "rain_loss_mm"),
        reduction_etc_stage_a=stage_a,
        reduction_etc_stage_b=stage_b,
        reduction_etc_stage_c=stage_c,
        reduction_etc_stage_d=stage_d,
    )


def crop_cycle_days(crop_file) -> Optional[int]:
    """อายุพืชรวม (วัน) จากไฟล์ .CRO — บรรทัดที่ 3 คือความยาว 4 ระยะการเจริญเติบโต (ยืนยันจาก
    ไฟล์จริง MAIZE_120.CRO: "20 30 40 30" = 120 วัน และผลจริง ปลูก 01/04 เก็บเกี่ยว 29/07)
    คืน None ถ้าอ่านไม่ได้หรือรูปแบบไม่ใช่ 4 ระยะ (เช่น ข้าว ที่มีช่วงกล้า/เตรียมแปลงเพิ่ม)"""
    try:
        lines = Path(crop_file).read_text(encoding="latin-1", errors="replace").splitlines()
        if not lines[0].lower().startswith("cropwat"):
            return None
        stages = [int(x) for x in lines[2].split()]
    except (OSError, IndexError, ValueError):
        return None
    if len(stages) != 4 or min(stages) < 0 or not 10 <= sum(stages) <= 400:
        return None
    return sum(stages)


def _day_month(text: str) -> Optional[tuple[int, int]]:
    m = re.match(r"^\s*(\d{1,2})/(\d{1,2})\s*$", text or "")
    return (int(m.group(1)), int(m.group(2))) if m else None


def detect_date_order(planting: str, harvest: str, year: int, cycle_days: Optional[int]) -> Optional[str]:
    """ไฟล์ผลลัพธ์เขียนวันที่แบบ วัน/เดือน ("dmy") หรือ เดือน/วัน ("mdy") — ตัดสินจากหลักฐาน:
    วันเก็บเกี่ยวต้องเท่ากับ วันปลูก + อายุพืช - 1 วัน (ยอมคลาด 1 วันเผื่อปีอธิกสุรทิน) ภายใต้การ
    อ่านแบบใดแบบหนึ่งเท่านั้น คืน None ถ้าไม่มีอายุพืช หรือหลักฐานไม่ชี้ชัดทางเดียว

    นี่คือสิ่งที่ทำให้แยก "04/05 = 4 พ.ค." ออกจาก "04/05 = 5 เม.ย." ได้ ทั้งที่ข้อความเหมือนกัน"""
    p, h = _day_month(planting), _day_month(harvest)
    if not cycle_days or p is None or h is None:
        return None
    fits = []
    for order in ("dmy", "mdy"):
        (pd, pm), (hd, hm) = (p, h) if order == "dmy" else ((p[1], p[0]), (h[1], h[0]))
        try:
            start = date(year, pm, pd)
        except ValueError:
            continue
        for slack in (0, -1, 1):
            expected = start + timedelta(days=cycle_days - 1 + slack)
            if (expected.day, expected.month) == (hd, hm):
                fits.append(order)
                break
    return fits[0] if len(fits) == 1 else None


def planting_date_matches(
    mmdd: str,
    planting_date: str,
    harvest_date: str = "",
    year: Optional[int] = None,
    cycle_days: Optional[int] = None,
) -> bool:
    """วันปลูกในหัวไฟล์ (ที่ CropWat พิมพ์เอง) ตรงกับ "MMDD" จากชื่อไฟล์หรือไม่ — ใช้ร่วมกัน
    ทั้งตอนตรวจ resume, ตอนตรวจหลัง export และตอนสร้าง Excel (v1.3.2: เดิมตัวสร้าง Excel
    ไม่ตรวจ ไฟล์ที่ตั้งวันปลูกไม่ติดจึงถูกลงคอลัมน์ผิดวันได้)

    ถ้าส่งวันเก็บเกี่ยว + ปี + อายุพืชมาด้วย จะตัดสินลำดับ วัน/เดือน จากหลักฐาน (ดู
    detect_date_order) แล้วเทียบแบบเคร่ง — แยกวัน/เดือนที่สลับกัน (วันที่ 1-12) ได้ ถ้าไม่มี
    หลักฐานพอ ยอมรับทั้งสองลำดับเหมือนเดิม (Region ของเครื่องต่างกันได้)"""
    got = _day_month(planting_date)
    if got is None or not re.fullmatch(r"\d{4}", mmdd or ""):
        return False
    month, day = int(mmdd[:2]), int(mmdd[2:])
    if got != (day, month) and got != (month, day):
        return False
    if year is not None:
        order = detect_date_order(planting_date, harvest_date, year, cycle_days)
        if order == "dmy":
            return got == (day, month)
        if order == "mdy":
            return got == (month, day)
    return True
