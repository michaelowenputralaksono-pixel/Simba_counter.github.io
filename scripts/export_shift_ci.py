#!/usr/bin/env python3
"""
Buat laporan Excel 1 shift dari Firebase -> reports/*.xlsx + reports/index.json
Dijalankan otomatis oleh GitHub Actions (lihat .github/workflows/laporan.yml).

Manual di laptop:
  pip install requests openpyxl
  python scripts/export_shift_ci.py                         # shift terakhir yang sudah selesai
  python scripts/export_shift_ci.py --date 2026-12-09 --shift 2
  python scripts/export_shift_ci.py --demo                  # data palsu, tanpa Firebase
"""
import argparse, json, os, random, sys
from datetime import datetime, timedelta, timezone

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from excel_report import build_workbook  # noqa: E402

WIB = timezone(timedelta(hours=7))
SHIFT_START = {1: 7, 2: 15, 3: 23}
REPORT_DIR = os.path.join(ROOT, "reports")


def load_config():
    with open(os.path.join(ROOT, "config.json"), encoding="utf-8") as f:
        return json.load(f)


def to_epoch(dt):
    return int(dt.replace(tzinfo=WIB).timestamp())


def last_completed_window(now):
    """(shift, mulai, selesai) shift TERAKHIR yang sudah selesai; waktu naive WIB."""
    cands = []
    for d in (0, -1):
        base = (now + timedelta(days=d)).replace(hour=0, minute=0, second=0, microsecond=0)
        for s, h in SHIFT_START.items():
            cands.append((base + timedelta(hours=h), s))
    end = max(c[0] for c in cands if c[0] <= now)
    start = end - timedelta(hours=8)
    shift = [s for s, h in SHIFT_START.items() if h == start.hour][0]
    return shift, start, end


def fetch_times(cfg, start, end):
    params = {"orderBy": '"ts"', "startAt": to_epoch(start), "endAt": to_epoch(end) - 1}
    secret = os.environ.get("FIREBASE_SECRET", "")
    if secret:
        params["auth"] = secret
    r = requests.get(f"{cfg['firebaseUrl'].rstrip('/')}/sortir/logs.json", params=params, timeout=30)
    r.raise_for_status()
    data = r.json() or {}
    return sorted(datetime.fromtimestamp(v["ts"], WIB).replace(tzinfo=None)
                  for v in data.values() if isinstance(v, dict) and "ts" in v)


def demo_times(start, end):
    out, t = [], start
    while t < end:
        slow = 3 <= (t - start).seconds // 3600 <= 4
        t += timedelta(seconds=random.randint(25, 70) if slow else random.randint(12, 40))
        if t < end:
            out.append(t)
    return out


def update_index(entry):
    path = os.path.join(REPORT_DIR, "index.json")
    try:
        with open(path, encoding="utf-8") as f:
            items = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        items = []
    items = [e for e in items if e.get("file") != entry["file"]] + [entry]
    items.sort(key=lambda e: e["start"], reverse=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default=os.environ.get("INPUT_DATE", ""))
    ap.add_argument("--shift", default=os.environ.get("INPUT_SHIFT", ""))
    ap.add_argument("--demo", action="store_true")
    a = ap.parse_args()

    cfg = load_config()
    os.environ.setdefault("NAMA_BARANG", cfg.get("namaBarang", "Barang"))
    now = datetime.now(WIB).replace(tzinfo=None)

    if a.date and a.shift:
        shift = int(a.shift)
        start = datetime.strptime(a.date, "%Y-%m-%d").replace(hour=SHIFT_START[shift])
        end = start + timedelta(hours=8)
        if start > now:
            sys.exit("Shift itu belum dimulai.")
    else:
        shift, start, end = last_completed_window(now)

    times = demo_times(start, end) if a.demo else fetch_times(cfg, start, end)
    os.makedirs(REPORT_DIR, exist_ok=True)
    name = f"Sortir_{start:%Y-%m-%d}_Shift{shift}.xlsx"
    build_workbook(times, shift, start, end, os.path.join(REPORT_DIR, name))
    update_index({"file": name, "date": f"{start:%Y-%m-%d}", "shift": shift,
                  "jam": f"{start:%H:%M} - {end:%H:%M}", "total": len(times),
                  "start": f"{start:%Y-%m-%dT%H:%M}"})
    print(f"Shift {shift} ({start:%d/%m %H:%M}-{end:%H:%M}): {len(times)} barang -> reports/{name}")


if __name__ == "__main__":
    main()
