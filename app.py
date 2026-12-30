import os, sys, csv, io, json, re, time, shutil, hashlib, threading, webbrowser
from pathlib import Path
from datetime import datetime, timedelta
from collections import defaultdict, Counter
from flask import Flask, request, jsonify, send_from_directory
from apscheduler.schedulers.background import BackgroundScheduler

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
SCHED_DIR = DATA_DIR / "schedule"
TEMP_DIR = DATA_DIR / "temp"
STATE_DIR = DATA_DIR / "state"
BACKUP_DIR = SCHED_DIR / "backups"

for d in (DATA_DIR, SCHED_DIR, TEMP_DIR, STATE_DIR, BACKUP_DIR):
    d.mkdir(parents=True, exist_ok=True)

ADMIN_PIN = os.environ.get("SETS_ADMIN_PIN", "1016")
TRADLINX_ID = os.environ.get("TRADLINX_ID", "minhyeong.cho@lxpantos.com")
TRADLINX_PW = os.environ.get("TRADLINX_PW", "hyungsk89?")

app = Flask(__name__, static_folder=str(ROOT), static_url_path="")
lock = threading.Lock()
cache = {"sig": None, "data": None}
sync_status = {"running": False, "last_error": None, "last_run": None}

def norm(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())

def port_key(s):
    t = norm(s)
    raw = str(s or "")
    aliases = {
        "BUSAN": ["BUSAN", "PUSAN", "부산"],
        "GWANGYANG": ["GWANGYANG", "KWANGYANG", "광양"],
        "INCHEON": ["INCHEON", "INCHON", "인천"],
        "ULSAN": ["ULSAN", "울산"],
        "PYEONGTAEK": ["PYEONGTAEK", "평택"],
        "POHANG": ["POHANG", "포항"],
    }
    for k, vals in aliases.items():
        if any(x in t or x in raw for x in vals):
            return k
    return t

def parse_dt(s):
    s = str(s or "").strip()
    for fmt, n in [("%Y%m%d", 8), ("%Y/%m/%d %H:%M", 16), ("%Y-%m-%d %H:%M", 16), ("%Y/%m/%d", 10), ("%Y-%m-%d", 10)]:
        try:
            return datetime.strptime(s[:n], fmt)
        except ValueError:
            pass
    return None

def read_json(p, default):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default

def atomic_json(p, obj):
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(p)

def find_latest_file(folder, default_names):
    for name in default_names:
        p = folder / name
        if p.is_file():
            return p
    return None

def load_temp_rows(tp):
    raw = tp.read_bytes()
    if raw[:2] == b"PK":
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        return [[str(c if c is not None else "").strip() for c in r] for r in ws.iter_rows(values_only=True)]
    if raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        import xlrd
        wb = xlrd.open_workbook(file_contents=raw, on_demand=True)
        sh = wb.sheet_by_index(0)
        return [[str(sh.cell_value(r, c)).strip() for c in range(sh.ncols)] for r in range(sh.nrows)]
    for enc in ("cp949", "utf-8-sig", "utf-8", "euc-kr"):
        try:
            text = raw.decode(enc)
            delim = "\t" if "\t" in text.splitlines()[0] else ","
            return list(csv.reader(io.StringIO(text), delimiter=delim))
        except Exception:
            continue
    raise ValueError("TEMP 파일 인코딩을 해석할 수 없습니다.")

def load_schedule_vessels(sp):
    import xlrd
    raw = sp.read_bytes()
    if raw[:2] == b"PK":
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        all_rows = [[str(c if c is not None else "").strip() for c in r] for r in ws.iter_rows(values_only=True)]
        asof = str(all_rows[0][1]) if len(all_rows) > 0 and len(all_rows[0]) > 1 else ""
        headers = [str(x).strip() for x in all_rows[1]]
        data_rows = all_rows[2:]
    else:
        sh = xlrd.open_workbook(file_contents=raw, on_demand=True).sheet_by_index(0)
        asof = str(sh.cell_value(0, 1)).strip()
        headers = [str(x).strip() for x in sh.row_values(1)]
        data_rows = [[str(v).strip() for v in sh.row_values(i)] for i in range(2, sh.nrows)]

    names = ["Port", "Terminal", "Vessel Name", "Vessel Call", "Cut-off", "Arrival", "Departure"]
    if any(n not in headers for n in names):
        raise ValueError("트래드링스 엑셀 열 구조가 일치하지 않습니다.")
    idx = {n: headers.index(n) for n in names}
    vessels = []
    for row in data_rows:
        if len(row) <= max(idx.values()):
            continue
        v = {n: str(row[j]).strip() for n, j in idx.items()}
        v["departure_dt"] = parse_dt(v["Departure"])
        v["port_key"] = port_key(v["Port"])
        v["name_key"] = norm(v["Vessel Name"])
        vessels.append(v)
    return vessels, asof

def vessel_key(v):
    return "|".join([v["name_key"], v["port_key"], norm(v["Terminal"]), str(v["Vessel Call"]).strip()])

def baseline_store(vessels, asof):
    stamp = parse_dt(asof)
    if not stamp or not (10 <= stamp.hour < 14):
        return
    target = stamp.replace(hour=12, minute=0, second=0, microsecond=0)
    path = STATE_DIR / ("baseline_" + stamp.strftime("%Y%m%d") + ".json")
    existing = read_json(path, {})
    old = parse_dt(existing.get("asof", ""))
    if old and abs((old - target).total_seconds()) <= abs((stamp - target).total_seconds()):
        return
    schedule = {vessel_key(v): {"departure": v["Departure"], "arrival": v["Arrival"], "cutoff": v["Cut-off"]} for v in vessels}
    atomic_json(path, {"asof": asof, "schedule": schedule})

def compare_yesterday(vessels, asof):
    stamp = parse_dt(asof)
    if not stamp:
        return {}
    day = (stamp.date() - timedelta(days=1)).strftime("%Y%m%d")
    snap = read_json(STATE_DIR / ("baseline_" + day + ".json"), {})
    baseline = snap.get("schedule", {})
    result = {}
    for v in vessels:
        k = vessel_key(v)
        old = baseline.get(k)
        if not old:
            continue
        a = parse_dt(old.get("departure"))
        b = v["departure_dt"]
        if a and b:
            delta = (b - a).total_seconds() / 86400
            result[k] = {"delta_days": round(delta, 2), "baseline_asof": snap.get("asof")}
    return result

def detect_cols(headers, sample_rows):
    inc_idx = 21
    for i, h in enumerate(headers):
        hs = str(h or "").strip().upper()
        if hs in ("INC", "INCOTERMS", "인코텀즈", "인코텀스", "조건"):
            inc_idx = i
            break
    else:
        inc_terms = {"FOB", "CIF", "CFR", "CNF", "EXW", "FCA", "CPT", "CIP", "DAP", "DPU", "DDP", "FAS"}
        for col_i in range(min(30, len(headers))):
            hits = sum(1 for r in sample_rows[:30] if col_i < len(r) and str(r[col_i]).strip().upper()[:3] in inc_terms)
            if hits >= 2:
                inc_idx = col_i
                break

    vol_indices = []
    for i, h in enumerate(headers):
        hl = str(h or "").lower().replace(" ", "")
        if any(k in hl for k in ("cntr유형", "cntr갯수", "cntr수량", "컨테이너", "cntr", "규격", "사이즈")):
            vol_indices.append(i)
    if not vol_indices:
        for col_i in range(len(headers)):
            hits = sum(1 for r in sample_rows[:30] if col_i < len(r) and re.search(r"(20|40|45)\s*(GP|HC|HQ|RF|OT|FR|TK|DC)", str(r[col_i]).upper()))
            if hits >= 1:
                vol_indices.append(col_i)
    return inc_idx, vol_indices

def build_dataset():
    tp = find_latest_file(TEMP_DIR, ["TEMP.xls", "TEMP.xlsx"]) or find_latest_file(ROOT / "temp_data", ["TEMP.xls", "TEMP.xlsx"])
    sp = find_latest_file(SCHED_DIR, ["latest.xls", "latest.xlsx"]) or find_latest_file(ROOT / "schedule_data", ["latest.xls", "latest.xlsx"])

    if not tp or not sp:
        return {
            "empty": True,
            "needs_setup": not bool(tp),
            "missing_temp": not bool(tp),
            "missing_schedule": not bool(sp),
            "asof": sync_status.get("last_run") or "대기 중",
            "vessels": []
        }

    rows = load_temp_rows(tp)
    if not rows or len(rows[0]) < 71:
        raise ValueError("TEMP 파일 열 구조가 올바르지 않습니다 (최소 71열 필요).")

    headers = rows[0]
    inc_idx, vol_indices = detect_cols(headers, rows[1:])

    vessels, asof = load_schedule_vessels(sp)
    baseline_store(vessels, asof)
    changes = compare_yesterday(vessels, asof)

    index = defaultdict(list)
    for v in vessels:
        if v["name_key"]:
            index[v["name_key"]].append(v)

    saved = read_json(STATE_DIR / "links.json", {})
    links = {}
    groups = {}
    stats = Counter()

    for row in rows[1:]:
        row = row + [""] * max(0, 71 - len(row))
        ship = row[0].strip()
        name = norm(row[66])
        origin = port_key(row[70])
        d = parse_dt(row[25])

        if not re.fullmatch(r"2[0-9]{7}", ship) or name in ("", "AIR", "TBA", "TBN"):
            stats["not_eligible"] += 1
            continue

        candidates = [v for v in index.get(name, []) if origin and v["port_key"] == origin and v["departure_dt"]]
        chosen = None
        status = ""

        prior = saved.get(ship)
        if prior and prior.get("name") == name and prior.get("port") == origin:
            same = [v for v in candidates if vessel_key(v) == prior.get("call_key")]
            if len(same) == 1:
                chosen = same[0]
                status = "추적 유지"

        if chosen is None:
            nearby = [v for v in candidates if d and abs((v["departure_dt"] - d).total_seconds()) <= 7 * 86400]
            nearby.sort(key=lambda v: abs((v["departure_dt"] - d).total_seconds()))
            if nearby:
                if len(nearby) == 1:
                    chosen = nearby[0]
                    status = "단일 후보"
                else:
                    first = abs((nearby[0]["departure_dt"] - d).total_seconds())
                    second = abs((nearby[1]["departure_dt"] - d).total_seconds())
                    if second - first >= 12 * 3600:
                        chosen = nearby[0]
                        status = "추정 매칭"

        if chosen is None:
            stats["unmatched_or_ambiguous"] += 1
            continue

        key = vessel_key(chosen)
        links[ship] = {"name": name, "port": origin, "call_key": key}
        if key not in groups:
            groups[key] = {
                "id": hashlib.sha256(key.encode()).hexdigest()[:16],
                "vessel": chosen["Vessel Name"],
                "port": chosen["Port"],
                "terminal": chosen["Terminal"],
                "cutoff": chosen["Cut-off"],
                "arrival": chosen["Arrival"],
                "departure": chosen["Departure"],
                "change": changes.get(key),
                "is_rollover": False,
                "rollover_label": "",
                "shipments": []
            }
        inc_val = row[inc_idx].strip() if (0 <= inc_idx < len(row)) else ""
        vol_parts = []
        for vi in vol_indices:
            if 0 <= vi < len(row):
                val = row[vi].strip()
                if val and val not in vol_parts:
                    vol_parts.append(val)
        vol_val = " / ".join(vol_parts)

        dep_dt = chosen["departure_dt"]
        is_roll = False
        roll_label = ""
        orig_etd_str = d.strftime("%Y-%m-%d") if d else ""
        if d and dep_dt:
            if (dep_dt.year, dep_dt.month) > (d.year, d.month):
                is_roll = True
                roll_label = f"{d.month}월 → {dep_dt.month}월 이월"
                groups[key]["is_rollover"] = True
                if not groups[key]["rollover_label"]:
                    groups[key]["rollover_label"] = roll_label

        groups[key]["shipments"].append({
            "number": ship,
            "customer": row[2].strip(),
            "sales": row[10].strip(),
            "booking": row[36].strip(),
            "voyage": row[67].strip(),
            "volume": vol_val,
            "inc": inc_val,
            "orig_etd": orig_etd_str,
            "is_rollover": is_roll,
            "rollover_label": roll_label,
            "match_status": status
        })
        stats[status] += 1

    atomic_json(STATE_DIR / "links.json", links)
    return {
        "empty": False,
        "asof": asof,
        "temp_rows": len(rows) - 1,
        "stats": dict(stats),
        "vessels": list(groups.values())
    }

def run_tradlinx_sync():
    if sync_status["running"]:
        return False, "이미 동기화가 진행 중입니다."
    sync_status["running"] = True
    try:
        from collector import download_tradlinx_schedule
        saved_path = download_tradlinx_schedule(
            user_id=TRADLINX_ID,
            password=TRADLINX_PW,
            dest_dir=SCHED_DIR,
            backup_dir=BACKUP_DIR
        )
        with lock:
            cache["sig"] = None
        sync_status["last_error"] = None
        sync_status["last_run"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        return True, str(saved_path)
    except Exception as e:
        sync_status["last_error"] = str(e)
        return False, str(e)
    finally:
        sync_status["running"] = False

@app.route("/")
def index():
    return send_from_directory(str(ROOT), "index.html")

@app.route("/api/data")
def api_data():
    try:
        tp = find_latest_file(TEMP_DIR, ["TEMP.xls", "TEMP.xlsx"]) or find_latest_file(ROOT / "temp_data", ["TEMP.xls", "TEMP.xlsx"])
        sp = find_latest_file(SCHED_DIR, ["latest.xls", "latest.xlsx"]) or find_latest_file(ROOT / "schedule_data", ["latest.xls", "latest.xlsx"])
        sig = (
            tp.stat().st_mtime_ns if tp else 0,
            sp.stat().st_mtime_ns if sp else 0
        )
        with lock:
            if cache["sig"] != sig or cache["data"] is None:
                cache["data"] = build_dataset()
                cache["sig"] = sig
            payload = dict(cache["data"])
        payload["sync_status"] = sync_status
        return jsonify(payload)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/admin/verify", methods=["POST"])
def admin_verify():
    body = request.get_json(silent=True) or {}
    if str(body.get("pin", "")).strip() == ADMIN_PIN:
        return jsonify({"ok": True})
    return jsonify({"ok": False, "error": "비밀번호가 일치하지 않습니다."}), 401

@app.route("/api/admin/upload-temp", methods=["POST"])
def admin_upload_temp():
    pin = request.form.get("pin", "").strip()
    if pin != ADMIN_PIN:
        return jsonify({"ok": False, "error": "관리자 인증 실패"}), 401
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"ok": False, "error": "업로드할 파일을 선택해 주세요."}), 400
    ext = Path(f.filename).suffix.lower()
    if ext not in (".xls", ".xlsx", ".csv", ".txt"):
        return jsonify({"ok": False, "error": "지원하지 않는 파일 형식입니다 (.xls, .xlsx 지원)."}), 400
    for old in TEMP_DIR.glob("TEMP.*"):
        try:
            old.unlink()
        except Exception:
            pass
    target = TEMP_DIR / ("TEMP" + (".xlsx" if ext == ".xlsx" else ".xls"))
    f.save(str(target))
    with lock:
        cache["sig"] = None
    return jsonify({"ok": True, "filename": target.name})

@app.route("/api/admin/sync-now", methods=["POST"])
def admin_sync_now():
    body = request.get_json(silent=True) or {}
    if str(body.get("pin", "")).strip() != ADMIN_PIN:
        return jsonify({"ok": False, "error": "관리자 인증 실패"}), 401
    ok, msg = run_tradlinx_sync()
    if ok:
        return jsonify({"ok": True, "message": "트래드링스 최신 스케줄 업데이트 완료"})
    return jsonify({"ok": False, "error": msg}), 500

def start_scheduler():
    scheduler = BackgroundScheduler(daemon=True)
    scheduler.add_job(run_tradlinx_sync, "cron", minute=0, id="hourly_tradlinx_sync", replace_existing=True)
    scheduler.start()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8765))
    start_scheduler()
    sp_exists = find_latest_file(SCHED_DIR, ["latest.xls", "latest.xlsx"]) or find_latest_file(ROOT / "schedule_data", ["latest.xls", "latest.xlsx"])
    if not sp_exists:
        threading.Thread(target=run_tradlinx_sync, daemon=True).start()
    if os.environ.get("RENDER") is None and os.environ.get("RAILWAY_ENVIRONMENT") is None:
        threading.Timer(1.2, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    app.run(host="0.0.0.0", port=port, debug=False)
