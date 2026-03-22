"""
Garmin Health Data Fetcher — Full Edition
-----------------------------------------
Pulls every available metric from Garmin Connect and saves to a multi-sheet
Excel file for review or Claude health coaching.

Metrics: Activity, Sleep, Heart Rate, HRV, Stress, Body Battery,
         Respiration, SpO2, Workouts, VO2 Max, Training Status,
         Training Readiness, Intensity Minutes, Floors, Body Composition,
         Race Predictions, Hydration, Device Info
"""

import json, os, sys, datetime
from pathlib import Path

SCRIPT_DIR  = Path(__file__).parent
CONFIG_FILE = SCRIPT_DIR / "garmin_config.json"
TOKEN_DIR   = SCRIPT_DIR / "garmin_tokens"
TODAY       = datetime.date.today()
OUTPUT_FILE = SCRIPT_DIR / f"garmin_health_{TODAY}.xlsx"

# ── Dependencies ───────────────────────────────────────────────────────────────
def ensure_deps():
    for pkg in ["garminconnect", "openpyxl"]:
        try:
            __import__(pkg)
        except ImportError:
            print(f"Installing {pkg}...")
            os.system(f'"{sys.executable}" -m pip install {pkg} --quiet --break-system-packages')

ensure_deps()

import garminconnect
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Config & Auth ──────────────────────────────────────────────────────────────
def load_config():
    if not CONFIG_FILE.exists():
        print("ERROR: garmin_config.json not found."); sys.exit(1)
    with open(CONFIG_FILE) as f:
        return json.load(f)

def get_mfa():
    return input("Enter MFA/2FA code from your Garmin app: ").strip()

def connect(email, password):
    TOKEN_DIR.mkdir(exist_ok=True)
    client = garminconnect.Garmin(email=email, password=password, is_cn=False, prompt_mfa=get_mfa)
    try:
        client.login(str(TOKEN_DIR))
        print("✅ Logged in via saved tokens.")
    except Exception:
        print("🔐 Logging in with credentials...")
        client.login()
        client.garth.dump(str(TOKEN_DIR))
        print("✅ Logged in. Tokens saved.")
    return client

# ── Fetch helpers ──────────────────────────────────────────────────────────────
def safe(fn, *args, label="", default=None):
    try:
        return fn(*args)
    except Exception as e:
        print(f"  ⚠ {label}: {e}")
        return default

def fmt_min(sec):
    if not sec: return "N/A"
    h, m = divmod(int(sec) // 60, 60)
    return f"{h}h {m:02d}m" if h else f"{m}m"

def fmt_pace(sec_per_km):
    if not sec_per_km: return "N/A"
    m, s = divmod(int(sec_per_km), 60)
    return f"{m}:{s:02d} /km"

# ── Excel styling ──────────────────────────────────────────────────────────────
BLUE  = "003087"
TEAL  = "00A6A0"
GREEN = "1A7A4A"
LGRAY = "F5F7FA"
WHITE = "FFFFFF"
thin  = Side(style="thin", color="D0D0D0")

def hdr(cell, bg=BLUE):
    cell.font      = Font(bold=True, color=WHITE, size=10)
    cell.fill      = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = Border(left=thin, right=thin, top=thin, bottom=thin)

def sec_hdr(cell, bg=TEAL):
    cell.font      = Font(bold=True, color=WHITE, size=10)
    cell.fill      = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border    = Border(left=thin, right=thin, top=thin, bottom=thin)

def val(cell, shade=False, bold=False, align="center"):
    cell.fill      = PatternFill("solid", fgColor=LGRAY if shade else WHITE)
    cell.alignment = Alignment(horizontal=align, vertical="center", indent=1 if align=="left" else 0)
    cell.font      = Font(size=10, bold=bold)
    cell.border    = Border(left=thin, right=thin, top=thin, bottom=thin)

def lbl(cell, shade=False):
    cell.fill      = PatternFill("solid", fgColor=LGRAY if shade else WHITE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=2)
    cell.font      = Font(size=10)
    cell.border    = Border(left=thin, right=thin, top=thin, bottom=thin)

def make_sheet(wb, title, col_widths):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    for col, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws

def title_block(ws, icon, title, subtitle, cols=3):
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 18
    ws.merge_cells(f"A1:{get_column_letter(cols)}1")
    c = ws["A1"]
    c.value = f"{icon}  {title}"
    c.font  = Font(bold=True, size=14, color=BLUE)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(f"A2:{get_column_letter(cols)}2")
    c2 = ws["A2"]
    c2.value = subtitle
    c2.font  = Font(italic=True, size=9, color="888888")
    c2.alignment = Alignment(horizontal="left", vertical="center")

# ── Sheet builders ─────────────────────────────────────────────────────────────

def build_overview(wb, d):
    ws = make_sheet(wb, "📊 Overview", [28, 20, 36])
    title_block(ws, "📊", "Garmin Health Overview",
                f"Date: {d['date']}  |  Generated: {datetime.datetime.now():%B %d, %Y %H:%M}", 3)

    SECTIONS = [
        ("🦶 Activity", [
            ("Steps",                d["steps"],               "Goal ≥ 10,000/day"),
            ("Distance",             d["distance_km"],         "km"),
            ("Calories Burned",      d["calories"],            "kcal (total)"),
            ("Active Calories",      d["active_calories"],     "kcal (movement only)"),
            ("Active Minutes",       d["active_min"],          "Goal ≥ 30 min/day"),
            ("Floors Climbed",       d["floors"],              "flights of stairs"),
            ("Moderate Intensity",   d["mod_intensity_min"],   "min (goal: 150/week)"),
            ("Vigorous Intensity",   d["vig_intensity_min"],   "min (goal: 75/week)"),
        ]),
        ("😴 Sleep", [
            ("Total Sleep",          d["sleep_duration"],      "Recommended: 7–9h"),
            ("Sleep Score",          d["sleep_score"],         "0–100 (Garmin score)"),
            ("Deep Sleep",           d["deep_sleep"],          "Ideal: 1–2h (13–23%)"),
            ("REM Sleep",            d["rem_sleep"],           "Ideal: 1.5–2h (20–25%)"),
            ("Light Sleep",          d["light_sleep"],         "Remainder"),
            ("Awake Time",           d["awake_time"],          "Time awake during night"),
            ("Avg Respiration",      d["sleep_resp_avg"],      "breaths/min during sleep"),
            ("Avg SpO2",             d["sleep_spo2_avg"],      "% blood oxygen during sleep"),
        ]),
        ("❤️ Heart Rate", [
            ("Resting HR",           d["resting_hr"],          "bpm — lower = better fitness"),
            ("Max HR",               d["max_hr"],              "bpm — peak during day"),
            ("Min HR",               d["min_hr"],              "bpm — usually during sleep"),
            ("Avg Waking HR",        d["avg_hr"],              "bpm — average while awake"),
        ]),
        ("💓 HRV (Recovery)", [
            ("HRV Last Night",       d["hrv_last"],            "ms — higher = better recovery"),
            ("HRV Weekly Avg",       d["hrv_weekly"],          "ms — your personal baseline"),
            ("HRV Status",           d["hrv_status"],          "Balanced / Unbalanced / Low"),
        ]),
        ("🧠 Stress & Energy", [
            ("Avg Stress",           d["avg_stress"],          "0–100 (lower = calmer)"),
            ("Max Stress",           d["max_stress"],          "0–100"),
            ("Rest Stress Duration", d["rest_stress"],         "min spent at low stress"),
            ("Body Battery Max",     d["bb_max"],              "Peak energy level (0–100)"),
            ("Body Battery Min",     d["bb_min"],              "Lowest energy point (0–100)"),
        ]),
        ("🫁 Respiration & SpO2", [
            ("Avg Respiration",      d["resp_avg"],            "breaths/min (waking)"),
            ("Max Respiration",      d["resp_max"],            "breaths/min"),
            ("Min Respiration",      d["resp_min"],            "breaths/min"),
            ("Avg SpO2",             d["spo2_avg"],            "% blood oxygen"),
            ("Min SpO2",             d["spo2_min"],            "%"),
        ]),
        ("🏋️ Performance", [
            ("VO2 Max",              d["vo2max"],              "ml/kg/min — aerobic fitness"),
            ("Training Status",      d["training_status"],     "Productive / Maintaining / etc."),
            ("Training Readiness",   d["training_readiness"],  "Score 0–100"),
            ("Training Load",        d["training_load"],       "7-day acute load"),
        ]),
        ("⚖️ Body", [
            ("Weight",               d["weight"],              "kg"),
            ("BMI",                  d["bmi"],                 "Body Mass Index"),
            ("Body Fat %",           d["body_fat"],            "%"),
            ("Muscle Mass",          d["muscle_mass"],         "kg"),
            ("Bone Mass",            d["bone_mass"],           "kg"),
        ]),
        ("💧 Hydration", [
            ("Water Intake",         d["hydration_ml"],        "ml logged today"),
            ("Hydration Goal",       d["hydration_goal"],      "ml (Garmin target)"),
        ]),
    ]

    row = 4
    shade = False
    for section_name, metrics in SECTIONS:
        # Section header
        ws.merge_cells(f"A{row}:C{row}")
        c = ws.cell(row=row, column=1, value=section_name)
        sec_hdr(c)
        for col in range(2, 4):
            sec_hdr(ws.cell(row=row, column=col))
        ws.row_dimensions[row].height = 20
        row += 1

        for label_text, value, notes in metrics:
            shade = not shade
            ws.row_dimensions[row].height = 18
            c1 = ws.cell(row=row, column=1, value=label_text); lbl(c1, shade)
            c2 = ws.cell(row=row, column=2, value=value);       val(c2, shade)
            c3 = ws.cell(row=row, column=3, value=notes)
            c3.font = Font(size=9, italic=True, color="777777")
            c3.fill = PatternFill("solid", fgColor=LGRAY if shade else WHITE)
            c3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            c3.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            row += 1

    return ws


def build_workouts(wb, activities):
    cols = [6, 18, 12, 12, 12, 12, 12, 14, 14, 16, 16]
    ws = make_sheet(wb, "🏃 Workouts", cols)
    title_block(ws, "🏃", "Workout & Activity Log",
                f"Last 20 activities from Garmin Connect", len(cols))

    headers = ["#", "Activity Type", "Date", "Duration", "Distance (km)",
               "Avg HR (bpm)", "Max HR (bpm)", "Avg Pace", "Calories",
               "Elevation Gain (m)", "Training Effect"]
    row = 4
    ws.row_dimensions[row].height = 22
    for col, h in enumerate(headers, 1):
        hdr(ws.cell(row=row, column=col))
        ws.cell(row=row, column=col).value = h
    row += 1

    if not activities:
        ws.merge_cells(f"A{row}:K{row}")
        ws.cell(row=row, column=1).value = "No recent activities found."
        return ws

    for i, act in enumerate(activities[:20], 1):
        shade = i % 2 == 0
        ws.row_dimensions[row].height = 18

        start_raw = act.get("startTimeLocal", act.get("startTimeGMT", ""))
        try:
            dt = datetime.datetime.strptime(start_raw[:19], "%Y-%m-%d %H:%M:%S")
            date_str = dt.strftime("%b %d, %Y %H:%M")
        except:
            date_str = start_raw[:16]

        dist_m   = act.get("distance", 0) or 0
        dist_km  = round(dist_m / 1000, 2) if dist_m else "N/A"
        dur_sec  = act.get("duration", 0) or 0
        pace_raw = act.get("averageSpeed", None)
        pace_str = fmt_pace(1 / pace_raw * 1000) if pace_raw and pace_raw > 0 else "N/A"
        elev     = act.get("elevationGain", "N/A")
        te_aero  = act.get("aerobicTrainingEffect", "N/A")

        row_data = [
            i,
            act.get("activityType", {}).get("typeKey", "Unknown").replace("_", " ").title(),
            date_str,
            fmt_min(dur_sec),
            dist_km,
            act.get("averageHR", "N/A"),
            act.get("maxHR", "N/A"),
            pace_str,
            act.get("calories", "N/A"),
            round(elev) if isinstance(elev, float) else elev,
            te_aero,
        ]

        for col, v in enumerate(row_data, 1):
            c = ws.cell(row=row, column=col, value=v)
            val(c, shade, align="left" if col == 2 else "center")
        row += 1

    return ws


def build_race_predictions(wb, race_data):
    ws = make_sheet(wb, "🏅 Race Predictions", [22, 18, 30])
    title_block(ws, "🏅", "Race Time Predictions",
                "Based on your current fitness (Garmin estimate)", 3)

    row = 4
    ws.row_dimensions[row].height = 20
    for col, h in enumerate(["Distance", "Predicted Time", "Notes"], 1):
        c = ws.cell(row=row, column=col); c.value = h; hdr(c)
    row += 1

    RACES = [
        ("5K",        "time5K"),
        ("10K",       "time10K"),
        ("Half Marathon", "timeHalfMarathon"),
        ("Marathon",  "timeMarathon"),
    ]

    if not race_data:
        ws.merge_cells(f"A{row}:C{row}")
        ws.cell(row=row, column=1).value = "Race predictions not available (requires running data)."
        return ws

    shade = False
    for label_text, key in RACES:
        shade = not shade
        secs = race_data.get(key)
        if secs:
            h2, rem = divmod(int(secs), 3600)
            m2, s2  = divmod(rem, 60)
            time_str = f"{h2}:{m2:02d}:{s2:02d}" if h2 else f"{m2}:{s2:02d}"
        else:
            time_str = "N/A"

        c1 = ws.cell(row=row, column=1, value=label_text); lbl(c1, shade)
        c2 = ws.cell(row=row, column=2, value=time_str);    val(c2, shade)
        c3 = ws.cell(row=row, column=3, value="Garmin estimate based on recent runs")
        c3.font = Font(size=9, italic=True, color="777777")
        c3.fill = PatternFill("solid", fgColor=LGRAY if shade else WHITE)
        c3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c3.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        row += 1

    return ws


# ── Main data fetch ────────────────────────────────────────────────────────────
def fetch(client, date):
    ds = date.isoformat()
    print(f"\n📡 Fetching all data for {ds} ...")

    stats       = safe(client.get_stats,               ds,       label="stats")        or {}
    sleep_raw   = safe(client.get_sleep_data,          ds,       label="sleep")        or {}
    hr_raw      = safe(client.get_heart_rates,         ds,       label="heart rate")   or {}
    hrv_raw     = safe(client.get_hrv_data,            ds,       label="HRV")          or {}
    stress_raw  = safe(client.get_stress_data,         ds,       label="stress")       or {}
    bb_raw      = safe(client.get_body_battery,        ds,       label="body battery") or []
    resp_raw    = safe(client.get_respiration_data,    ds,       label="respiration")  or {}
    spo2_raw    = safe(client.get_spo2_data,           ds,       label="SpO2")         or {}
    body_raw    = safe(client.get_body_composition,    ds,       label="body comp")    or {}
    hydra_raw   = safe(client.get_hydration_data,      ds,       label="hydration")    or {}
    maxmet_raw  = safe(client.get_max_metrics,         ds,       label="max metrics")  or {}
    tr_raw      = safe(client.get_training_readiness,  ds,       label="training readiness") or {}
    floors_raw  = safe(client.get_floors,              ds,       label="floors")       or {}
    intensity_raw = safe(client.get_intensity_minutes_data,
                         (date - datetime.timedelta(days=date.weekday())).isoformat(),
                         label="intensity minutes") or {}

    # Activities (last 20)
    activities  = safe(client.get_activities,          0, 20,    label="activities")   or []

    # Race predictions
    race_raw    = safe(client.get_race_predictions,              label="race predictions") or {}

    # ── Parse sleep ──
    sleep = sleep_raw.get("dailySleepDTO", {}) if isinstance(sleep_raw, dict) else {}
    sleep_score = "N/A"
    if isinstance(sleep.get("sleepScores"), dict):
        sleep_score = sleep["sleepScores"].get("overall", {}).get("value", "N/A")
    if sleep_score == "N/A":
        sleep_score = sleep.get("sleepScore", "N/A")

    awake_sec = sleep.get("awakeSleepSeconds") or sleep.get("awakingCount")
    if isinstance(awake_sec, int) and awake_sec > 300:
        awake_str = fmt_min(awake_sec)
    else:
        awake_str = "N/A"

    sleep_resp = sleep_raw.get("sleepRestlessMoments", {}) if isinstance(sleep_raw, dict) else {}
    sleep_resp_avg = sleep.get("averageRespirationValue", "N/A")
    sleep_spo2_avg = sleep.get("averageSpO2Value", "N/A")

    # ── Parse HR ──
    resting_hr = hr_raw.get("restingHeartRate", "N/A")
    max_hr     = hr_raw.get("maxHeartRate", "N/A")
    min_hr     = hr_raw.get("minHeartRate", "N/A")
    avg_hr     = hr_raw.get("lastSevenDaysAvgRestingHeartRate", "N/A")

    # ── Parse HRV ──
    hrv = hrv_raw.get("hrvSummary", {}) if isinstance(hrv_raw, dict) else {}
    hrv_status = hrv.get("status", "N/A")
    hrv_last   = hrv.get("lastNight", "N/A")
    hrv_weekly = hrv.get("weeklyAvg", "N/A")

    # ── Parse stress ──
    avg_stress  = stress_raw.get("avgStressLevel", "N/A")
    max_stress  = stress_raw.get("maxStressLevel", "N/A")
    rest_stress = stress_raw.get("restStressDuration", "N/A")
    if isinstance(rest_stress, int): rest_stress = f"{rest_stress // 60} min"

    # ── Parse body battery ──
    bb_vals = [e[1] for e in bb_raw if isinstance(e, list) and len(e) > 1 and e[1] is not None] if bb_raw else []
    bb_max = max(bb_vals) if bb_vals else "N/A"
    bb_min = min(bb_vals) if bb_vals else "N/A"

    # ── Parse respiration ──
    resp_avg = resp_raw.get("averageWakingRespirationValue", "N/A")
    resp_max = resp_raw.get("highestRespirationValue", "N/A")
    resp_min = resp_raw.get("lowestRespirationValue", "N/A")

    # ── Parse SpO2 ──
    spo2_avg = spo2_raw.get("averageSpO2", "N/A")
    spo2_min = spo2_raw.get("lowestSpO2", "N/A")

    # ── Parse body comp ──
    weight      = body_raw.get("weight", "N/A")
    if isinstance(weight, (int, float)) and weight > 0: weight = round(weight / 1000, 1)  # grams → kg
    bmi         = body_raw.get("bmi", "N/A")
    body_fat    = body_raw.get("bodyFat", "N/A")
    muscle_mass = body_raw.get("muscleMass", "N/A")
    if isinstance(muscle_mass, (int, float)): muscle_mass = round(muscle_mass / 1000, 1)
    bone_mass   = body_raw.get("boneMass", "N/A")
    if isinstance(bone_mass, (int, float)): bone_mass = round(bone_mass / 1000, 1)

    # ── Parse hydration ──
    hydration_ml   = hydra_raw.get("totalIntakeInML", "N/A")
    hydration_goal = hydra_raw.get("dailyIntakeGoalInML", "N/A")

    # ── Parse VO2 max / training ──
    mm = maxmet_raw.get("allMetrics", {}).get("metricsMap", {}) if isinstance(maxmet_raw, dict) else {}
    vo2max          = mm.get("VO2_MAX", [{}])[0].get("value", "N/A") if mm.get("VO2_MAX") else "N/A"
    training_status = mm.get("TRAINING_STATUS_ACUTE_LOAD", [{}])[0].get("value", "N/A") if mm.get("TRAINING_STATUS_ACUTE_LOAD") else "N/A"
    training_load   = mm.get("ACUTE_TRAINING_LOAD", [{}])[0].get("value", "N/A") if mm.get("ACUTE_TRAINING_LOAD") else "N/A"
    if isinstance(training_load, float): training_load = round(training_load)

    # Training readiness
    tr_score = "N/A"
    if isinstance(tr_raw, list) and tr_raw:
        tr_score = tr_raw[0].get("score", "N/A")
    elif isinstance(tr_raw, dict):
        tr_score = tr_raw.get("score", "N/A")

    # ── Parse floors ──
    floors = "N/A"
    if isinstance(floors_raw, list) and floors_raw:
        floors = sum(f.get("floorsAscended", 0) for f in floors_raw if isinstance(f, dict))
    elif isinstance(floors_raw, dict):
        floors = floors_raw.get("floorsAscended", "N/A")

    # ── Parse intensity minutes ──
    mod_min = intensity_raw.get("weeklyModerateIntensityMinutes", "N/A")
    vig_min = intensity_raw.get("weeklyVigorousIntensityMinutes", "N/A")

    # ── Parse stats ──
    steps           = stats.get("totalSteps", "N/A")
    calories        = stats.get("totalKilocalories", "N/A")
    active_cal      = stats.get("activeKilocalories", "N/A")
    dist_m          = stats.get("totalDistanceMeters", 0)
    dist_km         = round(dist_m / 1000, 2) if isinstance(dist_m, (int, float)) else "N/A"
    active_min      = stats.get("highlyActiveSeconds", 0)
    if isinstance(active_min, int): active_min = round(active_min / 60)
    sleep_sec       = sleep.get("sleepTimeSeconds")
    sleep_duration  = fmt_min(sleep_sec) if sleep_sec else "N/A"
    deep_sleep      = fmt_min(sleep.get("deepSleepSeconds"))
    rem_sleep       = fmt_min(sleep.get("remSleepSeconds"))
    light_sleep     = fmt_min(sleep.get("lightSleepSeconds"))

    print(f"  ✅ steps={steps}, sleep={sleep_duration}, resting_hr={resting_hr}, vo2max={vo2max}")

    return {
        "date": ds,
        # Activity
        "steps": steps, "distance_km": dist_km, "calories": calories,
        "active_calories": active_cal, "active_min": active_min,
        "floors": floors, "mod_intensity_min": mod_min, "vig_intensity_min": vig_min,
        # Sleep
        "sleep_duration": sleep_duration, "sleep_score": sleep_score,
        "deep_sleep": deep_sleep, "rem_sleep": rem_sleep,
        "light_sleep": light_sleep, "awake_time": awake_str,
        "sleep_resp_avg": sleep_resp_avg, "sleep_spo2_avg": sleep_spo2_avg,
        # HR
        "resting_hr": resting_hr, "max_hr": max_hr, "min_hr": min_hr, "avg_hr": avg_hr,
        # HRV
        "hrv_last": hrv_last, "hrv_weekly": hrv_weekly, "hrv_status": hrv_status,
        # Stress & energy
        "avg_stress": avg_stress, "max_stress": max_stress,
        "rest_stress": rest_stress, "bb_max": bb_max, "bb_min": bb_min,
        # Respiration & SpO2
        "resp_avg": resp_avg, "resp_max": resp_max, "resp_min": resp_min,
        "spo2_avg": spo2_avg, "spo2_min": spo2_min,
        # Performance
        "vo2max": vo2max, "training_status": training_status,
        "training_readiness": tr_score, "training_load": training_load,
        # Body
        "weight": weight, "bmi": bmi, "body_fat": body_fat,
        "muscle_mass": muscle_mass, "bone_mass": bone_mass,
        # Hydration
        "hydration_ml": hydration_ml, "hydration_goal": hydration_goal,
        # Extra
        "_activities": activities,
        "_race": race_raw,
    }


# ── Build workbook ─────────────────────────────────────────────────────────────
def build_workbook(data):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default sheet

    build_overview(wb, data)
    build_workouts(wb, data.get("_activities", []))
    build_race_predictions(wb, data.get("_race", {}))

    wb.save(OUTPUT_FILE)
    print(f"\n✅ Report saved → {OUTPUT_FILE}")
    print("Tip: Open Cowork and share this file with Claude for personalized coaching!")


# ── Entry point ────────────────────────────────────────────────────────────────
def main():
    cfg    = load_config()
    days   = cfg.get("fetch_days", 1)
    client = connect(cfg["email"], cfg["password"])

    target = TODAY - datetime.timedelta(days=1)
    data   = fetch(client, target)
    build_workbook(data)


if __name__ == "__main__":
    main()
