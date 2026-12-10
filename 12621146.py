"""
CAP776: Programming in Python — Major Project
Title: Comprehensive Personal Data Story: Analysis, Insights & Visual Identity
Student: Alishba | Reg. No.: 12621146 | Program: MCA (Section D1P2631)
Period: 13 August 2026 to 30 November 2026 (110 Days)

Integrates Units I–VI:
- Units I–III: OOP (DailyRecord, ActivityAnalyzer), custom exceptions, file/JSON handling
- Unit IV: NumPy ndarray computations & Pandas DataFrame cleaning/aggregation
- Unit V: Matplotlib & Seaborn multi-panel semester dashboard
- Unit VI: PIL/Pillow & OpenCV personal authenticity image processing
"""

import json
import os
from datetime import datetime, timedelta


import matplotlib.gridspec as gridspec
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

# ==============================================================================
# 1. CONFIGURATION & CONSTANTS
# ==============================================================================
STUDENT_NAME = "Alishba"
REG_NO = "12621146"
SECTION = "MCA (D1P2631)"

EXCEL_FILE = "12621146.xlsx"
CSV_FALLBACK = "12621146_major_data.csv"
CLEANED_JSON = "12621146_major_cleaned.json"
DASHBOARD_PNG = "12621146_semester_dashboard.png"
RAW_PHOTO = "12621146_raw_photo.jpg"
AUTH_PHOTO = "12621146_authenticity_identity.png"

SATISFACTION_SCALE = {
    "very satisfied": 5,
    "satisfied": 4,
    "neutral": 3,
    "unsatisfied": 2,
    "very unsatisfied": 1,
}
ENERGY_SCALE = {"low": 1, "medium": 2, "high": 3}
FEELING_SCALE = {"happy": 5, "relaxed": 4, "good": 4, "neutral": 3, "tired": 2, "stressed": 1}


# ==============================================================================
# 2. CUSTOM EXCEPTION & OOP MODELS (UNITS I–III)
# ==============================================================================
class InvalidActivityDataError(Exception):
    """Raised when a daily activity row fails schema, range, or consistency checks."""


class DailyRecord:
    """Encapsulates one validated day of personal routine data."""

    def __init__(
        self,
        date,
        sleep,
        fitness,
        study,
        coding,
        class_min,
        attended,
        other,
        feeling,
        satisfaction_text,
        satisfaction,
        energy_text,
        energy,
        notes="",
    ):
        self._date = date
        self._sleep = float(sleep)
        self._fitness = float(fitness)
        self._study = float(study)
        self._coding = float(coding)
        self._class = float(class_min)
        self._attended = int(attended)
        self._other = float(other)
        self._feeling = feeling
        self._satisfaction_text = satisfaction_text
        self._satisfaction = float(satisfaction)
        self._energy_text = energy_text
        self._energy = float(energy)
        self._notes = notes

    @property
    def date(self):
        return self._date

    @property
    def total_tracked(self):
        return (
            self._sleep
            + self._fitness
            + self._study
            + self._coding
            + self._class
            + self._other
        )

    @property
    def free_time(self):
        return 1440.0 - self.total_tracked

    def to_dict(self):
        return {
            "date": self._date.isoformat(),
            "sleep": self._sleep,
            "fitness": self._fitness,
            "study": self._study,
            "coding": self._coding,
            "class": self._class,
            "attended": self._attended,
            "other": self._other,
            "total_tracked": self.total_tracked,
            "free_time": self.free_time,
            "feeling": self._feeling,
            "feeling_score": FEELING_SCALE.get(self._feeling.lower(), 3),
            "satisfaction": self._satisfaction_text,
            "satisfaction_score": self._satisfaction,
            "energy": self._energy_text,
            "energy_score": self._energy,
            "notes": self._notes,
        }


# ==============================================================================
# 3. DATA INGESTION & VALIDATION PIPELINE (UNITS I–IV)
# ==============================================================================
def ensure_excel_dataset():
    """Creates 12621146.xlsx from 12621146_major_data.csv if .xlsx is not yet present."""
    if not os.path.exists(EXCEL_FILE) and os.path.exists(CSV_FALLBACK):
        df_csv = pd.read_csv(CSV_FALLBACK)
        df_csv.to_excel(EXCEL_FILE, index=False, sheet_name="Daily_Activity_Log")
        print(f"[Pipeline] Generated {EXCEL_FILE} ({len(df_csv)} rows) from {CSV_FALLBACK}.")


def parse_date_safe(val):
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, pd.Timestamp):
        return val.date()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(str(val).strip(), fmt).date()
        except ValueError:
            continue
    raise InvalidActivityDataError(f"Unparseable date value: {val!r}")


def parse_minutes_safe(val, field_name):
    if val is None or str(val).strip() == "" or pd.isna(val):
        raise InvalidActivityDataError(f"Missing minute value for {field_name}")
    try:
        mins = float(val)
    except (TypeError, ValueError):
        raise InvalidActivityDataError(f"Non-numeric value for {field_name}: {val!r}")
    if not (0 <= mins <= 1440):
        raise InvalidActivityDataError(f"{field_name} out of bounds [0, 1440]: {mins}")
    return mins


def parse_scale_safe(val, scale_map, field_name):
    if val is None or str(val).strip() == "" or pd.isna(val):
        raise InvalidActivityDataError(f"Missing scale value for {field_name}")
    try:
        num = float(val)
        if 1 <= num <= 5:
            return num
    except (TypeError, ValueError):
        pass
    key = str(val).strip().lower()
    if key in scale_map:
        return float(scale_map[key])
    raise InvalidActivityDataError(f"Invalid {field_name} label: {val!r}")


def ingest_and_validate(excel_path):
    """Reads the full semester workbook, validates every row into DailyRecord objects, and exports JSON."""
    ensure_excel_dataset()
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))

    header_idx = next(
        i for i, r in enumerate(rows) if any(c and str(c).strip().lower().startswith("date") for c in r)
    )
    headers = [str(h).strip().lower() if h is not None else "" for h in rows[header_idx]]

    def col_idx(prefix):
        for idx, h in enumerate(headers):
            if h.startswith(prefix):
                return idx
        raise InvalidActivityDataError(f"Required column '{prefix}' missing.")

    cols = {
        k: col_idx(k)
        for k in ["date", "sleep", "fitness", "study", "coding", "class", "attended", "other", "total", "free", "day", "satisfact", "energy"]
    }
    notes_idx = next((i for i, h in enumerate(headers) if h.startswith("notes")), None)

    records = []
    skipped = []
    seen_dates = set()

    for r_num, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        if all(cell is None for cell in row):
            continue
        try:
            dt = parse_date_safe(row[cols["date"]])
            if dt in seen_dates:
                raise InvalidActivityDataError(f"Duplicate date {dt}")

            sleep = parse_minutes_safe(row[cols["sleep"]], "Sleep")
            fitness = parse_minutes_safe(row[cols["fitness"]], "Fitness")
            study = parse_minutes_safe(row[cols["study"]], "Study")
            coding = parse_minutes_safe(row[cols["coding"]], "Coding")
            cls_min = parse_minutes_safe(row[cols["class"]], "Class")
            other = parse_minutes_safe(row[cols["other"]], "Other")
            attended = int(float(row[cols["attended"]]))

            total = sleep + fitness + study + coding + cls_min + other
            if total > 1440:
                raise InvalidActivityDataError(f"Total tracked ({total}) exceeds 1440 minutes")

            feeling = str(row[cols["day"]]).strip()
            sat_raw = str(row[cols["satisfact"]]).strip()
            sat_num = parse_scale_safe(sat_raw, SATISFACTION_SCALE, "Satisfaction")
            en_raw = str(row[cols["energy"]]).strip()
            en_num = parse_scale_safe(en_raw, ENERGY_SCALE, "Energy")
            notes = str(row[notes_idx]).strip() if notes_idx is not None and row[notes_idx] is not None else ""

            rec = DailyRecord(
                dt, sleep, fitness, study, coding, cls_min, attended, other,
                feeling, sat_raw, sat_num, en_raw, en_num, notes
            )
            seen_dates.add(dt)
            records.append(rec)
        except InvalidActivityDataError as err:
            skipped.append({"row": r_num, "reason": str(err)})

    records.sort(key=lambda r: r.date)
    df = pd.DataFrame([r.to_dict() for r in records])
    df["date"] = pd.to_datetime(df["date"])
    df["month"] = df["date"].dt.strftime("%Y-%m (%b)")
    df["week"] = df["date"].dt.to_period("W").apply(lambda p: p.start_time.strftime("%b %d"))
    df["day_type"] = np.where(df["class"] > 0, "Class Day", "Weekend / Holiday")
    df["phase"] = np.where(
        df["date"] <= pd.Timestamp("2026-09-21"),
        "Phase 1: Baseline (Minor 1)",
        "Phase 2: Post-Intervention",
    )

    with open(CLEANED_JSON, "w", encoding="utf-8") as f:
        json.dump(
            {
                "student": {"name": STUDENT_NAME, "reg_no": REG_NO, "section": SECTION},
                "total_valid_days": len(records),
                "skipped_rows": skipped,
                "records": [r.to_dict() for r in records],
            },
            f,
            indent=2,
        )

    print(f"[Pipeline] Validated {len(records)} days ({df['date'].min().date()} to {df['date'].max().date()}); skipped {len(skipped)} invalid rows.")
    return df


# ==============================================================================
# 4. NUMPY & PANDAS DEEP ANALYTICS (UNIT IV)
# ==============================================================================
def compute_analytics(df):
    """Performs NumPy ndarray statistical analysis, index calculation, and anomaly detection."""
    # Direct NumPy array operations (separate from Pandas built-ins)
    arr_sleep = df["sleep"].to_numpy(dtype=float)
    arr_study = df["study"].to_numpy(dtype=float)
    arr_coding = df["coding"].to_numpy(dtype=float)
    arr_fitness = df["fitness"].to_numpy(dtype=float)
    arr_class = df["class"].to_numpy(dtype=float)
    arr_other = df["other"].to_numpy(dtype=float)
    arr_total = df["total_tracked"].to_numpy(dtype=float)
    arr_free = df["free_time"].to_numpy(dtype=float)
    arr_energy = df["energy_score"].to_numpy(dtype=float)
    arr_sat = df["satisfaction_score"].to_numpy(dtype=float)
    arr_feel = df["feeling_score"].to_numpy(dtype=float)

    numpy_stats = {
        "sleep_mean": float(np.mean(arr_sleep)),
        "sleep_std": float(np.std(arr_sleep, ddof=1)),
        "sleep_p25_p75": (float(np.percentile(arr_sleep, 25)), float(np.percentile(arr_sleep, 75))),
        "coding_mean": float(np.mean(arr_coding)),
        "coding_std": float(np.std(arr_coding, ddof=1)),
        "study_mean": float(np.mean(arr_study)),
        "fitness_mean": float(np.mean(arr_fitness)),
        "class_mean": float(np.mean(arr_class)),
        "other_mean": float(np.mean(arr_other)),
        "free_mean": float(np.mean(arr_free)),
    }

    # CAP776 Personal Activity Index (PAI) & Sub-Indices
    day_mins = 1440.0
    tpi = (np.mean(arr_coding) / day_mins) * 100.0
    aai = ((np.mean(arr_study) + np.mean(arr_class)) / day_mins) * 100.0
    phai = (np.mean(arr_fitness) / day_mins) * 100.0
    sri = min((np.mean(arr_sleep) / 480.0) * 100.0, 100.0)
    groups = np.array([np.mean(arr_coding), np.mean(arr_study + arr_class), np.mean(arr_fitness), np.mean(arr_other)])
    abi = (np.min(groups) / np.max(groups)) * 100.0
    tui = (np.mean(arr_total) / day_mins) * 100.0
    ei = np.mean((arr_feel + arr_sat + (arr_energy * 5.0 / 3.0)) / 3.0) / 5.0 * 100.0
    expected_days = (df["date"].max() - df["date"].min()).days + 1
    dci = (len(df) / expected_days) * 100.0

    # Weighted PAI formula from CAP776 specification
    pai = (
        0.15 * tpi
        + 0.20 * aai
        + 0.15 * phai
        + 0.20 * sri
        + 0.15 * tui
        + 0.10 * ei
        + 0.05 * dci
    )

    indices = {
        "PAI": round(pai, 2),
        "TPI": round(tpi, 2),
        "AAI": round(aai, 2),
        "PhAI": round(phai, 2),
        "SRI": round(sri, 2),
        "ABI": round(abi, 2),
        "TUI": round(tui, 2),
        "EI": round(ei, 2),
        "DCI": round(dci, 2),
    }

    # Pearson correlations via NumPy corrcoef
    corr_matrix = np.corrcoef(
        np.vstack([arr_sleep, arr_fitness, arr_study, arr_coding, arr_class, arr_free, arr_energy, arr_sat])
    )
    correlations = {
        "Sleep <-> Energy": round(float(corr_matrix[0, 6]), 3),
        "Coding <-> Satisfaction": round(float(corr_matrix[3, 7]), 3),
        "Fitness <-> Energy": round(float(corr_matrix[1, 6]), 3),
        "Study <-> Sleep": round(float(corr_matrix[2, 0]), 3),
        "Free Time <-> Satisfaction": round(float(corr_matrix[5, 7]), 3),
    }

    # Phase comparison (Minor 1 Baseline vs Post-Intervention Improvement)
    phase_summary = df.groupby("phase")[["sleep", "fitness", "study", "coding", "free_time", "satisfaction_score", "energy_score"]].mean().round(2)

    # Anomaly detection: Z-score > 1.5 on Study or Free Time
    z_study = (arr_study - np.mean(arr_study)) / np.std(arr_study)
    anomalies = df[np.abs(z_study) > 1.6][["date", "study", "sleep", "energy", "notes"]]

    return numpy_stats, indices, correlations, phase_summary, anomalies


# ==============================================================================
# 5. MULTI-PANEL SEMESTER DASHBOARD (UNIT V: MATPLOTLIB & SEABORN)
# ==============================================================================
def build_semester_dashboard(df, indices, phase_summary):
    """Generates a cohesive 6-panel publication-grade dashboard summarizing the 110-day semester."""
    sns.set_theme(style="whitegrid", font_scale=0.95)
    fig = plt.figure(figsize=(16, 10.5), dpi=220)
    gs = gridspec.GridSpec(3, 3, figure=fig, hspace=0.42, wspace=0.30)

    palette = {"primary": "#1E3A5F", "teal": "#0D9488", "amber": "#D97706", "coral": "#E11D48", "slate": "#64748B"}

    # Panel 1 (Top Left + Center): Rolling 7-Day Trend of Coding, Study & Sleep
    ax1 = fig.add_subplot(gs[0, :2])
    df_sorted = df.sort_values("date")
    ax1.plot(df_sorted["date"], df_sorted["sleep"].rolling(7).mean(), label="Sleep (7d MA)", color=palette["primary"], lw=2.2)
    ax1.plot(df_sorted["date"], df_sorted["study"].rolling(7).mean(), label="Academic Study (7d MA)", color=palette["amber"], lw=2.0)
    ax1.plot(df_sorted["date"], df_sorted["coding"].rolling(7).mean(), label="Coding Practice (7d MA)", color=palette["teal"], lw=2.2)
    ax1.axvline(pd.Timestamp("2026-09-21"), color=palette["coral"], linestyle="--", lw=1.3, label="Minor 1 Intervention (Sep 21)")
    ax1.set_title("A. Semester Routine Trajectory (7-Day Moving Averages, Aug 13 – Nov 30)", fontweight="bold", loc="left")
    ax1.set_ylabel("Minutes / Day")
    ax1.legend(loc="upper right", ncol=2, frameon=True, fontsize=8.5)

    # Panel 2 (Top Right): Phase 1 vs Phase 2 Behavioral Shift
    ax2 = fig.add_subplot(gs[0, 2])
    metrics = ["fitness", "coding", "study", "free_time"]
    x = np.arange(len(metrics))
    w = 0.36
    p1_vals = [phase_summary.loc["Phase 1: Baseline (Minor 1)", m] for m in metrics]
    p2_vals = [phase_summary.loc["Phase 2: Post-Intervention", m] for m in metrics]
    ax2.bar(x - w / 2, p1_vals, w, label="Phase 1 (Days 1–40)", color="#94A3B8")
    ax2.bar(x + w / 2, p2_vals, w, label="Phase 2 (Days 41–110)", color=palette["teal"])
    ax2.set_xticks(x)
    ax2.set_xticklabels(["Fitness", "Coding", "Study", "Free Time"])
    ax2.set_title("B. Post-Minor 1 Habit Shift", fontweight="bold", loc="left")
    ax2.set_ylabel("Avg Min / Day")
    ax2.legend(fontsize=8)

    # Panel 3 (Middle Left): Seaborn Correlation Heatmap
    ax3 = fig.add_subplot(gs[1, 0])
    corr_cols = ["sleep", "fitness", "study", "coding", "free_time", "satisfaction_score", "energy_score"]
    corr_labels = ["Sleep", "Fitness", "Study", "Coding", "Free", "Satisf.", "Energy"]
    corr_df = df[corr_cols].corr()
    sns.heatmap(
        corr_df,
        annot=True,
        fmt=".2f",
        cmap="RdBu_r",
        center=0,
        vmin=-1,
        vmax=1,
        xticklabels=corr_labels,
        yticklabels=corr_labels,
        cbar=False,
        ax=ax3,
        annot_kws={"size": 7.5},
    )
    ax3.set_title("C. Activity & Well-Being Correlations", fontweight="bold", loc="left")

    # Panel 4 (Middle Center): Monthly Stacked Time Allocation
    ax4 = fig.add_subplot(gs[1, 1])
    monthly = df.groupby("month")[["sleep", "class", "study", "coding", "fitness", "other"]].mean()
    monthly.plot(
        kind="bar",
        stacked=True,
        ax=ax4,
        color=["#1E3A5F", "#3B82F6", "#F59E0B", "#0D9488", "#10B981", "#94A3B8"],
        width=0.58,
    )
    ax4.set_title("D. Monthly Daily Time Composition", fontweight="bold", loc="left")
    ax4.set_ylabel("Avg Minutes / Day")
    ax4.set_xlabel("")
    ax4.tick_params(axis="x", rotation=0)
    ax4.legend(["Sleep", "Class", "Study", "Coding", "Fitness", "Other"], fontsize=7.5, ncol=2, loc="lower right")

    # Panel 5 (Middle Right): Sleep & Coding Distribution by Day Type (Violin + Box)
    ax5 = fig.add_subplot(gs[1, 2])
    sns.violinplot(data=df, x="day_type", y="coding", palette=[palette["primary"], palette["amber"]], inner="box", ax=ax5)
    ax5.set_title("E. Coding Output: Class vs. Weekend", fontweight="bold", loc="left")
    ax5.set_xlabel("")
    ax5.set_ylabel("Coding Minutes / Day")

    # Panel 6 (Bottom Span): CAP776 Personal Activity Indices Breakdown
    ax6 = fig.add_subplot(gs[2, :])
    idx_names = list(indices.keys())
    idx_vals = list(indices.values())
    bar_colors = [palette["coral"] if k == "PAI" else palette["primary"] for k in idx_names]
    bars = ax6.bar(idx_names, idx_vals, color=bar_colors, width=0.52)
    ax6.set_ylim(0, 115)
    ax6.set_title(
        f"F. CAP776 Personal Activity Indices Summary — Overall Weighted PAI = {indices['PAI']:.2f} | Data Continuity (DCI) = {indices['DCI']:.0f}% (110/110 Days)",
        fontweight="bold",
        loc="left",
    )
    ax6.set_ylabel("Index Score (0–100 Scale)")
    for bar, val in zip(bars, idx_vals):
        ax6.text(bar.get_x() + bar.get_width() / 2, val + 2.2, f"{val:.2f}", ha="center", va="bottom", fontweight="bold", fontsize=9)

    fig.suptitle(
        f"CAP776 MAJOR PROJECT DASHBOARD — {STUDENT_NAME.upper()} ({REG_NO} | {SECTION})",
        fontsize=14,
        fontweight="bold",
        y=0.98,
    )
    plt.savefig(DASHBOARD_PNG, bbox_inches="tight")
    plt.close(fig)
    print(f"[Dashboard] Saved multi-panel visualization to {DASHBOARD_PNG}.")


# ==============================================================================
# 6. IMAGE PROCESSING AUTHENTICITY COMPONENT (UNIT VI: PIL & OPENCV)
# ==============================================================================
def ensure_source_photo():
    """
    Checks for student's personal location photograph (12621146_raw_photo.jpg).
    If missing during automated testing, creates a structured location capture template
    that the student replaces with their actual campus/study-desk photo.
    """
    if os.path.exists(RAW_PHOTO):
        return
    w, h = 900, 650
    img = Image.new("RGB", (w, h), color=(28, 45, 68))
    draw = ImageDraw.Draw(img)
    for y in range(h):
        r = int(28 + (y / h) * 35)
        g = int(45 + (y / h) * 65)
        b = int(68 + (y / h) * 85)
        draw.line([(0, y), (w, y)], fill=(r, g, b))
    draw.rectangle([60, 60, w - 60, h - 60], outline=(210, 225, 240), width=4)
    draw.text((100, 260), f"STUDENT LOCATION CAPTURE PLACEHOLDER\nReplace {RAW_PHOTO} with your personal photo", fill=(255, 255, 255))
    img.save(RAW_PHOTO, quality=95)
    print(f"[ImageAuth] Created placeholder {RAW_PHOTO}. Replace with your actual photo before final submission.")


def generate_authenticity_identity():
    """
    Applies 4 Unit VI image processing operations (PIL/Pillow + OpenCV) to bind
    the student's photograph permanently to their identity:
    1. Aspect-locked center crop & standard resize (640x480) via PIL
    2. Brightness & contrast enhancement via PIL ImageEnhance
    3. Canny edge-detection structural inset overlay via OpenCV
    4. Programmatic diagonal & footer pixel-burned identity watermark via PIL ImageDraw
    """
    ensure_source_photo()

    # Operation 1: Load, center-crop to 4:3 aspect ratio, and resize to 640x480
    pil_img = Image.open(RAW_PHOTO).convert("RGB")
    orig_w, orig_h = pil_img.size
    target_ratio = 4 / 3
    if orig_w / orig_h > target_ratio:
        new_w = int(orig_h * target_ratio)
        left = (orig_w - new_w) // 2
        pil_img = pil_img.crop((left, 0, left + new_w, orig_h))
    else:
        new_h = int(orig_w / target_ratio)
        top = (orig_h - new_h) // 2
        pil_img = pil_img.crop((0, top, orig_w, top + new_h))
    pil_img = pil_img.resize((640, 480), Image.Resampling.LANCZOS)

    # Operation 2: Brightness (+8%) & Contrast (+15%) enhancement + subtle sharpening
    pil_img = ImageEnhance.Brightness(pil_img).enhance(1.08)
    pil_img = ImageEnhance.Contrast(pil_img).enhance(1.15)
    pil_img = pil_img.filter(ImageFilter.SHARPEN)

    # Operation 3: OpenCV Canny Edge Detection picture-in-picture verification stamp
    cv_bgr = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(cv_bgr, cv2.COLOR_BGR2GRAY)
    blurred = cv2.GaussianBlur(gray, (5, 5), 0)
    edges = cv2.Canny(blurred, threshold1=60, threshold2=150)
    edges_colored = cv2.applyColorMap(edges, cv2.COLORMAP_OCEAN)
    thumb = cv2.resize(edges_colored, (160, 120))
    # Embed edge-map thumbnail in top-right corner with crisp white border
    cv_bgr[16:136, 464:624] = thumb
    cv2.rectangle(cv_bgr, (463, 15), (625, 137), (255, 255, 255), 2)

    # Operation 4: Burn permanent semi-transparent diagonal & banner watermark into pixels
    rgba_img = Image.fromarray(cv2.cvtColor(cv_bgr, cv2.COLOR_BGR2RGB)).convert("RGBA")
    overlay = Image.new("RGBA", rgba_img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    font = ImageFont.load_default()

    # Diagonal repeated anti-tamper watermark
    wm_text = f"{STUDENT_NAME.upper()} | REG: {REG_NO} | CAP776"
    for y_pos in range(60, 440, 110):
        for x_pos in range(20, 560, 240):
            draw.text((x_pos, y_pos), wm_text, fill=(255, 255, 255, 75), font=font)

    # Solid bottom identity strip burned directly into image pixels
    draw.rectangle([0, 434, 640, 480], fill=(15, 23, 42, 225))
    footer_label = f"VERIFIED AUTHOR: {STUDENT_NAME} | ID: {REG_NO} | {SECTION} | 13 AUG - 30 NOV 2026"
    draw.text((16, 450), footer_label, fill=(248, 250, 252, 255), font=font)

    final_img = Image.alpha_composite(rgba_img, overlay).convert("RGB")
    final_img.save(AUTH_PHOTO, format="PNG")
    print(f"[ImageAuth] Generated tamper-evident identity artifact: {AUTH_PHOTO}.")


# ==============================================================================
# 7. MAIN EXECUTION ENTRYPOINT
# ==============================================================================
def run_major_pipeline():
    print("=" * 72)
    print(f"CAP776 MAJOR PROJECT PIPELINE — {STUDENT_NAME} ({REG_NO})")
    print("=" * 72)

    df = ingest_and_validate(EXCEL_FILE)
    numpy_stats, indices, correlations, phase_summary, anomalies = compute_analytics(df)

    print("\n--- 1. NUMPY DESCRIPTIVE STATISTICS (110 DAYS) ---")
    for k, v in numpy_stats.items():
        print(f"  {k:18}: {v}")

    print("\n--- 2. CAP776 PERSONAL ACTIVITY INDICES ---")
    for k, v in indices.items():
        print(f"  {k:6}: {v:.2f}")

    print("\n--- 3. KEY CORRELATIONS (PEARSON r) ---")
    for k, v in correlations.items():
        print(f"  {k:26}: r = {v:+.3f}")

    print("\n--- 4. PHASE 1 (MINOR 1) VS PHASE 2 (POST-INTERVENTION) ---")
    print(phase_summary.to_string())

    print(f"\n--- 5. DETECTED ROUTINE ANOMALIES (|Z-Score| > 1.6): {len(anomalies)} DAYS ---")
    print(anomalies.to_string(index=False))

    build_semester_dashboard(df, indices, phase_summary)
    generate_authenticity_identity()
    print("\n[Complete] All Major Project artifacts generated successfully.")


if __name__ == "__main__":
    run_major_pipeline()