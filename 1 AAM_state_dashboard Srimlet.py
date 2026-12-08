import io
import os
import re
import json
import numpy as np
import pandas as pd
import streamlit as st
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Wedge, Polygon
from matplotlib.collections import PatchCollection
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

st.set_page_config(
    page_title="AAM & eSanjeevani State Performance Dashboard",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Custom High-Contrast Styling
st.markdown(
    """
    <style>
        .main-header {
            background-color: #0F172A;
            padding: 14px 20px;
            border-radius: 8px;
            margin-bottom: 12px;
        }
        .main-header h2 {
            color: #FFFFFF;
            margin: 0;
            font-size: 20px;
            font-weight: 700;
        }
        .main-header p {
            color: #94A3B8;
            margin: 4px 0 0 0;
            font-size: 13px;
        }
        .kpi-card {
            background-color: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-radius: 6px;
            padding: 10px 8px;
            text-align: center;
            box-shadow: 0 1px 2px rgba(0,0,0,0.04);
        }
        .kpi-title {
            color: #475569;
            font-size: 12px;
            font-weight: 700;
            margin-bottom: 4px;
        }
        .kpi-val {
            font-size: 22px;
            font-weight: 800;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# Standard UP District Abbreviations & Schematic Fallback Coordinates
UP_DISTRICT_META = {
    "SAHARANPUR": ("SHP", 1.8, 9.2),
    "SHAMLI": ("SML", 1.4, 8.3),
    "MUZAFFARNAGAR": ("MZN", 2.1, 8.3),
    "BIJNOR": ("BIJ", 3.1, 8.1),
    "BAGHPAT": ("BGT", 1.4, 7.5),
    "MEERUT": ("MRT", 2.2, 7.5),
    "AMROHA": ("AMR", 2.9, 7.2),
    "MORADABAD": ("MRD", 3.5, 7.4),
    "RAMPUR": ("RMP", 4.1, 7.2),
    "GHAZIABAD": ("GZA", 1.5, 6.9),
    "HAPUR": ("HAP", 2.2, 6.8),
    "SAMBHAL": ("SMB", 3.1, 6.4),
    "GAUTAM BUDDHA NAGAR": ("GBN", 1.6, 6.3),
    "BULANDSHAHR": ("BLS", 2.3, 6.0),
    "BUDAUN": ("BAD", 3.4, 5.7),
    "BAREILLY": ("BRL", 4.3, 6.4),
    "PILIBHIT": ("PIL", 5.0, 6.6),
    "ALIGARH": ("ALG", 2.3, 5.2),
    "KASGANJ": ("KAS", 3.3, 5.0),
    "SHAHJAHANPUR": ("SHA", 4.6, 5.5),
    "LAKHIMPUR KHERI": ("KRI", 5.7, 5.9),
    "KHERI": ("KRI", 5.7, 5.9),
    "MATHURA": ("MTR", 1.7, 4.6),
    "HATHRAS": ("HRT", 2.4, 4.6),
    "ETAH": ("ETA", 3.1, 4.5),
    "FARRUKHABAD": ("FKB", 4.1, 4.6),
    "HARDOI": ("HRD", 5.0, 4.5),
    "SITAPUR": ("STP", 5.9, 4.8),
    "BAHRAICH": ("BRC", 6.8, 5.1),
    "SHRAWASTI": ("SRW", 7.5, 5.2),
    "SHRAVASTI": ("SRW", 7.5, 5.2),
    "AGRA": ("AGR", 2.1, 3.9),
    "FIROZABAD": ("FER", 2.8, 4.0),
    "MAINPURI": ("MAI", 3.5, 4.0),
    "KANNAUJ": ("KNA", 4.4, 3.9),
    "UNNAO": ("UNN", 5.4, 3.4),
    "LUCKNOW": ("LNO", 5.9, 3.9),
    "BARABANKI": ("BBK", 6.6, 4.0),
    "GONDA": ("GND", 7.3, 4.3),
    "BALRAMPUR": ("BRP", 8.0, 4.9),
    "SIDDHARTHNAGAR": ("SDN", 8.7, 4.5),
    "MAHARAJGANJ": ("MHG", 9.6, 4.4),
    "ETAWAH": ("ETW", 3.4, 3.2),
    "AURAIYA": ("AUR", 4.1, 3.1),
    "KANPUR DEHAT": ("KPD", 4.7, 2.9),
    "KANPUR NAGAR": ("KPN", 5.2, 2.7),
    "RAE BARELI": ("RBL", 6.2, 2.8),
    "RAEBARELI": ("RBL", 6.2, 2.8),
    "AMETHI": ("AMT", 6.9, 2.9),
    "AYODHYA": ("AYD", 7.4, 3.5),
    "FAIZABAD": ("AYD", 7.4, 3.5),
    "BASTI": ("BST", 8.2, 3.8),
    "SANT KABIR NAGAR": ("SKN", 8.8, 3.9),
    "GORAKHPUR": ("GRP", 9.4, 3.6),
    "KUSHINAGAR": ("KSN", 10.2, 3.8),
    "JALAUN": ("JAL", 3.8, 2.1),
    "JHANSI": ("JNS", 3.4, 1.3),
    "LALITPUR": ("LLP", 3.0, 0.3),
    "HAMIRPUR": ("HMP", 4.5, 1.7),
    "MAHOBA": ("MHB", 4.2, 1.0),
    "BANDA": ("BND", 5.3, 1.4),
    "FATEHPUR": ("FTP", 5.9, 2.0),
    "CHITRAKOOT": ("CKT", 5.9, 0.9),
    "KAUSHAMBI": ("KSM", 6.5, 1.5),
    "PRATAPGARH": ("PTG", 7.1, 2.2),
    "SULTANPUR": ("SLN", 7.5, 2.7),
    "AMBEDKAR NAGAR": ("ABN", 8.2, 3.1),
    "AZAMGARH": ("AZG", 8.9, 2.6),
    "MAU": ("MAU", 9.5, 2.6),
    "DEORIA": ("DOR", 10.1, 3.1),
    "BALLIA": ("BAL", 10.4, 2.3),
    "PRAYAGRAJ": ("PRG", 7.1, 1.3),
    "ALLAHABAD": ("PRG", 7.1, 1.3),
    "JAUNPUR": ("JNP", 8.1, 2.0),
    "GHAZIPUR": ("GZP", 9.5, 1.9),
    "BHADOHI": ("BDH", 8.0, 1.3),
    "SANT RAVIDAS NAGAR": ("BDH", 8.0, 1.3),
    "VARANASI": ("VRN", 8.7, 1.4),
    "CHANDAULI": ("CND", 9.3, 1.2),
    "MIRZAPUR": ("MZP", 8.3, 0.7),
    "SONBHADRA": ("SBD", 9.0, -0.2),
}


def norm_dist_name(name: str) -> str:
    s = re.sub(r"[^A-Z0-9 ]", "", str(name).upper()).strip()
    aliases = {
        "ALLAHABAD": "PRAYAGRAJ",
        "FAIZABAD": "AYODHYA",
        "MAHAMAYA NAGAR": "HATHRAS",
        "MAHAMAYANAGAR": "HATHRAS",
        "SANT RAVIDAS NAGAR": "BHADOHI",
        "SANT RAVIDAS NAGAR BHADOHI": "BHADOHI",
        "KHERI": "LAKHIMPUR KHERI",
        "SHRAVASTI": "SHRAWASTI",
        "RAEBARELI": "RAE BARELI",
        "GAUTAM BUDH NAGAR": "GAUTAM BUDDHA NAGAR",
        "SIDDHARTH NAGAR": "SIDDHARTHNAGAR",
        "AMBEDKARNAGAR": "AMBEDKAR NAGAR",
        "KANPUR": "KANPUR NAGAR",
        "BARA BANKI": "BARABANKI",
        "BULANDSHAHAR": "BULANDSHAHR",
        "JYOTIBA PHULE NAGAR": "AMROHA",
        "KASHIRAM NAGAR": "KASGANJ",
        "CHHATRAPATI SHAHUJI MAHARAJ NAGAR": "AMETHI",
    }
    return aliases.get(s, s)


def score_to_bucket_color(val: float) -> str:
    if pd.isna(val):
        return "#CBD5E1"
    if val < 25.0:
        return "#EF4444"   # Red (0-25%)
    elif val < 50.0:
        return "#F59E0B"   # Orange (25-50%)
    elif val < 75.0:
        return "#FACC15"   # Yellow (50-75%)
    else:
        return "#16A34A"   # Green (75-100%)


@st.cache_data(show_spinner=False)
def decode_topojson_bytes(raw_bytes: bytes):
    data = json.loads(raw_bytes.decode("utf-8"))
    features_out = []
    all_x, all_y = [], []

    ftype = data.get("type", "")
    if ftype == "Topology":
        raw_arcs = data.get("arcs", [])
        transform = data.get("transform", {})
        scale = transform.get("scale", [1.0, 1.0])
        translate = transform.get("translate", [0.0, 0.0])

        decoded_arcs = []
        for arc in raw_arcs:
            pts = []
            x_acc, y_acc = 0, 0
            for dx, dy in arc:
                x_acc += dx
                y_acc += dy
                pts.append((x_acc * scale[0] + translate[0], y_acc * scale[1] + translate[1]))
            decoded_arcs.append(pts)

        def _stitch_arc_indices(arc_indices):
            ring_pts = []
            for idx in arc_indices:
                seg = list(reversed(decoded_arcs[~idx])) if idx < 0 else decoded_arcs[idx]
                if ring_pts and seg and ring_pts[-1] == seg[0]:
                    ring_pts.extend(seg[1:])
                else:
                    ring_pts.extend(seg)
            return np.array(ring_pts, dtype=float)

        for _, obj_val in data.get("objects", {}).items():
            geoms = obj_val.get("geometries", []) if obj_val.get("type") == "GeometryCollection" else [obj_val]
            for g in geoms:
                props = g.get("properties", {})
                dist_name = (
                    props.get("district")
                    or props.get("DISTRICT")
                    or props.get("dtname")
                    or props.get("NAME_2")
                    or props.get("name")
                    or "Unknown"
                )
                gtype = g.get("type", "")
                arcs_field = g.get("arcs", [])
                rings = []
                if gtype == "Polygon":
                    for ring_arcs in arcs_field:
                        arr = _stitch_arc_indices(ring_arcs)
                        if len(arr) >= 3:
                            rings.append(arr)
                elif gtype == "MultiPolygon":
                    for poly_arcs in arcs_field:
                        for ring_arcs in poly_arcs:
                            arr = _stitch_arc_indices(ring_arcs)
                            if len(arr) >= 3:
                                rings.append(arr)
                if rings:
                    largest_ring = max(rings, key=lambda r: len(r))
                    cx, cy = float(largest_ring[:, 0].mean()), float(largest_ring[:, 1].mean())
                    for r in rings:
                        all_x.extend(r[:, 0].tolist())
                        all_y.extend(r[:, 1].tolist())
                    features_out.append({
                        "name": str(dist_name).strip(),
                        "norm": norm_dist_name(dist_name),
                        "rings": rings,
                        "label_xy": (cx, cy),
                    })

    elif ftype == "FeatureCollection":
        for feat in data.get("features", []):
            props = feat.get("properties", {})
            dist_name = (
                props.get("district")
                or props.get("DISTRICT")
                or props.get("dtname")
                or props.get("NAME_2")
                or props.get("name")
                or "Unknown"
            )
            geom = feat.get("geometry", {})
            gtype = geom.get("type", "")
            coords = geom.get("coordinates", [])
            rings = []
            if gtype == "Polygon":
                for ring in coords:
                    arr = np.array(ring, dtype=float)
                    if len(arr) >= 3:
                        rings.append(arr[:, :2])
            elif gtype == "MultiPolygon":
                for poly in coords:
                    for ring in poly:
                        arr = np.array(ring, dtype=float)
                        if len(arr) >= 3:
                            rings.append(arr[:, :2])
            if rings:
                largest_ring = max(rings, key=lambda r: len(r))
                cx, cy = float(largest_ring[:, 0].mean()), float(largest_ring[:, 1].mean())
                for r in rings:
                    all_x.extend(r[:, 0].tolist())
                    all_y.extend(r[:, 1].tolist())
                features_out.append({
                    "name": str(dist_name).strip(),
                    "norm": norm_dist_name(dist_name),
                    "rings": rings,
                    "label_xy": (cx, cy),
                })

    if not features_out:
        return [], None
    return features_out, (min(all_x), max(all_x), min(all_y), max(all_y))


def auto_detect_previous_month_sheet(xl: pd.ExcelFile) -> str:
    for name in xl.sheet_names:
        if name.strip().lower() == "previous month":
            return name
    for name in xl.sheet_names:
        if "previous" in name.lower() or "prev" in name.lower():
            return name
    for name in xl.sheet_names:
        sample = pd.read_excel(xl, sheet_name=name, nrows=5, header=None).astype(str)
        joined = " ".join(sample.values.flatten()).lower()
        if "monthly reports" in joined and "jas meeting" in joined:
            return name
    return xl.sheet_names[0]


def find_header_row(xl: pd.ExcelFile, sheet_name: str) -> int:
    preview = pd.read_excel(xl, sheet_name=sheet_name, nrows=10, header=None)
    for idx, row in preview.iterrows():
        row_str = " ".join(row.dropna().astype(str)).lower()
        if "district" in row_str and ("facility" in row_str or "hfi" in row_str):
            return int(idx)
    return 1


def resolve_col(columns, candidates):
    norm_map = {re.sub(r"[^a-z0-9]", "", c.lower()): c for c in columns}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        for k, orig in norm_map.items():
            if key in k:
                return orig
    return None


@st.cache_data(show_spinner=False)
def load_excel_bytes(file_bytes: bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet = auto_detect_previous_month_sheet(xl)
    header_row = find_header_row(xl, sheet)

    raw_top = pd.read_excel(xl, sheet_name=sheet, nrows=1, header=None)
    top_text = str(raw_top.iloc[0, 0]) if not raw_top.empty else sheet
    report_period = top_text if "Reporting" in top_text else sheet

    df = pd.read_excel(xl, sheet_name=sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    col_div = resolve_col(df.columns, ["Division Name", "Division"])
    col_dist = resolve_col(df.columns, ["District_Name", "District Name", "District"])
    col_block = resolve_col(df.columns, ["Block_Name", "Block Name", "Block"])
    col_fac_type = resolve_col(df.columns, ["Facility_Type", "Facility Type"])
    col_fac_name = resolve_col(
        df.columns,
        ["Facility_Name", "Facility Name", "HFI_Name", "HFI Name", "Health Facility", "Facility", "HFI"],
    )
    col_monthly = resolve_col(df.columns, ["Monthly Reports"])
    col_jas = resolve_col(df.columns, ["JAS Meeting"])
    col_esanj = resolve_col(df.columns, ["eSanjeevani"])
    col_daily = resolve_col(df.columns, ["Daily Repots", "Daily Reports"])
    col_well = resolve_col(df.columns, ["Wellness"])
    col_foot = resolve_col(df.columns, ["Footfall"])

    required = [col_dist, col_monthly, col_jas, col_esanj, col_daily, col_well, col_foot]
    if any(c is None for c in required):
        raise ValueError("Missing one or more required indicator columns in detected sheet.")

    df = df.dropna(subset=[col_dist]).copy()
    df[col_dist] = df[col_dist].astype(str).str.strip()
    df = df[df[col_dist] != ""]

    if col_div:
        df[col_div] = df[col_div].fillna("Unknown").astype(str).str.strip()
    else:
        df["Division"] = "State"
        col_div = "Division"

    if col_block:
        df[col_block] = df[col_block].fillna("Unknown").astype(str).str.strip()
    else:
        df["Block"] = "All Blocks"
        col_block = "Block"

    if col_fac_type:
        df[col_fac_type] = df[col_fac_type].fillna("Other").astype(str).str.strip()
    else:
        df["Facility_Type"] = "Facility"
        col_fac_type = "Facility_Type"

    if col_fac_name and col_fac_name != col_fac_type:
        raw_fname = df[col_fac_name].fillna("Unknown Facility").astype(str).str.strip()
    else:
        raw_fname = pd.Series([f"Facility_{i+1}" for i in range(len(df))], index=df.index)

    df["_raw_fac_name"] = raw_fname
    df["_facility_display"] = raw_fname + " (" + df[col_fac_type] + " - " + df[col_block] + ")"
    col_fac_disp = "_facility_display"

    for col in [col_monthly, col_jas, col_esanj, col_daily, col_well, col_foot]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["_monthly_active"] = (df[col_monthly] >= 1).astype(int)
    df["_jas_active"] = (df[col_jas] >= 1).astype(int)
    df["_esanj_active"] = (df[col_esanj] >= 120).astype(int)
    df["_daily_active"] = (df[col_daily] >= 20).astype(int)
    df["_wellness_active"] = (df[col_well] >= 10).astype(int)

    cols_meta = {
        "div": col_div,
        "dist": col_dist,
        "block": col_block,
        "fac_type": col_fac_type,
        "fac_disp": col_fac_disp,
        "monthly": col_monthly,
        "jas": col_jas,
        "esanj": col_esanj,
        "daily": col_daily,
        "well": col_well,
        "foot": col_foot,
    }
    return df, sheet, report_period, cols_meta


def fig_to_png_bytes(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=240, bbox_inches="tight", facecolor=fig.get_facecolor())
    buf.seek(0)
    return buf.getvalue()


# -----------------------------------------------------------------------------
# CHART BUILDERS (Identical Visual Design to Desktop App)
# -----------------------------------------------------------------------------
def build_overview_figure(df, cols, state_metrics, scope_title, report_period, sel_fac, sel_fac_name, sel_div, sel_dist, sel_block, df_top10, df_bot10, tb_entity_title, tb_col_header):
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    plt.rcParams["axes.edgecolor"] = "#CBD5E1"
    plt.rcParams["axes.linewidth"] = 0.8

    fig = plt.figure(figsize=(15.2, 7.6), dpi=130)
    fig.patch.set_facecolor("#FFFFFF")
    fig.suptitle(
        f"Health Analytics ({scope_title}) — {report_period} | Facilities: {state_metrics['total_facilities']:,}",
        fontsize=11.5,
        fontweight="bold",
        color="#0F172A",
        y=0.975,
    )

    gs = fig.add_gridspec(
        2, 3,
        width_ratios=[1.15, 1.15, 0.95],
        left=0.045, right=0.985, top=0.91, bottom=0.08,
        wspace=0.22, hspace=0.34,
    )

    ax_fac_bar = fig.add_subplot(gs[0, 0])
    ax_col = fig.add_subplot(gs[0, 1])
    ax_bar = fig.add_subplot(gs[1, 0])
    ax_line = fig.add_subplot(gs[1, 1])
    ax_top_tbl = fig.add_subplot(gs[0, 2])
    ax_bot_tbl = fig.add_subplot(gs[1, 2])

    # 1. Bar Chart
    if sel_fac_name != "All Facilities":
        raw_metrics = ["Daily", "Wellness", "eSanjeevani", "Footfall"]
        raw_vals = [
            float(df[cols["daily"]].iloc[0]),
            float(df[cols["well"]].iloc[0]),
            float(df[cols["esanj"]].iloc[0]),
            float(df[cols["foot"]].iloc[0]),
        ]
        fbars = ax_fac_bar.bar(raw_metrics, raw_vals, color=["#D97706", "#DB2777", "#059669", "#0284C7"], width=0.48)
        max_fval = max(raw_vals) if max(raw_vals) > 0 else 10
        ax_fac_bar.set_ylim(0, max_fval * 1.22)
        ax_fac_bar.set_ylabel("Reported Count", fontsize=8)
        ax_fac_bar.set_title("1. Selected Facility Activity Counts", fontsize=9.5, fontweight="bold", color="#1E293B")
        ax_fac_bar.grid(axis="y", linestyle="--", alpha=0.4)
        for bar in fbars:
            h = bar.get_height()
            ax_fac_bar.text(bar.get_x() + bar.get_width() / 2, h + max_fval * 0.02, f"{h:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    else:
        if sel_fac == "All Facility Types":
            fac_series = df[cols["fac_type"]].value_counts()
            fac_title = "1. Number of Facilities by Facility Type"
            fac_xlabel = "Facility Type"
        else:
            fac_series = df[cols["dist"]].value_counts().head(8)
            fac_title = f"1. Number of Facilities ({sel_fac}) - Top Districts"
            fac_xlabel = "District"

        colors_fac = ["#2563EB", "#059669", "#D97706", "#7C3AED", "#DB2777", "#0D9488", "#0284C7", "#64748B"]
        fbars = ax_fac_bar.bar(fac_series.index, fac_series.values, color=colors_fac[: len(fac_series)], width=0.50)
        max_fval = fac_series.values.max() if len(fac_series) > 0 else 10
        ax_fac_bar.set_ylim(0, max_fval * 1.22)
        ax_fac_bar.set_ylabel("Facilities", fontsize=8)
        ax_fac_bar.set_xlabel(fac_xlabel, fontsize=8)
        ax_fac_bar.set_title(fac_title, fontsize=9.5, fontweight="bold", color="#1E293B")
        ax_fac_bar.grid(axis="y", linestyle="--", alpha=0.4)
        ax_fac_bar.tick_params(axis="x", labelsize=7.5, rotation=15 if len(fac_series) > 5 else 0)
        total_f_count = fac_series.values.sum()
        for bar in fbars:
            h = int(bar.get_height())
            pct_share = (h / total_f_count * 100) if total_f_count > 0 else 0
            ax_fac_bar.text(bar.get_x() + bar.get_width() / 2, h + max_fval * 0.02, f"{h:,}\n({pct_share:.1f}%)", ha="center", va="bottom", fontsize=7.5, fontweight="bold")

    # 2. Column Chart
    ind_names = ["Monthly\n(>=1)", "JAS\n(>=1)", "eSanj\n(>=120)", "Daily\n(>=20)", "Wellness\n(>=10)"]
    ind_vals = [
        state_metrics["monthly_pct"],
        state_metrics["jas_pct"],
        state_metrics["esanjeevani_pct"],
        state_metrics["daily_pct"],
        state_metrics["wellness_pct"],
    ]
    col_palette = ["#2563EB", "#7C3AED", "#059669", "#D97706", "#DB2777"]
    bars = ax_col.bar(ind_names, ind_vals, color=col_palette, width=0.48)
    ax_col.set_ylim(0, 114)
    ax_col.set_ylabel("Target %", fontsize=8, fontweight="bold")
    ax_col.set_title("2. Indicator Target Performance % (Column Chart)", fontsize=9.5, fontweight="bold", color="#1E293B")
    ax_col.grid(axis="y", linestyle="--", alpha=0.4)
    ax_col.tick_params(axis="x", labelsize=8.5)
    for lbl in ax_col.get_xticklabels():
        lbl.set_fontweight("bold")
    for bar in bars:
        h = bar.get_height()
        ax_col.text(bar.get_x() + bar.get_width() / 2, h + 2.0, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold")

    # 3. Horizontal Bar Chart
    if sel_block != "All Blocks" or sel_fac_name != "All Facilities":
        bar_col = cols["fac_disp"]
        bar_title = f"3. Facility-Wise Overall % in {sel_block if sel_block != 'All Blocks' else sel_dist}"
    elif sel_dist != "All Districts":
        bar_col = cols["block"]
        bar_title = f"3. Block-Wise Overall % in {sel_dist}"
    elif sel_div != "All Divisions":
        bar_col = cols["dist"]
        bar_title = f"3. District-Wise Overall % in {sel_div}"
    else:
        bar_col = cols["dist"]
        bar_title = "3. Top 10 Districts Overall %"

    bar_df = df.groupby(bar_col, as_index=False)[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean()
    bar_df["Score"] = bar_df.iloc[:, 1:].mean(axis=1) * 100
    bar_df = bar_df.sort_values("Score", ascending=False).head(10).iloc[::-1]
    y_pos = np.arange(len(bar_df))
    hbars = ax_bar.barh(y_pos, bar_df["Score"], color="#0284C7", height=0.58)
    ax_bar.set_yticks(y_pos)
    ax_bar.set_yticklabels([str(lbl)[:22] for lbl in bar_df[bar_col]], fontsize=7.5, fontweight="bold")
    ax_bar.set_xlim(0, 115)
    ax_bar.set_xlabel("Average Target %", fontsize=8)
    ax_bar.set_title(bar_title, fontsize=9.5, fontweight="bold", color="#1E293B")
    ax_bar.grid(axis="x", linestyle="--", alpha=0.4)
    for bar in hbars:
        w = bar.get_width()
        ax_bar.text(w + 1.2, bar.get_y() + bar.get_height() / 2, f"{w:.1f}%", va="center", ha="left", fontsize=7.5, fontweight="bold")

    # 4. Line Chart
    if sel_block != "All Blocks" or sel_fac_name != "All Facilities":
        line_col = cols["fac_disp"]
        line_title = "4. Facility Indicator Comparison"
    elif sel_fac == "All Facility Types" and (sel_div != "All Divisions" or sel_dist != "All Districts"):
        line_col = cols["fac_type"]
        line_title = "4. Facility Type Indicator Comparison"
    elif sel_div == "All Divisions":
        line_col = cols["div"]
        line_title = "4. Top 10 Divisions Indicator Trend"
    else:
        line_col = cols["block"] if sel_dist != "All Districts" else cols["dist"]
        line_title = f"4. {line_col} Indicator Trend"

    line_df = df.groupby(line_col, as_index=False)[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean()
    for c in ["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]:
        line_df[c] = line_df[c] * 100
    line_df = line_df.sort_values("_monthly_active", ascending=False).head(10)
    x_idx = np.arange(len(line_df))
    ax_line.plot(x_idx, line_df["_monthly_active"], marker="o", linewidth=2.0, markersize=4.5, label="Monthly", color="#2563EB")
    ax_line.plot(x_idx, line_df["_jas_active"], marker="s", linewidth=2.0, markersize=4.5, label="JAS", color="#7C3AED")
    ax_line.plot(x_idx, line_df["_esanj_active"], marker="^", linewidth=2.0, markersize=4.5, label="eSanj", color="#059669")
    ax_line.plot(x_idx, line_df["_daily_active"], marker="d", linewidth=2.0, markersize=4.5, label="Daily", color="#D97706")
    ax_line.plot(x_idx, line_df["_wellness_active"], marker="v", linewidth=2.0, markersize=4.5, label="Wellness", color="#DB2777")
    ax_line.set_xticks(x_idx)
    ax_line.set_xticklabels([str(lbl)[:15] for lbl in line_df[line_col]], rotation=24, ha="right", fontsize=7.5, fontweight="bold")
    ax_line.set_ylim(-14, 114)
    ax_line.set_ylabel("Target %", fontsize=8)
    ax_line.set_title(line_title, fontsize=9.5, fontweight="bold", color="#1E293B")
    ax_line.grid(True, linestyle="--", alpha=0.4)
    ax_line.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, 0.005),
        ncol=5,
        columnspacing=0.8,
        handletextpad=0.35,
        handlelength=1.5,
        borderpad=0.35,
        frameon=True,
        prop={"weight": "bold", "size": 8.2},
    )

    # 5 & 6. Top-10 & Bottom-10 Tables
    def _draw_side_table(ax_t, title_txt, hdr_bg, row_bg, txt_fg, df_sub):
        ax_t.axis("off")
        ax_t.set_title(title_txt, fontsize=9.5, fontweight="bold", color=hdr_bg, pad=6)
        if df_sub is None or df_sub.empty:
            ax_t.text(0.5, 0.5, "No Data", ha="center", va="center", fontsize=9)
            return
        cell_rows = [[int(r["Rank"]), str(r[tb_col_header])[:28], f"{r['Score']:.2f}%"] for _, r in df_sub.iterrows()]
        tbl = ax_t.table(
            cellText=cell_rows,
            colLabels=["#", tb_col_header, "Score %"],
            colWidths=[0.12, 0.66, 0.22],
            loc="upper center",
            bbox=[0.0, 0.0, 1.0, 0.98],
        )
        tbl.auto_set_font_size(False)
        tbl.set_fontsize(7.8)
        for (r_i, c_i), cell in tbl.get_celld().items():
            cell.set_edgecolor("#CBD5E1")
            cell.set_linewidth(0.6)
            if r_i == 0:
                cell.set_facecolor(hdr_bg)
                cell.get_text().set_color("#FFFFFF")
                cell.get_text().set_weight("bold")
            else:
                cell.set_facecolor(row_bg)
                cell.get_text().set_color(txt_fg)
                cell.get_text().set_weight("bold")
                if c_i == 1:
                    cell.get_text().set_ha("left")

    _draw_side_table(ax_top_tbl, f"TOP-10 {tb_entity_title} (SCORE %)", "#059669", "#ECFDF5", "#065F46", df_top10)
    _draw_side_table(ax_bot_tbl, f"BOTTOM-10 {tb_entity_title} (SCORE %)", "#DC2626", "#FEF2F2", "#991B1B", df_bot10)
    return fig


def _draw_powerbi_bar_card(ax, title, categories, values, bar_color, kpi_text, kpi_color="#111827", kpi_fontsize=14.5):
    ax.set_facecolor("#EAEAEA")
    ax.set_aspect("auto")
    ax.set_xticks([])
    ax.set_yticks([])

    if len(categories) == 0:
        ax.text(0.5, 0.45, "No Data", transform=ax.transAxes, ha="center", va="center", color="#DC2626", fontweight="bold")
        ax.text(0.5, 0.92, title, transform=ax.transAxes, ha="center", va="center", fontsize=11, fontweight="bold", color="#111827")
        return

    x_pos = np.arange(len(categories))
    max_v = max(values) if max(values) > 0 else 10.0
    ax.set_xlim(-0.58, len(categories) - 0.42)
    ax.set_ylim(-max_v * 0.16, max_v * 1.38)

    ax.axhline(0, color="#CBD5E1", linewidth=1.0, zorder=1)
    bars = ax.bar(x_pos, values, color=bar_color, width=0.50, zorder=2)

    for x, bar, cat, val in zip(x_pos, bars, categories, values):
        h = bar.get_height()
        ax.text(x, h + max_v * 0.03, f"{int(round(val)):,}", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#111827", zorder=4)
        ax.text(x, -max_v * 0.04, str(cat), ha="center", va="top", fontsize=8.6, fontweight="bold", color="#111827", zorder=4)

    ax.text(0.5, 0.92, title, transform=ax.transAxes, ha="center", va="center", fontsize=11, fontweight="bold", color="#111827", zorder=5)
    ax.text(
        0.79, 0.69, kpi_text, transform=ax.transAxes, ha="center", va="center",
        fontsize=kpi_fontsize, fontweight="bold", color=kpi_color,
        bbox=dict(boxstyle="square,pad=0.48", facecolor="#FFFFFF", edgecolor="#CBD5E1", linewidth=1.2), zorder=5,
    )


def _draw_powerbi_donut(ax, title, labels, values, colors, center_text=None, startangle=90, donut_radius=0.72):
    ax.set_facecolor("#EAEAEA")
    ax.set_aspect("auto")
    ax.set_xlim(-2.05, 2.05)
    ax.set_ylim(-1.12, 1.24)
    ax.set_xticks([])
    ax.set_yticks([])

    ax.add_patch(Rectangle((0, 0), 1, 1, transform=ax.transAxes, facecolor="#EAEAEA", edgecolor="none", zorder=0))
    ax.text(0.5, 0.935, title, transform=ax.transAxes, ha="center", va="center", fontsize=11, fontweight="bold", color="#111827", zorder=5)

    legend_handles = [plt.Line2D([0], [0], marker="o", color="w", label=lbl, markerfacecolor=col, markersize=7.5) for lbl, col in zip(labels, colors)]
    ax.legend(handles=legend_handles, loc="upper center", bbox_to_anchor=(0.5, 0.895), ncol=len(labels), frameon=False, handletextpad=0.25, columnspacing=0.65, prop={"weight": "bold", "size": 7.8})

    total = sum(values)
    if total <= 0:
        ax.text(0.5, 0.42, "No Data", transform=ax.transAxes, ha="center", va="center", fontsize=11, color="#DC2626", fontweight="bold")
        return

    nz_vals = [v for v in values if v > 0]
    nz_cols = [c for v, c in zip(values, colors) if v > 0]
    cy = -0.18
    wedges, _ = ax.pie(nz_vals, startangle=startangle, colors=nz_cols, radius=donut_radius, center=(0, cy), wedgeprops=dict(width=donut_radius * 0.46, edgecolor="#EAEAEA", linewidth=1.2))
    ax.set_aspect("auto")
    ax.set_xlim(-2.05, 2.05)
    ax.set_ylim(-1.12, 1.24)

    occupied_y_left, occupied_y_right = [], []
    for w, val in zip(wedges, nz_vals):
        pct = (val / total) * 100.0
        if pct < 0.4:
            continue
        ang = (w.theta2 + w.theta1) / 2.0
        rad = np.deg2rad(ang)
        x, y = np.cos(rad) * donut_radius, np.sin(rad) * donut_radius + cy
        side = 1 if np.cos(rad) >= 0 else -1
        x_elbow = np.cos(rad) * (donut_radius + 0.13)
        y_elbow = max(-0.96, min(0.56, np.sin(rad) * (donut_radius + 0.13) + cy))

        occ_list = occupied_y_right if side == 1 else occupied_y_left
        for prev_y in sorted(occ_list, reverse=(y_elbow < 0)):
            if abs(y_elbow - prev_y) < 0.21:
                y_elbow = prev_y - 0.22 if y_elbow <= prev_y else prev_y + 0.22
        occ_list.append(y_elbow)

        x_text = side * (donut_radius + 0.30)
        ha = "left" if side == 1 else "right"
        ax.plot([x, x_elbow, x_text - side * 0.04], [y, y_elbow, y_elbow], color="#737373", linewidth=0.95, zorder=4)
        ax.text(x_text, y_elbow, f"{val} ({pct:.0f}%)", ha=ha, va="center", fontsize=8.6, fontweight="bold", color="#111827", zorder=5)

    if center_text:
        ax.text(0, cy, center_text, ha="center", va="center", fontsize=8.3, fontweight="bold", color="#111827", zorder=5)


def build_page2_figure(df, cols, ff_mode, sel_fac_name):
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    total_n = len(df)
    fig = plt.figure(figsize=(14.4, 8.2), dpi=130)
    fig.patch.set_facecolor("#6E939E")
    gs = fig.add_gridspec(6, 3, width_ratios=[1.05, 1.0, 1.12], left=0.01, right=0.99, top=0.985, bottom=0.025, wspace=0.025, hspace=0.14)

    ax_ops = fig.add_subplot(gs[0:3, 0])
    ax_ff = fig.add_subplot(gs[3:6, 0])
    ax_mon = fig.add_subplot(gs[0:3, 1])
    ax_jas = fig.add_subplot(gs[3:6, 1])
    ax_day = fig.add_subplot(gs[0:2, 2])
    ax_wel = fig.add_subplot(gs[2:4, 2])
    ax_shc = fig.add_subplot(gs[4:6, 2])

    fac_counts = df[cols["fac_type"]].value_counts()
    _draw_powerbi_bar_card(ax_ops, "Number of Operational Facilities", fac_counts.index.tolist(), fac_counts.values.tolist(), "#0D4F63", f"{total_n:,}", "#111827", 15.5)

    if ff_mode == "Active Facilities (>0)":
        df_ff_src = df[df[cols["foot"]] > 0]
        ff_title = "Average Footfall by Facility Type (Active >0)"
    else:
        df_ff_src = df
        ff_title = "Average Footfall by Facility Type"

    if df_ff_src.empty:
        _draw_powerbi_bar_card(ax_ff, ff_title, [], [], "#0F766E", "Avg\n0", "#0F766E", 13.0)
    else:
        ff_grp = df_ff_src.groupby(cols["fac_type"], as_index=False)[cols["foot"]].mean().sort_values(cols["foot"], ascending=False)
        overall_avg_ff = int(round(df_ff_src[cols["foot"]].mean()))
        _draw_powerbi_bar_card(ax_ff, ff_title, ff_grp[cols["fac_type"]].tolist(), ff_grp[cols["foot"]].round(0).tolist(), "#0F766E", f"Avg\n{overall_avg_ff:,}", "#0F766E", 13.0)

    m_rep = int((df[cols["monthly"]] >= 1).sum())
    _draw_powerbi_donut(ax_mon, "Monthly Reports Status (>=1)", ["SDR Report", "SDR_Pending"], [m_rep, total_n - m_rep], ["#16A34A", "#EF4444"], startangle=20, donut_radius=0.80)

    j_rep = int((df[cols["jas"]] >= 1).sum())
    _draw_powerbi_donut(ax_jas, "JAS Meeting Status (>=1)", ["JAS_Meeting", "JAS_Pending"], [j_rep, total_n - j_rep], ["#16A34A", "#EF4444"], startangle=45, donut_radius=0.80)

    s_daily = df[cols["daily"]]
    _draw_powerbi_donut(
        ax_day, "Daily Reports (Target >=20)", ["Daily 1 - 9", "Daily 10 - 19", "Daily >=20", "Daily_Pending"],
        [int(((s_daily >= 1) & (s_daily <= 9)).sum()), int(((s_daily >= 10) & (s_daily <= 19)).sum()), int((s_daily >= 20).sum()), int((s_daily <= 0).sum())],
        ["#FACC15", "#4ADE80", "#16A34A", "#EF4444"], startangle=35, donut_radius=0.68,
    )

    s_well = df[cols["well"]]
    _draw_powerbi_donut(
        ax_wel, "Wellness Session Reports (Target >=10)", ["Wellness 1-4", "Wellness 5-9", "Wellness >=10", "Wellness Nill"],
        [int(((s_well >= 1) & (s_well < 5)).sum()), int(((s_well >= 5) & (s_well <= 9)).sum()), int((s_well >= 10).sum()), int((s_well <= 0).sum())],
        ["#FACC15", "#4ADE80", "#16A34A", "#EF4444"], startangle=10, donut_radius=0.68,
    )

    shc_mask = df[cols["fac_type"]].str.upper().str.contains("SHC") & ~df[cols["fac_type"]].str.upper().str.contains("USHC")
    if sel_fac_name == "All Facilities" and shc_mask.any():
        df_shc = df[shc_mask]
        card6_title, center_lbl = "SHC Tele-consultation Reports (Target >=120)", "Reported\nSHC"
    else:
        df_shc = df
        card6_title, center_lbl = "Tele-consultation (eOPD) Reports (Target >=120)", "Reported\neOPD"

    s_eopd = df_shc[cols["esanj"]]
    e_1_49 = int(((s_eopd >= 1) & (s_eopd <= 49)).sum())
    e_50_119 = int(((s_eopd >= 50) & (s_eopd <= 119)).sum())
    e_120_plus = int((s_eopd >= 120).sum())
    e_nill = int((s_eopd <= 0).sum())
    _draw_powerbi_donut(
        ax_shc, card6_title, ["eOPD 1-49", "eOPD 50-119", "eOPD >=120", "eOPD Nill"],
        [e_1_49, e_50_119, e_120_plus, e_nill], ["#FACC15", "#4ADE80", "#16A34A", "#EF4444"],
        center_text=f"{center_lbl}\n{e_1_49 + e_50_119 + e_120_plus}", startangle=20, donut_radius=0.68,
    )

    for ax in [ax_ops, ax_ff, ax_mon, ax_jas, ax_day, ax_wel, ax_shc]:
        for spine in ax.spines.values():
            spine.set_visible(True)
            spine.set_edgecolor("#4B6E78")
            spine.set_linewidth(2.0)

    return fig


def build_map_figure(df, cols, ind_name, report_period, map_features, map_bounds):
    ind_col_map = {
        "% Daily Report >=20": "_daily_active",
        "% JAS Meeting": "_jas_active",
        "% Monthly Report": "_monthly_active",
        "% Teleconsultation...": "_esanj_active",
        "% Wellness Sessions >=10": "_wellness_active",
    }
    active_col = ind_col_map.get(ind_name, "_daily_active")
    overall_pct = float(df[active_col].mean() * 100.0)

    dist_df = df.groupby(cols["dist"], as_index=False)[active_col].mean().rename(columns={cols["dist"]: "District", active_col: "Score"})
    dist_df["Score"] = dist_df["Score"] * 100.0
    dist_df["NormDist"] = dist_df["District"].apply(norm_dist_name)
    dist_df = dist_df.sort_values(["Score", "District"], ascending=[False, True]).reset_index(drop=True)
    score_lookup = dict(zip(dist_df["NormDist"], dist_df["Score"]))

    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    fig = plt.figure(figsize=(12.8, 7.6), dpi=130)
    fig.patch.set_facecolor("#6E939E")

    fig.text(0.37, 0.955, f"AAM Reporting Dashboard: {report_period}", ha="center", va="center", fontsize=17, fontweight="bold", color="#111827")

    gs = fig.add_gridspec(2, 2, width_ratios=[2.12, 0.72], height_ratios=[0.62, 1.55], left=0.015, right=0.985, top=0.915, bottom=0.03, wspace=0.04, hspace=0.06)
    ax_map = fig.add_subplot(gs[:, 0])
    ax_gauge = fig.add_subplot(gs[0, 1])
    ax_lists = fig.add_subplot(gs[1, 1])

    ax_map.set_facecolor("#6E939E")
    ax_map.axis("off")
    ax_map.text(0.50, 0.96, ind_name, transform=ax_map.transAxes, ha="center", va="center", fontsize=14, fontweight="bold", color="#FFFFFF")

    if map_features and map_bounds:
        patches, facecolors = [], []
        for feat in map_features:
            col = score_to_bucket_color(score_lookup.get(feat["norm"], np.nan))
            for ring in feat["rings"]:
                patches.append(Polygon(ring, closed=True))
                facecolors.append(col)
        ax_map.add_collection(PatchCollection(patches, facecolor=facecolors, edgecolor="#1E293B", linewidth=0.65, zorder=2))
        for feat in map_features:
            lx, ly = feat["label_xy"]
            abbr = UP_DISTRICT_META[feat["norm"]][0] if feat["norm"] in UP_DISTRICT_META else feat["name"][:3].upper()
            ax_map.text(lx, ly, abbr, ha="center", va="center", fontsize=6.3, fontweight="bold", color="#111827", zorder=4)

        min_x, max_x, min_y, max_y = map_bounds
        pad_x, pad_y = (max_x - min_x) * 0.03, (max_y - min_y) * 0.04
        ax_map.set_xlim(min_x - pad_x, max_x + pad_x)
        ax_map.set_ylim(min_y - pad_y, max_y + pad_y * 1.5)
        ax_map.set_aspect("equal")
    else:
        seen_codes = set()
        for norm_d, (code, x, y) in UP_DISTRICT_META.items():
            if code in seen_codes:
                continue
            seen_codes.add(code)
            fill_col = score_to_bucket_color(score_lookup.get(norm_d, np.nan))
            hex_pts = [(x - 0.34, y), (x - 0.17, y + 0.30), (x + 0.17, y + 0.30), (x + 0.34, y), (x + 0.17, y - 0.30), (x - 0.17, y - 0.30)]
            ax_map.add_patch(Polygon(hex_pts, closed=True, facecolor=fill_col, edgecolor="#334155", linewidth=0.85, zorder=2))
            ax_map.text(x, y, code, ha="center", va="center", fontsize=6.8, fontweight="bold", color="#111827", zorder=3)
        ax_map.set_xlim(0.7, 11.1)
        ax_map.set_ylim(-0.9, 10.2)
        ax_map.set_aspect("equal")

    # Semi-Circle Gauge
    ax_gauge.set_facecolor("#6E939E")
    ax_gauge.set_aspect("equal")
    ax_gauge.set_xlim(-1.25, 1.25)
    ax_gauge.set_ylim(-0.28, 1.22)
    ax_gauge.axis("off")
    pct_clamped = max(0.0, min(100.0, overall_pct))
    ax_gauge.add_patch(Wedge((0, 0), 1.0, 0, 180, width=0.34, facecolor="#F1F5F9", edgecolor="none", zorder=1))
    if pct_clamped > 0:
        ax_gauge.add_patch(Wedge((0, 0), 1.0, 180.0 - (pct_clamped / 100.0) * 180.0, 180.0, width=0.34, facecolor="#1D8FE1", edgecolor="none", zorder=2))
    ax_gauge.text(0.0, 0.26, f"{pct_clamped:.0f}%", ha="center", va="center", fontsize=20, fontweight="bold", color="#FFFFFF", zorder=4)
    ax_gauge.text(-0.83, -0.14, "0%", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#FFFFFF")
    ax_gauge.text(0.83, -0.14, "100%", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#FFFFFF")

    # Right Panel: Compact Top 10, Bottom 10 & Legend Card (Zero Map Overlap)
    ax_lists.set_facecolor("#6E939E")
    ax_lists.set_xlim(0, 1)
    ax_lists.set_ylim(0, 1)
    ax_lists.axis("off")

    top10_df = dist_df.head(10).reset_index(drop=True)
    bot10_df = dist_df.tail(10).iloc[::-1].reset_index(drop=True)

    def _draw_compact_rank_card(y_top, card_h, heading_txt, rows_df):
        ax_lists.add_patch(Rectangle((0.02, y_top - card_h), 0.96, card_h, transform=ax_lists.transAxes, facecolor="#CBD5E1", edgecolor="#94A3B8", linewidth=0.9, zorder=1))
        ax_lists.text(0.06, y_top - 0.032, heading_txt, transform=ax_lists.transAxes, ha="left", va="center", fontsize=9.2, fontweight="bold", color="#111827", zorder=3)
        ax_lists.plot([0.05, 0.95], [y_top - 0.056, y_top - 0.056], transform=ax_lists.transAxes, color="#94A3B8", linewidth=0.75, zorder=3)
        step_y = (card_h - 0.072) / 10.0
        for idx, r in rows_df.iterrows():
            yy = y_top - 0.078 - idx * step_y
            ax_lists.text(0.06, yy, f"{idx + 1}. {str(r['District'])[:21]} ({r['Score']:.1f}%)", transform=ax_lists.transAxes, ha="left", va="center", fontsize=7.8, fontweight="bold", color="#1E293B", zorder=3)

    _draw_compact_rank_card(0.99, 0.385, "Top 10 Districts", top10_df)
    _draw_compact_rank_card(0.585, 0.385, "Bottom 10 Districts", bot10_df)

    leg_y_top, leg_h = 0.180, 0.165
    ax_lists.add_patch(Rectangle((0.02, leg_y_top - leg_h), 0.96, leg_h, transform=ax_lists.transAxes, facecolor="#5A818D", edgecolor="#94B4BE", linewidth=1.0, zorder=2))
    legend_items = [("#EF4444", "0 - 25%"), ("#F59E0B", "25 - 50%"), ("#FACC15", "50 - 75%"), ("#16A34A", "75 - 100%")]
    for idx, (col_hex, lbl_txt) in enumerate(legend_items):
        col_i, row_i = idx % 2, idx // 2
        x_base = 0.06 + col_i * 0.47
        y_center = leg_y_top - 0.045 - row_i * 0.075
        ax_lists.add_patch(Rectangle((x_base, y_center - 0.024), 0.085, 0.048, transform=ax_lists.transAxes, facecolor=col_hex, edgecolor="#1E293B", linewidth=0.6, zorder=4))
        ax_lists.text(x_base + 0.115, y_center, lbl_txt, transform=ax_lists.transAxes, ha="left", va="center", fontsize=8.3, fontweight="bold", color="#FFFFFF", zorder=4)

    return fig


def build_excel_report(state_metrics, df_summary, df_top10, df_bot10, tb_entity_title, tb_col_header, group_label, scope_str, report_period) -> bytes:
    wb = Workbook()
    navy_fill = PatternFill("solid", fgColor="0F172A")
    blue_fill = PatternFill("solid", fgColor="1E3A8A")
    green_fill = PatternFill("solid", fgColor="059669")
    red_fill = PatternFill("solid", fgColor="DC2626")
    top_zebra = PatternFill("solid", fgColor="ECFDF5")
    bot_zebra = PatternFill("solid", fgColor="FEF2F2")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    white_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    reg_font = Font(name="Calibri", size=10, color="1E293B")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Sheet 1: KPI Summary
    ws1 = wb.active
    ws1.title = "KPI Summary"
    ws1.merge_cells("A1:C1")
    ws1["A1"] = f"KPI SUMMARY ({scope_str}) — {report_period}"
    ws1["A1"].fill = navy_fill
    ws1["A1"].font = title_font
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 30

    ws1.append(["Indicator", "Value", "Applied Target / Criteria"])
    for c_i in range(1, 4):
        c = ws1.cell(row=2, column=c_i)
        c.fill, c.font, c.alignment, c.border = blue_fill, white_font, Alignment(horizontal="center", vertical="center"), border

    m = state_metrics
    summary_rows = [
        ("Total Districts", m["total_districts"], scope_str),
        ("Total Facilities", m["total_facilities"], scope_str),
        ("Monthly Reports %", m["monthly_pct"] / 100.0, "Facilities with Monthly Reports >= 1"),
        ("JAS Meeting %", m["jas_pct"] / 100.0, "Facilities with JAS Meeting >= 1"),
        ("eSanjeevani %", m["esanjeevani_pct"] / 100.0, "Facilities with eSanjeevani >= 120"),
        ("Daily Reports %", m["daily_pct"] / 100.0, "Facilities with Daily Reports >= 20"),
        ("Wellness %", m["wellness_pct"] / 100.0, "Facilities with Wellness >= 10"),
        ("Average Footfall", int(round(m["avg_footfall"])), "Mean patient footfall per facility (rounded)"),
    ]
    for r_idx, (ind, val, desc) in enumerate(summary_rows, start=3):
        ws1.cell(row=r_idx, column=1, value=ind).font = bold_font
        vc = ws1.cell(row=r_idx, column=2, value=val)
        vc.font, vc.alignment = bold_font, Alignment(horizontal="right")
        vc.number_format = "0.00%" if "%" in ind else "#,##0"
        ws1.cell(row=r_idx, column=3, value=desc).font = reg_font
        for c_i in range(1, 4):
            ws1.cell(row=r_idx, column=c_i).border = border
            if r_idx % 2 == 1:
                ws1.cell(row=r_idx, column=c_i).fill = zebra_fill
    ws1.column_dimensions["A"].width = 24
    ws1.column_dimensions["B"].width = 18
    ws1.column_dimensions["C"].width = 52

    # Sheet 2: Top 10 & Bottom 10
    ws_tb = wb.create_sheet("Top 10 & Bottom 10")
    ws_tb.merge_cells("A1:G1")
    ws_tb["A1"] = f"TOP-10 & BOTTOM-10 {tb_entity_title} ({scope_str}) — {report_period}"
    ws_tb["A1"].fill, ws_tb["A1"].font, ws_tb["A1"].alignment = navy_fill, title_font, Alignment(horizontal="center", vertical="center")
    ws_tb.row_dimensions[1].height = 30

    ws_tb.merge_cells("A2:C2")
    ws_tb["A2"], ws_tb["A2"].fill, ws_tb["A2"].font, ws_tb["A2"].alignment = f"TOP-10 {tb_entity_title}", green_fill, white_font, Alignment(horizontal="center", vertical="center")
    ws_tb.merge_cells("E2:G2")
    ws_tb["E2"], ws_tb["E2"].fill, ws_tb["E2"].font, ws_tb["E2"].alignment = f"BOTTOM-10 {tb_entity_title}", red_fill, white_font, Alignment(horizontal="center", vertical="center")

    for c_i, h in [(1, "Rank"), (2, tb_col_header), (3, "Score %"), (5, "Rank"), (6, tb_col_header), (7, "Score %")]:
        c = ws_tb.cell(row=3, column=c_i, value=h)
        c.fill, c.font, c.alignment, c.border = blue_fill, white_font, Alignment(horizontal="center", vertical="center"), border

    for i, (_, r) in enumerate(df_top10.iterrows(), start=4):
        c1, c2, c3 = ws_tb.cell(row=i, column=1, value=int(r["Rank"])), ws_tb.cell(row=i, column=2, value=str(r[tb_col_header])), ws_tb.cell(row=i, column=3, value=float(r["Score"]) / 100.0)
        c1.alignment, c1.number_format = Alignment(horizontal="center"), "#,##0"
        c3.alignment, c3.number_format = Alignment(horizontal="right"), "0.00%"
        for c in (c1, c2, c3):
            c.font, c.fill, c.border = bold_font, top_zebra, border

    for i, (_, r) in enumerate(df_bot10.iterrows(), start=4):
        c5, c6, c7 = ws_tb.cell(row=i, column=5, value=int(r["Rank"])), ws_tb.cell(row=i, column=6, value=str(r[tb_col_header])), ws_tb.cell(row=i, column=7, value=float(r["Score"]) / 100.0)
        c5.alignment, c5.number_format = Alignment(horizontal="center"), "#,##0"
        c7.alignment, c7.number_format = Alignment(horizontal="right"), "0.00%"
        for c in (c5, c6, c7):
            c.font, c.fill, c.border = bold_font, bot_zebra, border

    for col_let, w in [("A", 10), ("B", 34), ("C", 14), ("D", 4), ("E", 10), ("F", 34), ("G", 14)]:
        ws_tb.column_dimensions[col_let].width = w

    # Sheet 3: Group Summary
    fourth_col_label = "Footfall" if group_label == "Facility" else "Total Facility"
    ws2 = wb.create_sheet(f"{group_label} Summary")
    export_cols = ["Rank", "Division", group_label, fourth_col_label, "Monthly Reports %", "JAS Meeting %", "eSanjeevani %", "Daily Reports %", "Wellness %", "Avg Score %"]
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(export_cols))
    ws2["A1"] = f"{group_label.upper()}-WISE SUMMARY ({scope_str}) — {report_period}"
    ws2["A1"].fill, ws2["A1"].font, ws2["A1"].alignment = navy_fill, title_font, Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 30

    ws2.append(export_cols)
    for c_i in range(1, len(export_cols) + 1):
        c = ws2.cell(row=2, column=c_i)
        c.fill, c.font, c.alignment, c.border = blue_fill, white_font, Alignment(horizontal="center", vertical="center"), border

    for idx, r in df_summary.iterrows():
        row_num = idx + 3
        ws2.append([
            int(r["Rank"]), r["Division"], r["Group_Entity"], int(r["Total Facility"]),
            r["Monthly Reports %"] / 100.0, r["JAS Meeting %"] / 100.0, r["eSanjeevani %"] / 100.0,
            r["Daily Reports %"] / 100.0, r["Wellness %"] / 100.0, r["Avg Score %"] / 100.0,
        ])
        for c_i in range(1, len(export_cols) + 1):
            cell = ws2.cell(row=row_num, column=c_i)
            cell.font, cell.border = reg_font, border
            if row_num % 2 == 1:
                cell.fill = zebra_fill
            if c_i in (1, 4):
                cell.alignment, cell.number_format = Alignment(horizontal="center"), "#,##0"
            elif c_i >= 5:
                cell.alignment, cell.number_format = Alignment(horizontal="right"), "0.00%"

    ws2.conditional_formatting.add(
        f"E3:J{len(df_summary) + 2}",
        ColorScaleRule(start_type="num", start_value=0.30, start_color="FCA5A5", mid_type="num", mid_value=0.65, mid_color="FDE68A", end_type="num", end_value=0.90, end_color="6EE7B7"),
    )
    for i, w in enumerate([8, 18, 32, 16, 18, 16, 16, 16, 14, 15], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# -----------------------------------------------------------------------------
# MAIN STREAMLIT APPLICATION UI
# -----------------------------------------------------------------------------
st.markdown(
    """
    <div class="main-header">
        <h2>STATE, DIVISION, DISTRICT & FACILITY HEALTH PERFORMANCE DASHBOARD</h2>
        <p>Interactive AAM & eSanjeevani Analytics Portal — Upload State.xlsx to generate live insights, maps & reports</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Sidebar: Data & Map Upload + Cascading Filters
with st.sidebar:
    st.header("📂 1. Data & Map Upload")
    uploaded_excel = st.file_uploader("Upload State Excel File (.xlsx)", type=["xlsx", "xls"])
    uploaded_map = st.file_uploader("Upload UP District Map (.json / .geojson)", type=["json", "geojson", "topojson"])

    # Load Map (User uploaded OR bundled UP_district -New District.json in repo)
    map_features, map_bounds, map_source_label = [], None, "Built-in Layout"
    if uploaded_map is not None:
        map_features, map_bounds = decode_topojson_bytes(uploaded_map.getvalue())
        map_source_label = uploaded_map.name
    else:
        for default_json in ["UP_district -New District.json", "UP_district.json", "up_districts.json"]:
            if os.path.exists(default_json):
                with open(default_json, "rb") as jf:
                    map_features, map_bounds = decode_topojson_bytes(jf.read())
                map_source_label = default_json
                break

    if map_features:
        st.success(f"🗺️ Map Active: {map_source_label} ({len(map_features)} districts)")
    else:
        st.info("🗺️ Using built-in UP schematic layout (upload .json for exact boundaries)")

# Load Excel (User uploaded OR local State.xlsx if present)
excel_bytes = None
excel_name = ""
if uploaded_excel is not None:
    excel_bytes = uploaded_excel.getvalue()
    excel_name = uploaded_excel.name
elif os.path.exists("State.xlsx"):
    with open("State.xlsx", "rb") as ef:
        excel_bytes = ef.read()
    excel_name = "State.xlsx"

if excel_bytes is None:
    st.info("👈 Please upload **State.xlsx** from the left sidebar to launch the dashboard.")
    st.stop()

try:
    df_raw, detected_sheet, report_period, cols = load_excel_bytes(excel_bytes)
except Exception as e:
    st.error(f"Error processing Excel file: {e}")
    st.stop()

# Sidebar Cascading Filters
with st.sidebar:
    st.divider()
    st.header("🔍 2. Cascading Filters")

    div_opts = ["All Divisions"] + sorted(df_raw[cols["div"]].unique().tolist())
    sel_div = st.selectbox("Division", div_opts, index=0)

    df_step1 = df_raw if sel_div == "All Divisions" else df_raw[df_raw[cols["div"]] == sel_div]
    dist_opts = ["All Districts"] + sorted(df_step1[cols["dist"]].unique().tolist())
    sel_dist = st.selectbox("District", dist_opts, index=0)

    df_step2 = df_step1 if sel_dist == "All Districts" else df_step1[df_step1[cols["dist"]] == sel_dist]
    block_opts = ["All Blocks"] + sorted(df_step2[cols["block"]].unique().tolist())
    sel_block = st.selectbox("Block", block_opts, index=0)

    df_step3 = df_step2 if sel_block == "All Blocks" else df_step2[df_step2[cols["block"]] == sel_block]
    type_opts = ["All Facility Types"] + sorted(df_step3[cols["fac_type"]].unique().tolist())
    sel_fac = st.selectbox("Facility Type", type_opts, index=0)

    df_step4 = df_step3 if sel_fac == "All Facility Types" else df_step3[df_step3[cols["fac_type"]] == sel_fac]
    fac_opts = ["All Facilities"] + sorted(df_step4[cols["fac_disp"]].unique().tolist())
    sel_fac_name = st.selectbox("Specific Facility", fac_opts, index=0)

# Apply Filters
df_filtered = df_step4 if sel_fac_name == "All Facilities" else df_step4[df_step4[cols["fac_disp"]] == sel_fac_name]
total_fac = len(df_filtered)
total_dist = df_filtered[cols["dist"]].nunique() if total_fac > 0 else 0

if total_fac > 0:
    state_metrics = {
        "total_districts": total_dist,
        "total_facilities": total_fac,
        "monthly_pct": round(df_filtered["_monthly_active"].mean() * 100, 2),
        "jas_pct": round(df_filtered["_jas_active"].mean() * 100, 2),
        "esanjeevani_pct": round(df_filtered["_esanj_active"].mean() * 100, 2),
        "daily_pct": round(df_filtered["_daily_active"].mean() * 100, 2),
        "wellness_pct": round(df_filtered["_wellness_active"].mean() * 100, 2),
        "avg_footfall": int(round(df_filtered[cols["foot"]].mean())),
    }
else:
    state_metrics = {k: 0 for k in ["total_districts", "total_facilities", "monthly_pct", "jas_pct", "esanjeevani_pct", "daily_pct", "wellness_pct", "avg_footfall"]}

scope_title = f"Facility: {sel_fac_name}" if sel_fac_name != "All Facilities" else f"{sel_div} | {sel_dist} | {sel_block} | {sel_fac}"
st.caption(f"**File:** `{excel_name}` | **Sheet:** `{detected_sheet}` ({report_period}) | **Active Scope:** `{scope_title}`")

# 8 KPI Summary Cards
kpi_specs = [
    ("Total Districts", f"{state_metrics['total_districts']:,}", "#1E293B"),
    ("Total Facilities", f"{state_metrics['total_facilities']:,}", "#0284C7"),
    ("Monthly Reports % (>=1)", f"{state_metrics['monthly_pct']:.2f}%", "#2563EB"),
    ("JAS Meeting % (>=1)", f"{state_metrics['jas_pct']:.2f}%", "#7C3AED"),
    ("eSanjeevani % (>=120)", f"{state_metrics['esanjeevani_pct']:.2f}%", "#059669"),
    ("Daily Reports % (>=20)", f"{state_metrics['daily_pct']:.2f}%", "#D97706"),
    ("Wellness % (>=10)", f"{state_metrics['wellness_pct']:.2f}%", "#DB2777"),
    ("Average Footfall", f"{state_metrics['avg_footfall']:,}", "#0D9488"),
]

kpi_cols = st.columns(8)
for col_ui, (lbl, val_str, color_hex) in zip(kpi_cols, kpi_specs):
    col_ui.markdown(
        f"""
        <div class="kpi-card" style="border-top: 4px solid {color_hex};">
            <div class="kpi-title">{lbl}</div>
            <div class="kpi-val" style="color: {color_hex};">{val_str}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

st.write("")

if df_filtered.empty:
    st.warning("No records match the selected filter combination.")
    st.stop()

# Compute Top-10 & Bottom-10 DataFrames
if sel_block != "All Blocks" or sel_fac_name != "All Facilities":
    tb_entity_title, tb_col_header = "FACILITIES", "Facility Name (Type)"
    sub = df_filtered.copy()
    sub["_entity_lbl"] = sub["_raw_fac_name"] + " (" + sub[cols["fac_type"]] + ")"
    sub["Score"] = sub[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean(axis=1) * 100
    ranked = sub[["_entity_lbl", "Score", cols["foot"]]].sort_values(["Score", cols["foot"]], ascending=[False, False]).reset_index(drop=True)
elif sel_dist != "All Districts":
    tb_entity_title, tb_col_header = "BLOCKS", "Block Name"
    ranked = df_filtered.groupby(cols["block"], as_index=False)[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean()
    ranked["_entity_lbl"] = ranked[cols["block"]]
    ranked["Score"] = ranked[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean(axis=1) * 100
    ranked = ranked.sort_values("Score", ascending=False).reset_index(drop=True)
else:
    tb_entity_title, tb_col_header = "DISTRICTS", "District Name"
    ranked = df_filtered.groupby(cols["dist"], as_index=False)[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean()
    ranked["_entity_lbl"] = ranked[cols["dist"]]
    ranked["Score"] = ranked[["_monthly_active", "_jas_active", "_esanj_active", "_daily_active", "_wellness_active"]].mean(axis=1) * 100
    ranked = ranked.sort_values("Score", ascending=False).reset_index(drop=True)

ranked["Rank"] = ranked.index + 1
ranked["Score"] = ranked["Score"].round(2)
df_top10 = ranked.head(10)[["Rank", "_entity_lbl", "Score"]].rename(columns={"_entity_lbl": tb_col_header})
df_bot10 = ranked.tail(10).iloc[::-1][["Rank", "_entity_lbl", "Score"]].rename(columns={"_entity_lbl": tb_col_header})

# 4 Dashboard Tabs
tab1, tab2, tab3, tab4 = st.tabs([
    "📈 Visual Analytics (Overview Charts)",
    "🍩 Indicator Status & Avg Footfall Dashboard",
    "🗺️ District Map & Indicator View",
    "📋 Summary Table & Excel Export",
])

with tab1:
    fig_p1 = build_overview_figure(df_filtered, cols, state_metrics, scope_title, report_period, sel_fac, sel_fac_name, sel_div, sel_dist, sel_block, df_top10, df_bot10, tb_entity_title, tb_col_header)
    st.pyplot(fig_p1, width="stretch")
    st.download_button(
        label="🖼️ Download Overview Dashboard (PNG)",
        data=fig_to_png_bytes(fig_p1),
        file_name="Filtered_Dashboard_with_Top10_Bottom10.png",
        mime="image/png",
    )
    plt.close(fig_p1)

with tab2:
    ff_mode = st.radio("Average Footfall Calculation Basis:", ["All Facilities", "Active Facilities (>0)"], horizontal=True)
    fig_p2 = build_page2_figure(df_filtered, cols, ff_mode, sel_fac_name)
    st.pyplot(fig_p2, width="stretch")
    st.download_button(
        label="🖼️ Download Donut & Footfall Dashboard (PNG)",
        data=fig_to_png_bytes(fig_p2),
        file_name="Indicator_Status_and_Avg_Footfall_Dashboard.png",
        mime="image/png",
    )
    plt.close(fig_p2)

with tab3:
    sel_map_ind = st.radio(
        "Select Map Indicator:",
        ["% Daily Report >=20", "% JAS Meeting", "% Monthly Report", "% Teleconsultation...", "% Wellness Sessions >=10"],
        horizontal=True,
    )
    fig_map = build_map_figure(df_filtered, cols, sel_map_ind, report_period, map_features, map_bounds)
    st.pyplot(fig_map, width="stretch")
    st.download_button(
        label="🖼️ Download District Map & Legend Dashboard (PNG)",
        data=fig_to_png_bytes(fig_map),
        file_name=f"AAM_District_Map_{re.sub(r'[^A-Za-z0-9]+', '_', sel_map_ind)}.png",
        mime="image/png",
    )
    plt.close(fig_map)

with tab4:
    c_grp, c_srch = st.columns([1, 2])
    default_grp_idx = 4 if (sel_block != "All Blocks" or sel_fac_name != "All Facilities") else (3 if sel_dist != "All Districts" else 0)
    group_mode = c_grp.selectbox("Group Data By:", ["District", "Division", "Facility Type", "Block", "Facility"], index=default_grp_idx)
    search_q = c_srch.text_input("Quick Search (Division / District / Block / Facility):", "")

    if group_mode == "Facility":
        df_sum = df_filtered.copy().reset_index(drop=True)
        df_sum["Monthly Reports %"] = (df_sum["_monthly_active"] * 100).round(2)
        df_sum["JAS Meeting %"] = (df_sum["_jas_active"] * 100).round(2)
        df_sum["eSanjeevani %"] = (df_sum["_esanj_active"] * 100).round(2)
        df_sum["Daily Reports %"] = (df_sum["_daily_active"] * 100).round(2)
        df_sum["Wellness %"] = (df_sum["_wellness_active"] * 100).round(2)
        df_sum["Avg Score %"] = df_sum[["Monthly Reports %", "JAS Meeting %", "eSanjeevani %", "Daily Reports %", "Wellness %"]].mean(axis=1).round(2)
        df_sum = df_sum.sort_values(["Avg Score %", cols["foot"]], ascending=[False, False]).reset_index(drop=True)
        df_sum["Rank"] = df_sum.index + 1
        df_sum["Division"] = df_sum[cols["div"]]
        df_sum["Group_Entity"] = df_sum[cols["fac_disp"]]
        df_sum["Total Facility"] = df_sum[cols["foot"]].round(0).astype(int)
    else:
        g_cols = [cols["div"]] if group_mode == "Division" else ([cols["fac_type"]] if group_mode == "Facility Type" else ([cols["div"], cols["dist"], cols["block"]] if group_mode == "Block" else [cols["div"], cols["dist"]]))
        df_sum = df_filtered.groupby(g_cols, as_index=False).agg(
            Total_Facility=(cols["dist"], "count"),
            Monthly_Active=("_monthly_active", "sum"),
            JAS_Active=("_jas_active", "sum"),
            eSanjeevani_Active=("_esanj_active", "sum"),
            Daily_Active=("_daily_active", "sum"),
            Wellness_Active=("_wellness_active", "sum"),
        )
        df_sum["Monthly Reports %"] = (df_sum["Monthly_Active"] / df_sum["Total_Facility"] * 100).round(2)
        df_sum["JAS Meeting %"] = (df_sum["JAS_Active"] / df_sum["Total_Facility"] * 100).round(2)
        df_sum["eSanjeevani %"] = (df_sum["eSanjeevani_Active"] / df_sum["Total_Facility"] * 100).round(2)
        df_sum["Daily Reports %"] = (df_sum["Daily_Active"] / df_sum["Total_Facility"] * 100).round(2)
        df_sum["Wellness %"] = (df_sum["Wellness_Active"] / df_sum["Total_Facility"] * 100).round(2)
        df_sum["Avg Score %"] = df_sum[["Monthly Reports %", "JAS Meeting %", "eSanjeevani %", "Daily Reports %", "Wellness %"]].mean(axis=1).round(2)
        df_sum = df_sum.sort_values("Avg Score %", ascending=False).reset_index(drop=True)
        df_sum["Rank"] = df_sum.index + 1
        df_sum["Division"] = sel_div if group_mode == "Facility Type" else df_sum[cols["div"]]
        df_sum["Group_Entity"] = (
            df_sum[cols["div"]] if group_mode == "Division"
            else (df_sum[cols["fac_type"]] if group_mode == "Facility Type"
                  else (df_sum[cols["block"]] + " (" + df_sum[cols["dist"]] + ")" if group_mode == "Block" else df_sum[cols["dist"]]))
        )
        df_sum.rename(columns={"Total_Facility": "Total Facility"}, inplace=True)

    disp_cols = ["Rank", "Division", "Group_Entity", "Total Facility", "Monthly Reports %", "JAS Meeting %", "eSanjeevani %", "Daily Reports %", "Wellness %", "Avg Score %"]
    df_view = df_sum[disp_cols].copy()
    if search_q.strip():
        q_low = search_q.strip().lower()
        df_view = df_view[df_view["Group_Entity"].str.lower().str.contains(q_low) | df_view["Division"].str.lower().str.contains(q_low)]

    st.dataframe(
        df_view.rename(columns={"Group_Entity": group_mode, "Total Facility": "Footfall" if group_mode == "Facility" else "Total Facility"}),
        width="stretch",
        hide_index=True,
    )

    excel_bytes_out = build_excel_report(state_metrics, df_sum, df_top10, df_bot10, tb_entity_title, tb_col_header, group_mode, scope_title, report_period)
    st.download_button(
        label="📊 Download Formatted Excel Report (KPI + Top/Bottom 10 + Summary)",
        data=excel_bytes_out,
        file_name="Filtered_Health_Dashboard_Summary.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )