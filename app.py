import streamlit as st
import pandas as pd
import joblib
import time
import os
import subprocess
import plotly.graph_objects as go
from openpyxl import load_workbook
from openpyxl.styles import Font

st.set_page_config(
    page_title="Optical Quality Analysis & Classification of LEDs",
    layout="wide",
    page_icon="💡",
    initial_sidebar_state="expanded",
)

# ════════════════════════════════════════════════════════════════════
#  CSS — Theme-Aware (Dark / Light)
#  Theme is injected after session_state is initialised (below).
# ════════════════════════════════════════════════════════════════════
_FONT_IMPORT = "@import url('https://fonts.googleapis.com/css2?family=Rajdhani:wght@400;500;600;700&family=Space+Grotesk:wght@300;400;500;600;700&display=swap');"

_DARK_CSS = """
html, body,
[data-testid="stAppViewContainer"],
[data-testid="stAppViewContainer"] > .main {
    font-family: 'Space Grotesk', sans-serif !important;
    background: #080C14 !important;
    color: #E2E8F0 !important;
}
[data-testid="stAppViewContainer"] > .main {
    background:
        radial-gradient(ellipse 70% 50% at 10% 10%, rgba(37,99,235,0.09) 0%, transparent 55%),
        radial-gradient(ellipse 60% 50% at 90% 90%, rgba(22,163,74,0.07) 0%, transparent 55%),
        radial-gradient(ellipse 50% 40% at 50% 0%,  rgba(220,38,38,0.04) 0%, transparent 50%),
        #080C14 !important;
}
p, span, label, div { color: #E2E8F0 !important; }
[data-testid="stSidebar"] {
    background: #0A0E1A !important;
    border-right: 1px solid rgba(255,255,255,0.06) !important;
    backdrop-filter: blur(20px) !important;
    box-shadow: 2px 0 20px rgba(0,0,0,0.4) !important;
}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 { color: #F1F5F9 !important; }
h1 { color: #F1F5F9 !important; }
h2 { color: #CBD5E1 !important; }
h3 { color: #94A3B8 !important; }
div.stButton > button {
    border: 1px solid rgba(255,255,255,0.12) !important;
    background: rgba(255,255,255,0.06) !important; color: #CBD5E1 !important;
    box-shadow: 0 1px 4px rgba(0,0,0,0.3) !important;
}
div.stButton > button:hover {
    background: rgba(255,255,255,0.1) !important;
    box-shadow: 0 2px 14px rgba(37,99,235,0.25) !important;
}
div.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, rgba(37,99,235,0.28), rgba(22,163,74,0.15)) !important;
    border-color: rgba(37,99,235,0.5) !important; color: #93C5FD !important;
    box-shadow: 0 2px 16px rgba(37,99,235,0.2) !important;
}
div.stButton > button[kind="secondary"] {
    background: rgba(255,255,255,0.03) !important;
    border-color: rgba(255,255,255,0.08) !important;
    color: #475569 !important; box-shadow: none !important;
}
div.stFormSubmitButton > button {
    background: linear-gradient(135deg, rgba(37,99,235,0.25), rgba(30,64,175,0.3)) !important;
    color: #93C5FD !important; border: 1px solid rgba(37,99,235,0.4) !important;
    box-shadow: 0 1px 10px rgba(37,99,235,0.2) !important;
}
div.stFormSubmitButton > button:hover {
    box-shadow: 0 4px 20px rgba(37,99,235,0.35) !important;
}
[data-testid="stTabs"] [role="tablist"] {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.08) !important;
    box-shadow: 0 1px 6px rgba(0,0,0,0.3) !important;
}
[data-testid="stTabs"] button[role="tab"] { color: #475569 !important; background: transparent !important; }
[data-testid="stTabs"] button[role="tab"][aria-selected="true"] {
    background: rgba(37,99,235,0.2) !important; color: #93C5FD !important;
    border: 1px solid rgba(37,99,235,0.35) !important;
    box-shadow: 0 1px 8px rgba(37,99,235,0.2) !important;
}
[data-testid="stMetric"] {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.08) !important;
}
[data-testid="stMetricLabel"] { color: #475569 !important; }
[data-testid="stMetricValue"] { color: #F1F5F9 !important; }
[data-testid="stExpander"] {
    background: rgba(255,255,255,0.03) !important;
    border: 1px solid rgba(255,255,255,0.08) !important;
}
[data-testid="stExpander"] summary { color: #64748B !important; }
[data-testid="stAlert"] {
    border: 1px solid rgba(255,255,255,0.08) !important;
    background: rgba(255,255,255,0.04) !important;
}
[data-testid="stProgress"] > div > div {
    background: linear-gradient(90deg, #2563EB, #16A34A) !important;
}
[data-testid="stProgress"] > div { background: rgba(255,255,255,0.06) !important; }
[data-testid="stNumberInput"] input, [data-testid="stTextInput"] input {
    background: rgba(255,255,255,0.06) !important;
    border: 1px solid rgba(255,255,255,0.12) !important;
    color: #E2E8F0 !important;
}
[data-testid="stNumberInput"] input:focus, [data-testid="stTextInput"] input:focus {
    border-color: rgba(37,99,235,0.6) !important;
    box-shadow: 0 0 0 3px rgba(37,99,235,0.15) !important;
}
[data-testid="stSelectbox"] > div > div {
    background: rgba(255,255,255,0.06) !important;
    border: 1px solid rgba(255,255,255,0.12) !important; color: #E2E8F0 !important;
}
[data-testid="stDataEditor"] { border: 1px solid rgba(255,255,255,0.08) !important; }
hr { border-top: 1px solid rgba(255,255,255,0.07) !important; }
::-webkit-scrollbar-track { background: #080C14; }
::-webkit-scrollbar-thumb { background: rgba(255,255,255,0.12); }
::-webkit-scrollbar-thumb:hover { background: rgba(37,99,235,0.5); }
"""

_LIGHT_CSS = """
html, body,
[data-testid="stAppViewContainer"],
[data-testid="stAppViewContainer"] > .main {
    font-family: 'Space Grotesk', sans-serif !important;
    background: #FFFFFF !important;
    color: #1E293B !important;
}
[data-testid="stAppViewContainer"] > .main {
    background:
        radial-gradient(ellipse 70% 50% at 10% 10%, rgba(37,99,235,0.05) 0%, transparent 55%),
        radial-gradient(ellipse 60% 50% at 90% 90%, rgba(22,163,74,0.04) 0%, transparent 55%),
        #FFFFFF !important;
}
p, span, label, div { color: #1E293B !important; }
[data-testid="stSidebar"] {
    background: #F8FAFC !important;
    border-right: 1px solid rgba(0,0,0,0.08) !important;
    box-shadow: 2px 0 12px rgba(0,0,0,0.06) !important;
}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 { color: #0F172A !important; }
h1 { color: #0F172A !important; }
h2 { color: #1E293B !important; }
h3 { color: #475569 !important; }
div.stButton > button {
    border: 1px solid rgba(0,0,0,0.12) !important;
    background: rgba(0,0,0,0.04) !important; color: #334155 !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.08) !important;
}
div.stButton > button:hover {
    background: rgba(37,99,235,0.07) !important;
    box-shadow: 0 2px 10px rgba(37,99,235,0.15) !important;
}
div.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, rgba(37,99,235,0.15), rgba(22,163,74,0.08)) !important;
    border-color: rgba(37,99,235,0.4) !important; color: #1D4ED8 !important;
    box-shadow: 0 2px 12px rgba(37,99,235,0.12) !important;
}
div.stButton > button[kind="secondary"] {
    background: rgba(0,0,0,0.02) !important;
    border-color: rgba(0,0,0,0.08) !important;
    color: #94A3B8 !important; box-shadow: none !important;
}
div.stFormSubmitButton > button {
    background: linear-gradient(135deg, rgba(37,99,235,0.15), rgba(30,64,175,0.18)) !important;
    color: #1D4ED8 !important; border: 1px solid rgba(37,99,235,0.35) !important;
    box-shadow: 0 1px 8px rgba(37,99,235,0.12) !important;
}
div.stFormSubmitButton > button:hover {
    box-shadow: 0 4px 16px rgba(37,99,235,0.22) !important;
}
[data-testid="stTabs"] [role="tablist"] {
    background: rgba(0,0,0,0.04) !important;
    border: 1px solid rgba(0,0,0,0.08) !important;
    box-shadow: 0 1px 4px rgba(0,0,0,0.06) !important;
}
[data-testid="stTabs"] button[role="tab"] { color: #94A3B8 !important; background: transparent !important; }
[data-testid="stTabs"] button[role="tab"][aria-selected="true"] {
    background: rgba(37,99,235,0.1) !important; color: #1D4ED8 !important;
    border: 1px solid rgba(37,99,235,0.3) !important;
    box-shadow: 0 1px 6px rgba(37,99,235,0.1) !important;
}
[data-testid="stMetric"] {
    background: rgba(0,0,0,0.03) !important;
    border: 1px solid rgba(0,0,0,0.08) !important;
}
[data-testid="stMetricLabel"] { color: #64748B !important; }
[data-testid="stMetricValue"] { color: #0F172A !important; }
[data-testid="stExpander"] {
    background: rgba(0,0,0,0.02) !important;
    border: 1px solid rgba(0,0,0,0.08) !important;
}
[data-testid="stExpander"] summary { color: #475569 !important; }
[data-testid="stAlert"] {
    border: 1px solid rgba(0,0,0,0.08) !important;
    background: rgba(0,0,0,0.03) !important;
}
[data-testid="stProgress"] > div > div {
    background: linear-gradient(90deg, #2563EB, #16A34A) !important;
}
[data-testid="stProgress"] > div { background: rgba(0,0,0,0.06) !important; }
[data-testid="stNumberInput"] input, [data-testid="stTextInput"] input {
    background: #F8FAFC !important;
    border: 1px solid rgba(0,0,0,0.14) !important;
    color: #1E293B !important;
}
[data-testid="stNumberInput"] input:focus, [data-testid="stTextInput"] input:focus {
    border-color: rgba(37,99,235,0.5) !important;
    box-shadow: 0 0 0 3px rgba(37,99,235,0.1) !important;
}
[data-testid="stSelectbox"] > div > div {
    background: #F8FAFC !important;
    border: 1px solid rgba(0,0,0,0.14) !important; color: #1E293B !important;
}
[data-testid="stDataEditor"] { border: 1px solid rgba(0,0,0,0.08) !important; }
hr { border-top: 1px solid rgba(0,0,0,0.08) !important; }
::-webkit-scrollbar-track { background: #F1F5F9; }
::-webkit-scrollbar-thumb { background: rgba(0,0,0,0.15); }
::-webkit-scrollbar-thumb:hover { background: rgba(37,99,235,0.4); }
"""

_COMMON_CSS = """
.main .block-container {
    padding-top: 1.2rem !important;
    padding-bottom: 2rem !important;
    max-width: 1440px !important;
}
h1, h2, h3 { font-family: 'Rajdhani', sans-serif !important; letter-spacing: 0.02em !important; }
h1 { font-weight: 700 !important; font-size: 1.9rem !important; }
h2 { font-weight: 600 !important; }
h3 { font-weight: 500 !important; }
div.stButton > button {
    font-family: 'Space Grotesk', sans-serif !important;
    font-weight: 600 !important; font-size: 0.85rem !important;
    padding: 0.5rem 1.5rem !important; border-radius: 8px !important;
    letter-spacing: 0.03em !important; transition: all 0.2s ease !important;
}
div.stButton > button:hover { transform: translateY(-1px) !important; }
div.stFormSubmitButton > button {
    font-family: 'Space Grotesk', sans-serif !important; font-weight: 600 !important;
    border-radius: 8px !important; padding: 0.5rem 1.6rem !important;
    transition: all 0.2s ease !important;
}
div.stFormSubmitButton > button:hover { transform: translateY(-1px) !important; }
[data-testid="stTabs"] [role="tablist"] {
    border-radius: 10px !important; padding: 4px !important;
    gap: 4px !important; display: inline-flex !important;
}
[data-testid="stTabs"] button[role="tab"] {
    border-radius: 7px !important; font-family: 'Space Grotesk', sans-serif !important;
    font-weight: 500 !important; font-size: 0.83rem !important;
    padding: 0.4rem 1.2rem !important; border: none !important;
    transition: all 0.2s ease !important; letter-spacing: 0.03em !important;
}
[data-testid="stMetric"] { border-radius: 12px !important; padding: 0.7rem 1rem !important; box-shadow: 0 1px 6px rgba(0,0,0,0.05) !important; }
[data-testid="stMetricLabel"] {
    font-family: 'Space Grotesk', sans-serif !important; font-size: 0.66rem !important;
    font-weight: 500 !important; text-transform: uppercase !important; letter-spacing: 0.09em !important;
}
[data-testid="stMetricValue"] { font-family: 'Rajdhani', sans-serif !important; font-size: 1.25rem !important; font-weight: 600 !important; }
[data-testid="stExpander"] { border-radius: 12px !important; box-shadow: 0 1px 6px rgba(0,0,0,0.05) !important; overflow: hidden !important; }
[data-testid="stExpander"] summary { font-family: 'Space Grotesk', sans-serif !important; font-weight: 500 !important; font-size: 0.84rem !important; }
[data-testid="stAlert"] { border-radius: 10px !important; font-family: 'Space Grotesk', sans-serif !important; }
[data-testid="stProgress"] > div > div { border-radius: 999px !important; }
[data-testid="stProgress"] > div { border-radius: 999px !important; }
[data-testid="stNumberInput"] input, [data-testid="stTextInput"] input {
    border-radius: 8px !important; font-family: 'Space Grotesk', sans-serif !important;
}
[data-testid="stSelectbox"] > div > div { border-radius: 8px !important; }
[data-testid="stDataEditor"] { border-radius: 10px !important; overflow: hidden !important; }
hr { border: none !important; margin: 1rem 0 !important; }
::-webkit-scrollbar { width: 5px; height: 5px; }

/* ── Floating theme toggle button ──────────────────────────────── */
#theme-toggle-btn {
    position: fixed;
    top: 14px;
    right: 18px;
    z-index: 99999;
    width: 42px;
    height: 42px;
    border-radius: 50%;
    border: none;
    cursor: pointer;
    font-size: 1.15rem;
    display: flex;
    align-items: center;
    justify-content: center;
    transition: all 0.25s ease;
    box-shadow: 0 2px 12px rgba(0,0,0,0.25);
}
#theme-toggle-btn:hover { transform: scale(1.1); }
"""

# ════════════════════════════════════════════════════════════════════
#  CONSTANTS & CONFIG
# ════════════════════════════════════════════════════════════════════
def find_excel():
    for name in ["Data Sheet.xlsx", "Data_Sheet.xlsx"]:
        if os.path.exists(name): return name
    return "Data Sheet.xlsx"

EXCEL_FILE     = find_excel()
MODEL_RF_FILE  = "led_rf_model.pkl"
MODEL_KNN_FILE = "led_knn_model.pkl"
TRAIN_FILE     = "train.py"
FEATURE_NAMES  = ['L10','L30','Slope','Linearity','Peak_Lambda',
                  'Red_pct','Green_pct','Blue_pct','Vf','rel_PCE','rel_EQE']

_I30_MA = 30.0
_I30_A  = _I30_MA / 1000.0
_K_EQE  = (1.602e-19 * 100.0) / (6.626e-34 * 3e8 * _I30_A) * 1e-12

DEFAULT_SENS_X = [400,450,500,550,600,650,700,750,800,850,900,950,1000,1050,1100]
DEFAULT_SENS_Y = [0.05,0.13,0.25,0.38,0.47,0.59,0.70,0.79,0.86,0.94,0.99,1.00,0.79,0.41,0.15]
_ADC_VREF = 5.0
_ADC_MAX  = 1023.0

DEFAULT_SENSOR_CONFIG = {
    "RESISTOR_PD_OHM": 4700.0, "PD_AREA_MM2": 7.5,
    "K_UI_PER_mWCM2": 31.6228, "LAMBDA_REF_NM": 950.0,
    "SENS_X": list(DEFAULT_SENS_X), "SENS_Y": list(DEFAULT_SENS_Y),
    "W_RED": 1.0/0.8333, "W_GRN": 1.0/0.66, "W_BLU": 1.0/0.56,
    "LAM_R_NM": 615.0, "LAM_G_NM": 525.0, "LAM_B_NM": 465.0,
}
CSV_TOTAL_FIELDS = 13

# ════════════════════════════════════════════════════════════════════
#  SESSION STATE
# ════════════════════════════════════════════════════════════════════
for key, default in {
    "collected_samples": [], "collection_done": False,
    "sensor_cfg": DEFAULT_SENSOR_CONFIG.copy(),
    "active_mode": "collect", "active_classifier": "rf",
    "theme": "dark",
}.items():
    if key not in st.session_state:
        st.session_state[key] = default

# ════════════════════════════════════════════════════════════════════
#  INJECT THEME CSS + FLOATING TOGGLE BUTTON
# ════════════════════════════════════════════════════════════════════
_is_dark   = st.session_state["theme"] == "dark"
_theme_css = _DARK_CSS if _is_dark else _LIGHT_CSS
_toggle_icon = "☀️" if _is_dark else "🌙"
_toggle_bg   = "rgba(30,41,59,0.92)" if _is_dark else "rgba(255,255,255,0.92)"
_toggle_clr  = "#CBD5E1" if _is_dark else "#334155"
_toggle_tip  = "Switch to Light Mode" if _is_dark else "Switch to Dark Mode"
_toggle_shadow = "0 2px 14px rgba(0,0,0,0.35)" if _is_dark else "0 2px 10px rgba(0,0,0,0.14)"

st.markdown(f"""<style>
{_FONT_IMPORT}
{_COMMON_CSS}
{_theme_css}
#theme-toggle-btn {{
    background: {_toggle_bg} !important;
    color: {_toggle_clr} !important;
    box-shadow: {_toggle_shadow} !important;
}}
</style>""", unsafe_allow_html=True)

# Floating button rendered via sidebar (reliable Streamlit rerun trigger)
with st.sidebar:
    st.markdown("<div style='height:0.1rem'></div>", unsafe_allow_html=True)
    _toggle_label = "☀️  Light Mode" if _is_dark else "🌙  Dark Mode"
    if st.button(_toggle_label, key="theme_toggle_sidebar", help=_toggle_tip):
        st.session_state["theme"] = "light" if _is_dark else "dark"
        st.rerun()
    st.markdown("---")

# Floating pill overlay (cosmetic — shows current theme icon in top-right)
st.markdown(f"""
<div style="position:fixed;top:14px;right:18px;z-index:99999;
            width:42px;height:42px;border-radius:50%;
            background:{_toggle_bg};box-shadow:{_toggle_shadow};
            display:flex;align-items:center;justify-content:center;
            font-size:1.15rem;pointer-events:none;
            border:1px solid {'rgba(255,255,255,0.1)' if _is_dark else 'rgba(0,0,0,0.08)'};">
  {_toggle_icon}
</div>""", unsafe_allow_html=True)

# ════════════════════════════════════════════════════════════════════
#  SERIAL HELPERS
# ════════════════════════════════════════════════════════════════════
def get_serial_module():
    try:
        import serial, serial.tools.list_ports
        return serial, serial.tools.list_ports
    except ImportError:
        return None, None

serial_mod, list_ports_mod = get_serial_module()

def get_com_ports():
    if list_ports_mod is None: return []
    return [p.device for p in list_ports_mod.comports()]

def _interp_sensitivity(sens_x, sens_y, lam):
    if len(sens_x) < 2: return 1.0
    if lam <= sens_x[0]:  return sens_y[0]
    if lam >= sens_x[-1]: return sens_y[-1]
    for i in range(len(sens_x)-1):
        if sens_x[i] <= lam <= sens_x[i+1]:
            t = (lam - sens_x[i]) / (sens_x[i+1] - sens_x[i])
            return sens_y[i] + t*(sens_y[i+1] - sens_y[i])
    return sens_y[-1]

# ════════════════════════════════════════════════════════════════════
#  PHYSICS COMPUTATION
# ════════════════════════════════════════════════════════════════════
def compute_features(raw_vals, cfg):
    adc_vref = _ADC_VREF;  adc_max = _ADC_MAX

    def _weighted(r, g, b):
        r_w = r*cfg["W_RED"]; g_w = g*cfg["W_GRN"]; b_w = b*cfg["W_BLU"]
        tot = max(r_w+g_w+b_w, 1e-9)
        lam = (r_w*cfg["LAM_R_NM"]+g_w*cfg["LAM_G_NM"]+b_w*cfg["LAM_B_NM"])/tot
        return r_w, g_w, b_w, tot, lam

    def _adc_to_irr(pd_adc, r, g, b):
        _, _, _, _, lam = _weighted(r, g, b)
        sens   = max(_interp_sensitivity(cfg["SENS_X"], cfg["SENS_Y"], lam), 1e-6)
        v      = pd_adc * (adc_vref / adc_max)
        Ipd    = (v / cfg["RESISTOR_PD_OHM"]) * 1e6
        return (Ipd / sens) / cfg["K_UI_PER_mWCM2"]

    L10 = _adc_to_irr(raw_vals["pd_adc_10"],raw_vals["r_10"],raw_vals["g_10"],raw_vals["b_10"])
    L30 = _adc_to_irr(raw_vals["pd_adc_30"],raw_vals["r_30"],raw_vals["g_30"],raw_vals["b_30"])
    slope     = (L30-L10) / 20.0
    linearity = L30/(3.0*L10) if L10 > 0 else 0.0

    r_w,g_w,b_w,tot,lambda_nm = _weighted(raw_vals["r_out"],raw_vals["g_out"],raw_vals["b_out"])
    r_pct = (r_w/tot)*100.0;  g_pct = (g_w/tot)*100.0;  b_pct = (b_w/tot)*100.0
    vf      = adc_vref - (raw_vals["vf_adc"]*(adc_vref/adc_max))
    rel_pce = (L30/(vf*_I30_MA))*100.0 if vf > 0 else 0.0
    rel_eqe = L30*lambda_nm*_K_EQE

    return {"L10":L10,"L30":L30,"Slope":slope,"Linearity":linearity,
            "Peak_Lambda":lambda_nm,"Red_pct":r_pct,"Green_pct":g_pct,
            "Blue_pct":b_pct,"Vf":vf,"rel_PCE":rel_pce,"rel_EQE":rel_eqe}

NO_LED_SENTINEL = {"no_led": True}

def parse_arduino_line(raw_line, cfg):
    parts = raw_line.split(',')
    if len(parts) != CSV_TOTAL_FIELDS: return None
    try:
        vf_adc = float(parts[9])
        vf     = _ADC_VREF - (vf_adc*(_ADC_VREF/_ADC_MAX))
        if vf > 4.5: return NO_LED_SENTINEL
        raw_vals = {
            "pd_adc_10":float(parts[1]),"r_10":float(parts[2]),
            "g_10":float(parts[3]),     "b_10":float(parts[4]),
            "pd_adc_30":float(parts[5]),"r_30":float(parts[6]),
            "g_30":float(parts[7]),     "b_30":float(parts[8]),
            "vf_adc":vf_adc,            "r_out":float(parts[10]),
            "g_out":float(parts[11]),   "b_out":float(parts[12]),
        }
        return compute_features(raw_vals, cfg)
    except (ValueError, IndexError):
        return None

def _derive_pce_eqe(l30, vf, lambda_nm):
    return ((l30/(vf*_I30_MA))*100.0 if vf > 0 else 0.0), l30*lambda_nm*_K_EQE

def _derive_all_from_inputs(l10, l30, red_pct, green_pct, blue_pct, vf, cfg):
    """Derive all 11 model features from the 6 raw inputs."""
    slope     = (l30 - l10) / 20.0
    linearity = l30 / (3.0 * l10) if l10 > 0 else 0.0
    peak_lam  = (red_pct * cfg["LAM_R_NM"] + green_pct * cfg["LAM_G_NM"] +
                 blue_pct * cfg["LAM_B_NM"]) / 100.0
    pce, eqe  = _derive_pce_eqe(l30, vf, peak_lam)
    return {"L10": l10, "L30": l30, "Slope": slope, "Linearity": linearity,
            "Peak_Lambda": peak_lam, "Red_pct": red_pct, "Green_pct": green_pct,
            "Blue_pct": blue_pct, "Vf": vf, "rel_PCE": pce, "rel_EQE": eqe}

# ════════════════════════════════════════════════════════════════════
#  EXCEL HELPERS
# ════════════════════════════════════════════════════════════════════
EXCEL_HEADER = [None,'L_10 (mW/cm²)','L_30 (mW/cm²)','Slope','Linearity',
                'Wavelength','Red(%)','Green(%)','Blue(%)','Vf','rel_PCE (%)','rel_EQE (%)']

def get_existing_classes():
    ef = find_excel()
    if not os.path.exists(ef): return []
    try: return pd.ExcelFile(ef).sheet_names
    except: return []

def append_to_excel(sheet_name, rows_df):
    ef = find_excel();  wb = load_workbook(ef)
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        led_numbers = []
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row[0] is not None:
                try: led_numbers.append(int(row[0]))
                except: pass
        next_led  = (max(led_numbers)+1) if led_numbers else 1
        start_row = ws.max_row + 1
    else:
        ws = wb.create_sheet(title=sheet_name)
        for ci, h in enumerate(EXCEL_HEADER, start=1):
            cell = ws.cell(row=1, column=ci, value=h)
            if h: cell.font = Font(bold=True)
        next_led = 1;  start_row = 2
    for i, (_, row) in enumerate(rows_df.iterrows()):
        er = start_row + i
        ws.cell(row=er,column=1, value=(next_led if i==0 else None))
        ws.cell(row=er,column=2, value=round(float(row['L10']),6))
        ws.cell(row=er,column=3, value=round(float(row['L30']),6))
        ws.cell(row=er,column=4, value=round(float(row['Slope']),6))
        ws.cell(row=er,column=5, value=round(float(row['Linearity']),6))
        ws.cell(row=er,column=6, value=round(float(row['Peak_Lambda']),1))
        ws.cell(row=er,column=7, value=round(float(row['Red_pct']),2))
        ws.cell(row=er,column=8, value=round(float(row['Green_pct']),2))
        ws.cell(row=er,column=9, value=round(float(row['Blue_pct']),2))
        ws.cell(row=er,column=10,value=round(float(row['Vf']),2))
        ws.cell(row=er,column=11,value=round(float(row['rel_PCE']),6))
        ws.cell(row=er,column=12,value=round(float(row['rel_EQE']),6))
    wb.save(ef)

# ════════════════════════════════════════════════════════════════════
#  MODEL HELPERS
# ════════════════════════════════════════════════════════════════════
@st.cache_resource
def load_models():
    return joblib.load(MODEL_RF_FILE), joblib.load(MODEL_KNN_FILE)

def try_load_models():
    try: return load_models()
    except: return None, None

# ════════════════════════════════════════════════════════════════════
#  UI COLOR & TIER HELPERS
# ════════════════════════════════════════════════════════════════════
def _accent(pred):
    if "Red"   in pred: return {"hex": "#F87171", "rgb": "248,113,113"}
    if "Blue"  in pred: return {"hex": "#60A5FA", "rgb": "96,165,250"}
    if "Green" in pred: return {"hex": "#4ADE80", "rgb": "74,222,128"}
    return                     {"hex": "#94A3B8",  "rgb": "148,163,184"}

def _tier(pred):
    if "Premium"  in pred: return "◆", "PREMIUM",  "#FCD34D"
    if "Standard" in pred: return "◈", "STANDARD", "#94A3B8"
    if "Cheap"    in pred: return "◇", "CHEAP",    "#64748B"
    return "○", pred.upper(), "#64748B"

def _slabel(txt, dark=True):
    clr = "#94A3B8" if dark else "#64748B"
    return (f"<p style='font-family:Space Grotesk,sans-serif;font-size:0.64rem;"
            f"font-weight:600;color:{clr};text-transform:uppercase;"
            f"letter-spacing:0.15em;margin:0.5rem 0 0.15rem;'>{txt}</p>")

# ════════════════════════════════════════════════════════════════════
#  PLOTLY CHART BUILDERS — dark theme
# ════════════════════════════════════════════════════════════════════
def _gauge_fig(conf, hex_color, dark=True):
    tick_clr  = "rgba(255,255,255,0.3)" if dark else "rgba(0,0,0,0.35)"
    step_a, step_b, step_c = (
        ("rgba(255,255,255,0.03)", "rgba(255,255,255,0.05)", "rgba(255,255,255,0.07)")
        if dark else
        ("rgba(0,0,0,0.04)", "rgba(0,0,0,0.07)", "rgba(0,0,0,0.10)")
    )
    fig = go.Figure(go.Indicator(
        mode="gauge+number", value=conf,
        number={"suffix":"%","valueformat":".1f",
                "font":{"size":34,"color":hex_color,"family":"Rajdhani"}},
        gauge={
            "axis":{"range":[0,100],"tickvals":[0,25,50,75,100],
                    "ticktext":["0","25","50","75","100"],
                    "tickcolor":tick_clr,"tickwidth":1,
                    "tickfont":{"color":tick_clr,"size":8}},
            "bar":{"color":hex_color,"thickness":0.26},
            "bgcolor":"rgba(0,0,0,0)","borderwidth":0,
            "steps":[{"range":[0, 33],"color":step_a},
                     {"range":[33,66],"color":step_b},
                     {"range":[66,100],"color":step_c}],
            "threshold":{"line":{"color":hex_color,"width":3},"thickness":0.78,"value":conf},
        }
    ))
    fig.update_layout(paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",
                      margin=dict(l=12,r=12,t=28,b=0),height=165)
    return fig

def _radar_fig(data, acc, dark=True):
    hc = acc["hex"];  rgb = acc["rgb"]
    tick_clr   = "rgba(255,255,255,0.35)" if dark else "rgba(0,0,0,0.4)"
    grid_clr   = "rgba(255,255,255,0.09)" if dark else "rgba(0,0,0,0.10)"
    ang_clr    = "#94A3B8"                if dark else "#475569"
    title_clr  = "#94A3B8"                if dark else "#64748B"
    cats = ["Red %","Green %","Blue %","Linearity","rel PCE"]
    vals = [
        min(data["Red_pct"],  100),
        min(data["Green_pct"],100),
        min(data["Blue_pct"], 100),
        min(data["Linearity"]*65.0, 100),
        min(data["rel_PCE"]  * 5.0, 100),
    ]
    fig = go.Figure()
    fig.add_trace(go.Scatterpolar(
        r=vals+[vals[0]], theta=cats+[cats[0]],
        fill="toself", fillcolor=f"rgba({rgb},0.10)",
        line=dict(color=hc,width=2.5),
        marker=dict(size=6,color=hc,line=dict(color="rgba(255,255,255,0.8)" if dark else "rgba(0,0,0,0.5)",width=1)),
        showlegend=False,
    ))
    fig.update_layout(
        polar=dict(
            bgcolor="rgba(0,0,0,0)",
            radialaxis=dict(visible=True,range=[0,100],tickvals=[25,50,75,100],
                            tickfont=dict(size=7,color=tick_clr),
                            gridcolor=grid_clr,
                            linecolor=grid_clr),
            angularaxis=dict(tickfont=dict(size=11,color=ang_clr,family="Space Grotesk"),
                             gridcolor=grid_clr,
                             linecolor=grid_clr),
        ),
        paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=58,r=58,t=38,b=28),height=310,
        title=dict(text="PHOTOMETRIC FINGERPRINT",
                   font=dict(size=9,color=title_clr,family="Space Grotesk"),x=0.5),
    )
    return fig

# ════════════════════════════════════════════════════════════════════
#  HTML COMPONENT BUILDERS — dark theme
# ════════════════════════════════════════════════════════════════════
def _kv_stat(label, value, hc, rgb):
    return (f"<div style='text-align:center;background:rgba({rgb},0.12);"
            f"border:1px solid rgba({rgb},0.3);border-radius:10px;"
            f"padding:0.45rem 0.75rem;min-width:68px;'>"
            f"<div style='font-family:Rajdhani,sans-serif;font-size:1.35rem;"
            f"font-weight:700;color:{hc};line-height:1;'>{value}</div>"
            f"<div style='font-family:Space Grotesk,sans-serif;font-size:0.58rem;"
            f"color:#64748B;letter-spacing:0.1em;"
            f"text-transform:uppercase;margin-top:2px;'>{label}</div></div>")

def _verdict_html(pred_rf, pred_knn, acc, data, dark=True):
    hc = acc["hex"];  rgb = acc["rgb"]
    tier_sym, tier_label, tier_color = _tier(pred_rf)
    color_word = pred_rf.split()[0].upper()
    card_bg = f"linear-gradient(135deg,rgba({rgb},0.18) 0%,rgba(13,18,32,0.97) 65%)" if dark else f"linear-gradient(135deg,rgba({rgb},0.12) 0%,rgba(248,250,252,0.98) 65%)"
    sub_clr = "#94A3B8" if dark else "#64748B"
    agree_html = (
        f'<span style="color:#16A34A;font-size:0.72rem;font-weight:600;">✓ Both models agree</span>'
        if pred_rf == pred_knn else
        f'<span style="color:#D97706;font-size:0.72rem;font-weight:500;">'
        f'⚡ RF: {pred_rf} · KNN: {pred_knn}</span>'
    )
    stats = "".join([
        _kv_stat("NM PEAK", f"{data['Peak_Lambda']:.1f}", hc, rgb),
        _kv_stat("Vf",      f"{data['Vf']:.2f} V",       hc, rgb),
        _kv_stat("rel PCE", f"{data['rel_PCE']:.2f}%",   hc, rgb),
        _kv_stat("rel EQE", f"{data['rel_EQE']:.2f}%",   hc, rgb),
    ])
    return f"""
    <div style="background:{card_bg};
                border:1px solid rgba({rgb},0.35);border-radius:18px;
                padding:1.5rem 1.8rem;margin-bottom:1rem;
                box-shadow:0 4px 32px rgba({rgb},0.18),inset 0 1px 0 {'rgba(255,255,255,0.05)' if dark else 'rgba(255,255,255,0.9)'};
                position:relative;overflow:hidden;">
      <div style="position:absolute;top:-30px;right:-30px;width:160px;height:160px;
                  background:radial-gradient(circle,rgba({rgb},0.1),transparent 70%);
                  border-radius:50%;pointer-events:none;"></div>
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:1rem;">
        <div>
          <div style="font-family:Space Grotesk,sans-serif;font-size:0.62rem;font-weight:600;
                      color:{sub_clr};letter-spacing:0.2em;text-transform:uppercase;">
            CLASSIFICATION RESULT</div>
          <div style="font-family:Rajdhani,sans-serif;font-size:3.4rem;font-weight:700;
                      color:{hc};line-height:1.05;margin-top:0.05rem;">{color_word}</div>
          <div style="font-family:Space Grotesk,sans-serif;font-size:0.95rem;font-weight:600;
                      color:{tier_color};letter-spacing:0.06em;margin-top:0.1rem;">
            {tier_sym} {tier_label}</div>
          <div style="margin-top:0.45rem;">{agree_html}</div>
        </div>
        <div style="display:flex;gap:0.7rem;flex-wrap:wrap;align-items:center;">{stats}</div>
      </div>
    </div>"""

def _physics_html(data, acc, dark=True):
    hc = acc["hex"]
    bg_grid  = "#0D1220"                          if dark else "#F8FAFC"
    border_c = "rgba(255,255,255,0.07)"           if dark else "rgba(0,0,0,0.08)"
    br_inner = "rgba(255,255,255,0.06)"           if dark else "rgba(0,0,0,0.07)"
    lbl_clr  = "#475569"                          if dark else "#64748B"
    val_clr  = "#F1F5F9"                          if dark else "#0F172A"
    unit_clr = "#475569"                          if dark else "#64748B"
    items = [
        ("L10 Power",       f"{data['L10']:.5f}",       "mW/cm²"),
        ("L30 Power",       f"{data['L30']:.5f}",       "mW/cm²"),
        ("Slope",           f"{data['Slope']:.5f}",     ""),
        ("Linearity",       f"{data['Linearity']:.4f}", ""),
        ("Forward Voltage", f"{data['Vf']:.2f}",        "V"),
        ("Peak Wavelength", f"{data['Peak_Lambda']:.1f}","nm"),
        ("Red",             f"{data['Red_pct']:.2f}",   "%"),
        ("Green",           f"{data['Green_pct']:.2f}", "%"),
        ("Blue",            f"{data['Blue_pct']:.2f}",  "%"),
        ("rel PCE",         f"{data['rel_PCE']:.5f}",   "%"),
        ("rel EQE",         f"{data['rel_EQE']:.5f}",   "%"),
    ]
    n = len(items)
    last_row_idx = ((n - 1) // 2) * 2
    cells = ""
    for i, (lbl, val, unit) in enumerate(items):
        br = f"border-right:1px solid {br_inner};" if i % 2 == 0 else ""
        bb = "" if i >= last_row_idx else f"border-bottom:1px solid {br_inner};"
        unit_html = (f"<span style='font-family:Space Grotesk,sans-serif;font-size:0.8rem;"
                     f"color:{unit_clr};margin-left:5px;font-weight:400;'>{unit}</span>") if unit else ""
        cells += (
            f"<div style='padding:0.85rem 1.1rem;{br}{bb}'>"
            f"<div style='font-family:Space Grotesk,sans-serif;font-size:0.6rem;"
            f"color:{lbl_clr};text-transform:uppercase;letter-spacing:0.12em;"
            f"margin-bottom:0.35rem;'>{lbl}</div>"
            f"<div style='font-family:Rajdhani,sans-serif;font-size:1.65rem;"
            f"font-weight:600;color:{val_clr};line-height:1.1;'>{val}{unit_html}</div>"
            f"</div>"
        )
    return (f"<div style='display:grid;grid-template-columns:1fr 1fr;"
            f"background:{bg_grid};border-radius:14px;overflow:hidden;"
            f"border:1px solid {border_c};'>{cells}</div>")

def _simple_badge(pred, conf, acc):
    hc = acc["hex"];  rgb = acc["rgb"]
    tier_sym, tier_label, tier_color = _tier(pred)
    return (f"<div style='background:rgba({rgb},0.06);border:1px solid rgba({rgb},0.2);"
            f"border-radius:14px;padding:1rem 1.3rem;margin-bottom:0.6rem;"
            f"box-shadow:0 2px 14px rgba({rgb},0.1);'>"
            f"<div style='font-family:Rajdhani,sans-serif;font-size:2rem;font-weight:700;"
            f"color:{hc};'>{pred}</div>"
            f"<div style='font-family:Space Grotesk,sans-serif;font-size:0.8rem;font-weight:600;"
            f"color:{tier_color};margin-top:0.15rem;'>{tier_sym} {tier_label}</div></div>")

# ════════════════════════════════════════════════════════════════════
#  RENDER FUNCTION
# ════════════════════════════════════════════════════════════════════
def render_result(container, pred, conf, data, model_label, key="gauge"):
    dark = st.session_state.get("theme", "dark") == "dark"
    acc = _accent(pred);  hc = acc["hex"];  rgb = acc["rgb"]
    tier_sym, tier_label, tier_color = _tier(pred)
    color_word = pred.split()[0].upper()
    card_bg  = f"linear-gradient(135deg,rgba({rgb},0.18) 0%,rgba(13,18,32,0.97) 65%)" if dark else f"linear-gradient(135deg,rgba({rgb},0.12) 0%,rgba(248,250,252,0.98) 65%)"
    sub_clr  = "#475569" if dark else "#64748B"
    with container.container():
        st.markdown(f"""
        <div style="background:{card_bg};
                    border:1px solid rgba({rgb},0.35);border-radius:18px;
                    padding:1.4rem 1.8rem;margin-bottom:1rem;
                    box-shadow:0 4px 32px rgba({rgb},0.18),inset 0 1px 0 {'rgba(255,255,255,0.05)' if dark else 'rgba(255,255,255,0.8)'};
                    position:relative;overflow:hidden;">
          <div style="position:absolute;top:-30px;right:-30px;width:160px;height:160px;
                      background:radial-gradient(circle,rgba({rgb},0.18),transparent 70%);
                      border-radius:50%;pointer-events:none;"></div>
          <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:1rem;">
            <div>
              <div style="font-family:Space Grotesk,sans-serif;font-size:0.6rem;font-weight:600;
                          color:{sub_clr};letter-spacing:0.2em;text-transform:uppercase;margin-bottom:0.2rem;">
                CLASSIFICATION · {model_label}</div>
              <div style="font-family:Rajdhani,sans-serif;font-size:3.2rem;font-weight:700;
                          color:{hc};line-height:1.05;">{color_word}</div>
              <div style="font-family:Space Grotesk,sans-serif;font-size:0.92rem;font-weight:600;
                          color:{tier_color};letter-spacing:0.06em;margin-top:0.1rem;">
                {tier_sym} {tier_label}</div>
            </div>
            <div style="display:flex;gap:0.6rem;flex-wrap:wrap;align-items:center;">
              {_kv_stat("NM PEAK", f"{data['Peak_Lambda']:.1f}", hc, rgb)}
              {_kv_stat("Vf", f"{data['Vf']:.2f}V", hc, rgb)}
              {_kv_stat("rel PCE", f"{data['rel_PCE']:.3f}%", hc, rgb)}
              {_kv_stat("rel EQE", f"{data['rel_EQE']:.3f}%", hc, rgb)}
            </div>
          </div>
        </div>""", unsafe_allow_html=True)
        c_g, c_p = st.columns([1, 1.2])
        with c_g:
            st.markdown(_slabel("CONFIDENCE SCORE", dark=dark), unsafe_allow_html=True)
            st.plotly_chart(_gauge_fig(conf, hc, dark=dark), use_container_width=True,
                            config={"displayModeBar": False}, key=key)
        with c_p:
            st.markdown(_physics_html(data, acc, dark=dark), unsafe_allow_html=True)

# ════════════════════════════════════════════════════════════════════
#  SIDEBAR
# ════════════════════════════════════════════════════════════════════
_sb_title_clr = "#F1F5F9" if _is_dark else "#0F172A"
_sb_sub_clr   = "#94A3B8" if _is_dark else "#64748B"
st.sidebar.markdown(f"""
<div style="padding:0.8rem 0 0.4rem;">
  <div style="font-family:Rajdhani,sans-serif;font-size:1.3rem;font-weight:700;
              color:{_sb_title_clr};letter-spacing:0.03em;line-height:1.2;">
    💡 Optical Quality Analysis
  </div>
  <div style="font-family:Space Grotesk,sans-serif;font-size:0.68rem;
              color:{_sb_sub_clr};letter-spacing:0.09em;text-transform:uppercase;margin-top:3px;">
    LED Classification System
  </div>
</div>""", unsafe_allow_html=True)
st.sidebar.caption(f"Dataset: `{EXCEL_FILE}`")
st.sidebar.markdown("---")

st.sidebar.subheader("🔌 Connection")
available_ports = get_com_ports()
if serial_mod is None:
    st.sidebar.error("pyserial not installed: `pip install pyserial`")
    com_port = None
elif available_ports:
    com_port = st.sidebar.selectbox("Arduino Port", available_ports)
else:
    st.sidebar.warning("No serial ports found.")
    com_port = None

baud_rate = st.sidebar.selectbox("Baud Rate", [9600,19200,38400,57600,115200], index=0)
st.sidebar.markdown("---")

with st.sidebar.expander("🔧 Sensor / PD Configuration"):
    st.caption("Defaults match .ino USER CONFIG. Change only if you swap hardware.")
    cfg = st.session_state["sensor_cfg"]
    st.markdown("**Photodiode**")
    cfg["RESISTOR_PD_OHM"] = st.number_input("RESISTOR_PD_OHM (Ω)", value=float(cfg["RESISTOR_PD_OHM"]), format="%.1f", step=100.0)
    cfg["PD_AREA_MM2"]     = st.number_input("PD_AREA_MM2 (mm²)",    value=float(cfg["PD_AREA_MM2"]),     format="%.2f", step=0.5)
    cfg["K_UI_PER_mWCM2"]  = st.number_input("K_UI_PER_mWCM2",       value=float(cfg["K_UI_PER_mWCM2"]),  format="%.4f", step=0.0001)
    cfg["LAMBDA_REF_NM"]   = st.number_input("LAMBDA_REF_NM (nm)",   value=float(cfg["LAMBDA_REF_NM"]),   format="%.1f", step=10.0)
    st.markdown("**Spectral Sensitivity S(λ)**")
    sens_df = pd.DataFrame({"Wavelength_nm":[float(x) for x in cfg["SENS_X"]],
                             "S_rel":        [float(y) for y in cfg["SENS_Y"]]})
    edited_sens = st.data_editor(sens_df, num_rows="dynamic", use_container_width=True,
        column_config={"Wavelength_nm":st.column_config.NumberColumn("λ (nm)",format="%.0f"),
                       "S_rel":        st.column_config.NumberColumn("S_rel", format="%.3f")},
        key="sens_editor")
    cfg["SENS_X"] = [float(v) for v in edited_sens["Wavelength_nm"].tolist()]
    cfg["SENS_Y"] = [float(v) for v in edited_sens["S_rel"].tolist()]
    st.markdown("**RGB Sensor (TCS34725)**")
    wc1, wc2 = st.columns(2)
    with wc1:
        st.caption("Correction weights")
        cfg["W_RED"] = st.number_input("W_RED", value=float(cfg["W_RED"]), format="%.5f", step=0.00001)
        cfg["W_GRN"] = st.number_input("W_GRN", value=float(cfg["W_GRN"]), format="%.5f", step=0.00001)
        cfg["W_BLU"] = st.number_input("W_BLU", value=float(cfg["W_BLU"]), format="%.5f", step=0.00001)
    with wc2:
        st.caption("Centre wavelengths")
        cfg["LAM_R_NM"] = st.number_input("LAM_R (nm)", value=float(cfg["LAM_R_NM"]), format="%.1f", step=1.0)
        cfg["LAM_G_NM"] = st.number_input("LAM_G (nm)", value=float(cfg["LAM_G_NM"]), format="%.1f", step=1.0)
        cfg["LAM_B_NM"] = st.number_input("LAM_B (nm)", value=float(cfg["LAM_B_NM"]), format="%.1f", step=1.0)
    if st.button("↺ Reset to Defaults"):
        st.session_state["sensor_cfg"] = DEFAULT_SENSOR_CONFIG.copy()
        st.rerun()

st.session_state["sensor_cfg"] = cfg

# ════════════════════════════════════════════════════════════════════
#  PAGE HEADER + MODE BUTTONS
# ════════════════════════════════════════════════════════════════════
_hdr_border = "rgba(255,255,255,0.08)" if _is_dark else "rgba(0,0,0,0.08)"
_hdr_sub    = "#94A3B8"               if _is_dark else "#64748B"
_hdr_title  = "#F1F5F9"               if _is_dark else "#0F172A"
st.markdown(f"""
<div style="margin-bottom:1.2rem;padding-bottom:1rem;
            border-bottom:1px solid {_hdr_border};">
  <div style="font-family:Rajdhani,sans-serif;font-size:0.7rem;font-weight:600;
              color:{_hdr_sub};letter-spacing:0.18em;text-transform:uppercase;
              margin-bottom:0.3rem;">💡 PhotonIQ System</div>
  <div style="font-family:Rajdhani,sans-serif;font-size:1.75rem;font-weight:700;
              color:{_hdr_title};letter-spacing:0.02em;line-height:1.2;">
    Optical Quality Analysis and Classification of LEDs
  </div>
</div>""", unsafe_allow_html=True)

# ---> CHANGED TO CENTER THE BUTTONS AND GIVE ENOUGH WIDTH FOR A SINGLE LINE <---
_, m1, m2, _ = st.columns([1.5, 2.5, 2.5, 1.5])
with m1:
    if st.button("🔬  Dataset Collection",
                 type="primary"   if st.session_state["active_mode"]=="collect" else "secondary",
                 use_container_width=True):
        st.session_state["active_mode"] = "collect";  st.rerun()
with m2:
    if st.button("✅  Quality Testing",
                 type="primary"   if st.session_state["active_mode"]=="test" else "secondary",
                 use_container_width=True):
        st.session_state["active_mode"] = "test";  st.rerun()

st.markdown("<div style='height:0.4rem'></div>", unsafe_allow_html=True)
active_mode = st.session_state["active_mode"]

# ════════════════════════════════════════════════════════════════════
#  THEME COLOR SHORTHANDS (used in inline HTML below)
# ════════════════════════════════════════════════════════════════════
_t = st.session_state.get("theme", "dark")
_dark = _t == "dark"
_c_title  = "#F1F5F9" if _dark else "#0F172A"   # section headings
_c_sub    = "#64748B" if _dark else "#475569"   # subtitles / captions
_c_muted  = "#94A3B8" if _dark else "#64748B"   # muted labels
_c_step   = "#2563EB"                           # step numbers (same both themes)
_c_border = "rgba(255,255,255,0.08)" if _dark else "rgba(0,0,0,0.08)"
_c_badge_bg  = "rgba(255,255,255,0.07)" if _dark else "rgba(37,99,235,0.08)"
_c_badge_br  = "rgba(255,255,255,0.1)"  if _dark else "rgba(37,99,235,0.2)"

# ════════════════════════════════════════════════════════════════════
#  MODE A — DATASET COLLECTION
# ════════════════════════════════════════════════════════════════════
if active_mode == "collect":
    st.markdown(f"""
    <div style="display:flex;align-items:center;gap:0.6rem;margin-bottom:0.3rem;">
      <span style="font-size:1.15rem;">🔬</span>
      <span style="font-family:Rajdhani,sans-serif;font-size:1.25rem;font-weight:700;
                   color:{_c_title};letter-spacing:0.03em;">Dataset Collection</span>
    </div>
    <p style="font-family:Space Grotesk,sans-serif;font-size:0.85rem;color:{_c_sub};
              margin-bottom:0.5rem;">
      Follow the steps below to collect, review, and save samples into the master dataset.
    </p>""", unsafe_allow_html=True)
    st.markdown("---")

    st.markdown(f"""<div style="font-family:Rajdhani,sans-serif;font-size:1.05rem;font-weight:700;
    color:{_c_step};letter-spacing:0.03em;margin:0.8rem 0 0.4rem;">
    ① &nbsp;LED Class</div>""", unsafe_allow_html=True)
    existing_classes = get_existing_classes()
    class_mode = st.radio("", ["Use existing class","Create new class"],
                          horizontal=True, label_visibility="collapsed")
    led_class = None
    if class_mode == "Use existing class":
        if existing_classes: led_class = st.selectbox("Select Sheet / Class", existing_classes)
        else: st.warning(f"`{EXCEL_FILE}` has no sheets yet. Create a new class.")
    else:
        new_name = st.text_input("New Class Name", placeholder="e.g. Blue Premium")
        if new_name:
            led_class = new_name
            if new_name in existing_classes:
                st.warning(f"'{new_name}' already exists — data will be appended.")

    st.markdown(f"""<div style="font-family:Rajdhani,sans-serif;font-size:1.05rem;font-weight:700;
    color:{_c_step};letter-spacing:0.03em;margin:0.8rem 0 0.4rem;">
    ② &nbsp;Target Sample Count</div>""", unsafe_allow_html=True)
    target_count = int(st.number_input("Samples to collect", min_value=1, max_value=500, value=20, step=1))

    st.markdown(f"""<div style="font-family:Rajdhani,sans-serif;font-size:1.05rem;font-weight:700;
    color:{_c_step};letter-spacing:0.03em;margin:0.8rem 0 0.4rem;">
    ③ &nbsp;Collect from Arduino</div>""", unsafe_allow_html=True)
    already = len(st.session_state["collected_samples"])
    needed  = target_count - already

    pc, rc = st.columns([3,1])
    with pc:
        st.progress(min(already/target_count, 1.0),
                    text=f"{'Target reached!' if needed<=0 else f'Collected {already} / {target_count}'}")
    with rc:
        if st.button("🗑 Reset"):
            st.session_state["collected_samples"] = []
            st.session_state["collection_done"]   = False
            st.rerun()

    can_collect   = com_port is not None and led_class is not None and needed > 0
    start_collect = st.button(
        f"▶ {'Continue' if already>0 else 'Start'} Collecting  ({max(needed,0)} remaining)",
        type="primary", disabled=not can_collect)
    if not can_collect and needed > 0:
        if com_port  is None: st.caption("⚠ Connect Arduino to enable collection.")
        if led_class is None: st.caption("⚠ Select or create a class first.")

    live_ph = st.empty();  prog_ph = st.empty()

    if start_collect:
        try:
            ser = serial_mod.Serial(com_port, baud_rate, timeout=2)
            time.sleep(2);  ser.reset_input_buffer()
            collected_this_run = 0
            while collected_this_run < needed:
                raw_line = ser.readline().decode("utf-8", errors="ignore").strip()
                if not raw_line: continue
                data = parse_arduino_line(raw_line, st.session_state["sensor_cfg"])
                if data is None: continue
                if data is NO_LED_SENTINEL:
                    live_ph.warning("⚠️ No LED connected — waiting...")
                    continue
                st.session_state["collected_samples"].append(data)
                collected_this_run += 1
                total_now = already + collected_this_run
                prog_ph.progress(total_now/target_count,
                                 text=f"Collecting... {total_now} / {target_count}")
                with live_ph.container():
                    st.caption(f"Latest reading — sample #{total_now}")
                    r1,r2,r3,r4 = st.columns(4)
                    r1.metric("L10 (mW/cm²)", f"{data['L10']:.5f}")
                    r1.metric("L30 (mW/cm²)", f"{data['L30']:.5f}")
                    r2.metric("Slope",         f"{data['Slope']:.5f}")
                    r2.metric("Linearity",     f"{data['Linearity']:.4f}")
                    r3.metric("Wavelength",    f"{data['Peak_Lambda']:.1f} nm")
                    r3.metric("Vf",            f"{data['Vf']:.2f} V")
                    r4.metric("Red %",         f"{data['Red_pct']:.2f}")
                    r4.metric("Green %",       f"{data['Green_pct']:.2f}")
                    r4.metric("Blue %",        f"{data['Blue_pct']:.2f}")
            ser.close()
            st.session_state["collection_done"] = True
            st.rerun()
        except Exception as e:
            st.error(f"Serial error: {e}")

    if st.session_state["collected_samples"]:
        st.markdown(f"""<div style="font-family:Rajdhani,sans-serif;font-size:1.05rem;font-weight:700;
        color:{_c_step};letter-spacing:0.03em;margin:0.8rem 0 0.4rem;">
        ④ &nbsp;Review &amp; Delete Bad Samples</div>""", unsafe_allow_html=True)
        st.caption("Tick rows to delete, click Remove Selected, then refill.")
        df_collected = pd.DataFrame(st.session_state["collected_samples"])
        df_display   = df_collected.copy()
        df_display.insert(0, "Delete?", False)
        df_display.index = range(1, len(df_display)+1)
        edited = st.data_editor(df_display, use_container_width=True, num_rows="fixed",
            column_config={
                "Delete?":     st.column_config.CheckboxColumn("Delete?", default=False),
                "L10":         st.column_config.NumberColumn(format="%.5f"),
                "L30":         st.column_config.NumberColumn(format="%.5f"),
                "Slope":       st.column_config.NumberColumn(format="%.6f"),
                "Linearity":   st.column_config.NumberColumn(format="%.4f"),
                "Peak_Lambda": st.column_config.NumberColumn("λ (nm)",      format="%.1f"),
                "Red_pct":     st.column_config.NumberColumn("Red %",       format="%.2f"),
                "Green_pct":   st.column_config.NumberColumn("Green %",     format="%.2f"),
                "Blue_pct":    st.column_config.NumberColumn("Blue %",      format="%.2f"),
                "Vf":          st.column_config.NumberColumn(format="%.2f"),
                "rel_PCE":     st.column_config.NumberColumn("rel PCE (%)", format="%.4f"),
                "rel_EQE":     st.column_config.NumberColumn("rel EQE (%)", format="%.4f"),
            })
        to_delete = edited[edited["Delete?"]==True].index.tolist()
        n_delete  = len(to_delete)
        n_keep    = len(df_collected) - n_delete
        d1, d2 = st.columns([1,3])
        with d1:
            if st.button(f"Remove {n_delete} row(s)", disabled=(n_delete==0)):
                kept = [s for i,s in enumerate(st.session_state["collected_samples"])
                        if (i+1) not in to_delete]
                st.session_state["collected_samples"] = kept
                st.session_state["collection_done"]   = False
                st.rerun()
        with d2:
            if n_keep < target_count:
                st.warning(f"After removal: {n_keep} / {target_count}. Collect {target_count-n_keep} more.")
            else:
                st.success(f"All {n_keep} samples look good. Ready to save.")

        st.markdown(f"""<div style="font-family:Rajdhani,sans-serif;font-size:1.05rem;font-weight:700;
        color:{_c_step};letter-spacing:0.03em;margin:0.8rem 0 0.4rem;">
        ⑤ &nbsp;Save to Dataset</div>""", unsafe_allow_html=True)
        save_ok = n_delete==0 and n_keep>=1 and led_class
        if st.button("💾 Save to Data Sheet", type="primary", disabled=not save_ok):
            df_to_save = pd.DataFrame(st.session_state["collected_samples"])
            try:
                append_to_excel(led_class, df_to_save)
                st.success(f"Saved {len(df_to_save)} samples → sheet '{led_class}' in `{find_excel()}`.")
                st.session_state["collected_samples"] = []
                st.session_state["collection_done"]   = False
                st.balloons()
            except PermissionError:
                st.error(f"Permission denied on `{find_excel()}`. Close it in Excel and retry.")
            except Exception as e:
                st.error(f"Save failed: {e}")
        if not save_ok and n_delete > 0:
            st.caption("Remove selected rows first, then save.")

    st.markdown("---")
    st.markdown(f"""<div style="display:flex;align-items:center;gap:0.6rem;margin-bottom:0.3rem;">
    <span style="font-size:1.1rem;">🧠</span>
    <span style="font-family:Rajdhani,sans-serif;font-size:1.2rem;font-weight:700;
                 color:{_c_title};letter-spacing:0.03em;">Train / Retrain Model</span>
    </div>""", unsafe_allow_html=True)
    st.markdown(f"<p style='font-family:Space Grotesk,sans-serif;font-size:0.83rem;"
                f"color:{_c_sub};margin-bottom:0.5rem;'>"
                "Run after saving new data to update both classifiers.</p>",
                unsafe_allow_html=True)
    if st.button("🚀 Train Model Now", type="primary"):
        if not os.path.exists(TRAIN_FILE):
            st.error(f"`{TRAIN_FILE}` not found.")
        else:
            with st.spinner("Training — please wait..."):
                result = subprocess.run(["python", TRAIN_FILE],
                                        capture_output=True, text=True, encoding="utf-8")
            if result.returncode == 0:
                load_models.clear()
                st.success("Models trained and saved!")
                st.code(result.stdout, language="text")
            else:
                st.error("Training failed.")
                st.code(result.stderr, language="text")

# ════════════════════════════════════════════════════════════════════
#  MODE B — QUALITY TESTING
# ════════════════════════════════════════════════════════════════════
else:
    model_rf, model_knn = try_load_models()
    if model_rf is None or model_knn is None:
        st.error("No trained models found. Switch to Dataset Collection and train first.")
        st.stop()

    # ── Classifier sub-mode buttons ──────────────────────────────────
    st.markdown(f"""<div style="font-family:Space Grotesk,sans-serif;font-size:0.62rem;
    font-weight:600;color:{_c_muted};letter-spacing:0.18em;text-transform:uppercase;
    margin-bottom:0.5rem;text-align:center;">SELECT CLASSIFIER</div>""", unsafe_allow_html=True)
    
    # ---> CHANGED TO CENTER THE BUTTONS AND GIVE ENOUGH WIDTH FOR A SINGLE LINE <---
    _, b1, b2, _ = st.columns([1.5, 2.5, 2.5, 1.5])
    with b1:
        if st.button("🌲  Random Forest",
                     type="primary" if st.session_state["active_classifier"]=="rf" else "secondary",
                     use_container_width=True):
            st.session_state["active_classifier"] = "rf";  st.rerun()
    with b2:
        if st.button("📍  KNN  (k=7)",
                     type="primary" if st.session_state["active_classifier"]=="knn" else "secondary",
                     use_container_width=True):
            st.session_state["active_classifier"] = "knn";  st.rerun()

    active_clf   = st.session_state["active_classifier"]
    active_model = model_rf if active_clf == "rf" else model_knn
    clf_label    = "🌲 Random Forest" if active_clf == "rf" else "📍 KNN (k=7)"
    clf_hex      = "#059669"          if active_clf == "rf" else "#7C3AED"

    # ── Live Classification ──────────────────────────────────────────
    st.markdown(f"""
    <div style="display:flex;align-items:center;gap:0.6rem;
                margin:1.2rem 0 0.5rem;padding-top:0.8rem;
                border-top:1px solid {_c_border};">
      <span style="font-size:1.15rem;">📡</span>
      <span style="font-family:Rajdhani,sans-serif;font-size:1.25rem;font-weight:700;
                   color:{_c_title};letter-spacing:0.03em;">Live Classification</span>
      <span style="font-family:Space Grotesk,sans-serif;font-size:0.7rem;font-weight:600;
                   color:{clf_hex};background:{_c_badge_bg};border-radius:6px;
                   padding:0.18rem 0.55rem;border:1px solid {_c_badge_br};">{clf_label}</span>
    </div>""", unsafe_allow_html=True)

    start_live = st.button("▶ Start Live Classification", type="primary",
                           disabled=(com_port is None))
    if com_port is None:
        st.caption("⚠ No Arduino detected. Select a port from the sidebar.")

    ui_main = st.empty()

    # ── Manual Test ──────────────────────────────────────────────────
    st.markdown("---")
    st.markdown(f"""
    <div style="display:flex;align-items:center;gap:0.6rem;margin-bottom:0.5rem;">
      <span style="font-size:1.15rem;">🧪</span>
      <span style="font-family:Rajdhani,sans-serif;font-size:1.25rem;font-weight:700;
                   color:{_c_title};letter-spacing:0.03em;">Manual Test</span>
      <span style="font-family:Space Grotesk,sans-serif;font-size:0.72rem;color:{_c_muted};">
        No hardware required</span>
    </div>""", unsafe_allow_html=True)

    ui_manual = st.empty()

    with st.expander("⌨️  Enter LED measurements to classify", expanded=False):
        st.caption("Slope · Linearity · λ Peak · rel PCE · rel EQE are all auto-derived from these 6 values.")
        c1, c2, c3 = st.columns(3)
        m_l10   = c1.number_input("L10 (mW/cm²)",  value=0.80071, format="%.5f", key="m_l10")
        m_l30   = c1.number_input("L30 (mW/cm²)",  value=2.41437, format="%.5f", key="m_l30")
        m_red   = c2.number_input("Red %",         value=79.68,   format="%.2f", key="m_r")
        m_green = c2.number_input("Green %",       value=6.74,    format="%.2f", key="m_g")
        m_blue  = c3.number_input("Blue %",        value=13.58,   format="%.2f", key="m_b")
        m_vf    = c3.number_input("Vf (V)",        value=2.10,    format="%.2f", key="m_vf")
        st.markdown("<div style='height:0.2rem'></div>", unsafe_allow_html=True)
        if st.button(f"Classify with {clf_label}", type="primary", key="manual_classify"):
            d    = _derive_all_from_inputs(m_l10, m_l30, m_red, m_green, m_blue, m_vf,
                                           st.session_state["sensor_cfg"])
            df_d = pd.DataFrame([d])
            pred = active_model.predict(df_d)[0]
            conf = max(active_model.predict_proba(df_d)[0]) * 100
            render_result(ui_manual, pred, conf, d, clf_label, key="gauge_manual")

    # ── Live loop ────────────────────────────────────────────────────
    if start_live:
        try:
            ser = serial_mod.Serial(com_port, baud_rate, timeout=2)
            st.success(f"Connected to {com_port}. Streaming live...")
            time.sleep(2);  ser.reset_input_buffer()
            _live_tick = 0
            while True:
                raw_line = ser.readline().decode("utf-8", errors="ignore").strip()
                if not raw_line: continue
                data = parse_arduino_line(raw_line, st.session_state["sensor_cfg"])
                if data is None: continue
                if data is NO_LED_SENTINEL:
                    ui_main.warning("⚠️ No LED connected — waiting...")
                    continue
                df_data = pd.DataFrame([data])
                pred    = active_model.predict(df_data)[0]
                conf    = max(active_model.predict_proba(df_data)[0]) * 100
                _live_tick += 1
                render_result(ui_main, pred, conf, data, clf_label, key=f"gauge_live_{_live_tick}")
                time.sleep(0.05)
        except Exception as e:
            st.error(f"Serial error: {e}\n\nClose the Arduino Serial Monitor and try again.")