import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import io

# --- Page Config ---
st.set_page_config(
    page_title="PinchHEN Designer - Pinch Analysis Tool",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- Inject Premium Dark Mode Styles ---
st.markdown("""
<style>
    /* Dark Theme Accents */
    .reportview-container {
        background: #090d16;
    }
    .main h1 {
        font-family: 'Outfit', sans-serif;
        font-weight: 600;
        background: linear-gradient(135deg, #ffffff 40%, #06b6d4);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 2px;
    }
    .subtitle {
        color: #94a3b8;
        font-size: 0.85rem;
        margin-bottom: 20px;
    }
    
    /* Metrics Layout */
    .metric-card {
        background: rgba(15, 23, 42, 0.65);
        backdrop-filter: blur(12px);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 10px;
        padding: 15px;
        text-align: center;
        margin-bottom: 15px;
    }
    .metric-label {
        font-size: 0.75rem;
        text-transform: uppercase;
        color: #94a3b8;
        margin-bottom: 4px;
        font-weight: 500;
        letter-spacing: 0.05em;
    }
    .metric-value {
        font-size: 1.35rem;
        font-weight: 700;
        color: #f8fafc;
        font-family: 'Fira Code', monospace;
    }
    .metric-value.highlight {
        color: #a855f7;
        text-shadow: 0 0 10px rgba(168, 85, 247, 0.3);
    }
    
    /* Diagnostics Styles */
    .diag-item {
        padding: 10px 14px;
        border-radius: 8px;
        font-size: 0.8rem;
        margin-bottom: 8px;
        border: 1px solid transparent;
        display: flex;
        align-items: center;
        gap: 10px;
        line-height: 1.4;
    }
    .diag-item.success {
        background: rgba(16, 185, 129, 0.08);
        color: #a7f3d0;
        border-color: rgba(16, 185, 129, 0.15);
    }
    .diag-item.warning {
        background: rgba(245, 158, 11, 0.08);
        color: #fef08a;
        border-color: rgba(245, 158, 11, 0.15);
    }
    .diag-item.error {
        background: rgba(239, 68, 68, 0.08);
        color: #fecaca;
        border-color: rgba(239, 68, 68, 0.15);
    }
</style>
""", unsafe_allow_html=True)

# --- Preloaded Examples Data ---
EXAMPLES = {
    "example4": {
        "delta_tmin": 10.0,
        "streams": [
            {"id": "H1", "type": "hot", "Tin": 150.0, "Tout": 60.0, "MCp": 20.0},
            {"id": "H2", "type": "hot", "Tin": 150.0, "Tout": 30.0, "MCp": 80.0},
            {"id": "C1", "type": "cold", "Tin": 20.0, "Tout": 135.0, "MCp": 80.0},
            {"id": "C2", "type": "cold", "Tin": 80.0, "Tout": 140.0, "MCp": 40.0}
        ],
        "matches": [],
        "utilities": []
    },
    "example5": {
        "delta_tmin": 15.0,
        "streams": [
            {"id": "H1", "type": "hot", "Tin": 250.0, "Tout": 120.0, "MCp": 10.0},
            {"id": "H2", "type": "hot", "Tin": 200.0, "Tout": 80.0, "MCp": 20.0},
            {"id": "H3", "type": "hot", "Tin": 180.0, "Tout": 50.0, "MCp": 5.0},
            {"id": "C1", "type": "cold", "Tin": 60.0, "Tout": 180.0, "MCp": 15.0},
            {"id": "C2", "type": "cold", "Tin": 90.0, "Tout": 220.0, "MCp": 25.0}
        ],
        "matches": [],
        "utilities": []
    }
}

# --- State Initialization ---
if "data_loaded" not in st.session_state:
    st.session_state.data_loaded = False
if "delta_tmin" not in st.session_state:
    st.session_state.delta_tmin = 10.0
if "streams" not in st.session_state:
    st.session_state.streams = []
if "matches" not in st.session_state:
    st.session_state.matches = []
if "utilities" not in st.session_state:
    st.session_state.utilities = []
if "active_example" not in st.session_state:
    st.session_state.active_example = "custom"

def load_example(key):
    ex = EXAMPLES[key]
    st.session_state.delta_tmin = ex["delta_tmin"]
    st.session_state.streams = list(ex["streams"])
    st.session_state.matches = list(ex["matches"])
    st.session_state.utilities = list(ex["utilities"])
    st.session_state.active_example = key
    st.session_state.data_loaded = True

# --- Excel Parser ---
def parse_excel_upload(uploaded_file):
    try:
        xls = pd.ExcelFile(io.BytesIO(uploaded_file.read()))
        sheet_names = [s.strip().lower() for s in xls.sheet_names]
        
        # 1. Parse settings
        tmin = 10.0
        settings_idx = next((i for i, name in enumerate(sheet_names) if name == "settings"), None)
        if settings_idx is not None:
            df_settings = pd.read_excel(xls, sheet_name=xls.sheet_names[settings_idx])
            if not df_settings.empty:
                # Find row where first column contains "Tmin"
                first_col = df_settings.columns[0]
                tmin_row = df_settings[df_settings[first_col].astype(str).str.strip().str.lower() == "tmin"]
                if not tmin_row.empty:
                    val_col = df_settings.columns[1]
                    tmin = float(tmin_row.iloc[0][val_col])
        
        # 2. Parse streams
        streams_idx = next((i for i, name in enumerate(sheet_names) if name == "streams"), None)
        if streams_idx is None:
            st.sidebar.error("Could not find a sheet named 'Streams' in the workbook.")
            return False
            
        df_streams = pd.read_excel(xls, sheet_name=xls.sheet_names[streams_idx])
        if df_streams.empty:
            st.sidebar.error("The 'Streams' sheet is empty.")
            return False
            
        # Case insensitive headers matching
        cols = [c.strip().lower() for c in df_streams.columns]
        def get_col_name(possible_names):
            idx = next((i for i, name in enumerate(cols) if any(pn in name for pn in possible_names)), None)
            return df_streams.columns[idx] if idx is not None else None
            
        col_id = get_col_name(["stream", "name", "id"])
        col_type = get_col_name(["type"])
        col_tin = get_col_name(["tin", "t_in", "supply"])
        col_tout = get_col_name(["tout", "t_out", "target"])
        col_mcp = get_col_name(["mcp", "fc_p", "fcp"])
        
        if not all([col_id, col_type, col_tin, col_tout, col_mcp]):
          st.sidebar.error("Missing required headers in Streams sheet. Check for: Stream, Type, Tin, Tout, MCp.")
          return False
          
        parsed_streams = []
        for idx, row in df_streams.iterrows():
            stream_id = str(row[col_id]).strip().upper()
            stream_type = str(row[col_type]).strip().lower()
            tin = float(row[col_tin])
            tout = float(row[col_tout])
            mcp = float(row[col_mcp])
            
            if stream_type not in ["hot", "cold"]:
                st.sidebar.error(f"Row {idx+2}: Type must be 'hot' or 'cold'. Found: '{stream_type}'")
                return False
            if np.isnan(tin) or np.isnan(tout) or np.isnan(mcp):
                st.sidebar.error(f"Row {idx+2} ({stream_id}): Invalid numerical values.")
                return False
                
            parsed_streams.append({
                "id": stream_id,
                "type": stream_type,
                "Tin": tin,
                "Tout": tout,
                "MCp": mcp
            })
            
        # Success! Update State
        st.session_state.delta_tmin = tmin
        st.session_state.streams = parsed_streams
        st.session_state.matches = []
        st.session_state.utilities = []
        st.session_state.active_example = "custom"
        st.session_state.data_loaded = True
        st.sidebar.success("Excel uploaded successfully!")
        return True
    except Exception as e:
        st.sidebar.error(f"Error parsing Excel: {str(e)}")
        return False


# ==========================================================================
# CORE ALGORITHMS — PROBLEM TABLE CASCADE TARGETS
# ==========================================================================
def solve_pinch_targets():
    streams = st.session_state.streams
    delta_tmin = st.session_state.delta_tmin
    if not streams:
        return None
        
    shift = delta_tmin / 2.0
    
    # 1. Shift Temperatures
    shifted = []
    for s in streams:
        tin_s = s["Tin"] - shift if s["type"] == "hot" else s["Tin"] + shift
        tout_s = s["Tout"] - shift if s["type"] == "hot" else s["Tout"] + shift
        shifted.append({**s, "Tin_s": tin_s, "Tout_s": tout_s})
        
    # 2. Sorted Shifted Temperature List
    all_temps = set()
    for s in shifted:
        all_temps.add(s["Tin_s"])
        all_temps.add(s["Tout_s"])
    temp_list = sorted(list(all_temps), reverse=True)
    
    # 3. Fk (flowrate differences at boundary levels)
    Fk = []
    for T in temp_list:
        fk = 0.0
        for s in shifted:
            if abs(T - s["Tin_s"]) < 1e-5: fk += s["MCp"]
            if abs(T - s["Tout_s"]) < 1e-5: fk -= s["MCp"]
        Fk.append(round(fk, 6))
        
    # 4. CumFk
    CumFk = []
    cumulative = 0.0
    for fk in Fk:
        cumulative += fk
        CumFk.append(round(cumulative, 6))
        
    # 5. Qk (Interval Heat loads)
    Qk = [0.0]
    for i in range(1, len(temp_list)):
        q = CumFk[i - 1] * (temp_list[i - 1] - temp_list[i])
        Qk.append(round(q, 6))
        
    # 6. Qcas
    Qcas = []
    cumulative_q = 0.0
    for q in Qk:
        cumulative_q += q
        Qcas.append(round(cumulative_q, 6))
        
    # 7. Rcas (Revised Cascade)
    min_qcas = min(Qcas)
    Rcas = [round(q - min_qcas, 6) for q in Qcas]
    
    # Key Targets
    qh_min = Rcas[0]
    qc_min = Rcas[-1]
    pinch_idx = Rcas.index(0.0)
    pinch_shifted = temp_list[pinch_idx]
    pinch_hot = pinch_shifted + shift
    pinch_cold = pinch_shifted - shift
    
    # Min Exchangers Target
    hot_streams = [s for s in streams if s["type"] == "hot"]
    cold_streams = [s for s in streams if s["type"] == "cold"]
    above_h = [s for s in hot_streams if s["Tin"] > pinch_hot]
    above_c = [s for s in cold_streams if s["Tout"] > pinch_cold]
    below_h = [s for s in hot_streams if s["Tout"] < pinch_hot]
    below_c = [s for s in cold_streams if s["Tin"] < pinch_cold]
    
    n_above = len(above_h) + len(above_c) + 1 # + heater
    n_below = len(below_h) + len(below_c) + 1 # + cooler
    n_min = (n_above - 1) + (n_below - 1)
    
    return {
        "QHmin": qh_min,
        "QCmin": qc_min,
        "pinchShifted": pinch_shifted,
        "pinchHot": pinch_hot,
        "pinchCold": pinch_cold,
        "tempList": temp_list,
        "Rcas": Rcas,
        "nMin": n_min
    }

# ==========================================================================
# PLOTLY INTERACTIVE CHARTS
# ==========================================================================
def build_composite_coords(stream_list):
    if not stream_list:
        return [], []
    temps = sorted(list(set(
        [s["Tin"] for s in stream_list] + [s["Tout"] for s in stream_list]
    )))
    coords_T = [temps[0]]
    coords_HD = [0.0]
    cum_hd = 0.0
    
    for i in range(len(temps) - 1):
        T_low = temps[i]
        T_high = temps[i + 1]
        mcp_total = 0.0
        for s in stream_list:
            t_min_s = min(s["Tin"], s["Tout"])
            t_max_s = max(s["Tin"], s["Tout"])
            if t_min_s <= T_low and t_max_s >= T_high:
                mcp_total += s["MCp"]
        cum_hd += mcp_total * (T_high - T_low)
        coords_T.append(T_high)
        coords_HD.append(cum_hd)
        
    return coords_HD, coords_T

def get_x_at_temp(coords_HD, coords_T, target_T):
    for i in range(len(coords_T) - 1):
        T1, T2 = coords_T[i], coords_T[i + 1]
        if T1 <= target_T <= T2:
            if abs(T2 - T1) < 1e-5:
                return coords_HD[i]
            frac = (target_T - T1) / (T2 - T1)
            return coords_HD[i] + frac * (coords_HD[i + 1] - coords_HD[i])
    return 0.0

def make_composite_curves_plot(targets):
    hot_streams = [s for s in st.session_state.streams if s["type"] == "hot"]
    cold_streams = [s for s in st.session_state.streams if s["type"] == "cold"]
    if not hot_streams or not cold_streams:
        return go.Figure()
        
    hot_H, hot_T = build_composite_coords(hot_streams)
    cold_H, cold_T = build_composite_coords(cold_streams)
    
    # Shift cold curve horizontally by QC_min
    cold_H_shifted = [h + targets["QCmin"] for h in cold_H]
    
    fig = go.Figure()
    
    # Hot Composite Curve
    fig.add_trace(go.Scatter(
        x=hot_H, y=hot_T,
        mode="lines+markers",
        name="Hot Composite Curve",
        line=dict(color="#f43f5e", width=3),
        marker=dict(size=6, color="#060911", line=dict(color="#f43f5e", width=1.5)),
        hovertemplate="Duty: %{x:.1f} MW<br>Temp: %{y:.1f} °C<extra></extra>"
    ))
    
    # Cold Composite Curve
    fig.add_trace(go.Scatter(
        x=cold_H_shifted, y=cold_T,
        mode="lines+markers",
        name="Cold Composite Curve",
        line=dict(color="#06b6d4", width=3),
        marker=dict(size=6, color="#060911", line=dict(color="#06b6d4", width=1.5)),
        hovertemplate="Duty: %{x:.1f} MW<br>Temp: %{y:.1f} °C<extra></extra>"
    ))
    
    # Pinch points markers
    px_hot = get_x_at_temp(hot_H, hot_T, targets["pinchHot"])
    px_cold = get_x_at_temp(cold_H_shifted, cold_T, targets["pinchCold"])
    
    fig.add_trace(go.Scatter(
        x=[px_hot, px_cold], y=[targets["pinchHot"], targets["pinchCold"]],
        mode="markers",
        name="Pinch Point",
        marker=dict(size=10, color="#a855f7", symbol="circle"),
        hovertemplate="Pinch Point<br>Duty: %{x:.1f} MW<br>Temp: %{y:.1f} °C<extra></extra>"
    ))
    
    # Dashed vertical pinch line
    fig.add_shape(
        type="line",
        x0=px_hot, y0=targets["pinchCold"], x1=px_hot, y1=targets["pinchHot"],
        line=dict(color="#a855f7", width=1.5, dash="dash")
    )
    
    fig.update_layout(
        title="Composite Curves (T-H Diagram)",
        xaxis_title="Enthalpy Heat Duty (MW)",
        yaxis_title="Temperature (°C)",
        template="plotly_dark",
        paper_bgcolor="#090d16",
        plot_bgcolor="rgba(15, 23, 42, 0.4)",
        hovermode="closest",
        legend=dict(yanchor="top", y=0.99, xanchor="left", x=0.01)
    )
    return fig

def make_gcc_plot(targets):
    temp_list = targets["tempList"]
    Rcas = targets["Rcas"]
    
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=Rcas, y=temp_list,
        mode="lines+markers",
        name="Grand Composite Curve",
        line=dict(color="#f8fafc", width=2.5),
        marker=dict(size=5, color="#060911", line=dict(color="#f8fafc", width=1.5)),
        hovertemplate="Cascade Flow: %{x:.1f} MW<br>Shifted Temp: %{y:.1f} °C<extra></extra>"
    ))
    
    # Pinch marker (at Rcas = 0)
    fig.add_trace(go.Scatter(
        x=[0.0], y=[targets["pinchShifted"]],
        mode="markers",
        name="Pinch Point",
        marker=dict(size=10, color="#a855f7"),
        hovertemplate="Pinch Shifted Temp: %{y:.1f} °C<extra></extra>"
    ))
    
    # Horizontal line at Pinch
    fig.add_shape(
        type="line",
        x0=0.0, y0=targets["pinchShifted"], x1=max(Rcas) * 1.05, y1=targets["pinchShifted"],
        line=dict(color="#a855f7", width=1, dash="dash")
    )
    
    fig.update_layout(
        title="Grand Composite Curve (GCC)",
        xaxis_title="Cascade Heat Flow (MW)",
        yaxis_title="Shifted Temperature (°C)",
        template="plotly_dark",
        paper_bgcolor="#090d16",
        plot_bgcolor="rgba(15, 23, 42, 0.4)",
        hovermode="closest",
        legend=dict(yanchor="top", y=0.99, xanchor="right", x=0.99)
    )
    return fig

# ==========================================================================
# COUNTER-CURRENT SIMULATION & DIAGNOSTIC VALIDATOR
# ==========================================================================
def simulate_network(targets):
    streams = st.session_state.streams
    matches = st.session_state.matches
    utilities = st.session_state.utilities
    delta_tmin = st.session_state.delta_tmin
    
    # Init temperatures slot boundaries: slots 1 to 8, so index 0 to 8
    stream_temps = {}
    for s in streams:
        stream_temps[s["id"]] = [None] * 9
        
    hot_streams = [s for s in streams if s["type"] == "hot"]
    cold_streams = [s for s in streams if s["type"] == "cold"]
    
    # 1. Hot streams Left-to-Right
    for h in hot_streams:
        temps = stream_temps[h["id"]]
        temps[0] = h["Tin"]
        for slot in range(1, 9):
            match = next((m for m in matches if m["hotStreamId"] == h["id"] and m["slot"] == slot), None)
            cooler = next((u for u in utilities if u["streamId"] == h["id"] and u["slot"] == slot and u["type"] == "cooler"), None)
            
            load = 0.0
            if match: load = match["load"]
            if cooler: load = cooler["load"]
            
            temps[slot] = temps[slot - 1] - load / h["MCp"]
            
    # 2. Cold streams Right-to-Left
    for c in cold_streams:
        temps = stream_temps[c["id"]]
        temps[8] = c["Tin"]
        for slot in range(8, 0, -1):
            match = next((m for m in matches if m["coldStreamId"] == c["id"] and m["slot"] == slot), None)
            heater = next((u for u in utilities if u["streamId"] == c["id"] and u["slot"] == slot and u["type"] == "heater"), None)
            
            load = 0.0
            if match: load = match["load"]
            if heater: load = heater["load"]
            
            temps[slot - 1] = temps[slot] + load / c["MCp"]
            
    # Diagnostics & Feasibility
    diagnostics = []
    is_feasible = True
    
    actual_qh = sum(u["load"] for u in utilities if u["type"] == "heater")
    actual_qc = sum(u["load"] for u in utilities if u["type"] == "cooler")
    
    # Utility check
    if actual_qh < targets["QHmin"] - 1e-2:
        diagnostics.append({"type": "warning", "text": f"Hot utility is below target ({actual_qh:.1f} / {targets['QHmin']:.1f} MW). Additional heat required."})
    elif actual_qh > targets["QHmin"] + 1e-2:
        diagnostics.append({"type": "warning", "text": f"Hot utility exceeds target ({actual_qh:.1f} / {targets['QHmin']:.1f} MW). More heat recovery possible!"})
        
    # Stream Satisfaction check
    satisfaction = {}
    for s in streams:
        temps = stream_temps[s["id"]]
        final_temp = temps[8] if s["type"] == "hot" else temps[0]
        total_req = abs(s["Tout"] - s["Tin"]) * s["MCp"]
        
        actual_trans = (s["Tin"] - final_temp) * s["MCp"] if s["type"] == "hot" else (final_temp - s["Tin"]) * s["MCp"]
        pct = min(100.0, max(0.0, (actual_trans / (total_req or 1.0)) * 100))
        is_sat = abs(final_temp - s["Tout"]) < 1e-2
        
        satisfaction[s["id"]] = {
            "pct": pct,
            "finalTemp": final_temp,
            "isSatisfied": is_sat
        }
        
        if not is_sat:
            is_feasible = False
            diagnostics.append({"type": "error", "text": f"Stream {s['id']} unsatisfied: Outlet is {final_temp:.1f}°C (Target: {s['Tout']:.1f}°C)."})
            
    # Match approach temperature & pinch crossover validation
    for m in matches:
        h_temps = stream_temps[m["hotStreamId"]]
        c_temps = stream_temps[m["coldStreamId"]]
        
        # Match at Slot S:
        S = m["slot"]
        Th_in, Th_out = h_temps[S-1], h_temps[S]
        Tc_in, Tc_out = c_temps[S], c_temps[S-1]
        
        dt_left = Th_in - Tc_out
        dt_right = Th_out - Tc_in
        
        m["hasCrossover"] = False
        
        if dt_left < 0 or dt_right < 0:
            is_feasible = False
            m["hasCrossover"] = True
            diagnostics.append({"type": "error", "text": f"Match {m['id']} has Temp Crossover! (Left: {dt_left:.1f}°C, Right: {dt_right:.1f}°C)"})
        elif dt_left < delta_tmin or dt_right < delta_tmin:
            m["hasCrossover"] = True
            diagnostics.append({"type": "warning", "text": f"Match {m['id']} violates ΔTmin approach ({min(dt_left, dt_right):.1f}°C < {delta_tmin:.1f}°C)."})
            
        # Pinch crossover rule check (Pinch is between slot 4 and 5)
        ph, pc = targets["pinchHot"], targets["pinchCold"]
        if S <= 4: # Above Pinch
            if Th_out < ph - 1e-2 or Tc_in < pc - 1e-2:
                is_feasible = False
                diagnostics.append({"type": "error", "text": f"Match {m['id']} crosses the Pinch! Transfers heat to below-pinch region."})
        else: # Below Pinch
            if Th_in > ph + 1e-2 or Tc_out > pc + 1e-2:
                is_feasible = False
                diagnostics.append({"type": "error", "text": f"Match {m['id']} crosses the Pinch! Transfers heat from above-pinch region."})
                
    # Utility placement rules
    for u in utilities:
        if u["type"] == "heater" and u["slot"] >= 5:
            is_feasible = False
            diagnostics.append({"type": "error", "text": f"Heater {u['id']} placed below the Pinch! (No hot utility allowed below pinch)"})
        if u["type"] == "cooler" and u["slot"] <= 4:
            is_feasible = False
            diagnostics.append({"type": "error", "text": f"Cooler {u['id']} placed above the Pinch! (No cold utility allowed above pinch)"})
            
    if is_feasible and not any(d["type"] == "warning" for d in diagnostics):
        diagnostics.append({"type": "success", "text": "Feasible and optimal heat exchanger network achieved!"})
        
    return stream_temps, satisfaction, diagnostics, actual_qh, actual_qc, is_feasible


# ==========================================================================
# DYNAMIC SVG GRID GENERATOR (DRAWING THE HEN NETWORKS)
# ==========================================================================
def generate_hen_svg(stream_temps, targets):
    streams = st.session_state.streams
    matches = st.session_state.matches
    utilities = st.session_state.utilities
    
    hot_streams = [s for s in streams if s["type"] == "hot"]
    cold_streams = [s for s in streams if s["type"] == "cold"]
    
    # Horizontal dimensions
    width = 1000
    padding_left = 110
    padding_right = 110
    active_w = width - padding_left - padding_right
    col_spacing = active_w / 9.0
    
    def get_slot_x(slot_num):
        return padding_left + slot_num * col_spacing
        
    # Vertical coordinates
    stream_y = {}
    curr_y = 50
    for h in hot_streams:
        stream_y[h["id"]] = curr_y
        curr_y += 60
    curr_y += 40 # partition gap
    for c in cold_streams:
        stream_y[c["id"]] = curr_y
        curr_y += 60
        
    height = curr_y + 30
    
    svg = []
    # Header tag
    svg.append(f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" width="100%" height="{height}" style="background-color:#060911; border-radius:10px; font-family:\'Outfit\', sans-serif;">')
    
    # Gradients defs
    svg.append("""
    <defs>
      <linearGradient id="hot-grad" x1="0%" y1="0%" x2="100%" y2="0%">
        <stop offset="0%" stop-color="#f43f5e" />
        <stop offset="100%" stop-color="#ea580c" />
      </linearGradient>
      <linearGradient id="cold-grad" x1="0%" y1="0%" x2="100%" y2="0%">
        <stop offset="0%" stop-color="#2563eb" />
        <stop offset="100%" stop-color="#06b6d4" />
      </linearGradient>
    </defs>
    """)
    
    # 1. Pinch vertical line (between slot 4 and 5)
    pinch_x = (get_slot_x(4) + get_slot_x(5)) / 2.0
    svg.append(f'<line x1="{pinch_x}" y1="20" x2="{pinch_x}" y2="{height - 20}" stroke="#a855f7" stroke-width="2.5" stroke-dasharray="6 4" style="filter: drop-shadow(0 0 4px rgba(168, 85, 247, 0.8)); opacity: 0.75;" />')
    
    # 2. Streams paths
    for s in streams:
        y = stream_y[s["id"]]
        is_hot = s["type"] == "hot"
        grad = "hot-grad" if is_hot else "cold-grad"
        
        # Main Line
        svg.append(f'<line x1="{padding_left}" y1="{y}" x2="{width - padding_right}" y2="{y}" stroke="url(#{grad})" stroke-width="6" stroke-linecap="round" />')
        
        # Arrows
        ax = width - padding_right + 10 if is_hot else padding_left - 10
        arrow_d = f"M {ax-10} {y-6} L {ax} {y} L {ax-10} {y+6} Z" if is_hot else f"M {ax+10} {y-6} L {ax} {y} L {ax+10} {y+6} Z"
        color = "#ea580c" if is_hot else "#06b6d4"
        svg.append(f'<path d="{arrow_d}" fill="{color}" />')
        
        # Labels Left
        svg.append(f'<text x="{padding_left - 20}" y="{y + 4}" fill="#ffffff" font-size="12" font-weight="600" text-anchor="end">{s["id"]} [CP={s["MCp"]}]</text>')
        # Target Temp Right
        svg.append(f'<text x="{width - padding_right + 20}" y="{y + 4}" fill="#94a3b8" font-size="11" font-family="monospace" text-anchor="start">{s["Tout"]}°C</text>')
        
        # Grid temperature boundaries values
        temps = stream_temps.get(s["id"])
        if temps:
            for slot in range(9):
                tx = padding_left + 5 if slot == 0 else get_slot_x(slot)
                ty = y - 10 if is_hot else y + 20
                val = temps[slot]
                if val is not None:
                    svg.append(f'<text x="{tx}" y="{ty}" fill="#94a3b8" font-size="10" font-family="monospace" text-anchor="middle">{val:.0f}°</text>')
                    
    # 3. Exchangers matches
    for m in matches:
        x = get_slot_x(m["slot"])
        y_hot = stream_y[m["hotStreamId"]]
        y_cold = stream_y[m["coldStreamId"]]
        
        stroke_color = "#ef4444" if m.get("hasCrossover", False) else "#06b6d4"
        selected_style = "stroke:#ffffff; stroke-width:4; filter:drop-shadow(0 0 8px #ffffff);" if st.session_state.get("selected_match") == m["id"] else ""
        
        # Line connecting matches
        svg.append(f'<line x1="{x}" y1="{y_hot}" x2="{x}" y2="{y_cold}" stroke="#ffffff" stroke-width="2" stroke-dasharray="4 2" opacity="0.7" />')
        
        # Circles
        svg.append(f'<circle cx="{x}" cy="{y_hot}" r="10" fill="#060911" stroke="{stroke_color}" stroke-width="3" style="{selected_style} cursor:pointer;" />')
        svg.append(f'<circle cx="{x}" cy="{y_cold}" r="10" fill="#060911" stroke="{stroke_color}" stroke-width="3" style="{selected_style} cursor:pointer;" />')
        
        # Load text
        svg.append(f'<text x="{x + 6}" y="{(y_hot + y_cold)/2 + 3}" fill="#ffffff" font-size="10" font-family="monospace">{m["load"]:.1f} MW</text>')
        
    # 4. Utilities
    for u in utilities:
        x = get_slot_x(u["slot"])
        y = stream_y[u["streamId"]]
        is_heater = u["type"] == "heater"
        color = "#f43f5e" if is_heater else "#06b6d4"
        text = "H" if is_heater else "C"
        
        selected_style = "stroke:#ffffff; stroke-width:4; filter:drop-shadow(0 0 8px #ffffff);" if st.session_state.get("selected_utility") == u["id"] else ""
        
        svg.append(f'<circle cx="{x}" cy="{y}" r="14" fill="#060911" stroke="{color}" stroke-width="3" style="{selected_style}" />')
        svg.append(f'<text x="{x}" y="{y + 4}" fill="#ffffff" font-size="11" font-weight="700" text-anchor="middle">{text}</text>')
        
        # Load label
        ly = y - 20 if is_heater else y + 30
        svg.append(f'<text x="{x}" y="{ly}" fill="#ffffff" font-size="10" font-family="monospace" text-anchor="middle">{u["load"]:.1f} MW</text>')
        
    svg.append('</svg>')
    return "".join(svg)

# ==========================================================================
# AUTO DESIGN HEURISTICS MATCHING ALGORITHM
# ==========================================================================
def run_auto_design(targets):
    st.session_state.matches = []
    st.session_state.utilities = []
    
    hot_streams = [s for s in st.session_state.streams if s["type"] == "hot"]
    cold_streams = [s for s in st.session_state.streams if s["type"] == "cold"]
    if not hot_streams or not cold_streams:
        return
        
    ph, pc = targets["pinchHot"], targets["pinchCold"]
    
    # Calculate initial loads
    above_h = {h["id"]: max(0.0, (h["Tin"] - max(h["Tout"], ph)) * h["MCp"]) for h in hot_streams}
    above_c = {c["id"]: max(0.0, (max(c["Tout"], pc) - max(c["Tin"], pc)) * c["MCp"]) for c in cold_streams}
    below_h = {h["id"]: max(0.0, (min(h["Tin"], ph) - h["Tout"]) * h["MCp"]) for h in hot_streams}
    below_c = {c["id"]: max(0.0, (min(c["Tout"], pc) - c["Tin"]) * c["MCp"]) for c in cold_streams}
    
    match_idx = 1
    utility_idx = 1
    
    # --- ABOVE PINCH: Match streams adjacent to pinch (slot 4 down to 1) ---
    # Heuristics: CP_hot <= CP_cold
    active_above_h = [h for h in hot_streams if above_h[h["id"]] > 0]
    active_above_c = [c for c in cold_streams if above_c[c["id"]] > 0]
    
    # Sort ascending for CP_hot <= CP_cold
    active_above_h.sort(key=lambda x: x["MCp"])
    active_above_c.sort(key=lambda x: x["MCp"])
    
    slot_above = 4
    for h in reversed(active_above_h):
        for c in reversed(active_above_c):
            h_rem = above_h[h["id"]]
            c_rem = above_c[c["id"]]
            if h_rem <= 0.1 or c_rem <= 0.1:
                continue
                
            load = min(h_rem, c_rem)
            st.session_state.matches.append({
                "id": f"M{match_idx}",
                "hotStreamId": h["id"],
                "coldStreamId": c["id"],
                "load": round(load, 1),
                "slot": slot_above
            })
            match_idx += 1
            above_h[h["id"]] -= load
            above_c[c["id"]] -= load
            slot_above = max(1, slot_above - 1)
            
    # Heaters for remaining cold loads above pinch (placed at slot 1)
    for c in cold_streams:
        rem = above_c[c["id"]]
        if rem > 0.1:
            st.session_state.utilities.append({
                "id": f"U{utility_idx}",
                "streamId": c["id"],
                "type": "heater",
                "load": round(rem, 1),
                "slot": 1
            })
            utility_idx += 1
            
    # --- BELOW PINCH: Match streams adjacent to pinch (slot 5 up to 8) ---
    # Heuristics: CP_hot >= CP_cold
    active_below_h = [h for h in hot_streams if below_h[h["id"]] > 0]
    active_below_c = [c for c in cold_streams if below_c[c["id"]] > 0]
    
    # Sort descending for CP_hot >= CP_cold
    active_below_h.sort(key=lambda x: x["MCp"], reverse=True)
    active_below_c.sort(key=lambda x: x["MCp"], reverse=True)
    
    slot_below = 5
    for h in active_below_h:
        for c in active_below_c:
            h_rem = below_h[h["id"]]
            c_rem = below_c[c["id"]]
            if h_rem <= 0.1 or c_rem <= 0.1:
                continue
                
            load = min(h_rem, c_rem)
            st.session_state.matches.append({
                "id": f"M{match_idx}",
                "hotStreamId": h["id"],
                "coldStreamId": c["id"],
                "load": round(load, 1),
                "slot": slot_below
            })
            match_idx += 1
            below_h[h["id"]] -= load
            below_c[c["id"]] -= load
            slot_below = min(8, slot_below + 1)
            
    # Coolers for remaining hot loads below pinch (placed at slot 8)
    for h in hot_streams:
        rem = below_h[h["id"]]
        if rem > 0.1:
            st.session_state.utilities.append({
                "id": f"U{utility_idx}",
                "streamId": h["id"],
                "type": "cooler",
                "load": round(rem, 1),
                "slot": 8
            })
            utility_idx += 1


# ==========================================================================
# STREAMLIT USER INTERFACE LAYOUT
# ==========================================================================

# ── LANDING / UPLOAD SCREEN ──────────────────────────────────────────────
if not st.session_state.data_loaded:
    st.markdown("""
    <style>
    /* Hide default sidebar on landing */
    [data-testid="stSidebar"] { display: none; }
    .landing-wrapper {
        display: flex; flex-direction: column; align-items: center;
        justify-content: center; min-height: 80vh; text-align: center;
        padding: 40px 20px;
    }
    .landing-logo {
        font-size: 3.5rem; font-weight: 800;
        background: linear-gradient(135deg, #f43f5e, #a855f7, #06b6d4);
        -webkit-background-clip: text; -webkit-text-fill-color: transparent;
        margin-bottom: 8px; font-family: 'Outfit', sans-serif;
    }
    .landing-sub {
        color: #64748b; font-size: 1.1rem; margin-bottom: 48px;
        font-family: 'Outfit', sans-serif;
    }
    .upload-card {
        background: rgba(15,23,42,0.75); backdrop-filter: blur(20px);
        border: 1px solid rgba(168,85,247,0.3);
        border-radius: 20px; padding: 40px 50px;
        max-width: 520px; width: 100%;
        box-shadow: 0 0 40px rgba(168,85,247,0.1);
        margin-bottom: 32px;
    }
    .upload-icon { font-size: 3rem; margin-bottom: 16px; }
    .upload-title {
        color: #f8fafc; font-size: 1.25rem; font-weight: 600;
        margin-bottom: 8px; font-family: 'Outfit', sans-serif;
    }
    .upload-hint {
        color: #64748b; font-size: 0.85rem; margin-bottom: 24px;
        line-height: 1.6;
    }
    .sheet-spec {
        background: rgba(6,185,212,0.06); border: 1px solid rgba(6,185,212,0.15);
        border-radius: 10px; padding: 14px 18px;
        color: #94a3b8; font-size: 0.8rem; text-align: left;
        margin-top: 20px; line-height: 1.8;
    }
    .divider-row { color:#334155; font-size:1rem; margin: 24px 0; }
    .example-title {
        color: #94a3b8; font-size: 0.9rem; font-weight: 500;
        margin-bottom: 12px; font-family: 'Outfit', sans-serif;
    }
    </style>
    """, unsafe_allow_html=True)

    # Centered layout via columns
    _, center, _ = st.columns([1, 2, 1])
    with center:
        st.markdown('<div class="landing-logo">🔥 PinchHEN Designer</div>', unsafe_allow_html=True)
        st.markdown('<div class="landing-sub">Interactive Pinch Analysis & Heat Exchanger Network Synthesis</div>', unsafe_allow_html=True)

        st.markdown('<div class="upload-card">', unsafe_allow_html=True)
        st.markdown('<div class="upload-icon">📊</div>', unsafe_allow_html=True)
        st.markdown('<div class="upload-title">Upload Your Stream Data</div>', unsafe_allow_html=True)
        st.markdown('<div class="upload-hint">Upload an Excel workbook with your process streams and settings to get started. The app will automatically read all stream data and ΔTmin.</div>', unsafe_allow_html=True)

        uploaded_file = st.file_uploader(
            "Choose .xlsx file", type=["xlsx", "xls"],
            label_visibility="collapsed"
        )
        if uploaded_file is not None:
            if st.button("🚀  Load Stream Data", use_container_width=True, type="primary"):
                if parse_excel_upload(uploaded_file):
                    st.rerun()

        st.markdown("""
        <div class="sheet-spec">
            <b style="color:#06b6d4">📋 Required Excel format:</b><br>
            <b>Sheet 1 — Streams</b>: Stream | Type | Tin | Tout | MCp<br>
            <b>Sheet 2 — Settings</b>: Parameter | Value &nbsp;(ΔTmin in row 1)
        </div>
        """, unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="divider-row">─── or try a preloaded example ───</div>', unsafe_allow_html=True)
        st.markdown('<div class="example-title">Choose a demo dataset to explore:</div>', unsafe_allow_html=True)

        ex_col1, ex_col2 = st.columns(2)
        with ex_col1:
            if st.button("⚡ Classic 4-Stream Case", use_container_width=True):
                load_example("example4")
                st.rerun()
        with ex_col2:
            if st.button("🏭 5-Stream Refinery Case", use_container_width=True):
                load_example("example5")
                st.rerun()

    st.stop()   # <-- Don't render anything else on the landing page


# ── MAIN DASHBOARD (shown after data is loaded) ──────────────────────────

# --- Header ---
st.title("PinchHEN Designer")
st.markdown("<p class=\"subtitle\">Interactive Pinch Analysis & Heat Exchanger Network Synthesis</p>", unsafe_allow_html=True)

# Solve Targets first
targets = solve_pinch_targets()

# --- Sidebar: File Upload & Configuration ---
with st.sidebar:
    st.header("Configuration")

    # Reset / go back to upload
    if st.button("⬅ Upload New File", use_container_width=True):
        st.session_state.data_loaded = False
        st.session_state.streams = []
        st.session_state.matches = []
        st.session_state.utilities = []
        st.rerun()

    st.markdown("---")

    # Preloaded Select
    ex_options = {"example4": "Classic 4-Stream Case", "example5": "5-Stream Refinery Case", "custom": "Custom Configuration"}
    active_ex = st.selectbox(
        "Switch to Preloaded Case",
        options=list(ex_options.keys()),
        format_func=lambda x: ex_options[x],
        index=list(ex_options.keys()).index(st.session_state.active_example)
    )
    if active_ex != st.session_state.active_example and active_ex != "custom":
        load_example(active_ex)
        st.rerun()

    st.markdown("---")

    # Delta Tmin slider
    delta_tmin = st.slider(
        "Approach Temperature ΔTmin (°C)",
        min_value=5.0, max_value=40.0, step=1.0,
        value=float(st.session_state.delta_tmin)
    )
    if delta_tmin != st.session_state.delta_tmin:
        st.session_state.delta_tmin = delta_tmin
        st.rerun()

    st.markdown("---")

    # Streams list table / Data editor
    st.subheader("Process Streams")
    df_streams = pd.DataFrame(st.session_state.streams)
    if not df_streams.empty:
        edited_df = st.data_editor(
            df_streams,
            column_config={
                "id": st.column_config.TextColumn("ID", disabled=True),
                "type": st.column_config.SelectboxColumn("Type", options=["hot", "cold"]),
                "Tin": st.column_config.NumberColumn("Tin (°C)", min_value=0.0, step=1.0),
                "Tout": st.column_config.NumberColumn("Tout (°C)", min_value=0.0, step=1.0),
                "MCp": st.column_config.NumberColumn("MCp (MW/°C)", min_value=0.1, step=0.1)
            },
            num_rows="dynamic",
            use_container_width=True,
            key="streams_editor_key"
        )
        new_streams = edited_df.to_dict(orient="records")
        new_streams = [s for s in new_streams if s["id"] and s["type"] and not pd.isna(s["Tin"])]
        if new_streams != st.session_state.streams:
            st.session_state.streams = new_streams
            st.session_state.matches = []
            st.session_state.utilities = []
            st.rerun()

# --- Main Columns layout ---
col_main, col_diag = st.columns([7, 3])

with col_main:
    # Target Metrics Dashboard Row
    if targets:
        m_col1, m_col2, m_col3, m_col4 = st.columns(4)
        with m_col1:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-label">Hot Utility Target (QHmin)</div>
                <div class="metric-value">{targets['QHmin']:.1f} MW</div>
            </div>
            """, unsafe_allow_html=True)
        with m_col2:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-label">Cold Utility Target (QCmin)</div>
                <div class="metric-value">{targets['QCmin']:.1f} MW</div>
            </div>
            """, unsafe_allow_html=True)
        with m_col3:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-label">Pinch Temp (Shifted)</div>
                <div class="metric-value highlight">{targets['pinchShifted']:.1f} °C</div>
            </div>
            """, unsafe_allow_html=True)
        with m_col4:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-label">Min Exchangers (Nmin)</div>
                <div class="metric-value">{targets['nMin']} units</div>
            </div>
            """, unsafe_allow_html=True)

    # Tabs
    tab_grid, tab_cc, tab_gcc = st.tabs(["Interactive HEN Designer", "Composite Curves (T-H)", "Grand Composite Curve (GCC)"])

    # Tab 1: HEN Grid Designer
    with tab_grid:
        if targets:
            stream_temps, satisfaction, diagnostics, act_qh, act_qc, is_feasible = simulate_network(targets)

            ac_col1, ac_col2, ac_col3 = st.columns([2, 2, 4])
            with ac_col1:
                if st.button("Auto-Design Heuristics", use_container_width=True):
                    run_auto_design(targets)
                    st.rerun()
            with ac_col2:
                if st.button("Clear Design Network", use_container_width=True):
                    st.session_state.matches = []
                    st.session_state.utilities = []
                    st.session_state.selected_match = None
                    st.session_state.selected_utility = None
                    st.rerun()

            grid_svg = generate_hen_svg(stream_temps, targets)
            st.components.v1.html(grid_svg, height=350, scrolling=True)

            ed_col1, ed_col2 = st.columns(2)

            with ed_col1:
                st.subheader("Manage Exchanger Matches")
                with st.form("add_match_form", clear_on_submit=True):
                    st.write("**Add Heat Exchanger Match**")
                    hot_opt = [s["id"] for s in st.session_state.streams if s["type"] == "hot"]
                    cold_opt = [s["id"] for s in st.session_state.streams if s["type"] == "cold"]
                    c1, c2, c3, c4 = st.columns(4)
                    with c1: h_id = st.selectbox("Hot Stream", hot_opt)
                    with c2: c_id = st.selectbox("Cold Stream", cold_opt)
                    with c3: slot = st.selectbox("Slot (1-8)", list(range(1, 9)), index=3)
                    with c4: load = st.number_input("Load (MW)", min_value=0.1, step=1.0, value=10.0)
                    if st.form_submit_button("Add Match"):
                        m_id = f"M{len(st.session_state.matches) + 1}"
                        st.session_state.matches.append({
                            "id": m_id, "hotStreamId": h_id, "coldStreamId": c_id, "load": load, "slot": slot
                        })
                        st.rerun()

                if st.session_state.matches:
                    st.write("**Current Matches:**")
                    for idx, m in enumerate(st.session_state.matches):
                        c1, c2, c3 = st.columns([5, 3, 2])
                        c1.write(f"**{m['id']}**: {m['hotStreamId']} ↔ {m['coldStreamId']} (Slot {m['slot']})")
                        new_load = c2.number_input("Load (MW)", min_value=0.1, value=float(m["load"]), key=f"m_load_{m['id']}_{idx}")
                        if new_load != m["load"]:
                            m["load"] = new_load
                            st.rerun()
                        if c3.button("Delete", key=f"m_del_{m['id']}_{idx}"):
                            st.session_state.matches.pop(idx)
                            st.rerun()

            with ed_col2:
                st.subheader("Manage Utility Units")
                with st.form("add_utility_form", clear_on_submit=True):
                    st.write("**Add Utility (Heater/Cooler)**")
                    s_opt = [s["id"] for s in st.session_state.streams]
                    c1, c2, c3 = st.columns(3)
                    with c1: stream_id = st.selectbox("Stream", s_opt)
                    with c2: slot = st.selectbox("Slot (1-8)", [1, 8])
                    with c3: load = st.number_input("Load (MW)", min_value=0.1, step=10.0, value=100.0)
                    if st.form_submit_button("Add Utility"):
                        ut_id = f"U{len(st.session_state.utilities) + 1}"
                        is_hot = next(s["type"] == "hot" for s in st.session_state.streams if s["id"] == stream_id)
                        ut_type = "cooler" if is_hot else "heater"
                        st.session_state.utilities.append({
                            "id": ut_id, "streamId": stream_id, "type": ut_type, "load": load, "slot": slot
                        })
                        st.rerun()

                if st.session_state.utilities:
                    st.write("**Current Utilities:**")
                    for idx, u in enumerate(st.session_state.utilities):
                        c1, c2, c3 = st.columns([5, 3, 2])
                        c1.write(f"**{u['id']}**: {u['type'].capitalize()} on {u['streamId']} (Slot {u['slot']})")
                        new_load = c2.number_input("Load (MW)", min_value=0.1, value=float(u["load"]), key=f"u_load_{u['id']}_{idx}")
                        if new_load != u["load"]:
                            u["load"] = new_load
                            st.rerun()
                        if c3.button("Delete", key=f"u_del_{u['id']}_{idx}"):
                            st.session_state.utilities.pop(idx)
                            st.rerun()

    # Tab 2: Composite Curves
    with tab_cc:
        if targets:
            fig_cc = make_composite_curves_plot(targets)
            st.plotly_chart(fig_cc, use_container_width=True)

    # Tab 3: Grand Composite Curve
    with tab_gcc:
        if targets:
            fig_gcc = make_gcc_plot(targets)
            st.plotly_chart(fig_gcc, use_container_width=True)

# --- Right Column: Diagnostics and Satisfaction ---
with col_diag:
    st.header("Design Reports")

    if targets:
        stream_temps, satisfaction, diagnostics, act_qh, act_qc, is_feasible = simulate_network(targets)

        st.subheader("Utility Budgets")
        col_u1, col_u2 = st.columns(2)
        with col_u1:
            st.write("**Hot Utility (MW):**")
            st.write(f"Actual: {act_qh:.1f}")
            st.write(f"Target: {targets['QHmin']:.1f}")
            if act_qh > targets['QHmin'] + 0.1:
                st.warning("Heat deficit")
        with col_u2:
            st.write("**Cold Utility (MW):**")
            st.write(f"Actual: {act_qc:.1f}")
            st.write(f"Target: {targets['QCmin']:.1f}")
            if act_qc > targets['QCmin'] + 0.1:
                st.warning("Cooling deficit")

        st.subheader("Stream Satisfaction")
        for s_id, sat in satisfaction.items():
            s = next(s for s in st.session_state.streams if s["id"] == s_id)
            label = f"{s_id} ({sat['finalTemp']:.1f}°C / {s['Tout']}°C)"
            st.progress(sat["pct"] / 100.0, text=label)

        st.subheader("Feasibility Checks")
        for diag in diagnostics:
            alert_class = "success" if diag["type"] == "success" else ("warning" if diag["type"] == "warning" else "error")
            icon = "✅" if diag["type"] == "success" else ("⚠️" if diag["type"] == "warning" else "❌")
            st.markdown(f"""
            <div class="diag-item {alert_class}">
                <span>{icon}</span> <span>{diag['text']}</span>
            </div>
            """, unsafe_allow_html=True)
    else:
        st.info("Define streams in the sidebar to run analysis.")
