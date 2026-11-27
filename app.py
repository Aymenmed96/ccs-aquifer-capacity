"""
CCS Analytical Saline Aquifer Storage Capacity & Injection Scheduler.

Streamlit web application implementing analytical saline aquifer CCS storage
capacity models, time-stepping injection scheduling, interactive charts, and
Eclipse schedule export.
"""

from __future__ import annotations

import io
import math
from typing import Dict

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

from ccs_model import (
    HAS_COOLPROP,
    NIST_CO2_50C,
    NIST_CO2_110C,
    CCSParameters,
    co2_density_kg_m3,
    combine_schedules,
    compute_cylindrical_finite,
    compute_cylindrical_infinite,
    compute_geomechanics,
    compute_linear_finite,
    generate_eclipse_schedule,
    run_sensitivity_sweep,
    run_time_schedule,
)

st.set_page_config(
    page_title="CCS Analytical Storage Capacity & Scheduler",
    page_icon="🌍",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Subtle custom styling for crisp engineering dashboard cards
st.markdown(
    """
    <style>
      .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
      div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 12px 16px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
      }
      .stTabs [data-baseweb="tab-list"] { gap: 8px; }
      .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 8px 16px;
        font-weight: 600;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


PRESETS: Dict[str, Dict] = {
    "Default (Excel Geometry + Span-Wagner EOS)": dict(
        depth_m=2000.0,
        p_init_bar=200.0,
        temp_c=110.0,
        delta_p_bar=60.0,
        duration_yr=25.0,
        dt_yr=1.0,
        permeability_md=375.0,
        porosity=0.22,
        water_viscosity_cp=0.44,
        total_compressibility_e5=8.0,
        thickness_m=100.0,
        r0_km=5.0,
        ra_km=14.0,
        sector_deg=360.0,
        lr1_km=7.3,
        lr2_km=14.6,
        la1_km=32.7,
        la2_km=0.0,
        la3_km=0.0,
        la4_km=0.0,
        density_mode="span_wagner" if HAS_COOLPROP else "nist_110c_interp",
        use_legacy_static_rho=False,
        legacy_static_rho=443.76,
    ),
    "Exact Excel Static Parity (ra=14 km, C12=443.76)": dict(
        depth_m=2000.0,
        p_init_bar=200.0,
        temp_c=110.0,
        delta_p_bar=60.0,
        duration_yr=25.0,
        dt_yr=1.0,
        permeability_md=375.0,
        porosity=0.22,
        water_viscosity_cp=0.44,
        total_compressibility_e5=8.0,
        thickness_m=100.0,
        r0_km=5.0,
        ra_km=14.0,
        sector_deg=360.0,
        lr1_km=7.3,
        lr2_km=14.6,
        la1_km=32.7,
        la2_km=0.0,
        la3_km=0.0,
        la4_km=0.0,
        density_mode="nist_110c_excel_vlookup",
        use_legacy_static_rho=True,
        legacy_static_rho=443.76,
    ),
    "Excel Frozen Macro Parity (ra=15 km -> 73.70 Mm3 / 41.19 Mt)": dict(
        depth_m=2000.0,
        p_init_bar=200.0,
        temp_c=110.0,
        delta_p_bar=60.0,
        duration_yr=25.0,
        dt_yr=1.0,
        permeability_md=375.0,
        porosity=0.22,
        water_viscosity_cp=0.44,
        total_compressibility_e5=8.0,
        thickness_m=100.0,
        r0_km=5.0,
        ra_km=15.0,
        sector_deg=360.0,
        lr1_km=7.3,
        lr2_km=14.6,
        la1_km=32.7,
        la2_km=0.0,
        la3_km=0.0,
        la4_km=0.0,
        density_mode="nist_110c_excel_vlookup",
        use_legacy_static_rho=True,
        legacy_static_rho=443.76,
    ),
    "Cooler Aquifer Reference (T=50 °C, Pi=150 bar)": dict(
        depth_m=1500.0,
        p_init_bar=150.0,
        temp_c=50.0,
        delta_p_bar=60.0,
        duration_yr=25.0,
        dt_yr=1.0,
        permeability_md=375.0,
        porosity=0.22,
        water_viscosity_cp=0.55,
        total_compressibility_e5=8.0,
        thickness_m=100.0,
        r0_km=7.3,
        ra_km=70.0,
        sector_deg=180.0,
        lr1_km=7.3,
        lr2_km=14.6,
        la1_km=32.7,
        la2_km=0.0,
        la3_km=0.0,
        la4_km=0.0,
        density_mode="span_wagner" if HAS_COOLPROP else "nist_50c_interp",
        use_legacy_static_rho=False,
        legacy_static_rho=795.94,
    ),
}


def _apply_preset(preset_name: str) -> None:
    for k, v in PRESETS[preset_name].items():
        st.session_state[k] = v


if "initialized" not in st.session_state:
    st.session_state["preset_choice"] = list(PRESETS.keys())[0]
    _apply_preset(st.session_state["preset_choice"])
    st.session_state["initialized"] = True


def build_excel_download(
    summary_df: pd.DataFrame,
    df_cyl: pd.DataFrame,
    df_lin: pd.DataFrame,
    df_comb: pd.DataFrame,
) -> bytes:
    """Export summary and schedules to a formatted in-memory .xlsx workbook."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        df_cyl.to_excel(writer, sheet_name="Cylindrical_Schedule", index=False)
        df_lin.to_excel(writer, sheet_name="Linear_Schedule", index=False)
        df_comb.to_excel(writer, sheet_name="Combined_Schedule", index=False)
    buf.seek(0)
    return buf.getvalue()


def plot_radial_geometry(r0_km: float, ra_km: float, sector_deg: float) -> go.Figure:
    """2D top-down schematic of the cylindrical store & surrounding aquifer."""
    theta = np.linspace(0, math.radians(sector_deg), 180)
    fig = go.Figure()

    # Outer aquifer
    if ra_km > r0_km:
        xa = np.concatenate(([0.0], ra_km * np.cos(theta), [0.0])) if sector_deg < 360 else ra_km * np.cos(theta)
        ya = np.concatenate(([0.0], ra_km * np.sin(theta), [0.0])) if sector_deg < 360 else ra_km * np.sin(theta)
        fig.add_trace(
            go.Scatter(
                x=xa,
                y=ya,
                fill="toself",
                fillcolor="rgba(59, 130, 246, 0.16)",
                line=dict(color="#1D4ED8", width=2),
                name=f"Aquifer (ra = {ra_km:g} km)",
            )
        )

    # Inner pressurized store
    xs = np.concatenate(([0.0], r0_km * np.cos(theta), [0.0])) if sector_deg < 360 else r0_km * np.cos(theta)
    ys = np.concatenate(([0.0], r0_km * np.sin(theta), [0.0])) if sector_deg < 360 else r0_km * np.sin(theta)
    fig.add_trace(
        go.Scatter(
            x=xs,
            y=ys,
            fill="toself",
            fillcolor="rgba(15, 98, 254, 0.42)",
            line=dict(color="#0F172A", width=2),
            name=f"Store (r0 = {r0_km:g} km)",
        )
    )

    lim = max(ra_km, r0_km) * 1.15
    fig.update_layout(
        title=f"Cylindrical Geometry ({sector_deg:g}° Sector, reD = {ra_km / r0_km:.2f})",
        xaxis=dict(title="X (km)", scaleanchor="y", scaleratio=1, range=[-lim, lim]),
        yaxis=dict(title="Y (km)", range=[-lim, lim]),
        height=340,
        margin=dict(l=20, r=20, t=42, b=30),
        legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
    )
    return fig


def plot_linear_geometry(p: CCSParameters) -> go.Figure:
    """2D top-down map of the rectangular store and up to 4 connected aquifer wings."""
    fig = go.Figure()

    # Store: [0, Lr1] x [0, Lr2]
    fig.add_trace(
        go.Scatter(
            x=[0, p.lr1_km, p.lr1_km, 0, 0],
            y=[0, 0, p.lr2_km, p.lr2_km, 0],
            fill="toself",
            fillcolor="rgba(249, 115, 22, 0.42)",
            line=dict(color="#9A3412", width=2),
            name=f"Store ({p.lr1_km:g} × {p.lr2_km:g} km)",
        )
    )

    wings = [
        ("Aquifer L1 (East)", [p.lr1_km, p.lr1_km + p.la1_km, p.lr1_km + p.la1_km, p.lr1_km, p.lr1_km], [0, 0, p.lr2_km, p.lr2_km, 0], p.la1_km),
        ("Aquifer L2 (North)", [0, p.lr1_km, p.lr1_km, 0, 0], [p.lr2_km, p.lr2_km, p.lr2_km + p.la2_km, p.lr2_km + p.la2_km, p.lr2_km], p.la2_km),
        ("Aquifer L3 (West)", [-p.la3_km, 0, 0, -p.la3_km, -p.la3_km], [0, 0, p.lr2_km, p.lr2_km, 0], p.la3_km),
        ("Aquifer L4 (South)", [0, p.lr1_km, p.lr1_km, 0, 0], [-p.la4_km, -p.la4_km, 0, 0, -p.la4_km], p.la4_km),
    ]
    for label, xw, yw, length in wings:
        if length > 0:
            fig.add_trace(
                go.Scatter(
                    x=xw,
                    y=yw,
                    fill="toself",
                    fillcolor="rgba(251, 146, 60, 0.16)",
                    line=dict(color="#EA580C", width=2, dash="dash"),
                    name=f"{label} ({length:g} km)",
                )
            )

    fig.update_layout(
        title="Linear / Rectangular Geometry (Store + Connected Aquifer Sides)",
        xaxis=dict(title="X (km)", scaleanchor="y", scaleratio=1),
        yaxis=dict(title="Y (km)"),
        height=340,
        margin=dict(l=20, r=20, t=42, b=30),
        legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
    )
    return fig


# ---------------------------------------------------------------------------
# SIDEBAR CONTROLS
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Model Parameters")

    preset = st.selectbox(
        "Load Preset",
        options=list(PRESETS.keys()),
        key="preset_choice",
        on_change=lambda: _apply_preset(st.session_state["preset_choice"]),
    )

    with st.expander("1. Reservoir & Pressure Ramp", expanded=True):
        depth_m = st.number_input("Crest Depth (m)", min_value=200.0, max_value=6000.0, step=50.0, key="depth_m")
        p_init_bar = st.number_input("Initial Pressure Pi (bar)", min_value=20.0, max_value=600.0, step=5.0, key="p_init_bar")
        temp_c = st.number_input("Reservoir Temperature (°C)", min_value=15.0, max_value=220.0, step=5.0, key="temp_c")
        delta_p_bar = st.number_input("Max Overpressure ΔP (bar)", min_value=1.0, max_value=300.0, step=5.0, key="delta_p_bar")
        duration_yr = st.number_input("Injection Duration (years)", min_value=1.0, max_value=100.0, step=1.0, key="duration_yr")
        dt_yr = st.number_input("Time Step Δt (years)", min_value=0.25, max_value=10.0, step=0.25, key="dt_yr")

    with st.expander("2. Rock, Fluid & Well Properties", expanded=True):
        permeability_md = st.number_input("Permeability k (mD)", min_value=0.1, max_value=10000.0, step=25.0, key="permeability_md")
        porosity = st.number_input("Porosity φ (fraction)", min_value=0.01, max_value=0.50, step=0.01, format="%.3f", key="porosity")
        thickness_m = st.number_input("Net Thickness h (m)", min_value=1.0, max_value=1000.0, step=10.0, key="thickness_m")
        water_viscosity_cp = st.number_input("Brine Viscosity μw (cP)", min_value=0.05, max_value=5.0, step=0.02, format="%.3f", key="water_viscosity_cp")
        total_comp_e5 = st.number_input(
            "Total Compressibility ct (×10⁻⁵ bar⁻¹)",
            min_value=0.5,
            max_value=50.0,
            step=0.5,
            format="%.2f",
            key="total_compressibility_e5",
        )
        col_w1, col_w2 = st.columns(2)
        with col_w1:
            n_wells = st.number_input("Target Wells", min_value=1, max_value=100, value=4, step=1)
        with col_w2:
            water_fvf = st.number_input("Water FVF", min_value=0.95, max_value=1.20, value=1.0038, step=0.001, format="%.4f")
        rho_surface = st.number_input("Surface CO₂ Density (kg/m³)", min_value=1.0, max_value=3.0, value=1.8604, step=0.01, format="%.4f")

    with st.expander("3. Cylindrical Geometry", expanded=False):
        r0_km = st.number_input("Store Radius r₀ (km)", min_value=0.1, max_value=100.0, step=0.5, key="r0_km")
        ra_km = st.number_input("Aquifer Radius rₐ (km)", min_value=0.1, max_value=500.0, step=1.0, key="ra_km")
        sector_deg = st.slider("Sector Angle (deg)", min_value=15.0, max_value=360.0, step=15.0, key="sector_deg")

    with st.expander("4. Linear / Rectangular Geometry", expanded=False):
        col_l1, col_l2 = st.columns(2)
        with col_l1:
            lr1_km = st.number_input("Store Lr1 (km)", min_value=0.1, max_value=200.0, step=0.5, key="lr1_km")
            la1_km = st.number_input("Aquifer La1 East (km)", min_value=0.0, max_value=500.0, step=1.0, key="la1_km")
            la3_km = st.number_input("Aquifer La3 West (km)", min_value=0.0, max_value=500.0, step=1.0, key="la3_km")
        with col_l2:
            lr2_km = st.number_input("Store Lr2 (km)", min_value=0.1, max_value=200.0, step=0.5, key="lr2_km")
            la2_km = st.number_input("Aquifer La2 North (km)", min_value=0.0, max_value=500.0, step=1.0, key="la2_km")
            la4_km = st.number_input("Aquifer La4 South (km)", min_value=0.0, max_value=500.0, step=1.0, key="la4_km")

    with st.expander("5. CO₂ Density & Geomechanics", expanded=False):
        density_labels = {
            "span_wagner": "Span–Wagner EOS (CoolProp — any P, T)" if HAS_COOLPROP else "Span–Wagner (fallback)",
            "nist_110c_interp": "NIST 110 °C Table (interpolated)",
            "nist_110c_excel_vlookup": "NIST 110 °C Table (Excel step VLOOKUP)",
            "nist_50c_interp": "NIST 50 °C Table (interpolated)",
            "constant": "Constant CO₂ Density",
        }
        density_mode = st.selectbox(
            "CO₂ Density Model (Schedule)",
            options=list(density_labels.keys()),
            format_func=lambda k: density_labels[k],
            key="density_mode",
        )
        const_rho = st.number_input(
            "Constant CO₂ Density (kg/m³)",
            min_value=50.0,
            max_value=1100.0,
            value=443.76,
            step=10.0,
            disabled=(density_mode != "constant"),
        )
        use_legacy_static = st.checkbox(
            "Override static-table ρ CO₂ (Excel C12 parity)",
            key="use_legacy_static_rho",
            help="Excel cell C12 used 443.76 kg/m³ (at ~202.8 bar). Uncheck to use density at final pressure Pi + ΔP.",
        )
        legacy_static_rho = st.number_input(
            "Static-Table ρ CO₂ Override (kg/m³)",
            min_value=50.0,
            max_value=1100.0,
            step=5.0,
            key="legacy_static_rho",
            disabled=not use_legacy_static,
        )
        st.divider()
        litho_grad = st.number_input("Lithostatic Gradient (psi/ft)", min_value=0.5, max_value=1.5, value=1.0, step=0.05)
        stress_ratio = st.number_input("(Shmin − Pp) / (Sv − Pp)", min_value=0.1, max_value=1.0, value=0.5, step=0.05)
        bhp_eclipse = st.number_input("Eclipse WCONINJE BHP Limit (bar)", min_value=50.0, max_value=600.0, value=214.9, step=5.0)


# Assemble parameter object
params = CCSParameters(
    depth_m=depth_m,
    p_init_bar=p_init_bar,
    temp_c=temp_c,
    delta_p_bar=delta_p_bar,
    duration_yr=duration_yr,
    dt_yr=dt_yr,
    permeability_md=permeability_md,
    porosity=porosity,
    water_viscosity_cp=water_viscosity_cp,
    total_compressibility_bar_inv=total_comp_e5 * 1e-5,
    thickness_m=thickness_m,
    water_fvf=water_fvf,
    rho_co2_surface_kg_m3=rho_surface,
    n_wells=int(n_wells),
    bhp_limit_eclipse_bar=bhp_eclipse,
    density_mode=density_mode,
    constant_rho_co2_kg_m3=const_rho,
    static_rho_override_kg_m3=legacy_static_rho if use_legacy_static else None,
    r0_km=r0_km,
    ra_km=ra_km,
    sector_deg=sector_deg,
    lr1_km=lr1_km,
    lr2_km=lr2_km,
    la1_km=la1_km,
    la2_km=la2_km,
    la3_km=la3_km,
    la4_km=la4_km,
    lithostatic_grad_psi_ft=litho_grad,
    stress_ratio_k0=stress_ratio,
)

# Run all core models
geo = compute_geomechanics(params)
res_cyl_inf = compute_cylindrical_infinite(params)
res_cyl_fin = compute_cylindrical_finite(params)
res_lin_fin = compute_linear_finite(params)
df_cyl = run_time_schedule(params, geometry="cylindrical")
df_lin = run_time_schedule(params, geometry="linear")
df_comb = combine_schedules(df_cyl, df_lin, n_wells=params.n_wells)


# ---------------------------------------------------------------------------
# HEADER
# ---------------------------------------------------------------------------
st.title("🌍 CCS Analytical Aquifer Storage Capacity & Injection Scheduler")
st.caption(
    f"Analytical saline aquifer CCS capacity screening & time-stepped injection scheduler • "
    f"P: **{params.p_init_bar:g} → {params.p_final_bar:g} bar** (+{params.ramp_bar_per_yr:.2f} bar/yr over {params.duration_yr:g} yr) • "
    f"T: **{params.temp_c:g} °C** • Diffusivity η: **{params.diffusivity_m2_s:.3f} m²/s**"
)

if geo.is_safe:
    st.success(
        f"**Geomechanical Check Passed:** Final pressure **{geo.p_final_bar:.1f} bar** stays below minimum horizontal stress "
        f"**Shmin = {geo.shmin_bar:.2f} bar** (Sv = {geo.sv_bar:.2f} bar; safety margin = **+{geo.safety_margin_bar:.2f} bar**)."
    )
else:
    st.error(
        f"**Geomechanical Limit Exceeded!** Final pressure **{geo.p_final_bar:.1f} bar** exceeds "
        f"**Shmin = {geo.shmin_bar:.2f} bar** by **{-geo.safety_margin_bar:.2f} bar**! Reduce ΔP or check depth/stress ratio."
    )

# Top KPI row
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric(
    "Cylindrical Finite (Volume)",
    f"{res_cyl_fin.total_mm3:.2f} Mm³",
    f"E = {res_cyl_fin.efficiency_total_pct:.2f}% | {df_cyl['Cum CO2 (Mt)'].iloc[-1]:.2f} Mt (sched)",
)
k2.metric(
    "Linear Finite (Volume)",
    f"{res_lin_fin.total_mm3:.2f} Mm³",
    f"E = {res_lin_fin.efficiency_total_pct:.2f}% | {df_lin['Cum CO2 (Mt)'].iloc[-1]:.2f} Mt (sched)",
)
k3.metric(
    "Combined Finite Complex",
    f"{res_cyl_fin.total_mm3 + res_lin_fin.total_mm3:.2f} Mm³",
    f"{df_comb['Cum CO2 (Mt)'].iloc[-1]:.2f} Mt CO₂ total",
)
k4.metric(
    "Peak Rate (Cyl / Lin)",
    f"{df_cyl['Rate (MTPA)'].max():.2f} / {df_lin['Rate (MTPA)'].max():.2f} MTPA",
    f"Combined peak: {df_comb['Rate (MTPA)'].max():.2f} MTPA",
)
k5.metric(
    "CO₂ Density (Pi → Pf)",
    f"{df_cyl['Rho CO2 (kg/m3)'].iloc[-1]:.1f} kg/m³",
    f"Starts at {co2_density_kg_m3(params.p_init_bar, params.temp_c, params.density_mode, params.constant_rho_co2_kg_m3):.1f} kg/m³",
)

# ---------------------------------------------------------------------------
# MAIN TABS
# ---------------------------------------------------------------------------
tab_overview, tab_schedule, tab_sens, tab_eclipse, tab_eos = st.tabs(
    [
        "📊 Overview & Capacity",
        "📈 Yearly Schedule (Macro)",
        "🎛️ Sensitivity Analysis",
        "💻 Eclipse Schedule Export",
        "🧪 CO₂ Properties & Parity",
    ]
)

# === TAB 1: OVERVIEW & CAPACITY ===
with tab_overview:
    summary_rows = []
    for res in (res_cyl_inf, res_cyl_fin, res_lin_fin):
        summary_rows.append(
            {
                "Model": res.name,
                "Store PV (Mm³)": round(res.store_pv_mm3, 2),
                "Aquifer PV (Mm³)": round(res.aquifer_pv_mm3, 2) if res.aquifer_pv_mm3 is not None else np.nan,
                "tD": round(res.t_d, 3),
                "WD": round(res.wd, 4),
                "Compression (Mm³)": round(res.compression_mm3, 3),
                "Outflow (Mm³)": round(res.outflow_mm3, 3),
                "Total (Mm³)": round(res.total_mm3, 3),
                "Total Mass (Mt)": round(res.total_mt, 3),
                "Efficiency E (%)": round(res.efficiency_total_pct, 3),
                "Avg Rate (m³/d)": round(res.avg_water_rate_m3_d, 1),
                "Avg Rate*FVF (m³/d)": round(res.avg_water_rate_fvf_m3_d, 1),
                "Avg CO₂ (MTPA)": round(res.avg_co2_rate_mtpa, 3),
            }
        )
    summary_rows.append(
        {
            "Model": "Combined Finite (Cyl + Lin)",
            "Store PV (Mm³)": round(res_cyl_fin.store_pv_mm3 + res_lin_fin.store_pv_mm3, 2),
            "Aquifer PV (Mm³)": round((res_cyl_fin.aquifer_pv_mm3 or 0) + (res_lin_fin.aquifer_pv_mm3 or 0), 2),
            "tD": np.nan,
            "WD": np.nan,
            "Compression (Mm³)": round(res_cyl_fin.compression_mm3 + res_lin_fin.compression_mm3, 3),
            "Outflow (Mm³)": round(res_cyl_fin.outflow_mm3 + res_lin_fin.outflow_mm3, 3),
            "Total (Mm³)": round(res_cyl_fin.total_mm3 + res_lin_fin.total_mm3, 3),
            "Total Mass (Mt)": round(res_cyl_fin.total_mt + res_lin_fin.total_mt, 3),
            "Efficiency E (%)": round(
                100.0
                * (res_cyl_fin.total_mm3 + res_lin_fin.total_mm3)
                / (res_cyl_fin.store_pv_mm3 + res_lin_fin.store_pv_mm3),
                3,
            ),
            "Avg Rate (m³/d)": round(res_cyl_fin.avg_water_rate_m3_d + res_lin_fin.avg_water_rate_m3_d, 1),
            "Avg Rate*FVF (m³/d)": round(res_cyl_fin.avg_water_rate_fvf_m3_d + res_lin_fin.avg_water_rate_fvf_m3_d, 1),
            "Avg CO₂ (MTPA)": round(res_cyl_fin.avg_co2_rate_mtpa + res_lin_fin.avg_co2_rate_mtpa, 3),
        }
    )
    summary_df = pd.DataFrame(summary_rows)

    st.subheader("Analytical Storage Capacity Comparison")
    st.caption(
        f"Static-table mass uses ρ CO₂ = **{res_cyl_fin.rho_used_kg_m3:.2f} kg/m³** "
        f"({'Excel C12 override' if params.static_rho_override_kg_m3 is not None else f'at Pf = {params.p_final_bar:g} bar'})."
    )
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    for res in (res_cyl_inf, res_cyl_fin, res_lin_fin):
        for w in res.warnings:
            st.warning(f"**{res.name}:** {w}")

    # Geometry plots + Capacity breakdown
    c_geo1, c_geo2 = st.columns(2)
    with c_geo1:
        st.plotly_chart(plot_radial_geometry(params.r0_km, params.ra_km, params.sector_deg), use_container_width=True)
    with c_geo2:
        st.plotly_chart(plot_linear_geometry(params), use_container_width=True)

    # Stacked bar chart: Compression vs Outflow
    fig_bar = go.Figure()
    models_fin = ["Finite Cylindrical", "Finite Linear", "Combined Finite"]
    comp_vals = [res_cyl_fin.compression_mm3, res_lin_fin.compression_mm3, res_cyl_fin.compression_mm3 + res_lin_fin.compression_mm3]
    out_vals = [res_cyl_fin.outflow_mm3, res_lin_fin.outflow_mm3, res_cyl_fin.outflow_mm3 + res_lin_fin.outflow_mm3]
    fig_bar.add_trace(go.Bar(name="Store Compression (Mm³)", x=models_fin, y=comp_vals, marker_color="#0F62FE"))
    fig_bar.add_trace(go.Bar(name="Aquifer Outflow (Mm³)", x=models_fin, y=out_vals, marker_color="#38BDF8"))
    fig_bar.update_layout(
        barmode="stack",
        title="Storage Volume Breakdown: Store Compression vs. Aquifer Outflow",
        yaxis_title="Stored Volume (Mm³)",
        height=320,
        margin=dict(l=20, r=20, t=42, b=30),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1.0),
    )
    st.plotly_chart(fig_bar, use_container_width=True)


# === TAB 2: YEARLY SCHEDULE (MACRO REPLACEMENT) ===
with tab_schedule:
    st.subheader("Dynamic Time-Stepped Injection Profiles (Replacing the Excel VBA Macro)")

    # Dual-axis chart replicating Excel Chart 3
    fig_ctrl = make_subplots(specs=[[{"secondary_y": True}]])
    fig_ctrl.add_trace(
        go.Bar(
            x=df_cyl["Year"],
            y=df_cyl["Q*FVF (m3/d)"],
            name="Cylindrical Rate Q*FVF (m³/d)",
            marker_color="rgba(15, 98, 254, 0.72)",
        ),
        secondary_y=False,
    )
    fig_ctrl.add_trace(
        go.Bar(
            x=df_lin["Year"],
            y=df_lin["Q*FVF (m3/d)"],
            name="Linear Rate Q*FVF (m³/d)",
            marker_color="rgba(249, 115, 22, 0.72)",
        ),
        secondary_y=False,
    )
    fig_ctrl.add_trace(
        go.Scatter(
            x=df_cyl["Year"],
            y=df_cyl["Total (Mm3)"],
            name="Cylindrical Cumulative (Mm³)",
            mode="lines+markers",
            line=dict(color="#1E3A8A", width=3),
        ),
        secondary_y=True,
    )
    fig_ctrl.add_trace(
        go.Scatter(
            x=df_lin["Year"],
            y=df_lin["Total (Mm3)"],
            name="Linear Cumulative (Mm³)",
            mode="lines+markers",
            line=dict(color="#C2410C", width=3),
        ),
        secondary_y=True,
    )
    fig_ctrl.update_layout(
        title="Yearly Control Rates (bars) & Cumulative Injection Volume (lines) — Cylindrical vs. Linear",
        barmode="group",
        height=420,
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
    )
    fig_ctrl.update_xaxes(title_text="Injection Time (years)")
    fig_ctrl.update_yaxes(title_text="Water-Equivalent Rate Q*FVF (m³/d)", secondary_y=False)
    fig_ctrl.update_yaxes(title_text="Cumulative Volume (Mm³)", secondary_y=True)
    st.plotly_chart(fig_ctrl, use_container_width=True)

    # Second row of charts: MTPA & Cum Mt + Wells
    ch1, ch2 = st.columns(2)
    with ch1:
        fig_mass = make_subplots(specs=[[{"secondary_y": True}]])
        fig_mass.add_trace(
            go.Scatter(x=df_cyl["Year"], y=df_cyl["Rate (MTPA)"], name="Cylindrical Rate (MTPA)", mode="lines+markers", line=dict(color="#0F62FE", width=2.5)),
            secondary_y=False,
        )
        fig_mass.add_trace(
            go.Scatter(x=df_lin["Year"], y=df_lin["Rate (MTPA)"], name="Linear Rate (MTPA)", mode="lines+markers", line=dict(color="#F97316", width=2.5)),
            secondary_y=False,
        )
        fig_mass.add_trace(
            go.Scatter(x=df_cyl["Year"], y=df_cyl["Cum CO2 (Mt)"], name="Cylindrical Cum (Mt)", mode="lines", line=dict(color="#1E3A8A", dash="dot", width=2)),
            secondary_y=True,
        )
        fig_mass.add_trace(
            go.Scatter(x=df_lin["Year"], y=df_lin["Cum CO2 (Mt)"], name="Linear Cum (Mt)", mode="lines", line=dict(color="#9A3412", dash="dot", width=2)),
            secondary_y=True,
        )
        fig_mass.update_layout(
            title="CO₂ Mass Rate (MTPA) & Cumulative Stored Mass (Mt)",
            height=360,
            hovermode="x unified",
            legend=dict(orientation="h", yanchor="bottom", y=-0.32, xanchor="center", x=0.5),
        )
        fig_mass.update_xaxes(title_text="Years")
        fig_mass.update_yaxes(title_text="Annual Rate (MTPA)", secondary_y=False)
        fig_mass.update_yaxes(title_text="Cumulative CO₂ (Mt)", secondary_y=True)
        st.plotly_chart(fig_mass, use_container_width=True)

    with ch2:
        fig_well = make_subplots(specs=[[{"secondary_y": True}]])
        fig_well.add_trace(
            go.Scatter(x=df_cyl["Year"], y=df_cyl["Per Well (MTPA)"], name="Cyl Per-Well Rate (MTPA)", mode="lines+markers", line=dict(color="#0F62FE")),
            secondary_y=False,
        )
        fig_well.add_trace(
            go.Scatter(x=df_lin["Year"], y=df_lin["Per Well (MTPA)"], name="Lin Per-Well Rate (MTPA)", mode="lines+markers", line=dict(color="#F97316")),
            secondary_y=False,
        )
        fig_well.add_trace(
            go.Bar(x=df_cyl["Year"], y=df_cyl["Active Wells"], name="Cyl Active Wells", marker_color="rgba(15, 98, 254, 0.22)"),
            secondary_y=True,
        )
        fig_well.update_layout(
            title=f"Per-Well Injection Rate & Active Well Ramp-Up (Target = {params.n_wells} wells)",
            height=360,
            hovermode="x unified",
            legend=dict(orientation="h", yanchor="bottom", y=-0.32, xanchor="center", x=0.5),
        )
        fig_well.update_xaxes(title_text="Years")
        fig_well.update_yaxes(title_text="Rate per Well (MTPA)", secondary_y=False)
        fig_well.update_yaxes(title_text="Active Wells", secondary_y=True, dtick=1)
        st.plotly_chart(fig_well, use_container_width=True)

    # Interactive table selector + downloads
    sched_view = st.radio(
        "Inspect Detailed Schedule Table",
        options=["Cylindrical Finite", "Linear Finite", "Combined (Cyl + Lin)"],
        horizontal=True,
    )
    active_df = {"Cylindrical Finite": df_cyl, "Linear Finite": df_lin, "Combined (Cyl + Lin)": df_comb}[sched_view]
    st.dataframe(
        active_df.style.format(
            {
                "Year": "{:.2f}",
                "dP (bar)": "{:.2f}",
                "P (bar)": "{:.2f}",
                "Compression (Mm3)": "{:.3f}",
                "Outflow (Mm3)": "{:.3f}",
                "Total (Mm3)": "{:.3f}",
                "dV (Mm3/step)": "{:.3f}",
                "Q (m3/d)": "{:,.1f}",
                "Q*FVF (m3/d)": "{:,.1f}",
                "Rho CO2 (kg/m3)": "{:.2f}",
                "Cum CO2 (Mt)": "{:.3f}",
                "Rate (MTPA)": "{:.3f}",
                "Rate (tCO2/d)": "{:,.1f}",
                "Gas Rate (Sm3/d)": "{:,.0f}",
                "Per Well (MTPA)": "{:.3f}",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            "⬇️ Download Full Results Workbook (.xlsx)",
            data=build_excel_download(summary_df, df_cyl, df_lin, df_comb),
            file_name="ccs_analytical_results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl2:
        st.download_button(
            f"⬇️ Download {sched_view} Schedule (.csv)",
            data=active_df.to_csv(index=False).encode("utf-8"),
            file_name=f"ccs_schedule_{sched_view.lower().replace(' ', '_')}.csv",
            mime="text/csv",
            use_container_width=True,
        )


# === TAB 3: SENSITIVITY ANALYSIS ===
with tab_sens:
    st.subheader("Parametric Sensitivity Analysis")
    sens_options = {
        "permeability_md": ("Permeability k (mD)", 25.0, 1500.0),
        "ra_km": ("Cylindrical Aquifer Radius ra (km)", max(params.r0_km + 1.0, 6.0), 80.0),
        "la1_km": ("Linear Aquifer Length La1 (km)", 5.0, 120.0),
        "delta_p_bar": ("Allowable Overpressure ΔP (bar)", 10.0, 150.0),
        "duration_yr": ("Injection Duration (years)", 5.0, 60.0),
        "thickness_m": ("Net Thickness h (m)", 20.0, 300.0),
        "porosity": ("Porosity φ", 0.05, 0.35),
    }

    sc1, sc2, sc3, sc4 = st.columns([2, 1, 1, 1])
    with sc1:
        sens_param = st.selectbox(
            "Parameter to Sweep",
            options=list(sens_options.keys()),
            format_func=lambda k: sens_options[k][0],
        )
    label_s, default_min, default_max = sens_options[sens_param]
    with sc2:
        s_min = st.number_input("Min", value=float(default_min))
    with sc3:
        s_max = st.number_input("Max", value=float(default_max))
    with sc4:
        s_pts = st.slider("Points", min_value=5, max_value=40, value=16)

    if s_max > s_min:
        sweep_vals = np.linspace(s_min, s_max, s_pts).tolist()
        df_sens = run_sensitivity_sweep(params, sens_param, sweep_vals)

        fig_s = make_subplots(specs=[[{"secondary_y": True}]])
        fig_s.add_trace(
            go.Scatter(x=df_sens["Value"], y=df_sens["Cyl Finite Total (Mt)"], name="Cylindrical Finite (Mt)", mode="lines+markers", line=dict(color="#0F62FE", width=3)),
            secondary_y=False,
        )
        fig_s.add_trace(
            go.Scatter(x=df_sens["Value"], y=df_sens["Lin Finite Total (Mt)"], name="Linear Finite (Mt)", mode="lines+markers", line=dict(color="#F97316", width=3)),
            secondary_y=False,
        )
        fig_s.add_trace(
            go.Scatter(x=df_sens["Value"], y=df_sens["Cyl Finite Eff (%)"], name="Cyl Efficiency (%)", mode="lines", line=dict(color="#1E3A8A", dash="dash")),
            secondary_y=True,
        )
        fig_s.add_trace(
            go.Scatter(x=df_sens["Value"], y=df_sens["Lin Finite Eff (%)"], name="Lin Efficiency (%)", mode="lines", line=dict(color="#9A3412", dash="dash")),
            secondary_y=True,
        )
        fig_s.update_layout(
            title=f"Storage Capacity & Efficiency vs. {label_s}",
            height=420,
            hovermode="x unified",
            legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
        )
        fig_s.update_xaxes(title_text=label_s)
        fig_s.update_yaxes(title_text="Stored CO₂ Mass (Mt)", secondary_y=False)
        fig_s.update_yaxes(title_text="Storage Efficiency E (%)", secondary_y=True)
        st.plotly_chart(fig_s, use_container_width=True)
        st.dataframe(df_sens.round(3), use_container_width=True, hide_index=True)
    else:
        st.warning("Please choose Max > Min for the sensitivity sweep.")


# === TAB 4: ECLIPSE SCHEDULE EXPORT ===
with tab_eclipse:
    st.subheader("Eclipse / Reservoir Simulator Schedule Generator")
    st.caption("Generates copy-pasteable `WCONINJE` / `GCONINJE` + `TSTEP` decks (fixing the missing quote in Excel's `GAS'` column).")

    ec1, ec2, ec3, ec4 = st.columns(4)
    with ec1:
        ec_sector = st.selectbox("Analytical Sector", ["Cylindrical Finite", "Linear Finite", "Combined (Cyl + Lin)"])
    with ec2:
        ec_mode = st.selectbox(
            "Keyword Format",
            options=["GCONINJE_GAS", "GCONINJE_WATER", "WCONINJE_WATER"],
            format_func=lambda k: {
                "GCONINJE_GAS": "GCONINJE (CO₂ Gas Sm³/d)",
                "GCONINJE_WATER": "GCONINJE (Water-eq m³/d)",
                "WCONINJE_WATER": "WCONINJE (Well Water-eq m³/d)",
            }[k],
        )
    with ec3:
        ec_well = st.text_input("Well Name (WCONINJE)", value="WINJ1")
    with ec4:
        ec_group = st.text_input("Group Name (GCONINJE)", value="W")

    ec_df = {"Cylindrical Finite": df_cyl, "Linear Finite": df_lin, "Combined (Cyl + Lin)": df_comb}[ec_sector]
    eclipse_text = generate_eclipse_schedule(
        ec_df,
        keyword_mode=ec_mode,
        well_name=ec_well,
        group_name=ec_group,
        bhp_limit_bar=params.bhp_limit_eclipse_bar,
        dt_yr=params.dt_yr,
    )

    st.download_button(
        "⬇️ Download Eclipse Schedule (.INC)",
        data=eclipse_text.encode("utf-8"),
        file_name=f"ccs_{ec_sector.split()[0].lower()}_{ec_mode.lower()}.INC",
        mime="text/plain",
    )
    st.code(eclipse_text, language="text")


# === TAB 5: CO2 PROPERTIES & EXCEL PARITY ===
with tab_eos:
    st.subheader("CO₂ Density Curve & Excel Verification")

    p_grid = np.linspace(max(50.0, params.p_init_bar - 50.0), max(320.0, params.p_final_bar + 40.0), 120)
    rho_eos = [co2_density_kg_m3(float(pr), params.temp_c, mode="span_wagner") for pr in p_grid]

    fig_rho = go.Figure()
    fig_rho.add_trace(
        go.Scatter(
            x=p_grid,
            y=rho_eos,
            name=f"Span–Wagner EOS at T = {params.temp_c:g} °C",
            mode="lines",
            line=dict(color="#0F62FE", width=3),
        )
    )
    fig_rho.add_trace(
        go.Scatter(
            x=[pt[0] for pt in NIST_CO2_110C],
            y=[pt[1] for pt in NIST_CO2_110C],
            name="Excel Embedded NIST Table (110 °C)",
            mode="markers",
            marker=dict(size=5, color="#DC2626"),
        )
    )
    fig_rho.add_trace(
        go.Scatter(
            x=[pt[0] for pt in NIST_CO2_50C],
            y=[pt[1] for pt in NIST_CO2_50C],
            name="Excel Embedded NIST Table (50 °C)",
            mode="markers",
            marker=dict(size=5, color="#16A34A"),
        )
    )
    fig_rho.add_vline(x=params.p_init_bar, line_dash="dash", line_color="#475569", annotation_text=f"Pi = {params.p_init_bar:g} bar")
    fig_rho.add_vline(x=params.p_final_bar, line_dash="dash", line_color="#0F62FE", annotation_text=f"Pf = {params.p_final_bar:g} bar")
    fig_rho.update_layout(
        title="Supercritical CO₂ Density vs. Pressure",
        xaxis_title="Pressure (bar)",
        yaxis_title="CO₂ Density (kg/m³)",
        height=390,
        legend=dict(orientation="h", yanchor="bottom", y=-0.28, xanchor="center", x=0.5),
    )
    st.plotly_chart(fig_rho, use_container_width=True)

    st.markdown(
        """
        ### Benchmark Parity & Improvements
        Select **`Exact Excel Static Parity`** or **`Excel Frozen Macro Parity`** in the sidebar to verify exact digit-for-digit agreement with the reference analytical spreadsheet:
        - **Cylindrical Finite (ra = 14 km):** `64.402 Mm³` (`8.294` compression + `56.109` outflow) = `28.579 Mt` at `443.76 kg/m³`.
        - **Cylindrical Frozen Macro (ra = 15 km, reD = 3.0):** `73.704 Mm³` (`8.294` compression + `65.410` outflow) = `41.192 Mt` at Year 25 (`1.964 MTPA`).
        - **Linear Finite (La1 = 32.7 km):** `56.746 Mm³` (`11.255` compression + `45.491` outflow) = `25.182 Mt` at `443.76 kg/m³`.

        **Spreadsheet issues fixed in this web app:**
        1. **Live recalculation:** Replaces the frozen VBA macro values in columns `X:Z` and `BR:BT` with instant analytical computation for any geometry, duration, or time step.
        2. **Fixed Linear CO₂ mass & gas rate:** In Excel, `BZ16:BZ40` returned `0` because of a broken exact-match `VLOOKUP` on the 50 °C table. Here, linear CO₂ mass (`Mt`), `MTPA`, and `Sm³/d` calculate properly at any temperature.
        3. **Any temperature & pressure (Span–Wagner EOS):** Uses CoolProp's NIST-reference Span–Wagner equation of state instead of being restricted to 50 °C / 110 °C tables.
        4. **Clean Eclipse syntax & zero-aquifer safety:** Fixes `GAS'` → `'GAS'` in `GCONINJE` and eliminates `#DIV/0!` when `La2..La4 = 0`.
        """
    )
