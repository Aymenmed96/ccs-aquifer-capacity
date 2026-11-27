"""
Analytical CCS Saline Aquifer Storage Capacity & Injection Scheduling Engine.

Faithfully implements and extends the analytical models and time-stepping macro
from `For Aymen.xlsx` (sheet `Analytic (2)`):
  1. Infinite cylindrical aquifer
  2. Finite closed cylindrical aquifer (radial store + surrounding aquifer)
  3. Finite closed linear/rectangular aquifer (up to 4 connected aquifer sides)
  4. Time-stepped yearly/custom injection schedule (replacing the VBA macro)
  5. Geomechanical fracture-pressure check (Sv, Shmin / BHPmax)
  6. CO2 thermophysical density (Span-Wagner EOS via CoolProp + embedded NIST tables)
  7. Eclipse reservoir simulator schedule export (WCONINJE / GCONINJE / TSTEP)
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Dict, List, Literal, Optional, Tuple

import numpy as np
import pandas as pd

try:
    from CoolProp.CoolProp import PropsSI

    HAS_COOLPROP = True
except Exception:  # pragma: no cover
    HAS_COOLPROP = False


# Polynomial coefficients a_0..a_7 from Excel cells N5:N12 for 1 <= tD <= 100
CYL_INF_AI: Tuple[float, ...] = (
    0.81638,
    0.85373,
    -2.7455e-2,
    1.0284e-3,
    -2.274e-5,
    2.8354e-7,
    -1.8436e-9,
    4.8534e-12,
)

# Embedded NIST CO2 density tables (Pressure [bar], Density [kg/m3]) from For Aymen.xlsx
NIST_CO2_50C: Tuple[Tuple[float, float], ...] = (
    (150.0, 699.75), (152.4, 705.51), (154.8, 711.00), (157.2, 716.25),
    (159.6, 721.27), (162.0, 726.09), (164.4, 730.72), (166.8, 735.18),
    (169.2, 739.48), (171.6, 743.63), (174.0, 747.64), (176.4, 751.52),
    (178.8, 755.28), (181.2, 758.93), (183.6, 762.48), (186.0, 765.92),
    (188.4, 769.27), (190.8, 772.53), (193.2, 775.71), (195.6, 778.80),
    (198.0, 781.83), (200.4, 784.78), (202.8, 787.66), (205.2, 790.48),
    (207.6, 793.24), (210.0, 795.94), (212.4, 798.58), (214.8, 801.17),
    (217.2, 803.71), (219.6, 806.20), (222.0, 808.64), (224.4, 811.03),
    (226.8, 813.39), (229.2, 815.70), (231.6, 817.97), (234.0, 820.20),
    (236.4, 822.40), (238.8, 824.56), (241.2, 826.68), (243.6, 828.77),
    (246.0, 830.83), (248.4, 832.86), (250.8, 834.85),
)

NIST_CO2_110C: Tuple[Tuple[float, float], ...] = (
    (150.0, 303.10), (152.4, 309.64), (154.8, 316.21), (157.2, 322.79),
    (159.6, 329.38), (162.0, 335.97), (164.4, 342.56), (166.8, 349.14),
    (169.2, 355.71), (171.6, 362.26), (174.0, 368.79), (176.4, 375.30),
    (178.8, 381.77), (181.2, 388.20), (183.6, 394.60), (186.0, 400.94),
    (188.4, 407.24), (190.8, 413.48), (193.2, 419.66), (195.6, 425.79),
    (198.0, 431.85), (200.4, 437.84), (202.8, 443.76), (205.2, 449.62),
    (207.6, 455.40), (210.0, 461.10), (212.4, 466.73), (214.8, 472.28),
    (217.2, 477.75), (219.6, 483.14), (222.0, 488.46), (224.4, 493.69),
    (226.8, 498.85), (229.2, 503.92), (231.6, 508.92), (234.0, 513.84),
    (236.4, 518.68), (238.8, 523.44), (241.2, 528.13), (243.6, 532.74),
    (246.0, 537.28), (248.4, 541.74), (250.8, 546.13), (253.2, 550.45),
    (255.6, 554.70), (258.0, 558.88), (260.4, 563.00), (262.8, 567.04),
    (265.2, 571.03), (267.6, 574.95), (270.0, 578.80), (272.4, 582.60),
    (274.8, 586.34), (277.2, 590.01), (279.6, 593.64), (282.0, 597.20),
    (284.4, 600.71), (286.8, 604.17), (289.2, 607.57), (291.6, 610.93),
    (294.0, 614.23), (296.4, 617.49), (298.8, 620.70), (301.2, 623.86),
)

DensityMode = Literal[
    "span_wagner",
    "nist_110c_interp",
    "nist_110c_excel_vlookup",
    "nist_50c_interp",
    "constant",
]


@dataclass
class CCSParameters:
    """All common, cylindrical, linear, geomechanical, and scheduling inputs."""

    # Common reservoir & fluid parameters (B3:C13)
    depth_m: float = 2000.0
    p_init_bar: float = 200.0
    temp_c: float = 110.0
    delta_p_bar: float = 60.0
    duration_yr: float = 25.0
    dt_yr: float = 1.0
    permeability_md: float = 375.0
    porosity: float = 0.22
    water_viscosity_cp: float = 0.44
    total_compressibility_bar_inv: float = 8.0e-5
    thickness_m: float = 100.0

    # Fluid & well conversion constants
    water_fvf: float = 1.0038
    rho_co2_surface_kg_m3: float = 1.8604
    n_wells: int = 4
    bhp_limit_eclipse_bar: float = 214.9

    # CO2 density model
    density_mode: DensityMode = "span_wagner"
    constant_rho_co2_kg_m3: float = 443.76
    static_rho_override_kg_m3: Optional[float] = None  # None -> use density at P_final

    # Cylindrical geometry (B17:C19)
    r0_km: float = 5.0
    ra_km: float = 14.0
    sector_deg: float = 360.0

    # Linear / rectangular geometry (B49:D52)
    lr1_km: float = 7.3
    lr2_km: float = 14.6
    la1_km: float = 32.7
    la2_km: float = 0.0
    la3_km: float = 0.0
    la4_km: float = 0.0

    # Geomechanical parameters (B36:C41)
    lithostatic_grad_psi_ft: float = 1.0
    stress_ratio_k0: float = 0.5  # (Shmin - Ppore) / (Sv - Ppore)

    @property
    def p_final_bar(self) -> float:
        return self.p_init_bar + self.delta_p_bar

    @property
    def ramp_bar_per_yr(self) -> float:
        return self.delta_p_bar / self.duration_yr if self.duration_yr > 0 else 0.0

    @property
    def permeability_m2(self) -> float:
        # Excel formula E8 = C8 / 1e15
        return self.permeability_md * 1e-15

    @property
    def water_viscosity_pa_s(self) -> float:
        return self.water_viscosity_cp / 1000.0

    @property
    def total_compressibility_pa_inv(self) -> float:
        return self.total_compressibility_bar_inv / 1e5

    @property
    def diffusivity_m2_s(self) -> float:
        return (
            self.permeability_m2
            / (self.porosity * self.water_viscosity_pa_s * self.total_compressibility_pa_inv)
        )

    @property
    def duration_s(self) -> float:
        # Excel formula E7 = C7 * 365 * 24 * 3600
        return self.duration_yr * 365.0 * 24.0 * 3600.0

    @property
    def sector_fraction(self) -> float:
        return self.sector_deg / 360.0


def co2_density_kg_m3(
    p_bar: float,
    temp_c: float,
    mode: DensityMode = "span_wagner",
    constant_rho: float = 443.76,
) -> float:
    """Return CO2 density [kg/m3] at (p_bar, temp_c) using the selected model."""
    if mode == "constant":
        return float(constant_rho)

    if mode == "nist_110c_excel_vlookup":
        # Exact Excel approximate VLOOKUP(..., TRUE) behavior on NIST 110 C table
        pressures = [pt[0] for pt in NIST_CO2_110C]
        densities = [pt[1] for pt in NIST_CO2_110C]
        if p_bar < pressures[0]:
            return 0.0
        idx = int(np.searchsorted(pressures, p_bar, side="right")) - 1
        idx = max(0, min(idx, len(densities) - 1))
        return float(densities[idx])

    if mode == "nist_110c_interp":
        pressures = np.array([pt[0] for pt in NIST_CO2_110C])
        densities = np.array([pt[1] for pt in NIST_CO2_110C])
        return float(np.interp(p_bar, pressures, densities))

    if mode == "nist_50c_interp":
        pressures = np.array([pt[0] for pt in NIST_CO2_50C])
        densities = np.array([pt[1] for pt in NIST_CO2_50C])
        return float(np.interp(p_bar, pressures, densities))

    # Default: Span-Wagner EOS via CoolProp (NIST WebBook reference EOS)
    if HAS_COOLPROP:
        p_pa = max(p_bar, 1.0) * 1e5
        t_k = temp_c + 273.15
        return float(PropsSI("D", "P", p_pa, "T", t_k, "CO2"))

    # Fallback if CoolProp is unavailable: interpolate nearest embedded table
    table = NIST_CO2_50C if abs(temp_c - 50.0) < abs(temp_c - 110.0) else NIST_CO2_110C
    pressures = np.array([pt[0] for pt in table])
    densities = np.array([pt[1] for pt in table])
    return float(np.interp(p_bar, pressures, densities))


def wd_cylindrical_infinite(t_d: float, allow_poly_above_100: bool = True) -> float:
    """
    Dimensionless aquifer outflow function WD for an infinite cylindrical aquifer
    subject to a linear pressure ramp (Excel cells I6, I7, I19, I20).

    Valid analytically for:
      - t_D < 1: early-time series expansion
      - 1 <= t_D <= 100: 8-term polynomial fit (coefficients N5:N12)
      - t_D > 100: polynomial loses accuracy; when allow_poly_above_100 is False,
        falls back to the late-time logarithmic approximation.
    """
    if t_d <= 0.0:
        return 0.0
    if t_d < 1.0:
        return (
            (4.0 / (3.0 * math.sqrt(math.pi))) * (t_d ** 0.5)
            + t_d / 4.0
            - (t_d ** 1.5) / (15.0 * math.sqrt(math.pi))
            + (t_d ** 2) / 48.0
        )
    if t_d <= 100.0 or (allow_poly_above_100 and t_d <= 250.0):
        acc = 19.0 / (15.0 * math.sqrt(math.pi)) + 13.0 / 48.0
        for idx, a_i in enumerate(CYL_INF_AI):
            power = idx + 1
            acc += (a_i / power) * ((t_d ** power) - 1.0)
        return acc / t_d

    # Smooth late-time radial asymptote for very large t_D (> 100 / 250)
    # For constant pressure, Q_D ~ t_D / (0.5 * (ln(t_D) + 0.80907)).
    # For linear ramp, dividing by 2 approximates the Duhamel integral.
    return t_d / (math.log(t_d) + 0.80907)


def wd_cylindrical_finite(t_d: float, r_ed: float) -> Tuple[float, float, float, float]:
    """
    Dimensionless aquifer outflow function WD for a finite closed cylindrical aquifer
    under a linear pressure ramp (Excel cells B20:C22, H18:I22).

    Returns (wd, t_d_star, j_star, wd_inf_at_td_star).
    """
    if r_ed <= 1.0 or t_d <= 0.0:
        return 0.0, 0.0, 0.0, 0.0

    r_ed2 = r_ed ** 2
    t_d_star = 0.4 * (r_ed2 - 1.0)
    j_star = ((r_ed ** 4) * math.log(r_ed) / (r_ed2 - 1.0)) + 0.25 * (1.0 - 3.0 * r_ed2)
    wd_inf_star = wd_cylindrical_infinite(t_d_star, allow_poly_above_100=False)

    if t_d < t_d_star:
        wd = wd_cylindrical_infinite(t_d, allow_poly_above_100=False)
    else:
        term1 = (t_d_star / t_d) * wd_inf_star
        term2_num = 0.5 * (r_ed2 - 1.0) * (t_d - t_d_star) + (
            0.5
            * (r_ed2 - 1.0)
            * (j_star / 2.0)
            * (math.exp(-2.0 * t_d / j_star) - math.exp(-2.0 * t_d_star / j_star))
        )
        wd = term1 + term2_num / t_d

    return wd, t_d_star, j_star, wd_inf_star


def wd_linear_finite(t_d: float) -> float:
    """
    Dimensionless aquifer outflow function WD for a finite closed 1D linear aquifer
    under a linear pressure ramp (Excel cells I50, I51).
    """
    if t_d <= 0.0:
        return 0.0
    if t_d < 0.47:
        return (4.0 / 3.0) * math.sqrt(t_d / math.pi)
    return (
        1.0
        + (4.0 * (0.47 ** 1.5) / (3.0 * math.sqrt(math.pi)) - 0.47) / t_d
        + (0.065807 / 0.6512) * ((t_d ** -0.6512) - (0.47 ** -0.6512)) / t_d
    )


@dataclass
class GeomechanicsResult:
    p_litho_bar: float
    sv_bar: float
    shmin_bar: float
    bhp_max_bar: float
    p_final_bar: float
    safety_margin_bar: float
    is_safe: bool


@dataclass
class AnalyticalCaseSummary:
    name: str
    store_pv_mm3: float
    aquifer_pv_mm3: Optional[float]
    t_d: float
    wd: float
    compression_mm3: float
    outflow_mm3: float
    total_mm3: float
    compression_mt: float
    outflow_mt: float
    total_mt: float
    efficiency_compression_pct: float
    efficiency_outflow_pct: float
    efficiency_total_pct: float
    avg_water_rate_m3_d: float
    avg_water_rate_fvf_m3_d: float
    avg_co2_rate_kt_d: float
    avg_co2_rate_mtpa: float
    rho_used_kg_m3: float
    warnings: List[str] = field(default_factory=list)
    extra: Dict[str, float] = field(default_factory=dict)


def compute_geomechanics(p: CCSParameters) -> GeomechanicsResult:
    """Compute vertical stress Sv, minimum horizontal stress Shmin, and safety margin."""
    # Excel C38 = C3 / 0.3048 * C36 / 14.5
    p_litho = (p.depth_m / 0.3048) * p.lithostatic_grad_psi_ft / 14.5
    sv = p_litho
    shmin = (sv - p.p_init_bar) * p.stress_ratio_k0 + p.p_init_bar
    bhp_max = shmin
    margin = bhp_max - p.p_final_bar
    return GeomechanicsResult(
        p_litho_bar=p_litho,
        sv_bar=sv,
        shmin_bar=shmin,
        bhp_max_bar=bhp_max,
        p_final_bar=p.p_final_bar,
        safety_margin_bar=margin,
        is_safe=margin >= 0.0,
    )


def _reference_static_rho(p: CCSParameters) -> float:
    if p.static_rho_override_kg_m3 is not None:
        return float(p.static_rho_override_kg_m3)
    return co2_density_kg_m3(
        p.p_final_bar,
        p.temp_c,
        mode=p.density_mode,
        constant_rho=p.constant_rho_co2_kg_m3,
    )


def compute_cylindrical_infinite(p: CCSParameters) -> AnalyticalCaseSummary:
    """Model 1: Infinite cylindrical aquifer (Excel H2:K12)."""
    r0_m = p.r0_km * 1000.0
    vw_mm3 = p.sector_fraction * math.pi * (r0_m ** 2) * p.thickness_m * p.porosity / 1e6
    t_d = p.diffusivity_m2_s * p.duration_s / (r0_m ** 2) if r0_m > 0 else 0.0

    warnings: List[str] = []
    if t_d > 100.0:
        warnings.append(
            f"tD = {t_d:.2f} exceeds the polynomial validity limit (1 < tD < 100) "
            "noted in the Excel workbook; infinite-aquifer outflow should be treated with caution."
        )

    wd = wd_cylindrical_infinite(t_d, allow_poly_above_100=True)
    dp_pa = p.delta_p_bar * 1e5
    comp_mm3 = vw_mm3 * p.total_compressibility_pa_inv * dp_pa
    out_mm3 = 2.0 * comp_mm3 * wd
    tot_mm3 = comp_mm3 + out_mm3

    rho = _reference_static_rho(p)
    comp_mt = comp_mm3 * rho / 1000.0
    out_mt = out_mm3 * rho / 1000.0
    tot_mt = tot_mm3 * rho / 1000.0

    avg_q = tot_mm3 / (p.duration_yr * 365.25) * 1e6 if p.duration_yr > 0 else 0.0
    avg_q_fvf = avg_q * p.water_fvf
    avg_kt_d = avg_q * rho / 1e6
    avg_mtpa = avg_kt_d * 0.36525

    return AnalyticalCaseSummary(
        name="Infinite Cylindrical",
        store_pv_mm3=vw_mm3,
        aquifer_pv_mm3=None,
        t_d=t_d,
        wd=wd,
        compression_mm3=comp_mm3,
        outflow_mm3=out_mm3,
        total_mm3=tot_mm3,
        compression_mt=comp_mt,
        outflow_mt=out_mt,
        total_mt=tot_mt,
        efficiency_compression_pct=100.0 * comp_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_outflow_pct=100.0 * out_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_total_pct=100.0 * tot_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        avg_water_rate_m3_d=avg_q,
        avg_water_rate_fvf_m3_d=avg_q_fvf,
        avg_co2_rate_kt_d=avg_kt_d,
        avg_co2_rate_mtpa=avg_mtpa,
        rho_used_kg_m3=rho,
        warnings=warnings,
    )


def compute_cylindrical_finite(p: CCSParameters) -> AnalyticalCaseSummary:
    """Model 2: Finite closed cylindrical aquifer (Excel H16:K34)."""
    r0_m = p.r0_km * 1000.0
    ra_m = p.ra_km * 1000.0
    vw_mm3 = p.sector_fraction * math.pi * (r0_m ** 2) * p.thickness_m * p.porosity / 1e6
    vaq_mm3 = max(
        0.0,
        p.sector_fraction * math.pi * (ra_m ** 2) * p.thickness_m * p.porosity / 1e6 - vw_mm3,
    )
    r_ed = p.ra_km / p.r0_km if p.r0_km > 0 else 1.0
    t_d = p.diffusivity_m2_s * p.duration_s / (r0_m ** 2) if r0_m > 0 else 0.0

    warnings: List[str] = []
    if r_ed <= 1.0:
        warnings.append("Aquifer radius ra <= store radius r0: aquifer outflow is zero (closed store).")

    wd, t_d_star, j_star, wd_inf_star = wd_cylindrical_finite(t_d, r_ed)
    if t_d_star > 100.0:
        warnings.append(
            f"tD* = {t_d_star:.2f} > 100: switched from polynomial fit to late-time radial asymptote."
        )

    dp_pa = p.delta_p_bar * 1e5
    comp_mm3 = vw_mm3 * p.total_compressibility_pa_inv * dp_pa
    out_mm3 = 2.0 * comp_mm3 * wd
    tot_mm3 = comp_mm3 + out_mm3

    rho = _reference_static_rho(p)
    comp_mt = comp_mm3 * rho / 1000.0
    out_mt = out_mm3 * rho / 1000.0
    tot_mt = tot_mm3 * rho / 1000.0

    avg_q = tot_mm3 / (p.duration_yr * 365.25) * 1e6 if p.duration_yr > 0 else 0.0
    avg_q_fvf = avg_q * p.water_fvf
    avg_kt_d = avg_q * rho / 1e6
    avg_mtpa = avg_kt_d * 0.36525

    # Boundary area and interstitial velocity (Excel M15:M16)
    boundary_area_km2 = p.sector_fraction * 2.0 * math.pi * r0_m * p.thickness_m * p.porosity / 1e6
    interstitial_vel_m_d = avg_q / (boundary_area_km2 * 1e6 * p.porosity) if boundary_area_km2 > 0 else 0.0

    return AnalyticalCaseSummary(
        name="Finite Closed Cylindrical",
        store_pv_mm3=vw_mm3,
        aquifer_pv_mm3=vaq_mm3,
        t_d=t_d,
        wd=wd,
        compression_mm3=comp_mm3,
        outflow_mm3=out_mm3,
        total_mm3=tot_mm3,
        compression_mt=comp_mt,
        outflow_mt=out_mt,
        total_mt=tot_mt,
        efficiency_compression_pct=100.0 * comp_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_outflow_pct=100.0 * out_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_total_pct=100.0 * tot_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        avg_water_rate_m3_d=avg_q,
        avg_water_rate_fvf_m3_d=avg_q_fvf,
        avg_co2_rate_kt_d=avg_kt_d,
        avg_co2_rate_mtpa=avg_mtpa,
        rho_used_kg_m3=rho,
        warnings=warnings,
        extra={
            "reD": r_ed,
            "tD_star": t_d_star,
            "J_star": j_star,
            "WD_inf_tD_star": wd_inf_star,
            "boundary_pore_area_km2": boundary_area_km2,
            "interstitial_velocity_m_d": interstitial_vel_m_d,
        },
    )


def compute_linear_finite(p: CCSParameters) -> AnalyticalCaseSummary:
    """Model 3: Finite closed rectangular / linear aquifer (Excel B47:M59)."""
    lr1_m = p.lr1_km * 1000.0
    lr2_m = p.lr2_km * 1000.0
    vw_mm3 = lr1_m * lr2_m * p.thickness_m * p.porosity / 1e6

    # Four aquifer sides:
    # Sides 1 & 3 connect along width Lr2; Sides 2 & 4 connect along width Lr1
    sides = [
        ("L1", lr2_m, p.la1_km * 1000.0),
        ("L2", lr1_m, p.la2_km * 1000.0),
        ("L3", lr2_m, p.la3_km * 1000.0),
        ("L4", lr1_m, p.la4_km * 1000.0),
    ]

    dp_pa = p.delta_p_bar * 1e5
    comp_mm3 = vw_mm3 * p.total_compressibility_pa_inv * dp_pa

    total_vaq_mm3 = 0.0
    total_out_mm3 = 0.0
    extra: Dict[str, float] = {}
    primary_td = 0.0
    primary_wd = 0.0

    for label, contact_w_m, la_m in sides:
        if la_m > 0.0 and contact_w_m > 0.0:
            vaq_i = contact_w_m * la_m * p.thickness_m * p.porosity / 1e6
            td_i = p.diffusivity_m2_s * p.duration_s / (la_m ** 2)
            wd_i = wd_linear_finite(td_i)
            out_i = vaq_i * p.total_compressibility_pa_inv * dp_pa * wd_i
        else:
            vaq_i = 0.0
            td_i = 0.0
            wd_i = 0.0
            out_i = 0.0
        total_vaq_mm3 += vaq_i
        total_out_mm3 += out_i
        extra[f"Vaq_{label}_Mm3"] = vaq_i
        extra[f"tD_{label}"] = td_i
        extra[f"WD_{label}"] = wd_i
        extra[f"Outflow_{label}_Mm3"] = out_i
        if label == "L1":
            primary_td = td_i
            primary_wd = wd_i

    tot_mm3 = comp_mm3 + total_out_mm3
    rho = _reference_static_rho(p)
    comp_mt = comp_mm3 * rho / 1000.0
    out_mt = total_out_mm3 * rho / 1000.0
    tot_mt = tot_mm3 * rho / 1000.0

    avg_q = tot_mm3 / (p.duration_yr * 365.25) * 1e6 if p.duration_yr > 0 else 0.0
    avg_q_fvf = avg_q * p.water_fvf
    avg_kt_d = avg_q * rho / 1e6
    avg_mtpa = avg_kt_d * 0.36525

    return AnalyticalCaseSummary(
        name="Finite Closed Linear",
        store_pv_mm3=vw_mm3,
        aquifer_pv_mm3=total_vaq_mm3,
        t_d=primary_td,
        wd=primary_wd,
        compression_mm3=comp_mm3,
        outflow_mm3=total_out_mm3,
        total_mm3=tot_mm3,
        compression_mt=comp_mt,
        outflow_mt=out_mt,
        total_mt=tot_mt,
        efficiency_compression_pct=100.0 * comp_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_outflow_pct=100.0 * total_out_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        efficiency_total_pct=100.0 * tot_mm3 / vw_mm3 if vw_mm3 > 0 else 0.0,
        avg_water_rate_m3_d=avg_q,
        avg_water_rate_fvf_m3_d=avg_q_fvf,
        avg_co2_rate_kt_d=avg_kt_d,
        avg_co2_rate_mtpa=avg_mtpa,
        rho_used_kg_m3=rho,
        extra=extra,
    )


def run_time_schedule(
    p: CCSParameters,
    geometry: Literal["cylindrical", "linear"] = "cylindrical",
) -> pd.DataFrame:
    """
    Replicates and fixes the Excel VBA time-stepping macro (columns U:AM and BO:CG).

    Steps linearly from t = dt_yr to duration_yr in increments of dt_yr, computing
    cumulative compression & outflow volumes, incremental rates, CO2 mass (Mt / MTPA),
    surface gas rates (Sm3/d), per-well rates, and active well count.
    """
    n_steps = max(1, int(round(p.duration_yr / p.dt_yr)))
    times_yr = [round((i + 1) * p.dt_yr, 6) for i in range(n_steps)]

    r0_m = p.r0_km * 1000.0
    r_ed = p.ra_km / p.r0_km if p.r0_km > 0 else 1.0
    vw_cyl_mm3 = p.sector_fraction * math.pi * (r0_m ** 2) * p.thickness_m * p.porosity / 1e6

    lr1_m = p.lr1_km * 1000.0
    lr2_m = p.lr2_km * 1000.0
    vw_lin_mm3 = lr1_m * lr2_m * p.thickness_m * p.porosity / 1e6
    lin_sides = [
        (lr2_m, p.la1_km * 1000.0),
        (lr1_m, p.la2_km * 1000.0),
        (lr2_m, p.la3_km * 1000.0),
        (lr1_m, p.la4_km * 1000.0),
    ]

    rows = []
    prev_tot_mm3 = 0.0
    prev_cum_mt = 0.0

    for step_idx, t_yr in enumerate(times_yr, start=1):
        dp_bar = min(p.ramp_bar_per_yr * t_yr, p.delta_p_bar)
        dp_pa = dp_bar * 1e5
        p_bar = p.p_init_bar + dp_bar
        t_s = t_yr * 365.0 * 24.0 * 3600.0

        if geometry == "cylindrical":
            comp_mm3 = vw_cyl_mm3 * p.total_compressibility_pa_inv * dp_pa
            t_d = p.diffusivity_m2_s * t_s / (r0_m ** 2) if r0_m > 0 else 0.0
            wd, _, _, _ = wd_cylindrical_finite(t_d, r_ed)
            out_mm3 = 2.0 * comp_mm3 * wd
        else:
            comp_mm3 = vw_lin_mm3 * p.total_compressibility_pa_inv * dp_pa
            out_mm3 = 0.0
            for contact_w_m, la_m in lin_sides:
                if la_m > 0.0 and contact_w_m > 0.0:
                    vaq_i = contact_w_m * la_m * p.thickness_m * p.porosity / 1e6
                    td_i = p.diffusivity_m2_s * t_s / (la_m ** 2)
                    out_mm3 += vaq_i * p.total_compressibility_pa_inv * dp_pa * wd_linear_finite(td_i)

        tot_mm3 = comp_mm3 + out_mm3
        dv_mm3 = max(tot_mm3 - prev_tot_mm3, 0.0)
        q_m3_d = dv_mm3 / (p.dt_yr * 365.25) * 1e6
        q_fvf_m3_d = q_m3_d * p.water_fvf

        rho_co2 = co2_density_kg_m3(
            p_bar,
            p.temp_c,
            mode=p.density_mode,
            constant_rho=p.constant_rho_co2_kg_m3,
        )
        cum_mt = rho_co2 * tot_mm3 / 1000.0
        mtpa = (cum_mt - prev_cum_mt) / p.dt_yr
        tco2_d = mtpa / 365.25 * 1e6
        gas_sm3_d = tco2_d * 1000.0 / p.rho_co2_surface_kg_m3 if p.rho_co2_surface_kg_m3 > 0 else 0.0
        per_well_mtpa = mtpa / p.n_wells if p.n_wells > 0 else 0.0

        rows.append(
            {
                "Step": step_idx,
                "Year": t_yr,
                "dP (bar)": dp_bar,
                "P (bar)": p_bar,
                "Compression (Mm3)": comp_mm3,
                "Outflow (Mm3)": out_mm3,
                "Total (Mm3)": tot_mm3,
                "dV (Mm3/step)": dv_mm3,
                "Q (m3/d)": q_m3_d,
                "Q*FVF (m3/d)": q_fvf_m3_d,
                "Rho CO2 (kg/m3)": rho_co2,
                "Cum CO2 (Mt)": cum_mt,
                "Rate (MTPA)": mtpa,
                "Rate (tCO2/d)": tco2_d,
                "Gas Rate (Sm3/d)": gas_sm3_d,
                "Per Well (MTPA)": per_well_mtpa,
            }
        )
        prev_tot_mm3 = tot_mm3
        prev_cum_mt = cum_mt

    df = pd.DataFrame(rows)
    max_per_well = float(df["Per Well (MTPA)"].max()) if not df.empty else 0.0
    if max_per_well > 0.0:
        df["Active Wells"] = np.ceil(df["Rate (MTPA)"] / max_per_well).astype(int)
    else:
        df["Active Wells"] = 0
    return df


def combine_schedules(df_cyl: pd.DataFrame, df_lin: pd.DataFrame, n_wells: int) -> pd.DataFrame:
    """Combine Cylindrical Finite + Linear Finite time schedules into a single complex."""
    df = pd.DataFrame(
        {
            "Step": df_cyl["Step"],
            "Year": df_cyl["Year"],
            "dP (bar)": df_cyl["dP (bar)"],
            "P (bar)": df_cyl["P (bar)"],
            "Compression (Mm3)": df_cyl["Compression (Mm3)"] + df_lin["Compression (Mm3)"],
            "Outflow (Mm3)": df_cyl["Outflow (Mm3)"] + df_lin["Outflow (Mm3)"],
            "Total (Mm3)": df_cyl["Total (Mm3)"] + df_lin["Total (Mm3)"],
            "dV (Mm3/step)": df_cyl["dV (Mm3/step)"] + df_lin["dV (Mm3/step)"],
            "Q (m3/d)": df_cyl["Q (m3/d)"] + df_lin["Q (m3/d)"],
            "Q*FVF (m3/d)": df_cyl["Q*FVF (m3/d)"] + df_lin["Q*FVF (m3/d)"],
            "Rho CO2 (kg/m3)": df_cyl["Rho CO2 (kg/m3)"],
            "Cum CO2 (Mt)": df_cyl["Cum CO2 (Mt)"] + df_lin["Cum CO2 (Mt)"],
            "Rate (MTPA)": df_cyl["Rate (MTPA)"] + df_lin["Rate (MTPA)"],
            "Rate (tCO2/d)": df_cyl["Rate (tCO2/d)"] + df_lin["Rate (tCO2/d)"],
            "Gas Rate (Sm3/d)": df_cyl["Gas Rate (Sm3/d)"] + df_lin["Gas Rate (Sm3/d)"],
        }
    )
    df["Per Well (MTPA)"] = df["Rate (MTPA)"] / n_wells if n_wells > 0 else 0.0
    max_pw = float(df["Per Well (MTPA)"].max()) if not df.empty else 0.0
    df["Active Wells"] = np.ceil(df["Rate (MTPA)"] / max_pw).astype(int) if max_pw > 0 else 0
    return df


def generate_eclipse_schedule(
    df: pd.DataFrame,
    keyword_mode: Literal["WCONINJE_WATER", "GCONINJE_WATER", "GCONINJE_GAS"] = "GCONINJE_GAS",
    well_name: str = "WINJ1",
    group_name: str = "W",
    bhp_limit_bar: float = 214.9,
    dt_yr: float = 1.0,
) -> str:
    """Generate an Eclipse-compatible schedule snippet (WCONINJE / GCONINJE + TSTEP)."""
    dt_days = dt_yr * 365.25
    lines: List[str] = [
        f"-- Analytical CCS Injection Schedule ({keyword_mode})",
        f"-- Generated by CCS Analytical Capacity Web App | {len(df)} steps, dt = {dt_days:.2f} days",
        "",
    ]

    for _, row in df.iterrows():
        yr = row["Year"]
        lines.append(f"-- Year {yr:g} | P = {row['P (bar)']:.1f} bar | Cum = {row['Total (Mm3)']:.2f} Mm3 ({row['Cum CO2 (Mt)']:.2f} Mt)")
        if keyword_mode == "WCONINJE_WATER":
            rate = row["Q*FVF (m3/d)"]
            lines.append("WCONINJE")
            lines.append(f"  '{well_name}'  'WATER'  'OPEN'  'RATE'  {rate:.2f}  1*  {bhp_limit_bar:.1f}  /")
            lines.append("/")
        elif keyword_mode == "GCONINJE_WATER":
            rate = row["Q*FVF (m3/d)"]
            lines.append("GCONINJE")
            lines.append(f"  '{group_name}'  'WATER'  'RATE'  {rate:.2f}  /")
            lines.append("/")
        else:
            rate = row["Gas Rate (Sm3/d)"]
            lines.append("GCONINJE")
            lines.append(f"  '{group_name}'  'GAS'  'RATE'  {rate:.0f}  /")
            lines.append("/")

        lines.append("TSTEP")
        lines.append(f"  {dt_days:.2f}  /")
        lines.append("/")
        lines.append("")

    return "\n".join(lines)


def run_sensitivity_sweep(
    base_params: CCSParameters,
    param_name: str,
    values: List[float],
) -> pd.DataFrame:
    """Sweep a single parameter across `values` and collect Finite Cyl & Linear outcomes."""
    records = []
    for val in values:
        kwargs = {f.name: getattr(base_params, f.name) for f in base_params.__dataclass_fields__.values()}
        kwargs[param_name] = val
        p_i = CCSParameters(**kwargs)
        cyl_fin = compute_cylindrical_finite(p_i)
        lin_fin = compute_linear_finite(p_i)
        records.append(
            {
                "Value": val,
                "Cyl Finite Total (Mm3)": cyl_fin.total_mm3,
                "Cyl Finite Total (Mt)": cyl_fin.total_mt,
                "Cyl Finite Eff (%)": cyl_fin.efficiency_total_pct,
                "Lin Finite Total (Mm3)": lin_fin.total_mm3,
                "Lin Finite Total (Mt)": lin_fin.total_mt,
                "Lin Finite Eff (%)": lin_fin.efficiency_total_pct,
                "Combined Total (Mm3)": cyl_fin.total_mm3 + lin_fin.total_mm3,
                "Combined Total (Mt)": cyl_fin.total_mt + lin_fin.total_mt,
            }
        )
    return pd.DataFrame(records)
