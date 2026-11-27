"""Exact numerical parity tests against the analytical reference model."""

import math
import pytest

from ccs_model import (
    CCSParameters,
    compute_cylindrical_finite,
    compute_cylindrical_infinite,
    compute_geomechanics,
    compute_linear_finite,
    generate_eclipse_schedule,
    run_time_schedule,
)


def excel_default_params() -> CCSParameters:
    """Reference parameters from the analytical benchmark case."""
    return CCSParameters(
        depth_m=2000.0,
        p_init_bar=200.0,
        temp_c=110.0,
        delta_p_bar=60.0,
        duration_yr=25.0,
        dt_yr=1.0,
        permeability_md=375.0,
        porosity=0.22,
        water_viscosity_cp=0.44,
        total_compressibility_bar_inv=8.0e-5,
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
        static_rho_override_kg_m3=443.76,  # Cell C12 in Excel
    )


def test_diffusivity_and_geomechanics():
    p = excel_default_params()
    assert math.isclose(p.diffusivity_m2_s, 4.8424586776859506, rel_tol=1e-12)
    geo = compute_geomechanics(p)
    assert math.isclose(geo.sv_bar, 452.52964069146526, rel_tol=1e-12)
    assert math.isclose(geo.shmin_bar, 326.26482034573263, rel_tol=1e-12)
    assert geo.is_safe is True


def test_cylindrical_infinite_parity():
    p = excel_default_params()
    res = compute_cylindrical_infinite(p)
    assert math.isclose(res.store_pv_mm3, 1727.8759594743863, rel_tol=1e-12)
    assert math.isclose(res.t_d, 152.71177685950414, rel_tol=1e-12)
    assert math.isclose(res.wd, 54.217042525368356, rel_tol=1e-12)
    assert math.isclose(res.compression_mm3, 8.2938046054770549, rel_tol=1e-12)
    assert math.isclose(res.outflow_mm3, 899.3311139844908, rel_tol=1e-12)
    assert math.isclose(res.total_mm3, 907.62491858996782, rel_tol=1e-12)
    assert math.isclose(res.total_mt, 402.76763387348416, rel_tol=1e-12)
    assert len(res.warnings) == 1  # tD > 100 warning


def test_cylindrical_finite_parity():
    p = excel_default_params()
    res = compute_cylindrical_finite(p)
    assert math.isclose(res.extra["reD"], 2.8, rel_tol=1e-12)
    assert math.isclose(res.extra["tD_star"], 2.736, rel_tol=1e-12)
    assert math.isclose(res.extra["J_star"], 3.6223648024400852, rel_tol=1e-12)
    assert math.isclose(res.wd, 3.3825554181258264, rel_tol=1e-12)
    assert math.isclose(res.compression_mm3, 8.2938046054770549, rel_tol=1e-12)
    assert math.isclose(res.outflow_mm3, 56.108507410266689, rel_tol=1e-12)
    assert math.isclose(res.total_mm3, 64.402312015743746, rel_tol=1e-12)
    assert math.isclose(res.total_mt, 28.579169980106442, rel_tol=1e-12)
    assert math.isclose(res.avg_water_rate_m3_d, 7052.9568258172476, rel_tol=1e-12)
    assert math.isclose(res.avg_water_rate_fvf_m3_d, 7079.7580617553531, rel_tol=1e-12)


def test_linear_finite_parity():
    p = excel_default_params()
    res = compute_linear_finite(p)
    assert math.isclose(res.store_pv_mm3, 2344.76, rel_tol=1e-12)
    assert math.isclose(res.aquifer_pv_mm3, 10503.24, rel_tol=1e-12)
    assert math.isclose(res.t_d, 3.5704013144119955, rel_tol=1e-12)
    assert math.isclose(res.wd, 0.90232960276099861, rel_tol=1e-12)
    assert math.isclose(res.compression_mm3, 11.254848, rel_tol=1e-12)
    assert math.isclose(res.outflow_mm3, 45.491445009136477, rel_tol=1e-12)
    assert math.isclose(res.total_mm3, 56.74629300913648, rel_tol=1e-12)
    assert math.isclose(res.total_mt, 25.181734985734405, rel_tol=1e-12)


def test_macro_time_schedule_parity():
    # Frozen Excel cylindrical macro columns X:AK were generated with ra = 15 km (reD = 3.0)
    p_cyl_macro = excel_default_params()
    p_cyl_macro.ra_km = 15.0
    df_cyl = run_time_schedule(p_cyl_macro, geometry="cylindrical")
    assert len(df_cyl) == 25
    assert math.isclose(df_cyl.loc[0, "Outflow (Mm3)"], 1.7852803392671979, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[0, "Total (Mm3)"], 2.1170325234862801, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[0, "Cum CO2 (Mt)"], 0.92692152008323281, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[24, "Outflow (Mm3)"], 65.410195217331719, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[24, "Total (Mm3)"], 73.703999822808768, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[24, "Cum CO2 (Mt)"], 41.191691420971367, rel_tol=1e-12)
    assert math.isclose(df_cyl.loc[24, "Rate (MTPA)"], 1.9642891485362739, rel_tol=1e-12)

    # Linear macro columns BR:BW match current Excel inputs directly
    p_lin = excel_default_params()
    df_lin = run_time_schedule(p_lin, geometry="linear")
    assert math.isclose(df_lin.loc[0, "Outflow (Mm3)"], 0.57329325312265988, rel_tol=1e-12)
    assert math.isclose(df_lin.loc[24, "Outflow (Mm3)"], 45.491445009136477, rel_tol=1e-12)
    assert math.isclose(df_lin.loc[24, "Total (Mm3)"], 56.74629300913648, rel_tol=1e-12)
    assert math.isclose(df_lin.loc[24, "Q*FVF (m3/d)"], 6733.3144954702366, rel_tol=1e-12)
    # And our fixed engine produces non-zero CO2 mass for linear too!
    assert df_lin.loc[24, "Cum CO2 (Mt)"] > 30.0


def test_eclipse_export():
    p = excel_default_params()
    df = run_time_schedule(p, geometry="cylindrical")
    sch = generate_eclipse_schedule(df, keyword_mode="GCONINJE_GAS")
    assert "GCONINJE" in sch
    assert "'GAS'" in sch
    assert "TSTEP" in sch
    assert "365.25" in sch
