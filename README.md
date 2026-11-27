# 🌍 CCS Analytical Saline Aquifer Storage Capacity & Injection Scheduler

An interactive Python web application built with **Streamlit**, **Plotly**, and **CoolProp** for rapid screening of **Carbon Capture and Storage (CCS)** capacity, pressure-constrained injection schedules, geomechanical limits, and reservoir simulation (`Eclipse`) deck generation in deep saline aquifers.

This application replaces and extends an analytical Excel workbook & VBA time-stepping macro (`Analytic (2)`), providing instant recalculation, interactive visualizations, parametric sensitivity analysis, and NIST-grade CO₂ thermophysical properties across any reservoir pressure and temperature.

---

## Table of Contents
1. [Key Capabilities](#key-capabilities)
2. [How It Works — Physical & Mathematical Model](#how-it-works--physical--mathematical-model)
   - [1. Hydraulic Diffusivity & Dimensionless Time](#1-hydraulic-diffusivity--dimensionless-time)
   - [2. Storage Mechanisms: Compression vs. Aquifer Outflow](#2-storage-mechanisms-compression-vs-aquifer-outflow)
   - [3. Analytical Aquifer Geometries](#3-analytical-aquifer-geometries)
   - [4. Time-Stepped Injection Scheduling (Macro Replacement)](#4-time-stepped-injection-scheduling-macro-replacement)
   - [5. CO₂ Density Equation of State](#5-co2-density-equation-of-state)
   - [6. Geomechanical Fracture Pressure Check](#6-geomechanical-fracture-pressure-check)
   - [7. Eclipse Simulation Schedule Export](#7-eclipse-simulation-schedule-export)
3. [Project Structure](#project-structure)
4. [Running Locally](#running-locally)
5. [Running Verification Tests](#running-verification-tests)
6. [Deploying Online on Streamlit Community Cloud](#deploying-online-on-streamlit-community-cloud)

---

## Key Capabilities

- **Three Analytical Aquifer Models + Combined Complex**:
  - **Infinite Cylindrical Aquifer** (radial store in an unbounded aquifer)
  - **Finite Closed Cylindrical Aquifer** (circular or sector store $r_0$ inside a closed radial aquifer $r_a$)
  - **Finite Closed Linear / Rectangular Aquifer** (rectangular store $L_{r1} \times L_{r2}$ with up to 4 connected regional aquifer wings $L_{a1} \dots L_{a4}$)
  - **Combined Complex** summing cylindrical and linear analytical sectors
- **Dynamic Time-Stepped Scheduling**: Replaces static VBA macro tables with live computation for any injection duration, time step $\Delta t$, and linear pressure ramp $\Delta P(t)$.
- **Full CO₂ Thermophysics**: Computes supercritical/dense-phase CO₂ density $\rho_{\text{CO}_2}(P, T)$ using the **Span–Wagner Equation of State** (`CoolProp`), plus embedded NIST tables (`50 °C` and `110 °C`) for exact benchmark parity.
- **Geomechanical Screening**: Automatically computes overburden stress $S_v$, minimum horizontal stress $S_{h,\min}$ ($\text{BHP}_{\max}$), and flags if $P_i + \Delta P > S_{h,\min}$.
- **Sensitivity Analysis**: Sweep permeability, aquifer extent, overpressure, duration, thickness, or porosity to evaluate capacity (`Mt`, `Mm³`) and storage efficiency ($E\%$).
- **One-Click Exports**:
  - Multi-sheet Excel results workbook (`.xlsx`) and schedule `.csv`
  - Ready-to-use **Eclipse** `.INC` schedule blocks (`WCONINJE`, `GCONINJE`, `TSTEP`)

---

## How It Works — Physical & Mathematical Model

### 1. Hydraulic Diffusivity & Dimensionless Time

Pressure diffusion in a homogeneous saline aquifer is governed by hydraulic diffusivity $\eta$:

$$\eta = \frac{k}{\phi \, \mu_w \, c_t}$$

where:
- $k$ is permeability ($\text{m}^2$, converted via $1\text{ mD} = 10^{-15}\text{ m}^2$),
- $\phi$ is porosity (fraction),
- $\mu_w$ is formation brine viscosity ($\text{Pa}\cdot\text{s}$),
- $c_t$ is total rock + brine compressibility ($\text{Pa}^{-1}$).

Dimensionless time $t_D$ scales elapsed injection time $t$ (in seconds) against the characteristic length $L$ ($r_0$ for cylindrical models, $L_{ai}$ for each linear aquifer wing):

$$t_D = \frac{\eta \, t}{L^2}$$

---

### 2. Storage Mechanisms: Compression vs. Aquifer Outflow

Under a linear pressure ramp from initial pressure $P_i$ to $P(t) = P_i + \Delta P(t)$, total injectable reservoir volume $V_{\text{total}}(t)$ is the sum of two physical contributions:

$$V_{\text{total}}(t) = V_{\text{comp}}(t) + V_{\text{outflow}}(t)$$

1. **Store Compression** — pore space created inside the pressurized storage zone ($V_w$):
   $$V_{\text{comp}}(t) = V_w \, c_t \, \Delta P(t)$$
2. **Aquifer Outflow (*Écoulement*)** — brine displaced from the storage zone into the surrounding regional aquifer, expressed via a dimensionless ramp-response function $W_D(t_D)$.

The **storage efficiency factor** $E$ is the fraction of storage-zone pore volume utilized:

$$E = \frac{V_{\text{total}}}{V_w} \times 100\%$$

---

### 3. Analytical Aquifer Geometries

#### A. Infinite Cylindrical Aquifer
Store pore volume for a sector of angle $\theta$ (degrees), radius $r_0$, and net thickness $h$:

$$V_w = \frac{\theta}{360}\pi r_0^2 h \phi$$

Aquifer outflow is $V_{\text{outflow}} = 2 \, V_{\text{comp}} \, W_{D,\infty}(t_D)$, where:
- **Early time ($t_D < 1$):**
  $$W_{D,\infty}(t_D) = \frac{4}{3\sqrt{\pi}} t_D^{1/2} + \frac{t_D}{4} - \frac{t_D^{3/2}}{15\sqrt{\pi}} + \frac{t_D^2}{48}$$
- **Intermediate time ($1 \le t_D \le 100$):** 8-term Duhamel-integrated polynomial approximation:
  $$W_{D,\infty}(t_D) = \frac{1}{t_D}\left[\frac{19}{15\sqrt{\pi}} + \frac{13}{48} + \sum_{i=0}^{7} \frac{a_i}{i+1}\left(t_D^{i+1} - 1\right)\right]$$
- **Very late time ($t_D > 100$):** The app displays a validity warning on the infinite-aquifer polynomial and transitions cleanly to a late-time logarithmic radial asymptote for finite-aquifer boundary matching.

#### B. Finite Closed Cylindrical Aquifer
Defined by store radius $r_0$, outer no-flow aquifer radius $r_a$, dimensionless radius ratio $r_{eD} = r_a / r_0$, transition time $t_D^*$, and pseudo-steady-state geometry factor $J^*$:

$$t_D^* = 0.4 \left(r_{eD}^2 - 1\right), \qquad J^* = \frac{r_{eD}^4 \ln(r_{eD})}{r_{eD}^2 - 1} + \frac{1 - 3 r_{eD}^2}{4}$$

- For $t_D < t_D^*$ (infinite-acting period): $W_{D,\text{cyl}}(t_D) = W_{D,\infty}(t_D)$.
- For $t_D \ge t_D^*$ (boundary-dominated / pseudo-steady-state period):
  $$W_{D,\text{cyl}}(t_D) = \frac{t_D^*}{t_D} W_{D,\infty}(t_D^*) + \frac{\frac{1}{2}(r_{eD}^2 - 1)(t_D - t_D^*) + \frac{1}{4}(r_{eD}^2 - 1) J^* \left(e^{-2 t_D / J^*} - e^{-2 t_D^* / J^*}\right)}{t_D}$$

#### C. Finite Closed Linear / Rectangular Aquifer
A rectangular storage zone ($L_{r1} \times L_{r2}$, pore volume $V_w = L_{r1} L_{r2} h \phi$) connected along up to four sides to finite closed regional aquifer wings ($L_{a1}, L_{a2}, L_{a3}, L_{a4}$). Each active side $i$ has aquifer pore volume $V_{\text{aq},i}$ and dimensionless time $t_{D,i} = \eta t / L_{ai}^2$:

- **Early time ($t_{D,i} < 0.47$):**
  $$W_{D,\text{lin}}(t_{D,i}) = \frac{4}{3}\sqrt{\frac{t_{D,i}}{\pi}}$$
- **Boundary-dominated time ($t_{D,i} \ge 0.47$):**
  $$W_{D,\text{lin}}(t_{D,i}) = 1 + \frac{\frac{4 \cdot 0.47^{3/2}}{3\sqrt{\pi}} - 0.47}{t_{D,i}} + \frac{0.065807}{0.6512}\frac{t_{D,i}^{-0.6512} - 0.47^{-0.6512}}{t_{D,i}}$$

Total linear outflow is $V_{\text{outflow}} = \sum_{i=1}^{4} V_{\text{aq},i} \, c_t \, \Delta P \, W_{D,\text{lin}}(t_{D,i})$.

---

### 4. Time-Stepped Injection Scheduling (Macro Replacement)

For each time step $k$ ($t_k = k \cdot \Delta t$, up to the injection duration):
1. Pressure ramps linearly: $\Delta P_k = \min\left(\frac{\Delta P_{\max}}{T_{\text{dur}}} t_k, \, \Delta P_{\max}\right)$, $P_k = P_i + \Delta P_k$.
2. Cumulative compression, aquifer outflow, and total volume $V_k$ ($\text{Mm}^3$) are evaluated analytically at $t_k$.
3. Incremental step volume $\Delta V_k = \max(V_k - V_{k-1}, 0)$ yields reservoir injection rate $Q_k$ ($\text{m}^3/\text{d}$) and surface water-equivalent rate $Q_k \cdot B_w$.
4. Cumulative stored CO₂ mass is computed using pressure- and temperature-dependent density:
   $$M_k\text{ (Mt)} = \frac{\rho_{\text{CO}_2}(P_k, T) \cdot V_k\text{ (Mm}^3\text{)}}{1000}$$
5. Annualized mass rate (`MTPA`), daily mass rate (`tCO₂/d`), standard gas rate (`Sm³/d` using $\rho_{\text{CO}_2,\text{surf}} = 1.8604\text{ kg/m}^3$), per-well rate (`MTPA/well`), and active well ramp-up count are derived automatically.

---

### 5. CO₂ Density Equation of State

The sidebar allows selecting between:
- **Span–Wagner EOS (`CoolProp`)** *(default)*: Full NIST WebBook reference accuracy at any temperature and pressure.
- **Embedded NIST 110 °C / 50 °C Tables**: Interpolated or exact Excel `VLOOKUP` step matching for benchmark verification.
- **Constant Density**: User-specified fixed $\rho_{\text{CO}_2}$ ($\text{kg/m}^3$).

---

### 6. Geomechanical Fracture Pressure Check

Vertical overburden stress $S_v$ and minimum horizontal stress $S_{h,\min}$ (used as maximum bottom-hole / reservoir pressure limit $\text{BHP}_{\max}$) are computed from crest depth $D$ (m), lithostatic gradient $G_{\text{litho}}$ ($\text{psi/ft}$), and effective stress ratio $k_0 = \frac{S_{h,\min} - P_i}{S_v - P_i}$:

$$S_v = \frac{D}{0.3048} \cdot \frac{G_{\text{litho}}}{14.5}\text{ (bar)}, \qquad S_{h,\min} = P_i + k_0 (S_v - P_i)$$

The dashboard displays a live **Geomechanical Check** banner showing the safety margin $S_{h,\min} - (P_i + \Delta P)$.

---

### 7. Eclipse Simulation Schedule Export

Tab 4 generates downloadable `.INC` blocks for reservoir simulators in three formats:
- `GCONINJE` (**CO₂ Gas** group control in $\text{Sm}^3/\text{d}$)
- `GCONINJE` (**Water-equivalent** group control in $\text{m}^3/\text{d}$)
- `WCONINJE` (**Well** water-equivalent rate + BHP limit)

Each step is followed by `TSTEP` (`365.25 * dt_yr` days).

---

## Project Structure

```text
CCS/
├── app.py                   # Streamlit 5-tab interactive dashboard
├── ccs_model.py             # Analytical CCS physics engine & Eclipse exporter
├── requirements.txt         # Python dependencies for local & cloud deployment
├── run_app.bat              # Windows one-click local launcher
├── .streamlit/
│   └── config.toml          # Streamlit UI theme & server settings
├── tests/
│   └── test_ccs_model.py    # Automated parity & unit tests (pytest)
├── .gitignore               # Excludes .venv, caches, and local .xlsx files
└── README.md                # Documentation
```

---

## Running Locally

### Windows (Quickest)
Double-click `run_app.bat`, or run in PowerShell:
```powershell
git clone https://github.com/Aymenmed96/ccs-aquifer-capacity.git
cd ccs-aquifer-capacity
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
.\.venv\Scripts\streamlit.exe run app.py
```

### macOS / Linux
```bash
git clone https://github.com/Aymenmed96/ccs-aquifer-capacity.git
cd ccs-aquifer-capacity
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

The app will open automatically at **`http://localhost:8501`**.

---

## Running Verification Tests

```bash
python -m pytest -v
```

All 6 automated tests verify:
- Hydraulic diffusivity and geomechanical stress calculations
- Exact numerical parity (`rel_tol = 1e-12`) for Infinite Cylindrical, Finite Closed Cylindrical, and Finite Closed Linear models
- Exact parity with the 25-year time-stepped injection schedule
- Valid Eclipse `GCONINJE` / `TSTEP` schedule generation

---

## Deploying Online on Streamlit Community Cloud

Hosting this app online is **free** with [Streamlit Community Cloud](https://share.streamlit.io):

1. **Push this project to GitHub** (public or private repository).
   - `.gitignore` is preconfigured to exclude `.venv/` and `*.xlsx` files so no confidential local workbooks are uploaded.
2. Go to **[share.streamlit.io](https://share.streamlit.io)** and sign in with your **GitHub** account.
3. Click **"Create app"** → **"Deploy a public app from GitHub"** (or private repo).
4. Fill in:
   - **Repository:** `Aymenmed96/ccs-aquifer-capacity`
   - **Branch:** `main`
   - **Main file path:** `app.py`
5. *(Optional)* Click **Advanced settings** and verify **Python version = 3.12** (recommended so `CoolProp` installs from prebuilt wheels cleanly).
6. Click **"Deploy!"**. Within ~1–2 minutes your app will be live at `https://<your-app-name>.streamlit.app`, and any future `git push` to `main` will auto-redeploy it!
