#!/usr/bin/env python3
"""
Batch Speed-Power Model Automation (range of speeds)
---------------------------------------------------

- Uses hardcoded JSON-like config (Python dict).
- Runs speeds from Vmin_kn to Vmax_kn step Vstep_kn and fills all rows.
- Writes Excel with 5 sheets (Inputs, BSeries, Resistance, PropMatch, Outputs).
- Produces a JSON summary of PD, PB, PB+SeaMargin (list-of-objects).
- Saves power curve image as power_curve.png.
- CLI kept: --output for Excel filename.

Requires: pandas, numpy, scipy, matplotlib, xlsxwriter
Install: pip install pandas numpy scipy matplotlib xlsxwriter
"""
import json
import math
import argparse
import numpy as np
import pandas as pd
from scipy.optimize import fsolve
import matplotlib.pyplot as plt
import sys

# ---------------------------
# Utilities
# ---------------------------
def fmt(x, max_dec=6):
    """Format numbers with up to max_dec decimal places. Non-numeric -> str(x)."""
    try:
        if x is None:
            return ''
        if isinstance(x, (np.generic,)):
            x = x.item()
    except Exception:
        pass
    try:
        if isinstance(x, bool):
            return str(x)
        xv = float(x)
    except Exception:
        return str(x)
    rounded = round(xv, 6)
    s = (f"{rounded:.{6}f}")
    if '.' in s:
        s = s.rstrip('0').rstrip('.')
    return s

# ---------------------------
# 1. Hardcoded config and B-series (JSON-like)
# ---------------------------
def inputs_data():
    """
    Returns a hardcoded dictionary of the model configuration (JSON-like).
    """
    config = {
        'LPP': 180.0,
        'S': 7800.0,
        'rho': 1025.0,
        'nu': 1.15e-06,
        'k_hull_factor': 1.1,
        'CA': 0.0004,
        'App_Rudder_S': 26.0,
        'App_Rudder_k': 1.15,
        'App_Shaft_S': 10.0,
        'App_Shaft_k': 1.8,
        'App_Bilge_S': 40.0,
        'App_Bilge_k': 1.1,
        'App_Other_S': 6.0,
        'App_Other_k': 1.5,
        't': 0.2,
        'w': 0.3,
        'Dmax': 7.2,
        'etaS': 0.985,
        'n_design_rpm': 90.0,
        'Vmin_kn': 6.0,
        'Vmax_kn': 16.0,
        'Vstep_kn': 0.5,
        'SeaMargin_pct': 15.0
    }
    return config

def get_bseries_data():
    """
    Returns a hardcoded DataFrame of the B-Series data
    (columns: 'J', 'KT', 'KQ') - JSON-like structure.
    """
    bseries_dict = {
        'J': [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0, 1.1],
        'KT': [0.29, 0.27, 0.25, 0.235, 0.24, 0.205, 0.175, 0.135, 0.11, 0.08, 0.04],
        'KQ': [0.045, 0.043, 0.04, 0.037, 0.032, 0.031, 0.03, 0.0285, 0.027, 0.026, 0.0255]
    }
    df = pd.DataFrame(bseries_dict)
    return df

# ---------------------------
# 2. Core calculation functions (Resistance, PropMatch, Outputs)
# ---------------------------
def calculate_resistance(V_kn, config):
    """
    Calculate resistance and related quantities for a single speed.
    Returns a dict of values.
    """
    V_ms = V_kn * 0.514444
    Rn = V_ms * config['LPP'] / config['nu']
    # avoid domain error when log10(Rn) <= 2: handle safe fallback
    if Rn <= 0 or (np.log10(Rn) - 2) == 0:
        CF = float('nan')
    else:
        CF = 0.075 / (np.log10(Rn) - 2)**2
    RF_hull = (0.5 * config['rho'] * config['S'] * V_ms**2) * \
              (CF * config['k_hull_factor'] + config['CA'])
    RApp_sum = (config['App_Rudder_S'] * config['App_Rudder_k'] +
                config['App_Shaft_S'] * config['App_Shaft_k'] +
                config['App_Bilge_S'] * config['App_Bilge_k'] +
                config['App_Other_S'] * config['App_Other_k'])
    RApp = (0.5 * config['rho'] * V_ms**2 * CF) * RApp_sum
    RW = 0.0  # Placeholder (kept as in original VBA)
    RTotal = (0.0 if math.isnan(RF_hull) else RF_hull) + (0.0 if math.isnan(RApp) else RApp) + RW
    PE_kW = RTotal * V_ms / 1000.0
    return {
        "V (kn)": V_kn,
        "V (m/s)": V_ms,
        "Re (-)": Rn,
        "CF_ITTC (-)": CF,
        "RV_hull (N)": RF_hull,
        "RA_apnd (N)": RApp,
        "RR_HM (N)": RW,
        "RT_total (N)": RTotal,
        "PE (kW)": PE_kW
    }

def interpolate_prop_coeffs(J, bseries_df):
    """
    Linear interpolation for KT and KQ on the B-series table.
    """
    KT = float(np.interp(J, bseries_df['J'], bseries_df['KT']))
    KQ = float(np.interp(J, bseries_df['J'], bseries_df['KQ']))
    return KT, KQ

def find_n_error(n_rps_arr, V_kn, config, bseries_df, T_req):
    """
    Error function for fsolve: f(n) = T_OW - T_req.
    Accepts n_rps_arr (array-like) because fsolve passes arrays.
    """
    # accept array-like input from fsolve
    if hasattr(n_rps_arr, '__len__'):
        n_rps = float(n_rps_arr[0])
    else:
        n_rps = float(n_rps_arr)

    V_ms = V_kn * 0.514444
    VA = V_ms * (1 - config['w'])

    if n_rps <= 0:
        return 1e6  # large error to avoid non-physical n

    J = VA / (n_rps * config['Dmax'])

    min_J = float(bseries_df['J'].min())
    max_J = float(bseries_df['J'].max())
    if J < min_J or J > max_J:
        # push solver away from invalid J
        # return difference scaled so solver seeks valid region
        return 1e6 if J > max_J else -1e6

    KT, _ = interpolate_prop_coeffs(J, bseries_df)
    T_OW = config['rho'] * (n_rps**2) * (config['Dmax']**4) * KT
    return float(T_OW - T_req)

def solve_prop_match(res_data, config, bseries_df):
    """
    Solve for propeller speed (n in rps) for a given resistance row.
    Returns a dict of prop-match results (including solver error).
    """
    V_kn = res_data['V (kn)']
    V_ms = res_data['V (m/s)']
    RTotal = res_data['RT_total (N)']

    T_req = RTotal / (1 - config['t']) if (1 - config['t']) != 0 else float('nan')

    # initial guess: design rpm converted to rps
    n_guess = config['n_design_rpm'] / 60.0

    try:
        n_solution = fsolve(
            find_n_error,
            x0=[n_guess],
            args=(V_kn, config, bseries_df, T_req),
            xtol=1e-9,
            maxfev=200
        )
        n_solved = float(n_solution[0])
        # verify solver result is reasonable
        if not np.isfinite(n_solved) or n_solved <= 0:
            raise RuntimeError("Invalid solver result")
        # compute final derived quantities
        VA = V_ms * (1 - config['w'])
        J = VA / (n_solved * config['Dmax'])
        KT, KQ = interpolate_prop_coeffs(J, bseries_df)
        T_OW = config['rho'] * (n_solved**2) * (config['Dmax']**4) * KT
        Q_OW = config['rho'] * (n_solved**2) * (config['Dmax']**5) * KQ
        final_error = T_OW - T_req
        return {
            "n (rps)": n_solved,
            "T_req (N)": T_req,
            "VA (m/s)": VA,
            "J (-)": J,
            "KT(J)": KT,
            "KQ(J)": KQ,
            "T_OW (N)": T_OW,
            "Q_OW (N·m)": Q_OW,
            "f(n)=T_OW−T_req": final_error
        }
    except Exception as e:
        # solver failed — return NaNs plus diagnostic values
        return {
            "n (rps)": float('nan'),
            "T_req (N)": T_req,
            "VA (m/s)": float('nan'),
            "J (-)": float('nan'),
            "KT(J)": float('nan'),
            "KQ(J)": float('nan'),
            "T_OW (N)": float('nan'),
            "Q_OW (N·m)": float('nan'),
            "f(n)=T_OW−T_req": float('nan'),
            "solver_error": str(e)
        }

def calculate_outputs(prop_data, config):
    """
    From prop_data (Q_OW and n), calculate PD, PB, PB+SeaMargin.
    """
    Q_OW = prop_data.get('Q_OW (N·m)', float('nan'))
    n_rps = prop_data.get('n (rps)', float('nan'))

    if not np.isfinite(Q_OW) or not np.isfinite(n_rps):
        return {
            "PD (kW)": float('nan'),
            "PB (kW)": float('nan'),
            "PB+SeaMargin (kW)": float('nan')
        }

    PD_kW = (Q_OW * 2.0 * math.pi * n_rps) / 1000.0
    PB_kW = PD_kW / config['etaS'] if config['etaS'] != 0 else float('nan')
    PB_SM_kW = PB_kW * (1.0 + config['SeaMargin_pct'] / 100.0) if np.isfinite(PB_kW) else float('nan')

    return {
        "PD (kW)": PD_kW,
        "PB (kW)": PB_kW,
        "PB+SeaMargin (kW)": PB_SM_kW
    }

# ---------------------------
# 3. Main workflow: batch over speed range and produce outputs
# ---------------------------
def main_workflow():
    config = inputs_data()
    bseries_df = get_bseries_data()

    parser = argparse.ArgumentParser(description='Run Speed-Power model for a speed range and save to Excel/JSON/PNG.')
    parser.add_argument('--output', type=str, default='speed_power_report.xlsx',
                        help='Output Excel file name (default: speed_power_report.xlsx)')
    parser.add_argument('--png', type=str, default='power_curve.png',
                        help='Output plot filename (default: power_curve.png)')
    parser.add_argument('--json', type=str, default=None,
                        help='Optional: override JSON output filename (default: same as Excel but .json)')
    args = parser.parse_args()

    output_excel = args.output
    output_png = args.png
    output_json = args.json or (output_excel.rsplit('.', 1)[0] + '.json')

    # build speed vector (inclusive of Vmax)
    Vmin = float(config['Vmin_kn'])
    Vmax = float(config['Vmax_kn'])
    Vstep = float(config['Vstep_kn'])
    speeds = np.arange(Vmin, Vmax + 1e-9, Vstep).round(6).tolist()

    print(f"Running speeds: {speeds}")
    print(f"Writing Excel: {output_excel}")
    print(f"Writing JSON summary: {output_json}")
    print(f"Saving plot as: {output_png}")

    # containers for sheet rows
    resistance_rows = []
    propmatch_rows = []
    outputs_rows = []
    json_results = []

    for i, V_kn in enumerate(speeds, start=1):
        # Resistance
        res = calculate_resistance(V_kn, config)

        # PropMatch (solve)
        prop = solve_prop_match(res, config, bseries_df)

        # Outputs
        out = calculate_outputs(prop, config)

        # Build rows that mirror previous single-row layout but now per-speed
        res_row = {
            "i": i,
            "V (kn)": res["V (kn)"],
            "V (m/s)": res["V (m/s)"],
            "Re (-)": res["Re (-)"],
            "CF_ITTC (-)": res["CF_ITTC (-)"],
            "RV_hull (N)": res["RV_hull (N)"],
            "RA_apnd (N)": res["RA_apnd (N)"],
            "RR_HM (N)": res["RR_HM (N)"],
            "RT_total (N)": res["RT_total (N)"],
            "PE (kW)": res["PE (kW)"]
        }
        resistance_rows.append(res_row)

        prop_row = {
            "i": i,
            "V (kn)": res["V (kn)"],
            "V (m/s)": res["V (m/s)"],
            "VA (m/s)": prop.get("VA (m/s)", float('nan')),
            "n (rps)": prop.get("n (rps)", float('nan')),
            "J (-)": prop.get("J (-)", float('nan')),
            "KT(J)": prop.get("KT(J)", float('nan')),
            "KQ(J)": prop.get("KQ(J)", float('nan')),
            "T_OW (N)": prop.get("T_OW (N)", float('nan')),
            "Q_OW (N·m)": prop.get("Q_OW (N·m)", float('nan')),
            "T_req (N)": prop.get("T_req (N)", float('nan')),
            "f(n)=T_OW−T_req": prop.get("f(n)=T_OW−T_req", float('nan'))
        }
        # if solver error included, attach it (helpful)
        if 'solver_error' in prop:
            prop_row['solver_error'] = prop['solver_error']
        propmatch_rows.append(prop_row)

        out_row = {
            "V (kn)": res["V (kn)"],
            "PD (kW)": out["PD (kW)"],
            "PB (kW)": out["PB (kW)"],
            "PB+SeaMargin (kW)": out["PB+SeaMargin (kW)"]
        }
        outputs_rows.append(out_row)

        # JSON result entry (list-of-objects format)
        json_results.append({
            "V_kn": float(fmt(res["V (kn)"], max_dec=3)),
            "PD_kW": (float(out["PD (kW)"]) if np.isfinite(out["PD (kW)"]) else None),
            "PB_kW": (float(out["PB (kW)"]) if np.isfinite(out["PB (kW)"]) else None),
            "PB_SeaMargin_kW": (float(out["PB+SeaMargin (kW)"]) if np.isfinite(out["PB+SeaMargin (kW)"]) else None)
        })

    # --- Write Excel with multiple sheets ---
    with pd.ExcelWriter(output_excel, engine='xlsxwriter') as writer:
        # Inputs sheet (config dumped as two columns)
        df_inputs = pd.DataFrame.from_dict(config, orient='index', columns=['Value'])
        df_inputs.index.name = 'Parameter'
        df_inputs.to_excel(writer, sheet_name='Inputs')

        # BSeries sheet
        bseries_df.to_excel(writer, sheet_name='BSeries', index=False)

        # Resistance sheet: all rows
        df_res = pd.DataFrame(resistance_rows)
        # keep column order similar to earlier single-row version if possible
        res_cols = ["i", "V (kn)", "V (m/s)", "Re (-)", "CF_ITTC (-)",
                    "RV_hull (N)", "RA_apnd (N)", "RR_HM (N)", "RT_total (N)", "PE (kW)"]
        # ensure columns exist
        res_cols = [c for c in res_cols if c in df_res.columns]
        df_res.to_excel(writer, sheet_name='Resistance', index=False, columns=res_cols)

        # PropMatch sheet
        df_prop = pd.DataFrame(propmatch_rows)
        prop_cols = [
            "i", "V (kn)", "V (m/s)", "VA (m/s)", "n (rps)", "J (-)", "KT(J)",
            "KQ(J)", "T_OW (N)", "Q_OW (N·m)", "T_req (N)", "f(n)=T_OW−T_req", "solver_error"
        ]
        prop_cols = [c for c in prop_cols if c in df_prop.columns]
        df_prop.to_excel(writer, sheet_name='PropMatch', index=False, columns=prop_cols)

        # Outputs sheet
        df_out = pd.DataFrame(outputs_rows)
        out_cols = ["V (kn)", "PD (kW)", "PB (kW)", "PB+SeaMargin (kW)"]
        out_cols = [c for c in out_cols if c in df_out.columns]
        df_out.to_excel(writer, sheet_name='Outputs', index=False, columns=out_cols)

    print(f"Excel saved: {output_excel}")

    # --- Prepare JSON summary (list-of-objects) and print to stdout ---
    summary_payload = {"results": json_results}
    print("\n--- JSON summary (results) ---")
    print(json.dumps(summary_payload, indent=2))

    # --- Prepare full sheet-level JSON payload and print it ---
    # Inputs as key:value
    inputs_payload = {k: (v if not isinstance(v, (np.floating, np.integer)) else float(v)) for k, v in config.items()}
    bseries_payload = bseries_df.to_dict(orient='records')
    sheets_payload = {
        "Inputs": inputs_payload,
        "BSeries": bseries_payload,
        "Resistance": resistance_rows,
        "PropMatch": propmatch_rows,
        "Outputs": outputs_rows
    }
    print("\n--- JSON payload (sheet-level data) ---")
    print(json.dumps(sheets_payload, indent=2, default=str))

    # --- Plot the power curves and save PNG ---
    # Construct arrays for plotting (use NaN-safe plotting)
    V_plot = [r["V (kn)"] for r in outputs_rows]
    PD_plot = [r["PD (kW)"] for r in outputs_rows]
    PB_plot = [r["PB (kW)"] for r in outputs_rows]
    PBsm_plot = [r["PB+SeaMargin (kW)"] for r in outputs_rows]

    plt.figure(figsize=(10, 6))
    plt.plot(V_plot, PD_plot, marker='o', label='PD (kW)')
    plt.plot(V_plot, PB_plot, marker='s', label='PB (kW)')
    plt.plot(V_plot, PBsm_plot, marker='^', label='PB+SeaMargin (kW)')
    plt.xlabel('V (kn)')
    plt.ylabel('Power (kW)')
    plt.title('Power Curves: PD, PB, PB+SeaMargin vs V (kn)')
    plt.legend()
    plt.grid(True)
    plt.tight_layout()
    plt.savefig(output_png, dpi=300)
    plt.close()
    print(f"Plot saved: {output_png}")

    print("\n===== Automation Complete. =====")


if __name__ == "__main__":
    main_workflow()
