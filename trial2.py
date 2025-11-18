"""
Full Speed-Power Model Automation
---------------------------------
This script correctly replicates the *ENTIRE* logic of the
Excel spreadsheet, including the "GoalSeek" function.

It uses hardcoded data that replicates the Excel files.

Requires: pandas, numpy, scipy
(Install with: pip install pandas numpy scipy)
"""

import pandas as pd
import numpy as np
from scipy.optimize import fsolve
import sys
import argparse


def fmt(x, max_dec=6):
    """Format numbers with up to max_dec decimal places.
    If x has fewer decimal digits, keep them; otherwise round to max_dec.
    Non-numeric values are returned with str(x).
    """
    try:
        if x is None:
            return ''
        # handle numpy types
        if isinstance(x, (np.generic,)):
            x = np.asscalar(x)
    except Exception:
        pass
    try:
        # treat booleans as non-numeric for clarity
        if isinstance(x, bool):
            return str(x)
        xv = float(x)
    except Exception:
        return str(x)

    # Round to requested decimals
    rounded = round(xv, max_dec)
    # Format with fixed decimals then strip trailing zeros
    s = (f"{rounded:.{max_dec}f}")
    # remove trailing zeros and possibly the dot
    if '.' in s:
        s = s.rstrip('0').rstrip('.')
    return s

# --- 1. Load Configuration Data ---

def get_hardcoded_config():
    """
    Returns a hardcoded dictionary of the model configuration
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


def get_hardcoded_bseries_data():
    """
    Returns a hardcoded DataFrame of the B-Series data
    """
    bseries_dict = {
        'J': [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0, 1.1],
        'KT': [0.29, 0.27, 0.25, 0.235, 0.24, 0.205, 0.175, 0.135, 0.11, 0.08, 0.04],
        'KQ': [0.045, 0.043, 0.04, 0.037, 0.032, 0.031, 0.03, 0.0285, 0.027, 0.026, 0.0255]
    }
    df = pd.DataFrame(bseries_dict)
    return df


# --- 2. Define the Calculation Functions (from Excel logic) ---

# --- Sheet 3 Logic ---
def calculate_resistance(V_kn, config):
    """
    Follows the logic of the "Resistance" sheet.
    Calculates RTotal for a given speed.
    """
    V_ms = V_kn * 0.514444
    
    # Column Re (–)
    Rn = V_ms * config['LPP'] / config['nu']
    
    # Column CF_ITTC (–)
    CF = 0.075 / (np.log10(Rn) - 2)**2
    
    # Column RV_hull (N)
    RF_hull = (0.5 * config['rho'] * config['S'] * V_ms**2) * \
              (CF * config['k_hull_factor'] + config['CA'])
    
    # Column RA_apnd (N)
    RApp_sum = (config['App_Rudder_S'] * config['App_Rudder_k'] +
                config['App_Shaft_S'] * config['App_Shaft_k'] +
                config['App_Bilge_S'] * config['App_Bilge_k'] +
                config['App_Other_S'] * config['App_Other_k'])
    
    RApp = (0.5 * config['rho'] * V_ms**2 * CF) * RApp_sum
    
    # Column RR_HM (N)
    RW = 0.0  # Placeholder, as per VBA
    
    # Column RT_total (N)
    RTotal = RF_hull + RApp + RW
    
    # Return all intermediate values
    return {
        "V (kn)": V_kn,
        "V (m/s)": V_ms,
        "Re (-)": Rn,
        "CF_ITTC (-)": CF,
        "RV_hull (N)": RF_hull,
        "RA_apnd (N)": RApp,
        "RT_total (N)": RTotal
    }

# --- BSeries Helper ---
def interpolate_prop_coeffs(J, bseries_df):
    """
    Uses numpy's interpolation function to replicate the
    Excel interpolation on the BSeries table.
    """
    # Use np.interp for fast linear interpolation
    KT = np.interp(J, bseries_df['J'], bseries_df['KT'])
    KQ = np.interp(J, bseries_df['J'], bseries_df['KQ'])
    return KT, KQ

# --- Sheet 4 Helper (Error Function for Solver) ---
def find_n_error(n_rps, V_kn, config, bseries_df, T_req):
    """
    This is the "error function" that fsolve (GoalSeek) tries to
    make equal to zero.
    
    f(n) = T_OW - T_req
    """
    # We must recalculate T_OW based on the new 'n_rps' guess
    V_ms = V_kn * 0.514444
    
    # Column VA (m/s)
    VA = V_ms * (1 - config['w'])
    
    # Handle division by zero if n_rps is 0
    if n_rps <= 0:
        return -T_req # Return a large error
        
    # Column J (–)
    J = VA / (n_rps * config['Dmax'])
    
    # Column KT(J)
    KT, _ = interpolate_prop_coeffs(J, bseries_df)
    
    # Column T_OW (N)
    T_OW = config['rho'] * (n_rps**2) * (config['Dmax']**4) * KT
    
    # Column f(n) (Error)
    error = T_OW - T_req
    return error

# --- Sheet 4 Logic ---
def solve_prop_match(res_data, config, bseries_df):
    """
    Follows the logic of the "PropMatch" sheet.
    Calculates T_req and solves for n(rps).
    """
    # Get values from Resistance calculation
    V_kn = res_data['V (kn)']
    V_ms = res_data['V (m/s)']
    RTotal = res_data['RT_total (N)']

    # Column T_req (N)
    T_req = RTotal / (1 - config['t'])
    
    # Run "GoalSeek" (fsolve) to find n_solved
    n_guess = config['n_design_rpm'] / 60
    n_solved = fsolve(
        find_n_error,       # The error function to solve
        n_guess,            # The starting guess
        args=(V_kn, config, bseries_df, T_req) # Extra args for the function
    )[0] # fsolve returns an array, get the first element

    # --- Recalculate final values with the SOLVED 'n' ---
    
    # Column VA (m/s)
    VA = V_ms * (1 - config['w'])
    
    # Column J (–)
    J = VA / (n_solved * config['Dmax'])
    
    # Columns KT(J), KQ(J)
    KT, KQ = interpolate_prop_coeffs(J, bseries_df)

    # Column T_OW (N) (for verification)
    T_OW = config['rho'] * (n_solved**2) * (config['Dmax']**4) * KT
    
    # Column Q_OW (N·m)
    Q_OW = config['rho'] * (n_solved**2) * (config['Dmax']**5) * KQ
    
    return {
        "n (rps)": n_solved,
        "T_req (N)": T_req,
        "VA (m/s)": VA,
        "J (-)": J,
        "KT (-)": KT,
        "KQ (-)": KQ,
        "T_OW (N)": T_OW,
        "Q_OW (N·m)": Q_OW
    }

# --- Sheet 5 Logic ---
def calculate_outputs(prop_data, config):
    """
    Follows the logic of the "Outputs" sheet.
    Calculates final power values.
    """
    # Get values from PropMatch calculation
    Q_OW = prop_data['Q_OW (N·m)']
    n_rps = prop_data['n (rps)']

    # Column PD (kW)
    PD_kW = (Q_OW * 2 * np.pi * n_rps) / 1000
    
    # Column PB (kW)
    PB_kW = PD_kW / config['etaS']
    
    # Column PB+SeaMargin (kW)
    PB_SM_kW = PB_kW * (1 + config['SeaMargin_pct'] / 100)
    
    return {
        "PD (kW)": PD_kW,
        "PB (kW)": PB_kW,
        "PB+SeaMargin (kW)": PB_SM_kW
    }

# --- 3. Main Workflow ---

def main_workflow():
    """
    Runs the full end-to-end calculation.
    """
    
    # --- Load Data ---
    config = get_hardcoded_config()
    bseries_data = get_hardcoded_bseries_data()

    # --- CLI: allow single-speed 'sea report' or full table ---
    parser = argparse.ArgumentParser(description='Speed-Power model: single-row sea report or full table')
    parser.add_argument('--speed', type=float, help='Run model for a single speed (knots).')
    args = parser.parse_args()

    # --- Setup Speed Grid ---
    # Default behavior: if no --speed is provided, run only for 13.0 kn
    if args.speed is not None:
        print(f"Running single calculation for {args.speed} knots.")
        speeds = np.array([float(args.speed)])
    else:
        default_speed = 13.0
        print(f"No --speed provided: defaulting to single-row sea report at {default_speed} knots.\n")
        speeds = np.array([default_speed])

    all_results = []
    
    print("===== STARTING MODEL CALCULATION =====")
    
    # --- Loop through each speed (like the macro) ---
    for V_kn in speeds:
        
        # --- 1. "Resistance" Sheet Calculation ---
        res_data = calculate_resistance(V_kn, config)
        
        # --- 2. "PropMatch" Sheet Calculation ---
        prop_data = solve_prop_match(res_data, config, bseries_data)
        
        # --- 3. "Outputs" Sheet Calculation ---
        output_data = calculate_outputs(prop_data, config)
        
        # --- Store Results ---
        # Combine the dictionaries for the final row
        result_row = {
            "V (kn)": V_kn,
            "RT_total (N)": res_data["RT_total (N)"],
            "T_req (N)": prop_data["T_req (N)"],
            "n (rps)": prop_data["n (rps)"],
            "J (-)": prop_data["J (-)"],
            "KT (-)": prop_data["KT (-)"],
            "KQ (-)": prop_data["KQ (-)"],
            "PD (kW)": output_data["PD (kW)"],
            "PB (kW)": output_data["PB (kW)"],
            "PB+SeaMargin (kW)": output_data["PB+SeaMargin (kW)"]
        }
        all_results.append(result_row)

        # --- Print detailed calculation when running a single-speed or for 13.0 sample ---
        if (args.speed is not None) or (V_kn == 13.0):
            print(f"--- DETAILED CALCULATION (V = {fmt(V_kn)} knots) ---")
            print("\n  1. 'Resistance' Sheet:")
            print(f"    V (kn)         = {fmt(res_data['V (kn)'])}")
            print(f"    V (m/s)        = {fmt(res_data['V (m/s)'])}")
            print(f"    Re (-)         = {fmt(res_data['Re (-)'])}")
            print(f"    CF_ITTC (-)    = {fmt(res_data['CF_ITTC (-)'])}")
            print(f"    RV_hull (N)    = {fmt(res_data['RV_hull (N)'])}")
            print(f"    RA_apnd (N)    = {fmt(res_data['RA_apnd (N)'])}")
            print(f"    RT_total (N)   = {fmt(res_data['RT_total (N)'])}")
            
            print("\n  2. 'PropMatch' Sheet (Solver):")
            print(f"    T_req (N)      = {fmt(prop_data['T_req (N)'])} (This is the 'Demand' target)")
            print(f"    SOLVED n (rps) = {fmt(prop_data['n (rps)'])} (This is the 'GoalSeek' answer)")
            print(f"    J (-)          = {fmt(prop_data['J (-)'])}")
            print(f"    KT (-)         = {fmt(prop_data['KT (-)'])}")
            print(f"    KQ (-)         = {fmt(prop_data['KQ (-)'])}")

            print("\n  3. 'Outputs' Sheet:")
            print(f"    PD (kW)        = {fmt(output_data['PD (kW)'])}")
            print(f"    PB (kW)        = {fmt(output_data['PB (kW)'])}")
            print(f"    PB+SeaMargin (kW) = {fmt(output_data['PB+SeaMargin (kW)'])}")
            print("-------------------------------------------\n")

    # --- Prepare DataFrame for printing ---
    df_results = pd.DataFrame(all_results)

    # Set display options
    pd.set_option('display.max_rows', None)
    pd.set_option('display.width', 1000)
    pd.set_option('display.precision', 4)

    # Define all columns to print
    final_cols = [
        "V (kn)", "PD (kW)", "PB (kW)", "PB+SeaMargin (kW)",
        "n (rps)", "J (-)", "KT (-)", "KQ (-)",
        "T_req (N)", "RT_total (N)"
    ]
    
    print_title = "===== FINAL SPEED-POWER TABLE ====="
    if args.speed is not None:
        print_title = f"===== MODEL RESULTS FOR {args.speed} kn ====="

    print(print_title)
    # Format numeric values for consistent display (up to 6 decimals, no unnecessary trailing zeros)
    df_print = df_results[final_cols].copy()
    for col in df_print.columns:
        df_print[col] = df_print[col].apply(lambda v: fmt(v))

    # If single-row, print a tidy header line and a value line with controlled spacing
    if len(df_print) == 1:
        # Print each column on its own line as 'Header: value' to avoid wrapping
        row = df_print.iloc[0]
        for col in df_print.columns:
            print(f"{col}: {row[col]}")
    else:
        # Fall back to DataFrame string for multi-row (should be rare)
        print(df_print.to_string(index=False))

    print("\n===== Automation Complete. =====")

# ==========================================================
#  EXECUTION
# ==========================================================

if __name__ == "__main__":
    main_workflow()