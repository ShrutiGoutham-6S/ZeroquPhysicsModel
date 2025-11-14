"""
Full Speed-Power Model Automation
---------------------------------
This script replicates the logic of the Excel spreadsheet and
generates a single-row report for a given speed.

It uses hardcoded data and outputs a multi-sheet Excel file.

Requires: pandas, numpy, scipy, xlsxwriter
(Install with: pip install pandas numpy scipy xlsxwriter)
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
            # Use .item() to convert numpy types to standard python types
            x = x.item()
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
    # Rename columns to match Excel
    df.columns = ['J (–)', 'KT (–)', 'KQ (–)']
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
    
    # Column PE (kW) - NEW
    PE_kW = RTotal * V_ms / 1000
    
    # Return all intermediate values
    return {
        "V (kn)": V_kn,
        "V (m/s)": V_ms,
        "Re (–)": Rn,
        "CF_ITTC (–)": CF,
        "RV_hull (N)": RF_hull,
        "RA_apnd (N)": RApp,
        "RT_total (N)": RTotal,
        "PE (kW)": PE_kW  # Added this column
    }

# --- BSeries Helper ---
def interpolate_prop_coeffs(J, bseries_df):
    """
    Uses numpy's interpolation function to replicate the
    Excel interpolation on the BSeries table.
    """
    # Use np.interp for fast linear interpolation
    KT = np.interp(J, bseries_df['J (–)'], bseries_df['KT (–)'])
    KQ = np.interp(J, bseries_df['J (–)'], bseries_df['KQ (–)'])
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
    
    # Prevent J from going out of the lookup table range
    min_J = bseries_df['J (–)'].min()
    max_J = bseries_df['J (–)'].max()
    if J < min_J or J > max_J:
        return 1e9 # Return a large error to push solver back
    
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
        "J (–)": J,
        "KT(J)": KT,
        "KQ(J)": KQ,
        "T_OW (N)": T_OW,
        "Q_OW (N·m)": Q_OW,
        "f(n)=T_OW−T_req": T_OW - T_req # Include the final error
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
    Runs the full end-to-end calculation for a single speed
    and saves the results to a multi-sheet Excel file.
    """
    
    # --- Load Data ---
    config = get_hardcoded_config()
    bseries_data = get_hardcoded_bseries_data()

    # --- CLI: Get the single speed and output filename ---
    parser = argparse.ArgumentParser(description='Run Speed-Power model for a single speed and save to Excel.')
    parser.add_argument('--speed', type=float, default=13.0,
                        help='Single speed (knots) to calculate (default: 13.0)')
    parser.add_argument('--output', type=str, default='speed_power_report.xlsx',
                        help='Output Excel file name (default: speed_power_report.xlsx)')
    args = parser.parse_args()
    
    V_kn = args.speed
    output_filename = args.output

    print(f"===== STARTING MODEL CALCULATION FOR V = {fmt(V_kn)} kn =====")
    
    # --- Run the full calculation chain ---
    
    # 1. "Resistance" Sheet Calculation
    res_data = calculate_resistance(V_kn, config)
    
    # 2. "PropMatch" Sheet Calculation
    prop_data = solve_prop_match(res_data, config, bseries_data)
    
    # 3. "Outputs" Sheet Calculation
    output_data = calculate_outputs(prop_data, config)
    
    # --- Print detailed console calculation ---
    print(f"--- DETAILED CALCULATION (V = {fmt(V_kn)} knots) ---")
    print("\n  1. 'Resistance' Sheet:")
    print(f"    V (kn)         = {fmt(res_data['V (kn)'])}")
    print(f"    V (m/s)        = {fmt(res_data['V (m/s)'])}")
    print(f"    Re (–)         = {fmt(res_data['Re (–)'])}")
    print(f"    CF_ITTC (–)    = {fmt(res_data['CF_ITTC (–)'])}")
    print(f"    RV_hull (N)    = {fmt(res_data['RV_hull (N)'])}")
    print(f"    RA_apnd (N)    = {fmt(res_data['RA_apnd (N)'])}")
    print(f"    RT_total (N)   = {fmt(res_data['RT_total (N)'])}")
    print(f"    PE (kW)        = {fmt(res_data['PE (kW)'])}") # Added PE (kW)
    
    print("\n  2. 'PropMatch' Sheet (Solver):")
    print(f"    T_req (N)      = {fmt(prop_data['T_req (N)'])} (This is the 'Demand' target)")
    print(f"    SOLVED n (rps) = {fmt(prop_data['n (rps)'])} (This is the 'GoalSeek' answer)")
    print(f"    J (–)          = {fmt(prop_data['J (–)'])}")
    print(f"    KT(J)          = {fmt(prop_data['KT(J)'])}")
    print(f"    KQ(J)          = {fmt(prop_data['KQ(J)'])}")
    print(f"    f(n)=T_OW−T_req = {fmt(prop_data['f(n)=T_OW−T_req'])}") # Updated name

    print("\n  3. 'Outputs' Sheet:")
    print(f"    PD (kW)        = {fmt(output_data['PD (kW)'])}")
    print(f"    PB (kW)        = {fmt(output_data['PB (kW)'])}")
    print(f"    PB+SeaMargin (kW) = {fmt(output_data['PB+SeaMargin (kW)'])}")
    print("-------------------------------------------\n")

    # --- 5. Write to Excel File ---
    print(f"===== Writing results to {output_filename} =====")
    
    with pd.ExcelWriter(output_filename, engine='xlsxwriter') as writer:
        
        # --- Sheet 1: Inputs ---
        df_inputs = pd.DataFrame.from_dict(config, orient='index', columns=['Value'])
        df_inputs.index.name = 'Parameter'
        df_inputs.to_excel(writer, sheet_name='Inputs')
        
        # --- Sheet 2: BSeries ---
        bseries_data.to_excel(writer, sheet_name='BSeries', index=False)
        
        # --- Sheet 3: Resistance ---
        # Added 'i' and 'PE (kW)' to match your list
        res_data['i'] = 1
        res_cols = ["i", "V (kn)", "V (m/s)", "Re (–)", "CF_ITTC (–)", 
                    "RV_hull (N)", "RA_apnd (N)", "RR_HM (N)", "RT_total (N)", "PE (kW)"]
        df_res = pd.DataFrame([res_data], columns=res_cols)
        df_res.to_excel(writer, sheet_name='Resistance', index=False)

        # --- Sheet 4: PropMatch ---
        # Assembled this row from all 3 data dictionaries to match your list
        prop_match_row = {
            "i": 1,
            "V (kn)": res_data["V (kn)"],
            "V (m/s)": res_data["V (m/s)"],
            "VA (m/s)": prop_data["VA (m/s)"],
            "n (rps)": prop_data["n (rps)"],
            "J (–)": prop_data["J (–)"],
            "KT(J)": prop_data["KT(J)"],
            "KQ(J)": prop_data["KQ(J)"],
            "T_OW (N)": prop_data["T_OW (N)"],
            "Q_OW (N·m)": prop_data["Q_OW (N·m)"],
            "T_req (N)": prop_data["T_req (N)"],
            "f(n)=T_OW−T_req": prop_data["f(n)=T_OW−T_req"],
            "PD (kW)": output_data["PD (kW)"], # Pulled from outputs
            "PB (kW)": output_data["PB (kW)"]  # Pulled from outputs
        }
        # Use your exact column list order
        prop_match_cols = [
            "i", "V (kn)", "V (m/s)", "VA (m/s)", "n (rps)", "J (–)", "KT(J)", 
            "KQ(J)", "T_OW (N)", "Q_OW (N·m)", "T_req (N)", "f(n)=T_OW−T_req", 
            "PD (kW)", "PB (kW)"
        ]
        df_prop = pd.DataFrame([prop_match_row], columns=prop_match_cols)
        df_prop.to_excel(writer, sheet_name='PropMatch', index=False)
        
        # --- Sheet 5: Outputs ---
        output_row = {
            "V (kn)": res_data["V (kn)"], # Pulled from resistance data
            "PD (kW)": output_data["PD (kW)"],
            "PB (kW)": output_data["PB (kW)"],
            "PB+SeaMargin (kW)": output_data["PB+SeaMargin (kW)"]
        }
        # Use your exact column list order
        output_cols = ["V (kn)", "PD (kW)", "PB (kW)", "PB+SeaMargin (kW)"]
        df_out = pd.DataFrame([output_row], columns=output_cols)
        df_out.to_excel(writer, sheet_name='Outputs', index=False)
        
    print(f"Successfully saved 5 sheets to {output_filename}")
    print("\n===== Automation Complete. =====")


# ==========================================================
#  EXECUTION
# ==========================================================

if __name__ == "__main__":
    main_workflow()