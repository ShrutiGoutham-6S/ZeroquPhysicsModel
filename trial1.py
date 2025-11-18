"""
Full Speed-Power Model Automation
---------------------------------
This script correctly replicates the *ENTIRE* logic of the
Excel spreadsheet, including the "GoalSeek" function.

It uses the real formulas from the macros and the data from:
- 'SpeedPower_GreyBox_V1.xlsx - Inputs.csv'
- 'SpeedPower_GreyBox_V1.xlsx - BSeries.csv'

Requires: pandas, numpy, scipy
(Install with: pip install pandas numpy scipy)
"""

import pandas as pd
import numpy as np
from scipy.optimize import fsolve
import sys

# --- 1. Load Configuration Data ---

def get_hardcoded_config():
    """
    Returns a hardcoded dictionary of the model configuration
    (replaces load_config from 'Inputs.csv').
    """
    print("Loading hardcoded configuration...")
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
    print("Configuration loaded successfully.\n")
    return config


def get_hardcoded_bseries_data():
    """
    Returns a hardcoded DataFrame of the B-Series data
    (replaces load_bseries from 'BSeries.csv').
    """
    print("Loading hardcoded B-Series data...")
    bseries_dict = {
        'J (-)': [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0, 1.1],
        'KT (-)': [0.29, 0.27, 0.25, 0.235, 0.24, 0.205, 0.175, 0.135, 0.11, 0.08, 0.04],
        'KQ (-)': [0.045, 0.043, 0.04, 0.037, 0.032, 0.031, 0.03, 0.0285, 0.027, 0.026, 0.0255]
    }
    df = pd.DataFrame(bseries_dict)
    print("B-Series data loaded successfully.\n")
    return df


# --- 2. Define the Calculation Functions (from Excel logic) ---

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
    
    # Return all intermediate values for printing
    return {
        "V (kn)": V_kn,
        "V (m/s)": V_ms,
        "Re (-)": Rn,
        "CF_ITTC (-)": CF,
        "RV_hull (N)": RF_hull,
        "RA_apnd (N)": RApp,
        "RT_total (N)": RTotal
    }

def interpolate_prop_coeffs(J, bseries_df):
    """
    Uses numpy's interpolation function to replicate the
    Excel interpolation on the BSeries table.
    """
    # Use np.interp for fast linear interpolation
    KT = np.interp(J, bseries_df['J (-)'], bseries_df['KT (-)'])
    KQ = np.interp(J, bseries_df['J (-)'], bseries_df['KQ (-)'])
    return KT, KQ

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

# --- 3. Main Workflow ---

def main_workflow():
    """
    Runs the full end-to-end calculation.
    """
    
    # --- Load Data ---
    config = get_hardcoded_config()
    bseries_data = get_hardcoded_bseries_data()

    # --- Setup Speed Grid ---
    speeds = np.arange(
        config['Vmin_kn'], 
        config['Vmax_kn'] + config['Vstep_kn'], 
        config['Vstep_kn']
    )
    
    all_results = []
    
    print("===== STARTING MODEL CALCULATION =====")
    print(f"Calculating for speeds from {config['Vmin_kn']} to {config['Vmax_kn']} knots.\n")
    
    # --- Loop through each speed (like the macro) ---
    for V_kn in speeds:
        
        # --- 1. "Resistance" Sheet Calculation ---
        res_calcs = calculate_resistance(V_kn, config)
        RTotal = res_calcs["RT_total (N)"]
        
        # --- 2. "PropMatch" Sheet Calculation ---
        
        # Column T_req (N)
        T_req = RTotal / (1 - config['t'])
        
        # Run "GoalSeek" (fsolve)
        n_guess = config['n_design_rpm'] / 60
        n_solved = fsolve(
            find_n_error,       # The function to solve
            n_guess,            # The starting guess
            args=(V_kn, config, bseries_data, T_req) # Extra args for the function
        )[0] # fsolve returns an array, get the first element
        
        # --- 3. "Outputs" Sheet Calculation ---
        
        # Recalculate intermediate values with the SOLVED 'n'
        V_ms = res_calcs["V (m/s)"]
        VA = V_ms * (1 - config['w'])
        J = VA / (n_solved * config['Dmax'])
        KT, KQ = interpolate_prop_coeffs(J, bseries_data)
        
        # Column Q_OW (N·m)
        Q_OW = config['rho'] * (n_solved**2) * (config['Dmax']**5) * KQ
        
        # Column PD (kW)
        PD_kW = (Q_OW * 2 * np.pi * n_solved) / 1000
        
        # Column PB (kW)
        PB_kW = PD_kW / config['etaS']
        
        # Column PB+SeaMargin (kW)
        PB_SM_kW = PB_kW * (1 + config['SeaMargin_pct'] / 100)
        
        # --- Store Results ---
        result_row = {
            "V (kn)": V_kn,
            "PD (kW)": PD_kW,
            "PB (kW)": PB_kW,
            "PB+SeaMargin (kW)": PB_SM_kW,
            "n (rps)": n_solved,
            "J (-)": J,
            "KT (-)": KT,
            "KQ (-)": KQ,
            "T_req (N)": T_req,
            "RT_total (N)": RTotal
        }
        all_results.append(result_row)

        # --- Print Sample Calculation (for 13.0 knots) ---
        if V_kn == 13.0:
            print("--- SAMPLE CALCULATION (V = 13.0 knots) ---")
            print("\n  1. 'Resistance' Sheet:")
            print(f"    V (kn)         = {res_calcs['V (kn)']:.1f}")
            print(f"    V (m/s)        = {res_calcs['V (m/s)']:.6f}")
            print(f"    Re (-)         = {res_calcs['Re (-)']:.2f}")
            print(f"    CF_ITTC (-)    = {res_calcs['CF_ITTC (-)']:.6f}")
            print(f"    RV_hull (N)    = {res_calcs['RV_hull (N)']:.2f}")
            print(f"    RA_apnd (N)    = {res_calcs['RA_apnd (N)']:.2f}")
            print(f"    RT_total (N)   = {res_calcs['RT_total (N)']:.2f}")
            
            print("\n  2. 'PropMatch' Sheet (Solver):")
            print(f"    T_req (N)      = {T_req:.2f} (This is the 'Demand' target)")
            print(f"    SOLVED n (rps) = {n_solved:.6f} (This is the 'GoalSeek' answer)")
            print(f"    J (-)          = {J:.6f}")
            print(f"    KT (-)         = {KT:.6f}")
            print(f"    KQ (-)         = {KQ:.6f}")

            print("\n  3. 'Outputs' Sheet:")
            print(f"    Q_OW (N·m)     = {Q_OW:.2f}")
            print(f"    PD (kW)        = {PD_kW:.2f}")
            print(f"    PB (kW)        = {PB_kW:.2f}")
            print(f"    PB+SeaMargin (kW) = {PB_SM_kW:.2f}")
            print("-------------------------------------------\n")

    # --- Print Final Full Table ---
    print("===== FINAL SPEED-POWER TABLE =====")
    
    df_results = pd.DataFrame(all_results)
    
    # Set display options for the final table
    pd.set_option('display.max_rows', None)
    pd.set_option('display.width', 1000)
    pd.set_option('display.precision', 4)
    
    # Define all columns to print, as requested
    final_cols = [
        "V (kn)", "PD (kW)", "PB (kW)", "PB+SeaMargin (kW)", 
        "n (rps)", "J (-)", "KT (-)", "KQ (-)", 
        "T_req (N)", "RT_total (N)"
    ]
    
    # Ensure we only try to print columns that exist in the DataFrame
    final_cols_exist = [col for col in final_cols if col in df_results.columns]
    
    print(df_results[final_cols_exist].to_string(index=False))
    print("\n===== Automation Complete. =====")


# ==========================================================
#  EXECUTION
# ==========================================================

if __name__ == "__main__":
    main_workflow()