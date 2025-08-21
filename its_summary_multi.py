#!/usr/bin/env python3
"""
Enhanced Interrupted Time Series Analysis Script

This script performs interrupted time series analysis on Excel data with multiple interventions
and multiple outcome variables (Impressions and Position).
"""

import argparse
import json
import pandas as pd
import numpy as np
import statsmodels.api as sm
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings

# Suppress warnings for cleaner output
warnings.filterwarnings('ignore')

def parse_arguments():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description='Enhanced Interrupted Time Series Analysis')
    parser.add_argument('--excel', required=True, help='Path to Excel file')
    parser.add_argument('--algo_start', default='2025-06-30', help='Algorithm start date (YYYY-MM-DD)')
    parser.add_argument('--algo_end', default='2025-07-17', help='Algorithm end date (YYYY-MM-DD)')
    parser.add_argument('--updates_json', default='{}', help='JSON string of brand update dates')
    parser.add_argument('--output', default='its_summary_multi.xlsx', help='Output Excel file name')
    parser.add_argument('--variables', default='clicks,impressions,psotion', help='Comma-separated list of variables to analyze')
    
    return parser.parse_args()

def normalize_column_names(df):
    """Normalize column names to lowercase."""
    df.columns = df.columns.str.lower()
    return df

def create_regressors(df, algo_start, algo_end, update_date):
    """Create regressors for interrupted time series analysis."""
    # Convert dates to datetime
    df['date'] = pd.to_datetime(df['date'])
    algo_start = pd.to_datetime(algo_start)
    algo_end = pd.to_datetime(algo_end)
    
    if update_date:
        update_date = pd.to_datetime(update_date)
    
    # Sort by date
    df = df.sort_values('date').reset_index(drop=True)
    
    # Create time index (days since first observation)
    first_date = df['date'].min()
    df['t'] = (df['date'] - first_date).dt.days
    
    # Algorithm intervention regressors
    df['D_algo'] = (df['date'] >= algo_start).astype(int)
    
    # Algorithm slope regressor (days since algo_start, capped at window length)
    window_length = (algo_end - algo_start).days
    df['H_algo'] = np.where(
        (df['date'] >= algo_start) & (df['date'] <= algo_end),
        np.minimum((df['date'] - algo_start).dt.days, window_length),
        0
    )
    
    # Update intervention regressors
    if update_date:
        df['D_update'] = (df['date'] >= update_date).astype(int)
        df['H_update'] = np.where(
            df['date'] >= update_date,
            (df['date'] - update_date).dt.days,
            0
        )
    else:
        df['D_update'] = 0
        df['H_update'] = 0
    
    return df

def fit_model(df, variable):
    """Fit OLS model with Newey-West HAC standard errors."""
    # Prepare variables
    y = df[variable]
    X = sm.add_constant(df[['t', 'D_algo', 'H_algo', 'D_update', 'H_update']])
    
    # Fit model
    model = sm.OLS(y, X)
    results = model.fit(cov_type='HAC', cov_kwds={'maxlags': 7})
    
    return results

def get_emoji_and_conclusion(coef, p_value, variable):
    """Get emoji based on coefficient sign and significance."""
    if p_value < 0.05:
        # For position, negative coefficients are good (lower position = better)
        if variable == 'psotion':
            if coef < 0:
                return '🟢'  # green circle (good - position improved)
            else:
                return '🔴'  # red circle (bad - position worsened)
        else:
            # For other metrics, positive coefficients are good
            if coef > 0:
                return '🟢'  # green circle
            else:
                return '🔴'  # red circle
    else:
        return '⚪'  # white circle

def determine_conclusion(update_level_coef, update_level_p, update_slope_coef, update_slope_p, variable):
    """Determine conclusion based on update coefficients."""
    if variable == 'psotion':
        # For position, negative coefficients are good (lower position = better)
        update_significant_positive = (
            (update_level_p < 0.05 and update_level_coef < 0) or
            (update_slope_p < 0.05 and update_slope_coef < 0)
        )
        
        update_significant_negative = (
            (update_level_p < 0.05 and update_level_coef > 0) or
            (update_slope_p < 0.05 and update_slope_coef > 0)
        )
        
        if update_significant_positive:
            return f"Update helped improve {variable} (lower is better)"
        elif update_significant_negative:
            return f"Update coincided with {variable} decline (higher is worse)"
        else:
            return f"No clear {variable} update effect"
    else:
        # For other metrics, positive coefficients are good
        update_significant_positive = (
            (update_level_p < 0.05 and update_level_coef > 0) or
            (update_slope_p < 0.05 and update_slope_coef > 0)
        )
        
        update_significant_negative = (
            (update_level_p < 0.05 and update_level_coef < 0) or
            (update_slope_p < 0.05 and update_slope_coef < 0)
        )
        
        if update_significant_positive:
            return f"Update helped sustain {variable} trend"
        elif update_significant_negative:
            return f"Update coincided with {variable} decline"
        else:
            return f"No clear {variable} update effect"

def create_excel_output(results_data, output_file, variables):
    """Create Excel output with formatted sheets for multiple variables."""
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Create sheets for each variable
    for variable in variables:
        var_name = variable.capitalize()
        
        # Create Colour sheet for this variable
        ws_colour = wb.create_sheet(f"{var_name}_Colour")
        
        # Prepare data for Colour sheet
        colour_data = []
        for brand, data in results_data.items():
            if variable in data:
                row = {
                    'Brand': brand,
                    'Algo Level (coef, p)': f"{data[variable]['algo_level_emoji']} {data[variable]['algo_level_coef']:.2f}, {data[variable]['algo_level_p']:.4f}",
                    'Algo Slope (coef, p)': f"{data[variable]['algo_slope_emoji']} {data[variable]['algo_slope_coef']:.2f}, {data[variable]['algo_slope_p']:.4f}",
                    'Update Level (coef, p)': f"{data[variable]['update_level_emoji']} {data[variable]['update_level_coef']:.2f}, {data[variable]['update_level_p']:.4f}",
                    'Update Slope (coef, p)': f"{data[variable]['update_slope_emoji']} {data[variable]['update_slope_coef']:.2f}, {data[variable]['update_slope_p']:.4f}",
                    'Conclusion': data[variable]['conclusion']
                }
                colour_data.append(row)
        
        # Write Colour sheet
        if colour_data:
            df_colour = pd.DataFrame(colour_data)
            for r in dataframe_to_rows(df_colour, index=False, header=True):
                ws_colour.append(r)
        
        # Create Numeric sheet for this variable
        ws_numeric = wb.create_sheet(f"{var_name}_Numeric")
        
        # Prepare data for Numeric sheet
        numeric_data = []
        for brand, data in results_data.items():
            if variable in data:
                row = {
                    'Brand': brand,
                    'Algo level coef': round(data[variable]['algo_level_coef'], 2),
                    'Algo level p': round(data[variable]['algo_level_p'], 4),
                    'Algo slope coef': round(data[variable]['algo_slope_coef'], 2),
                    'Algo slope p': round(data[variable]['algo_slope_p'], 4),
                    'Update level coef': round(data[variable]['update_level_coef'], 2),
                    'Update level p': round(data[variable]['update_level_p'], 4),
                    'Update slope coef': round(data[variable]['update_slope_coef'], 2),
                    'Update slope p': round(data[variable]['update_slope_p'], 4),
                    'Conclusion': data[variable]['conclusion']
                }
                numeric_data.append(row)
        
        # Write Numeric sheet
        if numeric_data:
            df_numeric = pd.DataFrame(numeric_data)
            for r in dataframe_to_rows(df_numeric, index=False, header=True):
                ws_numeric.append(r)
    
    # Save workbook
    wb.save(output_file)

def print_console_summary(results_data, variables):
    """Print console summary table for all variables."""
    for variable in variables:
        var_name = variable.capitalize()
        print(f"\n" + "="*80)
        print(f"INTERRUPTED TIME SERIES ANALYSIS SUMMARY - {var_name.upper()}")
        print("="*80)
        
        print(f"{'Brand':<20} {'Algo Level':<12} {'Algo Slope':<12} {'Update Level':<12} {'Update Slope':<12} {'Conclusion':<30}")
        print("-"*100)
        
        for brand, data in results_data.items():
            if variable in data:
                algo_level = f"{data[variable]['algo_level_coef']:.2f} ({data[variable]['algo_level_p']:.3f})"
                algo_slope = f"{data[variable]['algo_slope_coef']:.2f} ({data[variable]['algo_slope_p']:.3f})"
                update_level = f"{data[variable]['update_level_coef']:.2f} ({data[variable]['update_level_p']:.3f})"
                update_slope = f"{data[variable]['update_slope_coef']:.2f} ({data[variable]['update_slope_p']:.3f})"
                
                print(f"{brand:<20} {algo_level:<12} {algo_slope:<12} {update_level:<12} {update_slope:<12} {data[variable]['conclusion']:<30}")

def main():
    """Main function."""
    args = parse_arguments()
    
    # Parse variables
    variables = [v.strip().lower() for v in args.variables.split(',')]
    
    # Parse updates JSON
    try:
        updates = json.loads(args.updates_json)
    except json.JSONDecodeError:
        print("Error: Invalid JSON in --updates_json argument")
        return
    
    # Read Excel file
    try:
        excel_file = pd.ExcelFile(args.excel)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return
    
    results_data = {}
    
    # Process each brand sheet
    for sheet_name in excel_file.sheet_names:
        print(f"Processing brand: {sheet_name}")
        
        try:
            # Read sheet
            df = pd.read_excel(args.excel, sheet_name=sheet_name)
            
            # Normalize column names
            df = normalize_column_names(df)
            
            # Check required columns
            required_cols = ['date'] + variables
            missing_cols = [col for col in required_cols if col not in df.columns]
            if missing_cols:
                print(f"Warning: Missing required columns in {sheet_name}: {missing_cols}. Skipping.")
                continue
            
            # Get update date for this brand
            update_date = updates.get(sheet_name)
            
            # Create regressors
            df = create_regressors(df, args.algo_start, args.algo_end, update_date)
            
            # Initialize results for this brand
            results_data[sheet_name] = {}
            
            # Analyze each variable
            for variable in variables:
                try:
                    # Fit model
                    results = fit_model(df, variable)
                    
                    # Extract coefficients and p-values
                    params = results.params
                    pvalues = results.pvalues
                    
                    # Get coefficients for each term
                    algo_level_coef = params.get('D_algo', 0)
                    algo_level_p = pvalues.get('D_algo', 1.0)
                    algo_slope_coef = params.get('H_algo', 0)
                    algo_slope_p = pvalues.get('H_algo', 1.0)
                    update_level_coef = params.get('D_update', 0)
                    update_level_p = pvalues.get('D_update', 1.0)
                    update_slope_coef = params.get('H_update', 0)
                    update_slope_p = pvalues.get('H_update', 1.0)
                    
                    # Get emojis
                    algo_level_emoji = get_emoji_and_conclusion(algo_level_coef, algo_level_p, variable)
                    algo_slope_emoji = get_emoji_and_conclusion(algo_slope_coef, algo_slope_p, variable)
                    update_level_emoji = get_emoji_and_conclusion(update_level_coef, update_level_p, variable)
                    update_slope_emoji = get_emoji_and_conclusion(update_slope_coef, update_slope_p, variable)
                    

                    
                    # Determine conclusion
                    conclusion = determine_conclusion(
                        update_level_coef, update_level_p,
                        update_slope_coef, update_slope_p, variable
                    )
                    
                    # Store results for this variable
                    results_data[sheet_name][variable] = {
                        'algo_level_coef': algo_level_coef,
                        'algo_level_p': algo_level_p,
                        'algo_level_emoji': algo_level_emoji,
                        'algo_slope_coef': algo_slope_coef,
                        'algo_slope_p': algo_slope_p,
                        'algo_slope_emoji': algo_slope_emoji,
                        'update_level_coef': update_level_coef,
                        'update_level_p': update_level_p,
                        'update_level_emoji': update_level_emoji,
                        'update_slope_coef': update_slope_coef,
                        'update_slope_p': update_slope_p,
                        'update_slope_emoji': update_slope_emoji,
                        'conclusion': conclusion
                    }
                    
                except Exception as e:
                    print(f"Error analyzing {variable} for {sheet_name}: {e}")
                    continue
            
        except Exception as e:
            print(f"Error processing {sheet_name}: {e}")
            continue
    
    # Create Excel output
    if results_data:
        create_excel_output(results_data, args.output, variables)
        print(f"\nResults saved to: {args.output}")
        
        # Print console summary
        print_console_summary(results_data, variables)
    else:
        print("No valid data processed. Check your Excel file and column names.")

if __name__ == "__main__":
    main()
