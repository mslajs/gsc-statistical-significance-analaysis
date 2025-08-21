#!/usr/bin/env python3
"""
Interrupted Time Series Analysis Script

This script performs interrupted time series analysis on Excel data with multiple interventions.
It analyzes the impact of algorithm changes and brand updates on impressions.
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
    parser = argparse.ArgumentParser(description='Interrupted Time Series Analysis')
    parser.add_argument('--excel', required=True, help='Path to Excel file')
    parser.add_argument('--algo_start', default='2025-06-30', help='Algorithm start date (YYYY-MM-DD)')
    parser.add_argument('--algo_end', default='2025-07-17', help='Algorithm end date (YYYY-MM-DD)')
    parser.add_argument('--updates_json', default='{}', help='JSON string of brand update dates')
    parser.add_argument('--output', default='its_summary.xlsx', help='Output Excel file name')
    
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

def fit_model(df):
    """Fit OLS model with Newey-West HAC standard errors."""
    # Prepare variables
    y = df['impressions']
    X = sm.add_constant(df[['t', 'D_algo', 'H_algo', 'D_update', 'H_update']])
    
    # Fit model
    model = sm.OLS(y, X)
    results = model.fit(cov_type='HAC', cov_kwds={'maxlags': 7})
    
    return results

def get_emoji_and_conclusion(coef, p_value):
    """Get emoji based on coefficient sign and significance."""
    if p_value < 0.05:
        if coef > 0:
            return '🟢'  # green circle
        else:
            return '🔴'  # red circle
    else:
        return '⚪'  # white circle

def determine_conclusion(update_level_coef, update_level_p, update_slope_coef, update_slope_p):
    """Determine conclusion based on update coefficients."""
    update_significant_positive = (
        (update_level_p < 0.05 and update_level_coef > 0) or
        (update_slope_p < 0.05 and update_slope_coef > 0)
    )
    
    update_significant_negative = (
        (update_level_p < 0.05 and update_level_coef < 0) or
        (update_slope_p < 0.05 and update_slope_coef < 0)
    )
    
    if update_significant_positive:
        return "Update helped sustain trend"
    elif update_significant_negative:
        return "Update coincided with decline"
    else:
        return "No clear update effect"

def create_excel_output(results_data, output_file):
    """Create Excel output with formatted sheets."""
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Create Colour sheet
    ws_colour = wb.create_sheet("Colour")
    
    # Prepare data for Colour sheet
    colour_data = []
    for brand, data in results_data.items():
        row = {
            'Brand': brand,
            'Algo Level (coef, p)': f"{data['algo_level_emoji']} {data['algo_level_coef']:.2f}, {data['algo_level_p']:.4f}",
            'Algo Slope (coef, p)': f"{data['algo_slope_emoji']} {data['algo_slope_coef']:.2f}, {data['algo_slope_p']:.4f}",
            'Update Level (coef, p)': f"{data['update_level_emoji']} {data['update_level_coef']:.2f}, {data['update_level_p']:.4f}",
            'Update Slope (coef, p)': f"{data['update_slope_emoji']} {data['update_slope_coef']:.2f}, {data['update_slope_p']:.4f}",
            'Conclusion': data['conclusion']
        }
        colour_data.append(row)
    
    # Write Colour sheet
    df_colour = pd.DataFrame(colour_data)
    for r in dataframe_to_rows(df_colour, index=False, header=True):
        ws_colour.append(r)
    
    # Create Numeric sheet
    ws_numeric = wb.create_sheet("Numeric")
    
    # Prepare data for Numeric sheet
    numeric_data = []
    for brand, data in results_data.items():
        row = {
            'Brand': brand,
            'Algo level coef': round(data['algo_level_coef'], 2),
            'Algo level p': round(data['algo_level_p'], 4),
            'Algo slope coef': round(data['algo_slope_coef'], 2),
            'Algo slope p': round(data['algo_slope_p'], 4),
            'Update level coef': round(data['update_level_coef'], 2),
            'Update level p': round(data['update_level_p'], 4),
            'Update slope coef': round(data['update_slope_coef'], 2),
            'Update slope p': round(data['update_slope_p'], 4),
            'Conclusion': data['conclusion']
        }
        numeric_data.append(row)
    
    # Write Numeric sheet
    df_numeric = pd.DataFrame(numeric_data)
    for r in dataframe_to_rows(df_numeric, index=False, header=True):
        ws_numeric.append(r)
    
    # Save workbook
    wb.save(output_file)

def print_console_summary(results_data):
    """Print console summary table."""
    print("\n" + "="*80)
    print("INTERRUPTED TIME SERIES ANALYSIS SUMMARY")
    print("="*80)
    
    print(f"{'Brand':<20} {'Algo Level':<12} {'Algo Slope':<12} {'Update Level':<12} {'Update Slope':<12} {'Conclusion':<25}")
    print("-"*100)
    
    for brand, data in results_data.items():
        algo_level = f"{data['algo_level_coef']:.2f} ({data['algo_level_p']:.3f})"
        algo_slope = f"{data['algo_slope_coef']:.2f} ({data['algo_slope_p']:.3f})"
        update_level = f"{data['update_level_coef']:.2f} ({data['update_level_p']:.3f})"
        update_slope = f"{data['update_slope_coef']:.2f} ({data['update_slope_p']:.3f})"
        
        print(f"{brand:<20} {algo_level:<12} {algo_slope:<12} {update_level:<12} {update_slope:<12} {data['conclusion']:<25}")

def main():
    """Main function."""
    args = parse_arguments()
    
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
            required_cols = ['date', 'impressions']
            if not all(col in df.columns for col in required_cols):
                print(f"Warning: Missing required columns in {sheet_name}. Skipping.")
                continue
            
            # Get update date for this brand
            update_date = updates.get(sheet_name)
            
            # Create regressors
            df = create_regressors(df, args.algo_start, args.algo_end, update_date)
            
            # Fit model
            results = fit_model(df)
            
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
            algo_level_emoji = get_emoji_and_conclusion(algo_level_coef, algo_level_p)
            algo_slope_emoji = get_emoji_and_conclusion(algo_slope_coef, algo_slope_p)
            update_level_emoji = get_emoji_and_conclusion(update_level_coef, update_level_p)
            update_slope_emoji = get_emoji_and_conclusion(update_slope_coef, update_slope_p)
            
            # Determine conclusion
            conclusion = determine_conclusion(
                update_level_coef, update_level_p,
                update_slope_coef, update_slope_p
            )
            
            # Store results
            results_data[sheet_name] = {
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
            print(f"Error processing {sheet_name}: {e}")
            continue
    
    # Create Excel output
    if results_data:
        create_excel_output(results_data, args.output)
        print(f"\nResults saved to: {args.output}")
        
        # Print console summary
        print_console_summary(results_data)
    else:
        print("No valid data processed. Check your Excel file and column names.")

if __name__ == "__main__":
    main()
