#!/usr/bin/env python3
"""
Interrupted Time Series Visualization Script

This script creates visualizations of the interrupted time series data with intervention points marked.
"""

import argparse
import json
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime, timedelta
import warnings
from matplotlib.patches import Rectangle
import matplotlib.dates as mdates

# Suppress warnings for cleaner output
warnings.filterwarnings('ignore')

# Set style for better looking plots
plt.style.use('seaborn-v0_8')
sns.set_palette("husl")

def parse_arguments():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description='Interrupted Time Series Visualization')
    parser.add_argument('--excel', required=True, help='Path to Excel file')
    parser.add_argument('--algo_start', default='2025-06-30', help='Algorithm start date (YYYY-MM-DD)')
    parser.add_argument('--algo_end', default='2025-07-17', help='Algorithm end date (YYYY-MM-DD)')
    parser.add_argument('--updates_json', default='{}', help='JSON string of brand update dates')
    parser.add_argument('--variables', default='clicks,impressions,psotion', help='Comma-separated list of variables to analyze')
    parser.add_argument('--output_dir', default='charts', help='Output directory for charts')
    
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

def fit_model_and_predict(df, variable):
    """Fit OLS model and generate predictions."""
    import statsmodels.api as sm
    
    # Prepare variables
    y = df[variable]
    X = sm.add_constant(df[['t', 'D_algo', 'H_algo', 'D_update', 'H_update']])
    
    # Fit model
    model = sm.OLS(y, X)
    results = model.fit(cov_type='HAC', cov_kwds={'maxlags': 7})
    
    # Generate predictions
    df[f'{variable}_pred'] = results.predict(X)
    
    return df, results

def create_visualization(df, variable, brand, algo_start, algo_end, update_date, results):
    """Create a single visualization for a variable and brand."""
    
    # Create figure
    fig, ax = plt.subplots(figsize=(12, 8))
    
    # Plot actual data
    ax.plot(df['date'], df[variable], 'o-', alpha=0.7, linewidth=2, markersize=4, 
            label='Actual Data', color='#2E86AB')
    
    # Plot predicted trend
    ax.plot(df['date'], df[f'{variable}_pred'], '--', linewidth=2, 
            label='Model Prediction', color='#A23B72')
    
    # Add intervention lines
    algo_start_dt = pd.to_datetime(algo_start)
    algo_end_dt = pd.to_datetime(algo_end)
    
    # Algorithm intervention period
    ax.axvspan(algo_start_dt, algo_end_dt, alpha=0.2, color='orange', 
               label='Algorithm Intervention Period')
    ax.axvline(x=algo_start_dt, color='orange', linestyle='--', linewidth=2, 
               label='Algorithm Start')
    ax.axvline(x=algo_end_dt, color='orange', linestyle='--', linewidth=2, 
               label='Algorithm End')
    
    # Update intervention
    if update_date:
        update_dt = pd.to_datetime(update_date)
        ax.axvline(x=update_dt, color='red', linestyle='--', linewidth=2, 
                   label='Brand Update')
    
    # Customize plot
    ax.set_title(f'{brand} - {variable.capitalize()} Over Time\nInterrupted Time Series Analysis', 
                 fontsize=16, fontweight='bold', pad=20)
    ax.set_xlabel('Date', fontsize=12)
    ax.set_ylabel(f'{variable.capitalize()}', fontsize=12)
    
    # Format x-axis
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m-%d'))
    ax.xaxis.set_major_locator(mdates.WeekdayLocator(interval=1))
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')
    
    # Add grid
    ax.grid(True, alpha=0.3)
    
    # Add legend
    ax.legend(loc='best', framealpha=0.9)
    
    # Add model statistics with color-coded results
    params = results.params
    pvalues = results.pvalues
    
    # Extract key coefficients
    algo_level_coef = params.get('D_algo', 0)
    algo_level_p = pvalues.get('D_algo', 1.0)
    algo_slope_coef = params.get('H_algo', 0)
    algo_slope_p = pvalues.get('H_algo', 1.0)
    update_level_coef = params.get('D_update', 0)
    update_level_p = pvalues.get('D_update', 1.0)
    update_slope_coef = params.get('H_update', 0)
    update_slope_p = pvalues.get('H_update', 1.0)
    
    # Get emojis for each coefficient
    algo_level_emoji = get_emoji_and_conclusion(algo_level_coef, algo_level_p, variable)
    algo_slope_emoji = get_emoji_and_conclusion(algo_slope_coef, algo_slope_p, variable)
    update_level_emoji = get_emoji_and_conclusion(update_level_coef, update_level_p, variable)
    update_slope_emoji = get_emoji_and_conclusion(update_slope_coef, update_slope_p, variable)
    
    # Get conclusion
    conclusion = determine_conclusion(update_level_coef, update_level_p, update_slope_coef, update_slope_p, variable)
    
    # Create statistics text with emojis
    stats_text = f"""Model Statistics:
{algo_level_emoji} Algorithm Level: {algo_level_coef:.2f} (p={algo_level_p:.4f})
{algo_slope_emoji} Algorithm Slope: {algo_slope_coef:.2f} (p={algo_slope_p:.4f})
{update_level_emoji} Update Level: {update_level_coef:.2f} (p={update_level_p:.4f})
{update_slope_emoji} Update Slope: {update_slope_coef:.2f} (p={update_slope_p:.4f})
R²: {results.rsquared:.3f}

Conclusion: {conclusion}"""
    
    # Add text box with statistics
    ax.text(0.02, 0.98, stats_text, transform=ax.transAxes, fontsize=10,
            verticalalignment='top', bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.8))
    
    # Add results summary table
    results_text = f"""Results Summary:
{algo_level_emoji} Algo Level: {'Significant' if algo_level_p < 0.05 else 'Not Significant'}
{algo_slope_emoji} Algo Slope: {'Significant' if algo_slope_p < 0.05 else 'Not Significant'}
{update_level_emoji} Update Level: {'Significant' if update_level_p < 0.05 else 'Not Significant'}
{update_slope_emoji} Update Slope: {'Significant' if update_slope_p < 0.05 else 'Not Significant'}"""
    
    # Add results table in bottom right
    ax.text(0.98, 0.02, results_text, transform=ax.transAxes, fontsize=9,
            verticalalignment='bottom', horizontalalignment='right',
            bbox=dict(boxstyle='round', facecolor='lightblue', alpha=0.8))
    
    plt.tight_layout()
    return fig

def create_summary_chart(all_data, variables, algo_start, algo_end, updates):
    """Create a summary chart showing all brands and variables."""
    
    # Create subplots for each variable
    fig, axes = plt.subplots(len(variables), 1, figsize=(15, 5*len(variables)))
    if len(variables) == 1:
        axes = [axes]
    
    for i, variable in enumerate(variables):
        ax = axes[i]
        
        # Plot each brand
        for brand, data in all_data.items():
            if variable in data:
                df = data[variable]['df']
                ax.plot(df['date'], df[variable], 'o-', alpha=0.7, linewidth=1.5, 
                       markersize=3, label=brand)
        
        # Add intervention lines
        algo_start_dt = pd.to_datetime(algo_start)
        algo_end_dt = pd.to_datetime(algo_end)
        
        ax.axvspan(algo_start_dt, algo_end_dt, alpha=0.1, color='orange', 
                   label='Algorithm Period')
        ax.axvline(x=algo_start_dt, color='orange', linestyle='--', alpha=0.7)
        ax.axvline(x=algo_end_dt, color='orange', linestyle='--', alpha=0.7)
        
        # Add update lines
        for brand, update_date in updates.items():
            if update_date:
                update_dt = pd.to_datetime(update_date)
                ax.axvline(x=update_dt, color='red', linestyle=':', alpha=0.7)
        
        ax.set_title(f'{variable.capitalize()} - All Brands', fontsize=14, fontweight='bold')
        ax.set_ylabel(variable.capitalize())
        ax.grid(True, alpha=0.3)
        ax.legend(bbox_to_anchor=(1.05, 1), loc='upper left')
        
        # Format x-axis
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m-%d'))
        ax.xaxis.set_major_locator(mdates.WeekdayLocator(interval=1))
        plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')
    
    plt.tight_layout()
    return fig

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
    
    # Create output directory
    import os
    os.makedirs(args.output_dir, exist_ok=True)
    
    # Read Excel file
    try:
        excel_file = pd.ExcelFile(args.excel)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return
    
    all_data = {}
    
    # Process each brand sheet
    for sheet_name in excel_file.sheet_names:
        print(f"Processing visualizations for: {sheet_name}")
        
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
            
            # Initialize data storage for this brand
            all_data[sheet_name] = {}
            
            # Analyze each variable
            for variable in variables:
                try:
                    # Fit model and get predictions
                    df_with_pred, results = fit_model_and_predict(df.copy(), variable)
                    
                    # Store data
                    all_data[sheet_name][variable] = {
                        'df': df_with_pred,
                        'results': results
                    }
                    
                    # Create individual chart
                    fig = create_visualization(
                        df_with_pred, variable, sheet_name, 
                        args.algo_start, args.algo_end, update_date, results
                    )
                    
                    # Save individual chart
                    filename = f"{args.output_dir}/{sheet_name}_{variable}_chart.png"
                    fig.savefig(filename, dpi=300, bbox_inches='tight')
                    plt.close(fig)
                    
                    print(f"  Saved: {filename}")
                    
                except Exception as e:
                    print(f"Error analyzing {variable} for {sheet_name}: {e}")
                    continue
            
        except Exception as e:
            print(f"Error processing {sheet_name}: {e}")
            continue
    
    # Create summary chart
    if all_data:
        print("\nCreating summary chart...")
        summary_fig = create_summary_chart(all_data, variables, args.algo_start, args.algo_end, updates)
        summary_filename = f"{args.output_dir}/summary_all_brands.png"
        summary_fig.savefig(summary_filename, dpi=300, bbox_inches='tight')
        plt.close(summary_fig)
        print(f"Saved: {summary_filename}")
        
        print(f"\nAll charts saved to: {args.output_dir}/")
        print("Files created:")
        for brand in all_data.keys():
            for variable in variables:
                if variable in all_data[brand]:
                    print(f"  - {brand}_{variable}_chart.png")
        print(f"  - summary_all_brands.png")
    else:
        print("No valid data processed. Check your Excel file and column names.")

if __name__ == "__main__":
    main()
