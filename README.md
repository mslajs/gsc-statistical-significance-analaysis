# Interrupted Time Series Analysis Script

This Python script performs interrupted time series analysis on Excel data to analyze the impact of algorithm changes and brand updates on impressions.

## Features

- Reads Excel files with multiple brand sheets
- Performs interrupted time series analysis with two interventions
- Uses Newey-West HAC standard errors for robust inference
- Outputs results to Excel with formatted sheets
- Provides console summary table
- Handles missing data and errors gracefully

## Installation

1. Install required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
python its_summary.py --excel /path/to/your/data.xlsx
```

### Full Example

```bash
python its_summary.py \
  --excel data.xlsx \
  --algo_start 2025-06-30 \
  --algo_end 2025-07-17 \
  --updates_json '{"T1 BetMGM":"2025-07-22","T1 Duelz":"2025-07-14","T1 VoodooDreams":"2025-07-14"}' \
  --output results.xlsx
```

## Command Line Arguments

| Argument | Required | Default | Description |
|----------|----------|---------|-------------|
| `--excel` | Yes | - | Path to input Excel file |
| `--algo_start` | No | 2025-06-30 | Algorithm start date (YYYY-MM-DD) |
| `--algo_end` | No | 2025-07-17 | Algorithm end date (YYYY-MM-DD) |
| `--updates_json` | No | {} | JSON string of brand update dates |
| `--output` | No | its_summary.xlsx | Output Excel file name |

## Input Data Format

### Excel File Structure
- Each brand should have its own sheet
- Each sheet must contain at least these columns:
  - `Date` (or any case variation)
  - `Impressions` (or any case variation)
- Additional columns are ignored

### Example Excel Structure
```
Sheet: T1 BetMGM
| Date       | Impressions | Other_Column |
|------------|-------------|--------------|
| 2025-06-01 | 1000        | ...          |
| 2025-06-02 | 1100        | ...          |
| ...        | ...         | ...          |

Sheet: T1 Duelz
| Date       | Impressions | Other_Column |
|------------|-------------|--------------|
| 2025-06-01 | 800         | ...          |
| 2025-06-02 | 850         | ...          |
| ...        | ...         | ...          |
```

## Statistical Model

The script fits the following interrupted time series model:

```
Impressions = β₀ + β₁t + β₂D_algo + β₃H_algo + β₄D_update + β₅H_update + ε
```

Where:
- `t`: Time index (days since first observation)
- `D_algo`: Dummy variable for algorithm intervention (1 if date ≥ algo_start)
- `H_algo`: Slope change for algorithm intervention (days since algo_start, capped)
- `D_update`: Dummy variable for brand update (1 if date ≥ update_date)
- `H_update`: Slope change for brand update (days since update_date)

## Output

### Excel File with Two Sheets

#### 1. Colour Sheet
- **Brand**: Brand name
- **Algo Level (coef, p)**: Algorithm level effect with emoji indicator
- **Algo Slope (coef, p)**: Algorithm slope effect with emoji indicator
- **Update Level (coef, p)**: Update level effect with emoji indicator
- **Update Slope (coef, p)**: Update slope effect with emoji indicator
- **Conclusion**: Automated conclusion based on significance

#### 2. Numeric Sheet
- **Brand**: Brand name
- **Algo level coef**: Algorithm level coefficient
- **Algo level p**: Algorithm level p-value
- **Algo slope coef**: Algorithm slope coefficient
- **Algo slope p**: Algorithm slope p-value
- **Update level coef**: Update level coefficient
- **Update level p**: Update level p-value
- **Update slope coef**: Update slope coefficient
- **Update slope p**: Update slope p-value
- **Conclusion**: Automated conclusion

### Emoji Indicators
- 🟢 Green circle: Significant positive effect (p < 0.05, coef > 0)
- 🔴 Red circle: Significant negative effect (p < 0.05, coef < 0)
- ⚪ White circle: Non-significant effect (p ≥ 0.05)

### Conclusion Rules
- **"Update helped sustain trend"**: Any update term is positive and significant
- **"Update coincided with decline"**: Any update term is negative and significant
- **"No clear update effect"**: No significant update effects

## Console Output

The script also prints a summary table to the console showing:
- Brand names
- Coefficients and p-values for all terms
- Automated conclusions

## Error Handling

The script handles various error conditions:
- Invalid Excel file paths
- Missing required columns
- Invalid JSON in updates argument
- Statistical model fitting errors
- Missing or invalid date data

## Dependencies

- pandas: Data manipulation and Excel reading
- numpy: Numerical operations
- statsmodels: Statistical modeling and HAC standard errors
- openpyxl: Excel file writing

## Example Output

```
Processing brand: T1 BetMGM
Processing brand: T1 Duelz
Processing brand: T1 VoodooDreams

Results saved to: results.xlsx

================================================================================
INTERRUPTED TIME SERIES ANALYSIS SUMMARY
================================================================================
Brand                Algo Level   Algo Slope   Update Level Update Slope Conclusion
--------------------------------------------------------------------------------
T1 BetMGM           0.25 (0.045) 0.12 (0.123) 0.45 (0.012) 0.08 (0.234) Update helped sustain trend
T1 Duelz            -0.15 (0.034) -0.08 (0.156) 0.22 (0.067) 0.05 (0.345) No clear update effect
T1 VoodooDreams     0.18 (0.078) 0.09 (0.234) -0.12 (0.023) -0.06 (0.123) Update coincided with decline
```
