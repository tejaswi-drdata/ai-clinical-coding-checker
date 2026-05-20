import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import logging
import os
from datetime import datetime

# Create folders
os.makedirs('logs', exist_ok=True)
os.makedirs('output', exist_ok=True)

# Set up logging
logging.basicConfig(
    filename='logs/analyzer_log.txt',
    level=logging.INFO,
    format='%(asctime)s — %(levelname)s — %(message)s'
)

# Load data
def load_data():
    df = pd.read_csv('data/MUP_INP_RY26_P03_V10_DY24_Geo.CSV')
    df = df[df['Rndrng_Prvdr_Geo_Lvl'] == 'National']
    df.columns = df.columns.str.strip()
    logging.info(f"Data loaded — {len(df)} records")
    return df

# Calculate flags
def calculate_flags(df):
    df['charge_to_payment_ratio'] = (
        df['Avg_Submtd_Cvrd_Chrg'] / df['Avg_Mdcr_Pymt_Amt']
    ).round(2)
    df['high_charge_flag'] = df['charge_to_payment_ratio'] > 5
    df['DRG_Cd'] = pd.to_numeric(df['DRG_Cd'], errors='coerce')
    df['low_volume_flag'] = (
        (df['DRG_Cd'] < 100) &
        (df['Tot_Dschrgs'] < 50)
    )
    df['payment_gap'] = (
        df['Avg_Submtd_Cvrd_Chrg'] - df['Avg_Tot_Pymt_Amt']
    ).round(2)
    df['large_gap_flag'] = df['payment_gap'] > 100000
    df['needs_review'] = (
        df['high_charge_flag'] |
        df['low_volume_flag'] |
        df['large_gap_flag']
    )
    flagged_count = df['needs_review'].sum()
    logging.info(f"Flags calculated — {flagged_count} records flagged")
    return df

# Rule based analysis
def analyze(df):
    flagged = df[df['needs_review'] == True].head(20)
    results = []
    for _, row in flagged.iterrows():
        flags = []
        risk = "Low"
        recommendation = ""
        if row['high_charge_flag']:
            flags.append(
                f"Charge to payment ratio of {row['charge_to_payment_ratio']}x is unusually high"
            )
            risk = "High"
            recommendation = "Review billing practices against national benchmarks"
        if row['low_volume_flag']:
            flags.append(
                f"Only {row['Tot_Dschrgs']} discharges for a high complexity DRG"
            )
            if risk != "High":
                risk = "Medium"
            recommendation = "Verify data completeness and coding accuracy"
        if row['large_gap_flag']:
            flags.append(
                f"Payment gap of ${row['payment_gap']:,.2f}"
            )
            if risk != "High":
                risk = "Medium"
            recommendation = "Investigate payer mix and denial patterns"
        analysis = (
            f"DRG {row['DRG_Cd']} — {str(row['DRG_Desc'])[:50]}. "
            f"Flags: {'. '.join(flags)}. "
            f"Risk: {risk}. "
            f"Recommendation: {recommendation}"
        )
        results.append({
            'DRG_Code': row['DRG_Cd'],
            'DRG_Description': row['DRG_Desc'],
            'Total_Discharges': row['Tot_Dschrgs'],
            'Avg_Submitted_Charge': row['Avg_Submtd_Cvrd_Chrg'],
            'Avg_Medicare_Payment': row['Avg_Mdcr_Pymt_Amt'],
            'Charge_to_Payment_Ratio': row['charge_to_payment_ratio'],
            'Payment_Gap': row['payment_gap'],
            'High_Charge_Flag': row['high_charge_flag'],
            'Low_Volume_Flag': row['low_volume_flag'],
            'Large_Gap_Flag': row['large_gap_flag'],
            'Analysis': analysis,
            'Risk_Rating': risk
        })
        logging.info(f"Analysis complete for DRG {row['DRG_Cd']}")
    return pd.DataFrame(results)

# Build Excel
def build_excel(results_df):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Coding Analysis"
    HEADER_COLOR = "1a2744"
    HIGH_RISK = "FFCCCC"
    MEDIUM_RISK = "FFFF99"
    LOW_RISK = "CCFFCC"
    headers = [
        'DRG Code', 'DRG Description', 'Total Discharges',
        'Avg Submitted Charge', 'Avg Medicare Payment',
        'Charge:Payment Ratio', 'Payment Gap',
        'High Charge Flag', 'Low Volume Flag', 'Large Gap Flag',
        'Analysis', 'Risk Rating'
    ]
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor=HEADER_COLOR)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    for row_num, row in results_df.iterrows():
        risk = str(row['Risk_Rating']).upper()
        if risk == 'HIGH':
            row_color = HIGH_RISK
        elif risk == 'MEDIUM':
            row_color = MEDIUM_RISK
        else:
            row_color = LOW_RISK
        values = [
            row['DRG_Code'], row['DRG_Description'],
            row['Total_Discharges'],
            f"${row['Avg_Submitted_Charge']:,.2f}",
            f"${row['Avg_Medicare_Payment']:,.2f}",
            row['Charge_to_Payment_Ratio'],
            f"${row['Payment_Gap']:,.2f}",
            str(row['High_Charge_Flag']),
            str(row['Low_Volume_Flag']),
            str(row['Large_Gap_Flag']),
            row['Analysis'],
            row['Risk_Rating']
        ]
        for col_num, value in enumerate(values, 1):
            cell = ws.cell(row=row_num + 2, column=col_num, value=value)
            cell.fill = PatternFill(fill_type="solid", fgColor=row_color)
            cell.alignment = Alignment(wrap_text=True)
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 18
    ws.column_dimensions['H'].width = 18
    ws.column_dimensions['I'].width = 18
    ws.column_dimensions['J'].width = 18
    ws.column_dimensions['K'].width = 60
    ws.column_dimensions['L'].width = 15
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = 80
    report_date = datetime.now().strftime("%Y_%m_%d")
    output_path = f"output/Coding_Analysis_{report_date}.xlsx"
    wb.save(output_path)
    logging.info(f"Excel saved: {output_path}")
    return output_path

# Main
def main():
    try:
        logging.info("Starting analysis")
        print("Loading CMS data...")
        df = load_data()
        print(f"Loaded {len(df)} records")
        print("Calculating flags...")
        df = calculate_flags(df)
        flagged = df['needs_review'].sum()
        print(f"{flagged} records flagged")
        print("Analyzing flagged records...")
        results_df = analyze(df)
        print(f"{len(results_df)} records analyzed")
        print("Building Excel report...")
        output_path = build_excel(results_df)
        print(f"Report saved to {output_path}")
        logging.info("Analysis completed successfully")
        print("Done.")
    except Exception as e:
        logging.error(f"Analysis failed: {str(e)}")
        print(f"Error: {str(e)}")

if __name__ == "__main__":
    main()