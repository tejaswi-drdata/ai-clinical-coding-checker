# AI Clinical Coding Checker

## Overview
Analyzes Medicare inpatient DRG data from CMS public datasets to identify 
potential billing anomalies and coding inconsistencies using rule-based 
analysis. Flags records for review and generates a color-coded Excel report.

## What It Does
- Loads CMS Medicare Inpatient public data
- Calculates three anomaly flags:
  - High charge to payment ratio (>5x)
  - Low volume high complexity DRGs (<50 discharges for DRG <100)
  - Large payment gap (>$100,000)
- Generates formatted Excel report with risk ratings (High/Medium/Low)
- Color codes rows — red for high risk, yellow for medium, green for low

## Tech Stack
- Python 3.x
- pandas — data loading and transformation
- openpyxl — formatted Excel output
- CMS Medicare Inpatient Hospitals by Geography and Service (2024)

## Data Source
CMS Medicare Inpatient Hospitals — by Geography and Service
https://data.cms.gov

## Project Structure
## Key Findings (2024 Data)
- 730 of 767 national DRG records triggered at least one anomaly flag
- Highest charge to payment ratio: Simultaneous Pancreas and Kidney 
  Transplant at 11x
- Largest payment gap: CAR T-Cell therapy at $1.7M average per case
- High complexity transplant DRGs consistently flagged across all three 
  anomaly types

## Future Enhancements
- Integrate Claude AI API for natural language clinical explanation 
  of each flagged DRG
- Add state-level geographic comparison
- Build Power BI dashboard on top of output
- Add HEDIS measure correlation analysis