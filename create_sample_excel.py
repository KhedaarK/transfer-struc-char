#!/usr/bin/env python3
"""
Create a sample Excel file for testing the Excel to PowerPoint converter
"""

import pandas as pd
import numpy as np

def create_sample_excel():
    """Create a sample Excel file with organizational hierarchy data"""
    
    # Sample organizational data
    data = {
        'Level 1': [
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises',
            'Cargill Enterprises'
        ],
        'Level 2': [
            'Agricultural Division',
            'Agricultural Division',
            'Agricultural Division',
            'Agricultural Division',
            'Financial Services',
            'Financial Services',
            'Financial Services',
            'Industrial Division',
            'Industrial Division',
            'Industrial Division'
        ],
        'Level 3': [
            'Grain Trading',
            'Animal Nutrition',
            'Food Ingredients',
            'Biofuels',
            'Risk Management',
            'Trading Operations',
            'Investment Services',
            'Steel Manufacturing',
            'Energy Trading',
            'Transportation'
        ],
        'Level 4': [
            'North America',
            'Europe',
            'Asia Pacific',
            'Latin America',
            'Global',
            'Commodities',
            'Private Equity',
            'North America',
            'Global',
            'Logistics'
        ],
        'Ownership': [
            1.0,
            0.85,
            0.75,
            0.60,
            1.0,
            0.90,
            0.70,
            0.80,
            0.65,
            0.55
        ],
        'Country': [
            'USA',
            'Netherlands',
            'Singapore',
            'Brazil',
            'USA',
            'Switzerland',
            'USA',
            'USA',
            'UK',
            'Canada'
        ]
    }
    
    # Create DataFrame
    df = pd.DataFrame(data)
    
    # Save to Excel
    filename = 'sample_org_chart.xlsx'
    df.to_excel(filename, index=False)
    
    print(f"Sample Excel file created: {filename}")
    print(f"Contains {len(df)} rows of organizational data")
    print("\nSample data preview:")
    print(df.head())
    
    return filename

if __name__ == "__main__":
    create_sample_excel() 