#!/usr/bin/env python3
"""
Create a better sample Excel file that demonstrates proper organizational hierarchy
"""

import pandas as pd

def create_better_sample():
    """Create a sample Excel file with proper organizational hierarchy data"""
    
    # Sample organizational data with proper hierarchy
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
            'Transportation',
            'Mining Operations',
            'Chemical Division'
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
            'Logistics',
            'Australia',
            'Europe'
        ],
        'Level 5': [
            'US Operations',
            'Netherlands Hub',
            'Singapore Hub',
            'Brazil Hub',
            'Headquarters',
            'Trading Desk',
            'Investment Fund',
            'US Steel Mills',
            'Energy Desk',
            'Fleet Management',
            'Mining Sites',
            'Chemical Plants'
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
            0.55,
            0.45,
            0.40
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
            'Canada',
            'Australia',
            'Germany'
        ]
    }
    
    # Create DataFrame
    df = pd.DataFrame(data)
    
    # Save to Excel
    filename = 'better_sample_org_chart.xlsx'
    df.to_excel(filename, index=False)
    
    print(f"Better sample Excel file created: {filename}")
    print(f"Contains {len(df)} rows of organizational data")
    print("\nSample data preview:")
    print(df.head())
    
    return filename

if __name__ == "__main__":
    create_better_sample() 