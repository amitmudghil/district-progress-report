"""
MMPBY District-Wise Progress Report Generator
Put your 5 raw files in a folder and run:
    python make_report.py

Edit the folder_path and output_file_path at the bottom of this file.
"""

import os
import glob
import pandas as pd
from tqdm import tqdm

# ─── Output column order ────────────────────────────────────────────────────
REPORT_COLUMNS = [
    'S.No.',
    'District',
    'Total Cattle Target',
    "Total No of Farmer's (Janadhar)",
    'Total Cattle',
    'Registration Achievement (%)',
    'Total cattle (fit)',
    'Unfit/Not Available Cattle',
    'HC Achievement (%)',
    'Total Survey Done (Cattle Photo Completed)',
    'Cattle Photo Rejected',
    'No of Cattles in Policy Rejected',
    'No of Cattles in Policy Reverted',
    'Policy Issued (Farmer Benefitted) (Janaadhar)',
    'Total No of Cattles in Policy Issued'
]

# ─── File name → internal key (handles typos in filenames) ──────────────────
INPUT_SHEET_MAP = {
    'Jan Aadhar Registration': 'jan_aadhar',
    'Registration':            'registration',
    'Health Certificate':      'health_certificate',
    'Cattle Photo':            'cattle_photo',
    'Total Policy Generated':  'policy_generated',
    'Total Policy Gernate':    'policy_generated',   # typo variant
    'Total Policy Genrate':    'policy_generated',   # typo variant
    'TotalPolicyGernate':      'policy_generated',
}

# ─── District targets (hardcoded master) ────────────────────────────────────
DISTRICT_TARGETS = {
    "Ajmer": 55514,        "Alwar": 51475,         "Balotara": 67529,
    "Banswara": 41517,     "Baran": 24769,          "Barmer": 126823,
    "Beawar": 21025,       "Bharatpur": 26670,      "Bhilwara": 86068,
    "Bikaner": 126606,     "Bundi": 29104,           "Chittorgarh": 42879,
    "Churu": 74054,        "Dausa": 39098,           "Deeg": 20818,
    "Dholpur": 22252,      "Didwana-Kuchaman": 51346,"Dungarpur": 44743,
    "Hanumangarh": 56136,  "Jaipur": 93939,          "Jaisalmer": 110096,
    "Jalore": 70739,       "Jhalawar": 44536,        "Jhunjhunu": 51889,
    "Jodhpur": 83789,      "Karauli": 34852,         "Khairthal-Tijara": 17504,
    "Kota": 22268,         "Kotputli-Behror": 24339, "Nagaur": 51346,
    "Pali": 113204,        "Phalodi": 58000,          "Pratapgarh": 27421,
    "Rajsamand": 35473,    "Salumbar": 25116,         "Sawai Madhopur": 29155,
    "Sikar": 73173,        "Sirohi": 40963,           "Sri Ganganagar": 57638,
    "Tonk": 44795,         "Udaipur": 56343,
}
GRAND_TOTAL_TARGET = 2175000

DISTRICT_NAME_MAP = {d.upper(): d for d in DISTRICT_TARGETS}

def normalise_district(name):
    if pd.isna(name):
        return ""
    return DISTRICT_NAME_MAP.get(str(name).strip().upper(), str(name).strip())

def clean_numeric(series):
    return pd.to_numeric(
        series.astype(str).str.replace(',', '', regex=False),
        errors='coerce'
    ).fillna(0)

def pick_key(file_path):
    name = os.path.basename(file_path).lower().replace(' ', '').replace('_', '')
    for label, key in INPUT_SHEET_MAP.items():
        if label.lower().replace(' ', '').replace('_', '') in name:
            return key
    return None

def district_agg(df, value_col):
    """Sum value_col by District, skip Grand Total rows."""
    if 'District' not in df.columns or value_col not in df.columns:
        return pd.DataFrame(columns=['District', value_col])
    tmp = df[['District', value_col]].copy()
    tmp[value_col] = clean_numeric(tmp[value_col])
    tmp = tmp[tmp['District'].astype(str).str.strip() != '']
    tmp = tmp[~tmp['District'].astype(str)
              .str.contains(r'Grand Total|^Total$', case=False, na=False, regex=True)]
    return tmp.groupby('District', as_index=False)[value_col].sum()

def load_files(folder):
    files = (glob.glob(os.path.join(folder, '*.xlsx')) +
             glob.glob(os.path.join(folder, '*.xls')))

    print("\nFILES FOUND:")
    for f in files:
        print(" -", os.path.basename(f))

    data = {}
    for fp in tqdm(files, desc="Loading"):
        key = pick_key(fp)
        if key is None:
            print(f"\n  SKIPPED (unrecognised): {os.path.basename(fp)}")
            continue
        try:
            df = pd.read_excel(fp)
            # Clean column names
            df.columns = (df.columns.astype(str)
                          .str.strip()
                          .str.replace('\n', ' ', regex=False)
                          .str.replace('\r', ' ', regex=False))
            # Normalise District column
            dist_col = next((c for c in df.columns
                             if c.strip().lower() in ('district', 'district ')), None)
            if dist_col:
                if dist_col != 'District':
                    df = df.rename(columns={dist_col: 'District'})
                df['District'] = df['District'].apply(normalise_district)
            print(f"\n  LOADED: {os.path.basename(fp)}  → key='{key}'")
            data[key] = df
        except Exception as e:
            print(f"\n  ERROR reading {os.path.basename(fp)}: {e}")
    return data

def build_report(data):
    report = pd.DataFrame({'District': sorted(DISTRICT_TARGETS.keys())})
    report['Total Cattle Target'] = report['District'].map(DISTRICT_TARGETS)

    # ── Jan Aadhar: filter AC == 'Total' rows only ──────────────────────────
    jan = data.get('jan_aadhar')
    if jan is not None and 'AC' in jan.columns and 'Grand Total' in jan.columns:
        jan_f = jan[jan['AC'].astype(str).str.strip() == 'Total'].copy()
        jan_f = jan_f.rename(columns={'Grand Total': "Total No of Farmer's (Janadhar)"})
        s = district_agg(jan_f, "Total No of Farmer's (Janadhar)")
        report = report.merge(s, on='District', how='left')

    # ── Registration: City/Block == 'Total' rows for district-level totals ──
    reg = data.get('registration')
    if reg is not None and 'Grand Total' in reg.columns:
        if 'City/Block' in reg.columns:
            reg = reg[reg['City/Block'].astype(str).str.strip() == 'Total']
        reg = reg.rename(columns={'Grand Total': 'Total Cattle'})
        s = district_agg(reg, 'Total Cattle')
        report = report.merge(s, on='District', how='left')

    # ── Health Certificate ───────────────────────────────────────────────────
    hc = data.get('health_certificate')
    if hc is not None:
        hc = hc.rename(columns={
            'Fit': 'Total cattle (fit)',
            'Unfit/Not Available': 'Unfit/Not Available Cattle'
        })
        for col in ['Total cattle (fit)', 'Unfit/Not Available Cattle']:
            if col in hc.columns:
                s = district_agg(hc, col)
                report = report.merge(s, on='District', how='left')

    # ── Cattle Photo ─────────────────────────────────────────────────────────
    cp = data.get('cattle_photo')
    if cp is not None:
        cp = cp.rename(columns={
            'Photo Complete': 'Total Survey Done (Cattle Photo Completed)',
            'Photo Reject':   'Cattle Photo Rejected'
        })
        for col in ['Total Survey Done (Cattle Photo Completed)', 'Cattle Photo Rejected']:
            if col in cp.columns:
                s = district_agg(cp, col)
                report = report.merge(s, on='District', how='left')

    # ── Policy Generated ─────────────────────────────────────────────────────
    pg = data.get('policy_generated')
    if pg is not None:
        pg = pg.rename(columns={
            'Policy Generated':             'Policy Issued (Farmer Benefitted) (Janaadhar)',
            'Cattle in Policy':             'Total No of Cattles in Policy Issued',
            'Policy Rejected':              'No of Cattles in Policy Rejected',
            'Policy Revert':                'No of Cattles in Policy Reverted',
            'Jan family(Policy generated)': 'Policy Issued (Farmer Benefitted) (Janaadhar)',
            'Cattle (Policy generated)':    'Total No of Cattles in Policy Issued',
        })
        for col in [
            'No of Cattles in Policy Rejected',
            'No of Cattles in Policy Reverted',
            'Policy Issued (Farmer Benefitted) (Janaadhar)',
            'Total No of Cattles in Policy Issued'
        ]:
            if col in pg.columns:
                s = district_agg(pg, col)
                report = report.merge(s, on='District', how='left')

    report = report.fillna(0)

    # Add any missing columns
    for col in REPORT_COLUMNS:
        if col not in report.columns:
            report[col] = 0

    # Percentages
    report['Registration Achievement (%)'] = (
        report['Total Cattle'] /
        report['Total Cattle Target'].replace(0, float('nan'))
    ).fillna(0).round(2)

    report['HC Achievement (%)'] = (
        report['Total cattle (fit)'] /
        report['Total Cattle Target'].replace(0, float('nan'))
    ).fillna(0).round(2)

    report = report.sort_values('District').reset_index(drop=True)
    report['S.No.'] = range(1, len(report) + 1)
    return report[REPORT_COLUMNS]

def add_grand_total(report):
    num_cols = [c for c in report.columns if c not in ('S.No.', 'District')]
    total = {'S.No.': '', 'District': 'Grand Total'}
    for col in num_cols:
        total[col] = pd.to_numeric(report[col], errors='coerce').fillna(0).sum()
    if total['Total Cattle Target']:
        total['Registration Achievement (%)'] = round(
            total['Total Cattle'] / total['Total Cattle Target'], 2)
        total['HC Achievement (%)'] = round(
            total['Total cattle (fit)'] / total['Total Cattle Target'], 2)
    return pd.concat([pd.DataFrame([total]), report], ignore_index=True)

def main(folder_path, output_file_path='district_progress_report.xlsx'):
    data = load_files(folder_path)
    print("\nLoaded sheets:", list(data.keys()))

    report = build_report(data)
    final  = add_grand_total(report)

    with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
        final.to_excel(writer, sheet_name='outputreport', index=False)

    print(f"\n✅ REPORT SAVED → {output_file_path}")
    print(f"   Rows: {len(final)}  |  Columns: {len(final.columns)}")


# ─── EDIT THESE TWO PATHS ────────────────────────────────────────────────────
if __name__ == '__main__':
    main(
        folder_path   = 'input_files',                    # ← folder with your 5 raw files
        output_file_path = 'district_progress_report.xlsx'  # ← output file name
    )