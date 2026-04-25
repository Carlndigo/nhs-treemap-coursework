import pandas as pd
import plotly.express as px
from pathlib import Path

# Setup paths and parameters
file_name = 'hosp-epis-stat-admi-diag-2023-24-tab.xlsx'
out_dir = Path('output')
out_dir.mkdir(exist_ok=True)
sheet_keywords = ['3 character', '3-character', 'primary diagnosis 3']
top_n_per_chapter = 10 

# Map ICD-10 codes to broad chapters based on the starting letter
def get_icd_chapter(code):
    letter = str(code)[0].upper()
    if letter in ['A', 'B']: return 'A-B: Infectious & parasitic'
    if letter in ['C', 'D']: return 'C-D: Neoplasms & blood'
    if letter == 'E': return 'E: Endocrine & metabolic'
    if letter == 'F': return 'F: Mental & behavioural'
    if letter == 'G': return 'G: Nervous system'
    if letter == 'H': return 'H: Eye / ear'
    if letter == 'I': return 'I: Circulatory'
    if letter == 'J': return 'J: Respiratory'
    if letter == 'K': return 'K: Digestive'
    if letter == 'L': return 'L: Skin'
    if letter == 'M': return 'M: Musculoskeletal'
    if letter == 'N': return 'N: Genitourinary'
    if letter == 'O': return 'O: Pregnancy & childbirth'
    if letter == 'P': return 'P: Perinatal'
    if letter == 'Q': return 'Q: Congenital'
    if letter == 'R': return 'R: Symptoms & signs'
    if letter in ['S', 'T']: return 'S-T: Injury & poisoning'
    if letter == 'U': return 'U: Special purpose codes'
    if letter in ['V', 'W', 'X', 'Y']: return 'V-Y: External causes'
    if letter == 'Z': return 'Z: Health-status factors'
    return 'Other'

# Dynamically locate the target sheet
xl = pd.ExcelFile(file_name)
sheet_name = next(s for s in xl.sheet_names if any(k in s.lower() for k in sheet_keywords))

# Locate the actual header row dynamically
raw = pd.read_excel(file_name, sheet_name=sheet_name, header=None)
header_idx = raw.apply(
    lambda r: r.astype(str).str.contains('Finished Admission Episodes', case=False, na=False).any(), axis=1
).idxmax()
df = pd.read_excel(file_name, sheet_name=sheet_name, header=header_idx)

# Find specific columns via keyword matching
def find_col(df, keywords):
    for c in df.columns:
        if all(k in str(c).replace('\n', ' ').strip().lower() for k in keywords): return c
    return None

col_diag = df.columns[0]
col_fae = find_col(df, ['finished', 'admission', 'episodes'])
col_mean_age = find_col(df, ['mean', 'age'])

age_map = {
    'Age 0 FCE': ['age 0'], 'Age 1-4 FCE': ['age 1-4'], 'Age 5-9 FCE': ['age 5-9'],
    'Age 10-14 FCE': ['age 10-14'], 'Age 15 FCE': ['age 15'], 'Age 16 FCE': ['age 16'],
    'Age 17 FCE': ['age 17'], 'Age 18 FCE': ['age 18'], 'Age 19 FCE': ['age 19'],
    'Age 20-24 FCE': ['age 20-24'], 'Age 25-29 FCE': ['age 25-29'], 'Age 30-34 FCE': ['age 30-34'],
    'Age 35-39 FCE': ['age 35-39'], 'Age 40-44 FCE': ['age 40-44'], 'Age 45-49 FCE': ['age 45-49'],
    'Age 50-54 FCE': ['age 50-54'], 'Age 55-59 FCE': ['age 55-59'], 'Age 60-64 FCE': ['age 60-64'],
    'Age 65-69 FCE': ['age 65-69'], 'Age 70-74 FCE': ['age 70-74'], 'Age 75-79 FCE': ['age 75-79'],
    'Age 80-84 FCE': ['age 80-84'], 'Age 85-89 FCE': ['age 85-89'], 'Age 90 FCE': ['age 90']
}

resolved_age_cols = {target: find_col(df, keys) for target, keys in age_map.items()}
use_cols = [col_diag, col_fae, col_mean_age] + [c for c in resolved_age_cols.values() if c is not None]

# Extract needed columns and rename them
df = df[use_cols].rename(columns={col_diag: 'Diagnosis', col_fae: 'FAE', col_mean_age: 'Mean_Age'})
for target, actual in resolved_age_cols.items():
    if actual: df = df.rename(columns={actual: target})
    else: df[target] = 0

# Clean diagnosis strings and extract 3-character codes
df['Diagnosis'] = df['Diagnosis'].astype(str).str.strip()
df['Code'] = df['Diagnosis'].str.extract(r'^([A-Z][0-9]{2})')
df['Description'] = df['Diagnosis'].str.replace(r'^[A-Z][0-9]{2}\s*', '', regex=True).str.strip()

# Drop invalid rows and convert types
df = df.dropna(subset=['Code'])
df['FAE'] = pd.to_numeric(df['FAE'], errors='coerce')
df['Mean_Age'] = pd.to_numeric(df['Mean_Age'], errors='coerce')
for c in age_map.keys():
    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

df = df[(df['FAE'].notna()) & (df['FAE'] > 0)]
df = df[~df['Description'].str.contains('total|copyright|zero bed day|small numbers', case=False, na=False)]

# Calculate demographic ratios
child_cols = ['Age 0 FCE', 'Age 1-4 FCE', 'Age 5-9 FCE', 'Age 10-14 FCE']
older_cols = ['Age 65-69 FCE', 'Age 70-74 FCE', 'Age 75-79 FCE', 'Age 80-84 FCE', 'Age 85-89 FCE', 'Age 90 FCE']
df['Child_Share'] = df[child_cols].sum(axis=1) / df['FAE']
df['Older_Share'] = df[older_cols].sum(axis=1) / df['FAE']

# Construct hierarchy and filter top items per chapter
df['Chapter'] = df['Code'].apply(get_icd_chapter)
df['Label'] = df['Code'] + ' ' + df['Description'].apply(lambda x: x if len(str(x)) <= 38 else str(x)[:37] + '…')

ranked = df.sort_values(['Chapter', 'FAE'], ascending=[True, False])
ranked['rank'] = ranked.groupby('Chapter')['FAE'].rank(method='first', ascending=False)
df_plot = ranked[ranked['rank'] <= top_n_per_chapter].sort_values('FAE', ascending=False)

# Generate interactive treemap
fig = px.treemap(
    df_plot,
    path=[px.Constant('All admissions (2023-24)'), 'Chapter', 'Label'],
    values='FAE',
    color='Older_Share',
    color_continuous_scale='RdBu_r',
    range_color=[0, max(0.6, float(df_plot['Older_Share'].max()))],
    hover_data={'Code': True, 'Description': True, 'FAE': ':.0f', 'Mean_Age': ':.1f', 'Older_Share': ':.1%', 'Child_Share': ':.1%', 'Chapter': False, 'Label': False},
    title='NHS admissions 2023-24: diagnosis burden and older-age concentration'
)

fig.update_traces(texttemplate='<b>%{label}</b><br>%{value:,.0f}', textfont_size=14, root_color='whitesmoke')
fig.update_layout(margin=dict(t=70, l=20, r=20, b=20), coloraxis_colorbar=dict(title='65+ share'), uniformtext=dict(minsize=10, mode='hide'))

# Export outputs
fig.write_html(out_dir / 'NHS_Treemap_Visualization_Improved.html')

"""
References
1. Plotly. Treemap charts in Python. https://plotly.com/python/treemaps/
2. Plotly. plotly.graph_objects.Treemap - Plotly Python documentation. https://plotly.github.io/plotly.py-docs/generated/plotly.graph_objects.Treemap.html
3. Plotly. Static image export in Python. https://plotly.com/python/static-image-export/
4. Plotly. Text and annotations in Python. https://plotly.com/python/text-and-annotations/
5. Plotly. Python Figure Reference: treemap Traces. https://plotly.com/python/reference/treemap/
6. Plotly. Introduction to Treemaps in Plotly Express (YouTube). https://www.youtube.com/watch?v=Jy4iyYTwrb8
7. HOLTZY. Custom treemap plotly notebook. https://github.com/holtzy/The-Python-Graph-Gallery/blob/master/src/notebooks/581-custom-treemap-plotly.ipynb
"""