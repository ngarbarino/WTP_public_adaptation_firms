import urllib.request, zipfile, io, re, ssl, os, shutil, pandas as pd
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ssl_ctx = ssl.create_default_context()
ssl_ctx.check_hostname = False
ssl_ctx.verify_mode = ssl.CERT_NONE

stations = {
    'Frankfurt': '01420', 'Stuttgart': '04931', 'Cologne': '02564',
    'Berlin':    '00403', 'Düsseldorf': '01078', 'Munich': '03379',
    'Hamburg':   '01975',
}
base = "https://opendata.dwd.de/climate_environment/CDC/observations_germany/climate/daily/kl/historical/"

OUT_DIR = os.path.dirname(os.path.abspath(__file__))  # script lives inside heat_days/

def find_hist_filename(sid):
    listing = urllib.request.urlopen(base, context=ssl_ctx).read().decode('utf-8')
    pattern = rf'tageswerte_KL_{sid}_\d{{8}}_\d{{8}}_hist\.zip'
    match = re.search(pattern, listing)
    if not match:
        raise FileNotFoundError(f"No historical file found for station {sid}")
    return match.group(0)

# Fetch data — store full daily tmax series per city
city_data = {}
for city, sid in stations.items():
    print(f"Fetching {city}...")
    fname_zip = find_hist_filename(sid)
    url = base + fname_zip
    z = zipfile.ZipFile(io.BytesIO(urllib.request.urlopen(url, context=ssl_ctx).read()))
    fname = [f for f in z.namelist() if f.startswith('produkt_klima')][0]
    df = pd.read_csv(z.open(fname), sep=';', encoding='latin1')
    df.columns = df.columns.str.strip()
    df['date'] = pd.to_datetime(df['MESS_DATUM'].astype(str), format='%Y%m%d')
    df['tmax'] = pd.to_numeric(df['TXK'].astype(str).str.strip(), errors='coerce')
    df = df[(df['date'].dt.year >= 2005) & (df['date'].dt.year <= 2024)].dropna(subset=['tmax'])
    city_data[city] = df[['date', 'tmax']].copy()
    df[['date', 'tmax']].to_csv(os.path.join(OUT_DIR, f'{city}_tmax_2005_2024.csv'), index=False)

YEARS = 20

# ── Table 1: Frequency table (baseline, >=30C) ──────────────────────────────
# Buckets: 30.0-30.5, 30.5-31.0, then integer bands 31-32 ... 37-38, >=38
BUCKETS = [
    ('30.0-30.5C', 30.0, 30.5),
    ('30.5-31.0C', 30.5, 31.0),
] + [(f'{t}-{t+1}C', float(t), float(t + 1)) for t in range(31, 38)]

rows = []
for city, df in city_data.items():
    temps = df.loc[df['tmax'] >= 30, 'tmax']
    total = len(temps) / YEARS
    row = {'City': city, 'Total >=30C': round(total, 1)}
    for label, lo, hi in BUCKETS:
        row[label] = round(((temps >= lo) & (temps < hi)).sum() / YEARS, 1)
    row['>=38C'] = round((temps >= 38).sum() / YEARS, 1)
    rows.append(row)

freq = pd.DataFrame(rows).set_index('City')
pct_cols = {}
for col in [c for c in freq.columns if c != 'Total >=30C']:
    pct_cols[f'{col} %'] = (freq[col] / freq['Total >=30C'].replace(0, float('nan')) * 100).round(1)
freq_pct = pd.concat([freq, pd.DataFrame(pct_cols, index=freq.index)], axis=1)

# ── Tables 2, 3, 4: Adaptation scenarios (0, 0.5, 1, 2, 3 degree reductions) ─
reductions = [0, 0.5, 1, 2, 3]
col_labels = {0: 'No measure', 0.5: '-0.5C', 1: '-1C', 2: '-2C', 3: '-3C'}

avg_rows, prob_rows = [], []
for city, df in city_data.items():
    year = df['date'].dt.year
    avg_row  = {'City': city}
    prob_row = {'City': city}
    for red in reductions:
        threshold = 30 + red
        annual_counts = df.groupby(year)['tmax'].apply(lambda x: (x >= threshold).sum())
        avg_row[col_labels[red]]  = round(annual_counts.mean(), 1)
        prob_row[col_labels[red]] = round((annual_counts > 0).mean(), 3)
    avg_rows.append(avg_row)
    prob_rows.append(prob_row)

avg_table  = pd.DataFrame(avg_rows).set_index('City')
prob_table = pd.DataFrame(prob_rows).set_index('City')

reduction_cols = [c for c in avg_table.columns if c != 'No measure']
pct_reduction = avg_table[reduction_cols].apply(
    lambda col: ((avg_table['No measure'] - col) / avg_table['No measure'] * 100).round(1)
)
pct_reduction.columns = [f'{c} reduction %' for c in pct_reduction.columns]

# Print to console
print("\n=== Table 1: Heat days per year (avg 2005-2024, baseline) ===")
print(freq_pct.to_string())
print("\n=== Table 2: Avg heat days per year by adaptation level ===")
print(avg_table.to_string())
print("\n=== Table 3: Probability of >=1 heat day in a year ===")
print(prob_table.to_string())
print("\n=== Table 4: Reduction in heat days per year (% vs no measure) ===")
print(pct_reduction.to_string())

# ── Excel export ─────────────────────────────────────────────────────────────
xlsx_path = os.path.join(OUT_DIR, 'heat_days_results.xlsx')

HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(color='FFFFFF', bold=True)
ALT_FILL    = PatternFill('solid', fgColor='D6E4F0')
BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def write_sheet(writer, sheet_name, df, title):
    df.to_excel(writer, sheet_name=sheet_name, startrow=2)
    ws = writer.sheets[sheet_name]
    ws.cell(1, 1, title).font = Font(bold=True, size=12)
    for col in range(1, df.shape[1] + 2):
        cell = ws.cell(3, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
        cell.border = BORDER
    for row_idx, row in enumerate(range(4, 4 + len(df)), start=0):
        fill = ALT_FILL if row_idx % 2 == 0 else PatternFill()
        for col in range(1, df.shape[1] + 2):
            cell = ws.cell(row, col)
            cell.fill = fill
            cell.border = BORDER
            cell.alignment = Alignment(horizontal='center')
    for col in ws.columns:
        max_len = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 2, 10)

with pd.ExcelWriter(xlsx_path, engine='openpyxl') as writer:
    write_sheet(writer, 'Freq baseline', freq_pct,      'Table 1: Heat days per year by degree band (avg 2005-2024) — count and % of total')
    write_sheet(writer, 'Avg heat days', avg_table,     'Table 2: Average heat days per year by adaptation level (temperature reduction)')
    write_sheet(writer, 'Probability',   prob_table,    'Table 3: Probability of at least 1 heat day in a year by adaptation level')
    write_sheet(writer, 'Pct reduction', pct_reduction, 'Table 4: Reduction in heat days per year (%) vs no-measure baseline')

print(f"\nExcel saved to: {xlsx_path}")
