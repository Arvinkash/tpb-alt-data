import re, sys, math
import pandas as pd, numpy as np
sys.path.insert(0, '/home/user/tpb-alt-data-src/tpb-alt-data')
import os; os.chdir('/home/user/tpb-alt-data-src/tpb-alt-data')
from scrapers.common import TODAY
fre = pd.read_csv('data/locator/fre/2026-11-28.csv', dtype=str)
alp = pd.read_csv('data/locator/alp/2026-11-28.csv', dtype=str)
for d in (fre, alp):
    d['lat'] = pd.to_numeric(d.lat, errors='coerce'); d['lon'] = pd.to_numeric(d.lon, errors='coerce')
    d['zip5'] = d['zip'].fillna('').str[:5]
    a = d.address.fillna('').str.upper()
    a = a.str.replace(r'[.,#]', ' ', regex=True)
    for k, v in {r'\bSTREET\b':'ST', r'\bAVENUE\b':'AVE', r'\bROAD\b':'RD', r'\bHIGHWAY\b':'HWY', r'\bBOULEVARD\b':'BLVD',
                 r'\bDRIVE\b':'DR', r'\bNORTH\b':'N', r'\bSOUTH\b':'S', r'\bEAST\b':'E', r'\bWEST\b':'W', r'\bSUITE\b.*$':'', r'\bSTE\b.*$':''}.items():
        a = a.str.replace(k, v, regex=True)
    d['addr_key'] = a.str.split().str.join(' ') + '|' + d.zip5
alp_u = alp[~alp.dup_of_other_id.astype(str).eq('True')].copy()

# match 1: normalized address + zip ; match 2: within 75 m (grid search) for the rest
m1 = set(fre.addr_key) & set(alp_u.addr_key)
fre['both'] = fre.addr_key.isin(m1); alp_u['both'] = alp_u.addr_key.isin(m1)
def grid(df): return {(round(la, 3), round(lo, 3)): i for i, la, lo in zip(df.index, df.lat, df.lon) if not math.isnan(la)}
fre_rest = fre[~fre.both]; cells = {}
for i, la, lo in zip(fre_rest.index, fre_rest.lat, fre_rest.lon):
    if not math.isnan(la): cells.setdefault((round(la, 3), round(lo, 3)), []).append(i)
def near(la, lo):
    for dla in (-0.001, 0, 0.001):
        for dlo in (-0.001, 0, 0.001):
            for j in cells.get((round(la + dla, 3), round(lo + dlo, 3)), []):
                if math.hypot((fre.at[j, 'lat'] - la) * 111000, (fre.at[j, 'lon'] - lo) * 111000 * math.cos(math.radians(la))) < 75:
                    return j
    return None
for i in alp_u[~alp_u.both].index:
    la, lo = alp_u.at[i, 'lat'], alp_u.at[i, 'lon']
    if math.isnan(la): continue
    j = near(la, lo)
    if j is not None: alp_u.at[i, 'both'] = True; fre.at[j, 'both'] = True
both = int(alp_u.both.sum())
ov = pd.DataFrame([
    ['Total listings', 74013, len(fre), 29496, len(alp)],
    ['FRE in stock', 49367, int((fre.in_stock == 'Y').sum()), None, None],
    ['Both (overlap, store matched)', 19632, both, 19632, both],
    ['FRE only', 54381, len(fre) - int(fre.both.sum()), None, None],
    ['ALP only', 9864, None, 9864, len(alp_u) - both],
], columns=['measure', 'FRE_nov', 'FRE_today', 'ALP_nov', 'ALP_today'])
ov['ALP share of FRE stores nov'] = None
print("== Totals and overlap (Nov 5-6 vs today)\n", ov.to_string(index=False))
print(f"ALP share of FRE stores: Nov 26.5% -> today {both/len(fre):.1%};  FRE share of ALP: Nov 66.6% -> today {both/len(alp_u):.1%}")

st_nov = pd.DataFrame([r.split() for r in """AL 1292 1579 759
LA 1447 974 650
TN 3311 1674 1354
MS 1414 753 573
MI 2746 2000 1101
NV 912 397 358
WV 625 117 87
VA 2273 614 310
NE 613 204 82
MA 752 95 61
MD 594 148 39
IA 962 86 59
CA 6095 1568 .""".splitlines()], columns=['state', 'fre_nov', 'alp_nov', 'both_nov'])
for c in ['fre_nov', 'alp_nov']: st_nov[c] = st_nov[c].astype(int)
st_nov['both_nov'] = pd.to_numeric(st_nov.both_nov, errors='coerce')
t = pd.DataFrame({'fre_today': fre.groupby('state').size(), 'fre_instock_today': fre[fre.in_stock == 'Y'].groupby('state').size(),
                  'alp_today': alp.groupby('state').size(), 'both_today': alp_u[alp_u.both].groupby('state').size()})
st = st_nov.join(t, on='state')
st['fre_chg'] = st.fre_today - st.fre_nov; st['alp_chg'] = st.alp_today - st.alp_nov
st['fre_chg_%'] = (st.fre_chg / st.fre_nov * 100).round(1); st['alp_chg_%'] = (st.alp_chg / st.alp_nov * 100).round(1)
print("\n== States in the November tables\n", st.to_string(index=False))

ch_nov = pd.DataFrame([["WALGREENS",5850,2],["CIRCLE K",4757,1247],["CASEY'S",1953,5],["7-ELEVEN/SPEEDWAY",1358,127],
    ["QUIKTRIP",1232,0],["WAWA",1025,4],["SHEETZ",809,0],["SHELL",508,190],["MAVERIK",439,0],["BP",344,162],
    ["MURPHY USA/EXPRESS",329,0],["VALERO CORNER STORE",290,147],["TERRIBLE HERBST",172,168]], columns=['chain','fre_nov','alp_nov'])
alp_chain = alp.chain.replace({'TERRIBLES': 'TERRIBLE HERBST'})
fre_chain = fre.chain.replace({'TERRIBLES': 'TERRIBLE HERBST'})
ch = ch_nov.join(pd.DataFrame({'fre_today': fre_chain.value_counts(), 'alp_today': alp_chain.value_counts()}), on='chain').fillna(0)
ch['fre_chg'] = ch.fre_today - ch.fre_nov; ch['alp_chg'] = ch.alp_today - ch.alp_nov
print("\n== Chains in the November table (chain names grouped by my rules; Nov used its own By Chain mapping)\n", ch.to_string(index=False))
out = f"data/locator/compare_vs_nov_aggregate_{TODAY}.xlsx"
with pd.ExcelWriter(out) as w:
    ov.to_excel(w, sheet_name='overlap', index=False); st.to_excel(w, sheet_name='states', index=False); ch.to_excel(w, sheet_name='chains', index=False)
fre[['location_id','both']].to_csv(f"data/locator/fre/overlap_flags_{TODAY}.csv", index=False)
print("\nsaved", out)
