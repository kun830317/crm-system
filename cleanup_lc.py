"""
Local Charges CSV Cleanup
批量清除所有有疑慮的記錄
"""
import pandas as pd

CSV = 'C:/Users/kun83/Desktop/報價/data/local_charges.csv'
df = pd.read_csv(CSV, encoding='utf-8')

AMT_COLS = ['amount_20gp','amount_40gp','amount_40hq','amount_45hq','amount_20rf','amount_40rf']
for c in AMT_COLS + ['per_bl']:
    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

active = df['expiry_date'].fillna('') == ''
deleted_ids = set()
hapag_usd_ids = set()

def mark(mask, reason):
    ids = df[mask]['lc_id'].tolist()
    deleted_ids.update(ids)
    if ids:
        print(f'  [{len(ids):3d}] {reason}')

def all_nonzero_below(row, thr):
    vals = [row[c] for c in AMT_COLS + ['per_bl']]
    nz = [v for v in vals if v > 0]
    return bool(nz) and max(nz) < thr

# ═══════════════════════════════════════
# A: 明顯錯誤 / 非費率
# ═══════════════════════════════════════

# A1: 表格標題 / 重量限制關鍵字
header_kw = [
    'surcharge name', 'service mode', 'container type', 'cargo weight tier',
    'cargo weight limitation', 'mexico cargo', 'time period', 'ontainer type',
    'freetime at pol',
]
for kw in header_kw:
    mark(active & df['charge_name'].str.lower().str.contains(kw, na=False),
         f'表格標題/非費率: "{kw}"')

# A2: 最大承重噸位列
for kw in ["20dc / 40dc", "45'hq", "20rf / 40rq", "20rf / 40rh"]:
    mark(active & df['charge_name'].str.lower().str.contains(kw, na=False),
         f'最大承重限制列: "{kw}"')

# A3: 天文數字（日期誤解析）
for c in AMT_COLS:
    mark(active & (df[c] > 50_000_000_000), f'天文數字 {c} > 50B')

# A4: SAFMARINE 滯期費
for kw in ['day 8 onwards','day 8-10','day 11-14','day 15-29','day 30 onwards',
           'ho chi minh (sai gon)','hai phong','da nang','qui nhon']:
    mask = active & df['carrier'].str.contains('SAFMARINE', na=False) & \
           df['charge_name'].str.lower().str.contains(kw, na=False)
    mark(mask, f'SAFMARINE 滯期費: "{kw}"')

# SAFMARINE port header rows (Days/Port header)
for kw in ['days (vnd)', '^port$']:
    mask = active & df['carrier'].str.contains('SAFMARINE', na=False) & \
           df['charge_name'].str.lower().str.contains(kw, na=False, regex=True)
    mark(mask, f'SAFMARINE 滯期費表頭: "{kw}"')

# A5: HASCO 滯期費
for kw in ['free time', '8day', '6day', 'after 11']:
    mask = active & df['carrier'].str.contains('HASCO', na=False) & \
           df['charge_name'].str.lower().str.contains(kw, na=False)
    mark(mask, f'HASCO 滯期費: "{kw}"')

# A6: COSCO late payment
mark(active & df['carrier'].str.contains('COSCO', na=False) &
     df['charge_name'].str.lower().str.contains('late payment', na=False),
     'COSCO Late payment')

# A7: GEMADEPT / RCL / HEUNG A 表頭
mark(active & df['carrier'].str.contains('GEMADEPT', na=False) &
     df['charge_name'].str.lower().str.match(r'^charges$'),
     'GEMADEPT Charges 表頭')

# A8: WAN HAI TYPE 欄位標題
mark(active & df['carrier'].str.upper().str.contains('WAN HAI', na=False) &
     df['charge_name'].str.lower().str.match(r'^type$'),
     'WAN HAI TYPE 欄位標題')

# A9: EVERGREEN THC 第二列 (20GP=20, 明顯錯位)
mask = active & df['carrier'].str.contains('EVERGREEN', na=False) & \
       (df['charge_code'] == 'THC') & (df['amount_20gp'] < 100) & (df['amount_20gp'] > 0)
mark(mask, 'EVERGREEN THC 異常第二列 (20GP=20)')

# ═══════════════════════════════════════
# B: VND 標記但值極小 (USD 附加費)
# ═══════════════════════════════════════
vnd = active & (df['currency'] == 'VND')

def del_if_small(carrier_kw, name_kws, threshold=1000, label=''):
    for nkw in name_kws:
        mask = vnd & df['carrier'].str.upper().str.contains(carrier_kw.upper(), na=False) & \
               df['charge_name'].str.lower().str.contains(nkw.lower(), na=False)
        for idx, row in df[mask].iterrows():
            if all_nonzero_below(row, threshold):
                deleted_ids.add(row['lc_id'])
        cnt = sum(1 for _, row in df[mask].iterrows() if all_nonzero_below(row, threshold))
        if cnt:
            print(f'  [{cnt:3d}] B類USD附加費 {carrier_kw}: "{nkw}"')

del_if_small('HMM', ['ecc'])
del_if_small('DONGJIN', ['low sulphur', 'surcharge'])
del_if_small('HEUNG A', ['lss'])
del_if_small('CK LINE', ['vietnam -', '1. vietnam', '2. vietnam', '3. vietnam'])
del_if_small('KMTC', ['asia', 'india', 'middle east', 'korea', 'vn'])
del_if_small('NAM SUNG', ['vietnam -', '1. vietnam', '2. vietnam', '3. vietnam'])
del_if_small('WAN HAI', ['s.prc','taiwan','philippines','cambodia','japan',
                          'india','middle east','red sea','south america'])
del_if_small('RCL', ['zone a', 'zone b', 'wb', 'eb', 'v.v'])
del_if_small('INTERASIA', ['new baf'])
del_if_small('TS LINES', ['new baf'])
del_if_small('ONE', ['equipment'])
del_if_small('CMA CGM', ['time period'])
del_if_small('CULINES', ['monitoring'])

# YML / YANG MING — small-value OW/BK/LSS/特殊
for carr in ['YML', 'YANG MING']:
    for nkw in ['over weight', 'bunker charge', 'low sulphur', 'dc/hq',
                'dg \\(all', 'fc/fo', 'rf/rq', 'mexico cargo', 'surcharge name', 'service mode']:
        mask = vnd & df['carrier'].str.upper().str.contains(carr.upper(), na=False) & \
               df['charge_name'].str.lower().str.contains(nkw.lower(), na=False)
        for idx, row in df[mask].iterrows():
            if all_nonzero_below(row, 1_000_000):
                deleted_ids.add(row['lc_id'])
                print(f'  [  1] B/A類 {carr}: "{row["charge_name"][:50]}"')

# ═══════════════════════════════════════
# C: 欄位錯位 (GP 欄極小, RF 欄正常)
# ═══════════════════════════════════════
def del_misaligned(carrier_kw, name_kws):
    for nkw in name_kws:
        mask = active & df['carrier'].str.upper().str.contains(carrier_kw.upper(), na=False) & \
               df['charge_name'].str.lower().str.contains(nkw.lower(), na=False, regex=True)
        for idx, row in df[mask].iterrows():
            gp_small = any(0 < row[c] < 100 for c in ['amount_20gp','amount_40gp','amount_40hq'])
            rf_big   = any(row[c] > 10000 for c in ['amount_20rf','amount_40rf','amount_45hq'])
            if gp_small and rf_big:
                deleted_ids.add(row['lc_id'])
                print(f'  [  1] C類欄位錯位 {carrier_kw}: "{row["charge_name"][:50]}"')

del_misaligned('EVERGREEN', ['dry cargo', '^rf$'])
del_misaligned('WAN HAI',   ['^sd$', 'fr,fo', '^rf$', 'sd fr fo'])
del_misaligned('PIL',       ['dry, nor', '^rf$'])
del_misaligned('TS LINES',  ['oog', 'dc/tank', '^rf$'])
del_misaligned('YANG MING', ['dc/hq', 'dg \\(all', 'fc/fo', 'rf/rq'])
del_misaligned('YML',       ['dc/hq'])

# ═══════════════════════════════════════
# D: HAPAG 超重費 → 改 USD 幣別 (保留)
# ═══════════════════════════════════════
hapag_ow = active & df['carrier'].str.contains('HAPAG', na=False) & \
           df['charge_name'].str.lower().str.contains("x 8", na=False)
hapag_usd_ids = set(df[hapag_ow]['lc_id'].tolist())
print(f'\n  [{len(hapag_usd_ids):3d}] HAPAG 超重費 → 改為 USD')

# ═══════════════════════════════════════
# Apply
# ═══════════════════════════════════════
df_clean = df[~df['lc_id'].isin(deleted_ids)].copy()
df_clean.loc[df_clean['lc_id'].isin(hapag_usd_ids), 'currency'] = 'USD'

before_active = len(df[df['expiry_date'].fillna('') == ''])
after_active  = len(df_clean[df_clean['expiry_date'].fillna('') == ''])
after_hist    = len(df_clean[df_clean['expiry_date'].fillna('') != ''])

print(f'\n=== 清理結果 ===')
print(f'刪除: {len(deleted_ids)} 筆')
print(f'修改幣別: {len(hapag_usd_ids)} 筆')
print(f'有效記錄: {before_active} → {after_active} 筆')
print(f'歷史記錄保留: {after_hist} 筆')

df_clean.to_csv(CSV, index=False, encoding='utf-8')
df_clean.to_csv('C:/Users/kun83/Desktop/EXCEL分析/local_charges_import.csv',
                index=False, encoding='utf-8')
print('儲存完成')
