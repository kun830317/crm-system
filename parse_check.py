"""
資料擷取驗證腳本 — 輸出每個船公司解析結果供確認
"""
import pandas as pd, re, sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

TARIFF_FILE = r'C:/Users/kun83/Desktop/Kodai/Local Charge/TARIFF LOCAL CHARGES - UPDATED.xlsx'

# ── 容器欄位標準化 ────────────────────────────────────────────
COL_MAP = {}
for raw, std in [
    ("20'","20GP"),("20DC","20GP"),("20'DC","20GP"),("20DV","20GP"),
    ("20'GP","20GP"),("PER 20'","20GP"),("20GP","20GP"),
    ("40'","40GP"),("40DC","40GP"),("40'DC","40GP"),("40'GP","40GP"),
    ("40GP","40GP"),("40 DC, HQ","40GP"),("40'DC/40'HC","40GP"),
    ("40'GP/HQ","40GP"),("40'GP/40'HQ","40GP"),("40'GP= 40'HQ","40GP"),
    ("40HQ","40HQ"),("40'HQ","40HQ"),("40'HC","40HQ"),
    ("45'","45HQ"),("45HC","45HQ"),("45HQ","45HQ"),("45'HC","45HQ"),
    ("45'HQ","45HQ"),("45'DC","45HQ"),("45'GP","45HQ"),
    ("20RF","20RF"),("20'RF","20RF"),("20RF/SP","20RF"),
    ("20'RF/DG","20RF"),("20'RF/OT/FR","20RF"),("20'RH","20RF"),
    ("20'FR/OT","20RF"),("20'OT/FR","20RF"),("20RH","20RF"),
    ("20'FO/FR","20RF"),("20FO, 20FC","20RF"),("20'FO,FC","20RF"),
    ("20FO,FC","20RF"),("20'RF/OOG/DG","20RF"),
    ("40RF","40RF"),("40'RF","40RF"),("40RF/SP","40RF"),
    ("40'RF/DG","40RF"),("40'RF/OT/FR","40RF"),("40'RH","40RF"),
    ("40'FR/OT","40RF"),("40'OT/FR","40RF"),("40RH","40RF"),
    ("40RQ","40RF"),("40'RH","40RF"),("40RF'/40HRF","40RF"),
    ("40'RF/RH","40RF"),("40 FO, 40FC","40RF"),("40'FO,FC","40RF"),
    ("40FO,FC","40RF"),("40'RF/OOG/DG","40RF"),
]:
    COL_MAP[raw.upper().strip()] = std

CONTAINER_ORDER = ["20GP","40GP","40HQ","45HQ","20RF","40RF"]

PORT_MAP = {
    "HCM":("HCM","Ho Chi Minh"),
    "HCMC":("HCM","Ho Chi Minh"),
    "HP":("HP","Hai Phong"),
    "HPH":("HP","Hai Phong"),
    "DAD":("DAD","Da Nang"),
    "DN":("DAD","Da Nang"),
    "ĐN":("DAD","Da Nang"),
}

def detect_port(sheet_name):
    s = sheet_name.upper().strip()
    for k, v in PORT_MAP.items():
        if k in s:
            return v
    return ("HCM","Ho Chi Minh")

def detect_carrier(sheet_name, df):
    # 排除匯率數字（例如 23080, 26000）和 'Below tariff' 開頭的說明文字
    def _is_carrier_name(s):
        if not s or s.startswith('Below') or s.startswith('['):
            return False
        if re.match(r'^\d+$', s):   # 純數字 → 是匯率，不是船公司名
            return False
        if len(s) < 2:
            return False
        return True

    # 優先：同一行第一個有效欄位，且另一欄是 'Below tariff...'
    for i in range(min(6, len(df))):
        row_vals = [str(v).strip() for v in df.iloc[i] if str(v).strip() not in ('nan','')]
        if len(row_vals) >= 1 and _is_carrier_name(row_vals[0]):
            return row_vals[0].strip()

    # 備用：從分頁名稱清理
    s = sheet_name.strip()
    for p in [' HCM','- HCM','- HP','- HP ','- DAD',' HP ',' HPH',' DAD',' ĐN']:
        s = s.replace(p,'')
    return s.strip().strip('-').strip()

def normalize_col(raw):
    k = raw.upper().strip()
    if k in COL_MAP:
        return COL_MAP[k]
    for pattern, std in COL_MAP.items():
        if pattern and pattern in k:
            return std
    return None

def find_header_row(df):
    for i, row in df.iterrows():
        vals = [str(v).strip().lower() for v in row]
        if any(v in ('charge','charges') for v in vals):
            has_ctr = any(
                "'" in str(v) or any(c in str(v).upper()
                for c in ['DC','GP','HC','RF','RH','20','40','45'])
                for v in row
            )
            if has_ctr:
                return i
    return None

def parse_number(s):
    s = str(s).strip()
    if s in ('nan','','None','Free','free','-','N/A'):
        return None
    # 取第一個數字段（去掉 VND / BL / 說明文字）
    orig = s.replace(',','').replace(' ','')
    orig = re.split(r'[A-Za-z/\n(]', orig)[0].strip()
    if not orig:
        return None

    # 越南千分位判斷規則：
    # 750.000 → 750000 (點後剛好3位且 >= 5位總長度)
    # 7.50    → 7.50   (點後2位 → 是小數)
    # 750.50  → 750.50 (點後2位 → 是小數)
    if '.' in orig:
        parts = orig.split('.')
        # 多個點（如 2.308.000）→ 全部移除點後轉數字
        if len(parts) > 2:
            try:
                return float(orig.replace('.',''))
            except:
                return None
        if len(parts) == 2:
            integer_part, decimal_part = parts
            if len(decimal_part) == 3 and decimal_part.isdigit():
                # 越南千分位：750.000 → 750000
                return float(integer_part + decimal_part)
            else:
                # 真正的小數：7.50
                try:
                    return float(orig)
                except:
                    pass
    try:
        return float(re.sub(r'[^\d]','', orig))
    except:
        return None

def parse_sheet(sheet_name, df):
    port_code, port_name = detect_port(sheet_name)
    carrier = detect_carrier(sheet_name, df)
    hdr_row = find_header_row(df)
    if hdr_row is None:
        return [], carrier, port_code, 'NO HEADER FOUND'

    headers = [str(v).strip() for v in df.iloc[hdr_row]]

    # 找所有 'Charge'/'Charges' 欄位位置
    charge_positions = [i for i,h in enumerate(headers) if h.lower() in ('charge','charges')]
    cur_positions    = [i for i,h in enumerate(headers) if h.upper().strip() == 'CUR']
    if not charge_positions or not cur_positions:
        return [], carrier, port_code, 'NO CUR COL'

    # 取 VND 表 (第一組，左側)
    charge_col = charge_positions[0]
    cur_col    = cur_positions[0]

    # 欄位映射
    col_std = {}
    for ci in range(charge_col+1, cur_col):
        if ci >= len(headers): break
        std = normalize_col(headers[ci])
        if std and std not in col_std.values():
            col_std[ci] = std

    records = []
    for i in range(hdr_row+1, len(df)):
        row = df.iloc[i]
        charge_name = str(row.iloc[charge_col]).strip() if charge_col < len(row) else ''
        if charge_name in ('nan','','None'): continue

        # 擷取各欄金額
        amounts = {}
        for ci, std in col_std.items():
            if ci >= len(row): continue
            v = str(row.iloc[ci]).strip()
            num = parse_number(v)
            if num is not None and num > 0 and std not in amounts:
                amounts[std] = num

        # 確認幣別
        cur_val = str(row.iloc[cur_col]).strip() if cur_col < len(row) else ''
        currency = 'VND' if 'VND' in cur_val.upper() or cur_val == '' else 'USD'
        if currency == 'USD': continue  # 只要VND

        # 至少有一個金額才記錄
        if not amounts: continue

        # 整理成顯示格式
        rec = {
            'carrier':   carrier,
            'port':      port_code,
            'charge':    charge_name[:60].replace('\n',' '),
            '20GP':  int(amounts.get('20GP',0)) or '',
            '40GP':  int(amounts.get('40GP',0)) or '',
            '45HQ':  int(amounts.get('45HQ',0)) or '',
            '20RF':  int(amounts.get('20RF',0)) or '',
            '40RF':  int(amounts.get('40RF',0)) or '',
            'cur':   'VND',
        }
        records.append(rec)

    return records, carrier, port_code, f'OK ({len(records)} rows)'

# ── 執行解析 ──────────────────────────────────────────────────
xl = pd.ExcelFile(TARIFF_FILE)
all_records = []
print(f'{"分頁":<26} {"船公司":<22} {"港口":<5} {"狀態"}')
print('-'*75)
for s in xl.sheet_names:
    if s.strip().upper() == 'OUTBOUND': continue
    df = pd.read_excel(TARIFF_FILE, sheet_name=s, header=None)
    recs, carrier, port, status = parse_sheet(s, df)
    all_records.extend(recs)
    print(f'{s:<26} {carrier:<22} {port:<5} {status}')

# ── 輸出完整解析結果 ──────────────────────────────────────────
df_out = pd.DataFrame(all_records)
print(f'\n共解析 {len(df_out)} 筆費率，{df_out["carrier"].nunique()} 家船公司\n')

# 每家船公司詳細費率
print('='*100)
print('各船公司解析結果（VND，僅主要費用項目）')
print('='*100)
for carrier in sorted(df_out['carrier'].unique()):
    sub = df_out[df_out['carrier']==carrier]
    port = sub.iloc[0]['port']
    print(f'\n【{carrier}】 港口:{port}  ({len(sub)}筆)')
    print(f'  {"費用名稱":<55} {"20GP":>12} {"40GP":>12} {"45HQ":>12} {"20RF":>12} {"40RF":>12}')
    print(f'  {"-"*115}')
    for _, r in sub.iterrows():
        print(f'  {r["charge"]:<55} {str(r["20GP"]):>12} {str(r["40GP"]):>12} {str(r["45HQ"]):>12} {str(r["20RF"]):>12} {str(r["40RF"]):>12}')

# 儲存預覽 CSV
out_csv = r'C:/Users/kun83/Desktop/EXCEL分析/parse_preview.csv'
df_out.to_csv(out_csv, index=False, encoding='utf-8-sig')
print(f'\n\n✅ 預覽 CSV 已輸出 → {out_csv}')
print('請檢查金額是否正確，確認後再執行完整工具建立。')
