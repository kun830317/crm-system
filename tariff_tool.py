"""
TARIFF LOCAL CHARGES 整合工具
- 解析所有38個船公司分頁（VND費率）
- 輸出 Excel 分析工具（5分頁）
- 輸出 SQIS 相容 local_charges.csv（直接匯入報價軟體）
- 保留歷史費率追蹤
"""
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import re, sys, io
from datetime import datetime
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ── 路徑設定 ──────────────────────────────────────────────────
TARIFF_FILE  = r'C:/Users/kun83/Desktop/Kodai/Local Charge/TARIFF LOCAL CHARGES - UPDATED.xlsx'
OUTPUT_EXCEL = r'C:/Users/kun83/Desktop/EXCEL分析/海關費率分析工具.xlsx'
OUTPUT_CSV   = r'C:/Users/kun83/Desktop/EXCEL分析/local_charges_import.csv'
SQIS_CSV     = r'C:/Users/kun83/Desktop/報價/data/local_charges.csv'
TODAY        = datetime.now().strftime('%Y-%m-%d')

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

# 費用代碼偵測
CHARGE_CODE_MAP = {
    "THC":"THC","TERMINAL HANDLING":"THC","LTHC":"THC",
    "SEAL":"SEAL","SEAL FEE":"SEAL",
    "DOC FEE":"DOC","DOC":"DOC","DOCUMENTATION":"DOC","BILL":"DOC",
    "TELEX":"TELEX","SURRENDER":"TELEX","TELEX RELEASE":"TELEX",
    "AMS":"AMS",
    "AFR":"AFR","AFR FOR":"AFR","AFR/":"AFR","AFS":"AFR",
    "ENS":"ENS",
    "ACI":"ACI",
    "VGM":"VGM",
    "ISPS":"ISPS","SSO":"ISPS","ISPD":"ISPS",
    "BRC":"EBS","BUNKER RECOVERY":"EBS","EBS":"EBS","EBC":"EBS",
    "EMERGENCY BUNKER":"EBS","ECC":"EBS","FAF":"EBS",
    "LSS":"LSS","LOW SULPHUR":"LSS","LOW SULFUR":"LSS","LR ":"LSS",
    "PSS":"PSS","PEAK SEASON":"PSS","CAS ":"PSS",
    "CIC":"CIC","CONTAINER IMBALANCE":"CIC",
    "GRI":"GRI","GENERAL RATES INCREASE":"GRI",
    "REEFER MONITORING":"REEFER","RMC":"REEFER","POWER CHARGE":"REEFER",
    "CERT":"CERT","CERTIFICATE":"CERT",
    "ECRS":"EBS",
}

def detect_charge_code(name):
    u = name.upper().strip()
    for k, v in CHARGE_CODE_MAP.items():
        if k in u:
            return v
    return "OTHER"

def detect_port(sheet_name):
    s = sheet_name.upper().strip()
    for k, v in PORT_MAP.items():
        if k in s:
            return v
    return ("HCM","Ho Chi Minh")

def detect_carrier(sheet_name, df):
    def _valid(s):
        if not s or s.startswith('Below') or s.startswith('['):
            return False
        if re.match(r'^\d+$', s):  # 純數字 = 匯率，跳過
            return False
        return len(s) >= 2
    for i in range(min(6, len(df))):
        row_vals = [str(v).strip() for v in df.iloc[i] if str(v).strip() not in ('nan','')]
        if row_vals and _valid(row_vals[0]):
            return row_vals[0].strip()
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
    orig = s.replace(',','').replace(' ','')
    orig = re.split(r'[A-Za-z/\n(~]', orig)[0].strip()
    if not orig:
        return None
    if '.' in orig:
        parts = orig.split('.')
        if len(parts) > 2:
            try:
                return float(orig.replace('.',''))
            except:
                return None
        if len(parts) == 2:
            int_p, dec_p = parts
            if len(dec_p) == 3 and dec_p.isdigit():
                # 越南千分位：750.000 → 750000
                return float(int_p + dec_p)
            else:
                try:
                    return float(orig)
                except:
                    pass
    try:
        return float(re.sub(r'[^\d]','', orig)) if re.search(r'\d', orig) else None
    except:
        return None

def parse_sheet(sheet_name, df):
    port_code, port_name = detect_port(sheet_name)
    carrier = detect_carrier(sheet_name, df)
    hdr_row = find_header_row(df)
    if hdr_row is None:
        return []

    headers = [str(v).strip() for v in df.iloc[hdr_row]]
    charge_positions = [i for i,h in enumerate(headers) if h.lower() in ('charge','charges')]
    cur_positions    = [i for i,h in enumerate(headers) if h.upper().strip() == 'CUR']
    if not charge_positions or not cur_positions:
        return []

    charge_col = charge_positions[0]
    cur_col    = cur_positions[0]

    col_std = {}
    for ci in range(charge_col+1, cur_col):
        if ci >= len(headers): break
        std = normalize_col(headers[ci])
        if std:
            col_std[ci] = std  # 允許同std多欄（如 40GP + 40HQ 同時存在）

    records = []
    for i in range(hdr_row+1, len(df)):
        row = df.iloc[i]
        charge_name = str(row.iloc[charge_col]).strip() if charge_col < len(row) else ''
        if charge_name in ('nan','','None'):
            continue

        amounts = {}
        for ci, std in col_std.items():
            if ci >= len(row): continue
            num = parse_number(str(row.iloc[ci]))
            if num is not None and num > 0 and std not in amounts:
                amounts[std] = num

        cur_val = str(row.iloc[cur_col]).strip() if cur_col < len(row) else ''
        if 'USD' in cur_val.upper():
            continue  # 只要VND
        if not amounts:
            continue

        charge_name_clean = charge_name.replace('\n',' ').strip()
        records.append({
            'carrier':      carrier,
            'port':         port_code,
            'port_name':    port_name,
            'charge_name':  charge_name_clean[:80],
            'charge_code':  detect_charge_code(charge_name_clean),
            'amount_20gp':  amounts.get('20GP', 0.0),
            'amount_40gp':  amounts.get('40GP', 0.0),
            'amount_40hq':  amounts.get('40HQ', amounts.get('40GP', 0.0)),
            'amount_45hq':  amounts.get('45HQ', 0.0),
            'amount_20rf':  amounts.get('20RF', 0.0),
            'amount_40rf':  amounts.get('40RF', 0.0),
            'currency':     'VND',
            'per_bl':       0.0,
            'effective_date': TODAY,
            'expiry_date':  '',
            'updated_at':   TODAY,
        })
    return records

# ── 主解析 ───────────────────────────────────────────────────
def parse_all():
    xl = pd.ExcelFile(TARIFF_FILE)
    all_records = []
    print(f'  {"分頁":<26} {"船公司":<28} {"港口":<5} {"筆數"}')
    print(f'  {"-"*70}')
    for s in xl.sheet_names:
        if s.strip().upper() == 'OUTBOUND':
            continue
        df = pd.read_excel(TARIFF_FILE, sheet_name=s, header=None)
        recs = parse_sheet(s, df)
        all_records.extend(recs)
        carrier = recs[0]['carrier'] if recs else '-'
        port    = recs[0]['port']    if recs else '-'
        print(f'  {s:<26} {carrier:<28} {port:<5} {len(recs)}')

    df = pd.DataFrame(all_records)
    # 流水號去重 lc_id
    df = df.reset_index(drop=True)
    df['_key'] = df['carrier'] + '-' + df['port'] + '-' + df['charge_code']
    df['_seq'] = df.groupby('_key').cumcount()
    df['lc_id'] = df.apply(
        lambda r: f"{re.sub(r'[^A-Z0-9]','',r['carrier'].upper())[:10]}"
                  f"-{r['port']}"
                  f"-{r['charge_code']}"
                  f"{'' if r['_seq']==0 else '-'+str(r['_seq']+1)}",
        axis=1
    )
    df = df.drop(columns=['_key','_seq'])
    return df

# ── SQIS CSV 輸出 ─────────────────────────────────────────────
LC_COLUMNS = [
    "lc_id","carrier","port","charge_code","charge_name",
    "amount_20gp","amount_40gp","amount_40hq","amount_45hq",
    "amount_20rf","amount_40rf",
    "currency","per_bl","note",
    "effective_date","expiry_date","updated_at",
]

def export_csv(df: pd.DataFrame):
    df_out = df.copy()
    # amount_40hq: 優先用 40HQ，fallback 40GP
    df_out['amount_40hq'] = df_out.apply(
        lambda r: r['amount_40hq'] if r['amount_40hq'] > 0 else r['amount_40gp'], axis=1)
    # note 保留文字說明（已不需要放金額，金額有獨立欄位）
    if 'note' not in df_out.columns:
        df_out['note'] = ''

    sqis = df_out[LC_COLUMNS].copy()

    # 保留歷史：如果 SQIS CSV 已存在，標記舊費率過期
    p = Path(SQIS_CSV)
    if p.exists():
        old = pd.read_csv(SQIS_CSV, encoding='utf-8', on_bad_lines='skip',
                          dtype={'expiry_date': str, 'effective_date': str})
        old['expiry_date'] = old['expiry_date'].fillna('').astype(str).replace('nan','')
        old_ids = set(sqis['lc_id'].values)
        mask = old['lc_id'].isin(old_ids) & (old['expiry_date'] == '')
        old.loc[mask, 'expiry_date'] = TODAY
        combined = pd.concat([old, sqis], ignore_index=True)
        combined.to_csv(SQIS_CSV, index=False, encoding='utf-8')
        combined.to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
        print(f'  保留歷史：{len(old)} 舊筆（已標記過期）+ {len(sqis)} 新筆')
    else:
        sqis.to_csv(SQIS_CSV, index=False, encoding='utf-8')
        sqis.to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
        print(f'  新建 CSV：{len(sqis)} 筆')
    return sqis

# ── Excel 樣式工具 ────────────────────────────────────────────
def _s(style='thin', color='D0D0D0'):
    return Side(style=style, color=color)

def _border(color='D0D0D0'):
    s = _s(color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _cell(ws, r, c, v='', bold=False, bg=None, fg='000000',
          align='left', size=10, num_fmt=None, wrap=False, italic=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name='Arial', bold=bold, color=fg, size=size, italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    if bg:
        cell.fill = PatternFill('solid', start_color=bg)
    if num_fmt:
        cell.number_format = num_fmt
    cell.border = _border()
    return cell

def _hdr(ws, r, c, v, bg='1F4E79', fg='FFFFFF', size=10, align='center'):
    return _cell(ws, r, c, v, bold=True, bg=bg, fg=fg, align=align, size=size, wrap=True)

def _title_row(ws, r, c1, c2, v, bg='1F4E79', size=14):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    cell = ws.cell(row=r, column=c1, value=v)
    cell.font = Font(name='Arial', bold=True, color='FFFFFF', size=size)
    cell.fill = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[r].height = 34
    return cell

def _subtitle(ws, r, c1, c2, v, bg='2E75B6'):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    cell = ws.cell(row=r, column=c1, value=v)
    cell.font = Font(name='Arial', size=9, color='FFFFFF')
    cell.fill = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[r].height = 16

def _w(ws, widths):
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def _num(v):
    """Display helper: int if >0, else '-'"""
    f = float(v) if v else 0
    return int(f) if f > 0 else '-'

# ── Sheet 1: 費率比較儀表板 ───────────────────────────────────
def build_dashboard(wb, df):
    ws = wb.active
    ws.title = '📊 費率比較'
    ws.sheet_view.showGridLines = False

    carriers = sorted(df['carrier'].unique())
    n = len(carriers)

    _title_row(ws, 1, 1, 4+n, f'📊 Local Charge 費率比較表  |  {n} 家船公司  |  VND（不含 VAT 10%）  |  更新：{TODAY}')
    _subtitle(ws, 2, 1, 4+n, '費率來源：TARIFF LOCAL CHARGES - UPDATED.xlsx   ·   僅顯示 VND 費率主要項目')

    # 欄位頭：費用代碼 / 費用類型 / 港口 / 櫃型 / [各船司]
    r = 4
    ws.row_dimensions[r].height = 40
    for ci, h in enumerate(['費用代碼','費用說明','港口','櫃型'], 1):
        _hdr(ws, r, ci, h, bg='404040')
    for ci, carrier in enumerate(carriers, 5):
        _hdr(ws, r, ci, carrier[:18], bg='1F4E79', size=8)

    ws.freeze_panes = 'E5'

    # 定義顯示的費用項目×櫃型組合
    charge_rows = [
        ('THC',  'THC 貨櫃場操作費',  [('HCM','20GP'),('HCM','40GP'),('HCM','45HQ'),('HCM','20RF'),('HCM','40RF'),
                                        ('HP', '20GP'),('HP', '40GP'),('DAD','20GP'),('DAD','40GP')]),
        ('SEAL', 'Seal 封條費',         [('HCM','20GP'),('HP','20GP'),('DAD','20GP')]),
        ('DOC',  'Doc / B/L 文件費',    [('HCM','20GP'),('HP','20GP'),('DAD','20GP')]),
        ('TELEX','Telex 電放費',        [('HCM','20GP'),('HP','20GP')]),
        ('AFR',  'AFR/AFS 申報費',     [('HCM','20GP')]),
        ('AMS',  'AMS 美國申報費',      [('HCM','20GP')]),
        ('ENS',  'ENS 歐盟申報費',      [('HCM','20GP')]),
        ('EBS',  'EBS/BRC 燃油附加費', [('HCM','20GP'),('HCM','40GP')]),
        ('LSS',  'LSS 低硫油附加費',   [('HCM','20GP')]),
        ('REEFER','REEFER 冷凍監控費', [('HCM','20RF'),('HCM','40RF')]),
        ('CIC',  'CIC 不平衡附加費',   [('HCM','20GP'),('HCM','40GP')]),
    ]

    amt_map = {'20GP':'amount_20gp','40GP':'amount_40gp','40HQ':'amount_40hq',
               '45HQ':'amount_45hq','20RF':'amount_20rf','40RF':'amount_40rf'}

    r = 5
    prev_code = None
    for code, label, port_ctrs in charge_rows:
        sub_all = df[df['charge_code']==code]
        for port, ctr in port_ctrs:
            alt = 'F2F7FF' if (r-5)%2==0 else 'FFFFFF'
            # 換費用代碼時加深背景
            if code != prev_code:
                alt = 'E8F0FE' if (r-5)%2==0 else 'F0F4FF'
            prev_code = code

            _cell(ws, r, 1, code,  bold=True, bg=alt, align='center', size=9)
            _cell(ws, r, 2, label, bg=alt, size=9)
            _cell(ws, r, 3, port,  bg=alt, align='center', size=9)
            _cell(ws, r, 4, ctr,   bg=alt, align='center', size=9, bold=True)

            for ci, carrier in enumerate(carriers, 5):
                sub = sub_all[(sub_all['carrier']==carrier) & (sub_all['port']==port)]
                if sub.empty:
                    sub = sub_all[(sub_all['carrier']==carrier)]
                if not sub.empty:
                    # 最新一筆（最後一行）
                    row_data = sub.iloc[-1]
                    amt_col = amt_map.get(ctr, 'amount_20gp')
                    v = float(row_data.get(amt_col, 0) or 0)
                    disp = int(v) if v > 0 else '-'
                    c_obj = _cell(ws, r, ci, disp, bg=alt, align='right', size=9,
                                  num_fmt='#,##0' if isinstance(disp,int) else '@')
                    if disp == '-':
                        c_obj.font = Font(name='Arial', color='CCCCCC', size=9)
                else:
                    c_obj = _cell(ws, r, ci, '-', bg=alt, align='center', size=9)
                    c_obj.font = Font(name='Arial', color='CCCCCC', size=9)

            ws.row_dimensions[r].height = 16
            r += 1

    # 備注
    ws.row_dimensions[r+1].height = 20
    ws.merge_cells(start_row=r+1, start_column=1, end_row=r+1, end_column=4+n)
    n_cell = ws.cell(row=r+1, column=1,
        value='⚠️  費率不含VAT 10%。各欄顯示最新費率；若同船司有多筆歷史紀錄，詳見「📋 完整資料庫」分頁。')
    n_cell.font = Font(name='Arial', size=9, color='7F7F7F', italic=True)

    widths = {1:10, 2:22, 3:6, 4:8}
    for ci in range(n): widths[5+ci] = 13
    _w(ws, widths)

# ── Sheet 2: 完整費率資料庫 ───────────────────────────────────
def build_database(wb, df):
    ws = wb.create_sheet('📋 完整資料庫')
    ws.sheet_view.showGridLines = False

    _title_row(ws, 1, 1, 15, f'📋 完整費率資料庫  |  {len(df)} 筆  |  含所有歷史紀錄（多筆=費率變更追蹤）')
    ws.row_dimensions[2].height = 6

    hdrs = ['lc_id','船公司','港口','費用代碼','費用名稱',
            '20GP','40GP','40HQ','45HQ','20RF','40RF',
            '幣別','生效日期','到期日']
    for ci, h in enumerate(hdrs, 1):
        _hdr(ws, 3, ci, h, size=9)
    ws.row_dimensions[3].height = 24
    ws.freeze_panes = 'A4'

    num_ci = {6,7,8,9,10,11}
    col_keys = ['lc_id','carrier','port','charge_code','charge_name',
                'amount_20gp','amount_40gp','amount_40hq','amount_45hq',
                'amount_20rf','amount_40rf','currency','effective_date','expiry_date']

    for ri, row in df.iterrows():
        r = 4 + ri
        # 有到期日 = 歷史紀錄 → 灰色
        is_hist = str(row.get('expiry_date','')).strip() not in ('','nan')
        alt = 'F5F5F5' if is_hist else ('EBF3FB' if ri%2==0 else 'FFFFFF')
        fg  = 'AAAAAA' if is_hist else '000000'

        for ci, key in enumerate(col_keys, 1):
            val = row.get(key,'')
            if ci in num_ci:
                v = float(val) if pd.notna(val) and str(val) not in ('','nan') else 0
                disp = int(v) if v > 0 else '-'
                c = _cell(ws, r, ci, disp, bg=alt, fg=fg, align='right', size=9,
                          num_fmt='#,##0' if isinstance(disp,int) else '@')
            else:
                c = _cell(ws, r, ci, str(val) if pd.notna(val) and str(val)!='nan' else '',
                          bg=alt, fg=fg, size=9)
        ws.row_dimensions[r].height = 15

    ws.auto_filter.ref = f'A3:{get_column_letter(len(hdrs))}3'
    _w(ws, {1:26,2:22,3:6,4:10,5:40,6:12,7:12,8:12,9:12,10:12,11:12,
            12:6,13:12,14:12})

    # 色彩尺度：THC 20GP 欄
    last_r = 3 + len(df)
    ws.conditional_formatting.add(f'F4:F{last_r}',
        ColorScaleRule(start_type='min', start_color='FFFFFF',
                       mid_type='percentile', mid_value=50, mid_color='BDD7EE',
                       end_type='max', end_color='1F4E79'))

# ── Sheet 3: 費率查詢（船司總覽） ─────────────────────────────
def build_lookup(wb, df):
    ws = wb.create_sheet('🔍 費率查詢')
    ws.sheet_view.showGridLines = False

    _title_row(ws, 1, 1, 10, '🔍 各船公司費率總覽  —  最新 THC / Seal / Doc / Telex 一覽')
    ws.row_dimensions[2].height = 6

    hdrs = ['船公司','港口','THC 20GP','THC 40GP','THC 45HQ','THC 20RF','THC 40RF',
            'Seal','Doc/BL','Telex']
    for ci, h in enumerate(hdrs, 1):
        _hdr(ws, 3, ci, h, size=10)
    ws.row_dimensions[3].height = 26
    ws.freeze_panes = 'A4'

    # 取每家最新費率（最後一筆）
    def _latest(carrier, port, code, col):
        sub = df[(df['carrier']==carrier)&(df['port']==port)&(df['charge_code']==code)]
        if sub.empty and port != 'HCM':
            sub = df[(df['carrier']==carrier)&(df['charge_code']==code)]
        if sub.empty:
            return '-'
        v = float(sub.iloc[-1].get(col,0) or 0)
        return int(v) if v > 0 else '-'

    carriers_ports = df[['carrier','port']].drop_duplicates().sort_values(['carrier','port'])

    for ri, (_, cp) in enumerate(carriers_ports.iterrows()):
        carrier, port = cp['carrier'], cp['port']
        r = 4 + ri
        alt = 'EBF3FB' if ri%2==0 else 'FFFFFF'

        _cell(ws, r, 1, carrier, bg=alt, bold=True, size=9)
        _cell(ws, r, 2, port,    bg=alt, align='center', size=9)

        for ci, (code, col) in enumerate([
            ('THC','amount_20gp'),('THC','amount_40gp'),('THC','amount_45hq'),
            ('THC','amount_20rf'),('THC','amount_40rf'),
            ('SEAL','amount_20gp'),('DOC','amount_20gp'),('TELEX','amount_20gp'),
        ], 3):
            v = _latest(carrier, port, code, col)
            c = _cell(ws, r, ci, v, bg=alt, align='right', size=9,
                      num_fmt='#,##0' if isinstance(v,int) else '@')
            if v == '-':
                c.font = Font(name='Arial', color='CCCCCC', size=9)
        ws.row_dimensions[r].height = 16

    _w(ws, {1:26,2:7,3:14,4:14,5:14,6:14,7:14,8:12,9:12,10:12})

# ── Sheet 4: SQIS 匯入預覽 ────────────────────────────────────
def build_sqis_preview(wb, df_sqis):
    ws = wb.create_sheet('📤 SQIS匯入預覽')
    ws.sheet_view.showGridLines = False

    _title_row(ws, 1, 1, 13,
        f'📤 SQIS local_charges.csv 匯入預覽  |  {len(df_sqis)} 筆  |  格式對應 sqis/database.py LC_COLUMNS')
    ws.row_dimensions[2].height = 6

    for ci, h in enumerate(LC_COLUMNS, 1):
        _hdr(ws, 3, ci, h, bg='375623', size=9)
    ws.row_dimensions[3].height = 22
    ws.freeze_panes = 'A4'

    num_ci = {6,7,9}
    for ri, row in df_sqis.iterrows():
        r = 4 + ri
        alt = 'E2EFDA' if ri%2==0 else 'FFFFFF'
        for ci, col in enumerate(LC_COLUMNS, 1):
            val = row.get(col,'')
            if ci in num_ci:
                v = float(val) if pd.notna(val) and str(val) not in ('','nan') else 0
                _cell(ws, r, ci, int(v) if v>0 else 0, bg=alt, align='right', size=9)
            else:
                _cell(ws, r, ci, str(val) if pd.notna(val) and str(val)!='nan' else '',
                      bg=alt, size=9)
        ws.row_dimensions[r].height = 14

    ws.auto_filter.ref = f'A3:{get_column_letter(len(LC_COLUMNS))}3'
    _w(ws, {1:28,2:20,3:6,4:10,5:38,6:12,7:12,8:6,9:10,10:40,11:12,12:12,13:18})

    # 使用說明
    nr = 4 + len(df_sqis) + 2
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=13)
    n = ws.cell(row=nr, column=1,
        value='📌 匯入方法：此 CSV 已同步寫入 報價/data/local_charges.csv。重啟軟體後自動載入。若要手動更新，直接覆蓋該檔案即可。')
    n.font = Font(name='Arial', size=9, color='375623', bold=True)
    n.alignment = Alignment(horizontal='left', vertical='center')

# ── Sheet 5: 費率變更記錄 ─────────────────────────────────────
def build_changelog(wb, df):
    ws = wb.create_sheet('📜 變更記錄')
    ws.sheet_view.showGridLines = False

    _title_row(ws, 1, 1, 8, '📜 費率變更記錄  —  每次匯入自動追加，歷史費率標記到期日', bg='C55A11')
    ws.row_dimensions[2].height = 6

    hdrs = ['更新日期','船公司','港口','費用代碼','費用名稱','20GP(VND)','40GP(VND)','20RF(VND)']
    for ci, h in enumerate(hdrs, 1):
        _hdr(ws, 3, ci, h, bg='C55A11', size=10)
    ws.row_dimensions[3].height = 24
    ws.freeze_panes = 'A4'

    for ri, row in df.iterrows():
        r = 4 + ri
        is_hist = str(row.get('expiry_date','')).strip() not in ('','nan')
        alt = 'F5F5F5' if is_hist else ('FCE4D6' if ri%2==0 else 'FFFFFF')
        fg  = 'AAAAAA' if is_hist else '000000'
        label = '⚪ 歷史' if is_hist else '🟢 現行'

        _cell(ws, r, 1, row.get('effective_date',''), bg=alt, fg=fg, align='center', size=9)
        _cell(ws, r, 2, row.get('carrier',''),        bg=alt, fg=fg, size=9)
        _cell(ws, r, 3, row.get('port',''),           bg=alt, fg=fg, align='center', size=9)
        _cell(ws, r, 4, row.get('charge_code',''),    bg=alt, fg=fg, align='center', size=9, bold=True)
        _cell(ws, r, 5, str(row.get('charge_name',''))[:45], bg=alt, fg=fg, size=9)
        for ci, col in enumerate(['amount_20gp','amount_40gp','amount_20rf'], 6):
            v = float(row.get(col,0) or 0)
            disp = int(v) if v>0 else '-'
            c = _cell(ws, r, ci, disp, bg=alt, fg=fg, align='right', size=9,
                      num_fmt='#,##0' if isinstance(disp,int) else '@')
        ws.row_dimensions[r].height = 14

    _w(ws, {1:12,2:24,3:7,4:10,5:38,6:14,7:14,8:14})

# ── 主程式 ────────────────────────────────────────────────────
def main():
    print('='*65)
    print('  TARIFF LOCAL CHARGES 整合工具')
    print(f'  來源：{TARIFF_FILE}')
    print('='*65)

    print('\n▶ 解析各船公司分頁...')
    df = parse_all()
    print(f'\n  ✅ 共 {len(df)} 筆費率，{df["carrier"].nunique()} 家船公司')

    print('\n▶ 輸出 SQIS CSV...')
    df_sqis = export_csv(df)
    print(f'  ✅ → {SQIS_CSV}')
    print(f'  ✅ → {OUTPUT_CSV}')

    print('\n▶ 建立 Excel 分析工具...')
    wb = openpyxl.Workbook()
    build_dashboard(wb, df)
    build_database(wb, df)
    build_lookup(wb, df)
    build_sqis_preview(wb, df_sqis)
    build_changelog(wb, df)
    wb.save(OUTPUT_EXCEL)
    print(f'  ✅ → {OUTPUT_EXCEL}')
    print(f'  分頁：{wb.sheetnames}')

    print('\n' + '='*65)
    print('  ✅ 完成！')
    print(f'  Excel  → {OUTPUT_EXCEL}')
    print(f'  SQIS   → {SQIS_CSV}')
    print('='*65)

if __name__ == '__main__':
    main()
