"""
Kodai DATA 資料夾 — 出口商（客戶）產業分類總表
整合 DATA 資料夾所有海關資料，對照已研究名單，輸出依產業分類的客戶總表
"""
import sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import warnings
warnings.filterwarnings('ignore')

BASE = r'C:\Users\kun83\Desktop\Kodai\DATA'
OUT_DIR = r'C:\Users\kun83\Desktop\EXCEL分析'

# ══════════════════════════════════════════════════════════════════════════════
# HS碼 → 產業大類 自動對照表
# ══════════════════════════════════════════════════════════════════════════════
HS_INDUSTRY = {
    '03': '🐟 冷凍水產/海鮮',
    '16': '🐟 冷凍水產/海鮮 (加工品)',
    '08': '🍌 水果/農產品',
    '09': '☕ 咖啡/胡椒/農產品',
    '10': '🌾 穀物/農產品',
    '11': '🌿 澱粉/木薯 (Tapioca)',
    '17': '🍬 糖/甜味劑',
    '20': '🥫 蔬果加工品',
    '07': '🥦 蔬菜/農產品',
    '15': '🫒 植物油/農產品',
    '23': '🐄 飼料/魚粉',
    '21': '🍵 食品/茶',
    '22': '🍵 飲料',
    '72': '🔧 鋼鐵',
    '73': '🔩 鋼鐵製品',
    '74': '🔩 銅製品',
    '76': '🏗 鋁製品',
    '85': '💡 電子/電氣設備',
    '84': '⚙️ 機械設備',
    '87': '🚗 汽車/車輛零件',
    '64': '👟 鞋類',
    '61': '👕 針織服裝',
    '62': '👗 梭織服裝',
    '63': '🧣 紡織製品',
    '94': '🪑 家具',
    '44': '🪵 木材/木製品',
    '39': '🧴 塑膠製品',
    '40': '🧴 橡膠製品',
    '90': '🔬 光學/精密儀器',
    '29': '🧪 化工/化學品',
    '30': '💊 醫藥品',
    '48': '📄 紙張/紙品',
}

FILENAME_INDUSTRY = {
    'frozen': '🐟 冷凍水產/海鮮',
    'seafood': '🐟 冷凍水產/海鮮',
    'octopus': '🐟 冷凍水產/海鮮',
    'squid': '🐟 冷凍水產/海鮮',
    'shrimp': '🐟 冷凍水產/海鮮',
    'pangasius': '🐟 冷凍水產/海鮮',
    'tuna': '🐟 冷凍水產/海鮮',
    'surimi': '🐟 冷凍水產/海鮮',
    'fruit': '🍌 水果/農產品',
    'banana': '🍌 香蕉/水果',
    'durian': '🍈 榴蓮/水果',
    'cashew': '🌰 腰果/農產品',
    'coffee': '☕ 咖啡/農產品',
    'pepper': '🌶 胡椒/農產品',
    'tapioca': '🌿 木薯澱粉',
    'asparagus': '🥦 蘆筍/蔬菜',
    'cabbage': '🥬 高麗菜/蔬菜',
    'tea': '🍵 茶葉/農產品',
    'steel': '🔧 鋼鐵',
    'stainless': '🔧 不銹鋼',
    'taiwan': '🇻🇳→🇹🇼 越南→台灣',
    'japan': '🇻🇳→🇯🇵 越南→日本',
    'hs08': '🍌 水果/農產品',
    'hs03': '🐟 冷凍水產/海鮮',
}

# 產業大類合併（細→粗）
INDUSTRY_MACRO = {
    '電子': '💡 電子/電機',
    '電氣': '💡 電子/電機',
    '半導體': '💡 電子/電機',
    '通訊': '📡 通訊設備',
    '手機': '💡 電子/電機',
    '電腦': '💡 電子/電機',
    '海鮮': '🐟 水產/海鮮',
    '水產': '🐟 水產/海鮮',
    '冷凍': '🐟 水產/海鮮',
    '魚': '🐟 水產/海鮮',
    '蝦': '🐟 水產/海鮮',
    '農產': '🌾 農產品',
    '蔬果': '🌾 農產品',
    '水果': '🌾 農產品',
    '咖啡': '☕ 咖啡/茶葉',
    '茶': '☕ 咖啡/茶葉',
    '木薯': '🌿 澱粉/木薯',
    '澱粉': '🌿 澱粉/木薯',
    '鋼': '🔧 鋼鐵/金屬',
    '鐵': '🔧 鋼鐵/金屬',
    '金屬': '🔧 鋼鐵/金屬',
    '機械': '⚙️ 機械設備',
    '塑膠': '🧴 塑膠/橡膠',
    '橡膠': '🧴 塑膠/橡膠',
    '服裝': '👕 紡織/服裝',
    '紡織': '👕 紡織/服裝',
    '鞋': '👟 鞋類',
    '家具': '🪑 家具/木材',
    '木材': '🪑 家具/木材',
    '化工': '🧪 化工/化學',
    '醫藥': '💊 醫藥/醫療',
    '食品': '🍱 食品加工',
    '飼料': '🐄 飼料',
    '光學': '🔬 光學/精密',
    '汽車': '🚗 汽車零件',
}

def guess_macro_industry(text):
    if not text or text in ('nan', ''):
        return '❓ 未分類'
    for kw, macro in INDUSTRY_MACRO.items():
        if kw in text:
            return macro
    return '🏭 其他製造/貿易'

def guess_industry_from_file(fname):
    fl = fname.lower()
    for kw, ind in FILENAME_INDUSTRY.items():
        if kw in fl:
            return ind
    return ''

def guess_industry_from_hs(hs):
    if not hs or str(hs) in ('nan', ''):
        return ''
    hs = str(hs).strip()[:2]
    return HS_INDUSTRY.get(hs, '')

# ══════════════════════════════════════════════════════════════════════════════
# Step 1: 讀取已研究名單 (完整表格)
# ══════════════════════════════════════════════════════════════════════════════
print('[1/8] 讀取已研究出口商名單...')
RESEARCH_FILE = r'C:\Users\kun83\Desktop\Kodai\DATA\開發名單\整理\越南出口台灣 整理 排名 紀錄 最初的開始.xls'
raw_res = pd.read_excel(RESEARCH_FILE, sheet_name='完整表格', header=None)

researched = {}
for i in range(1, len(raw_res)):
    row = raw_res.iloc[i]
    company = str(row.iloc[11]).strip() if pd.notna(row.iloc[11]) else ''
    if not company or company in ('nan', '公司全名', ''):
        continue
    industry_raw = str(row.iloc[13]).strip() if pd.notna(row.iloc[13]) else ''
    if industry_raw == 'nan':
        industry_raw = ''
    researched[company] = {
        '票數': row.iloc[9] if pd.notna(row.iloc[9]) else '',
        '公司國籍': str(row.iloc[10]).strip() if pd.notna(row.iloc[10]) else '',
        '公司全名': company,
        '國際名稱': str(row.iloc[12]).strip() if pd.notna(row.iloc[12]) else '',
        '產業描述': industry_raw,
        '產業大類': guess_macro_industry(industry_raw),
        '代表人': str(row.iloc[14]).strip() if pd.notna(row.iloc[14]) else '',
        '聯繫人': str(row.iloc[15]).strip() if pd.notna(row.iloc[15]) else '',
        '電話': str(row.iloc[16]).strip() if pd.notna(row.iloc[16]) else '',
        '地區': str(row.iloc[17]).strip() if pd.notna(row.iloc[17]) else '',
        '地址': str(row.iloc[18]).strip() if pd.notna(row.iloc[18]) else '',
        '網站': str(row.iloc[19]).strip() if pd.notna(row.iloc[19]) else '',
        '聯繫狀態': str(row.iloc[5]).strip() if pd.notna(row.iloc[5]) else '',
    }

# 也讀 Ocean AI sheet (章魚魷魚已研究)
OCTO_FILE = r'C:\Users\kun83\Desktop\Kodai\DATA\開發名單\整理\海鮮\Frozen Octopus Squid export data Oct 2025 Kun Sort Information.xls'
if os.path.exists(OCTO_FILE):
    df_ai = pd.read_excel(OCTO_FILE, sheet_name='AI', header=0)
    for _, row in df_ai.iterrows():
        name = str(row.get('搜尋名稱', row.iloc[0])).strip()
        if not name or name == 'nan':
            continue
        if name not in researched:
            researched[name] = {
                '票數': '',
                '公司國籍': str(row.get('公司國籍', '')).strip(),
                '公司全名': name,
                '國際名稱': str(row.get('國際名稱', '')).strip(),
                '產業描述': '🐟 冷凍水產/海鮮',
                '產業大類': '🐟 水產/海鮮',
                '代表人': str(row.get('代表人', '')).strip(),
                '聯繫人': str(row.get('聯繫人', '')).strip(),
                '電話': str(row.get('電話', '')).strip(),
                '地區': str(row.get('地區', '')).strip(),
                '地址': str(row.get('地址', '')).strip(),
                '網站': str(row.get('網站', '')).strip(),
                '聯繫狀態': '',
            }

print(f'   已研究出口商: {len(researched):,} 家')
print(f'   有產業資料: {sum(1 for v in researched.values() if v["產業描述"])} 家')

# ══════════════════════════════════════════════════════════════════════════════
# Step 2: 掃描所有 CUSTOM 格式海關資料
# ══════════════════════════════════════════════════════════════════════════════
print('[2/8] 掃描所有海關資料檔...')

# 定義要讀取的檔案（排除重複、排除非標準格式）
SKIP_FILES = {
    # 與其他檔重複的
    '202507越南-台灣出口海關資料(1).xls',
    '202507越南-台灣出口海關資料.xls',  # 出口資料/下面有同名
    '越南-台灣（Exporter排名）导出数据2025_09_11_13_21_57.xls',
    '越南出口中國（Exporter排名）导出数据2025_09_11_13_40_35.xls',
}

all_files = []
for root, dirs, files in os.walk(BASE):
    for f in files:
        if not (f.endswith('.xls') or f.endswith('.xlsx')):
            continue
        fpath = os.path.join(root, f)
        rel = fpath[len(BASE):].lstrip(os.sep)
        if f in SKIP_FILES:
            continue
        if f.endswith('.docx'):
            continue
        all_files.append((fpath, rel, f))

all_frames = []
load_log = []

for fpath, rel, fname in all_files:
    try:
        raw = pd.read_excel(fpath, sheet_name=0, header=None, nrows=8)
        # 找表頭行
        hrow = None
        for i in range(8):
            row_str = ' '.join([str(v) for v in raw.iloc[i] if pd.notna(v)])
            if '出口商' in row_str and ('日期' in row_str or '申报' in row_str):
                hrow = i
                break
            if '进口商' in row_str and '日期' in row_str:
                hrow = i
                break
        if hrow is None:
            load_log.append({'檔案': rel, '狀態': '略過(非標準格式)', '筆數': 0, '產業': ''})
            continue

        df = pd.read_excel(fpath, sheet_name=0, header=hrow)
        df.columns = [str(c).strip() for c in df.columns]

        # 統一欄位
        rename = {}
        for c in df.columns:
            if '出口商' in c and 'ID' not in c and '英文' not in c and '地址' not in c:
                rename[c] = '出口商'
            elif '出口商英文' in c:
                rename[c] = '出口商英文'
            elif '进口商' in c and '地址' not in c and '英文' not in c:
                rename[c] = '进口商'
            elif '目的国' in c or '目的國' in c:
                rename[c] = '目的国'
            elif 'HS' in c and '编码' in c:
                rename[c] = 'HS编码'
            elif '发票金额' in c or '金額' in c:
                rename[c] = '发票金额'
            elif '日期' in c:
                rename[c] = '日期'
            elif '申报号' in c:
                rename[c] = '申报号'
            elif '贸易方式' in c:
                rename[c] = '贸易方式'
        df = df.rename(columns=rename)

        if '出口商' not in df.columns:
            load_log.append({'檔案': rel, '狀態': '略過(無出口商欄)', '筆數': 0, '產業': ''})
            continue

        df['出口商'] = df['出口商'].astype(str).str.strip()
        df = df[df['出口商'].notna() & (df['出口商'] != 'nan') & (df['出口商'] != '')].copy()

        # 從檔名推測產業
        file_industry = guess_industry_from_file(fname.lower())
        df['_來源檔'] = rel
        df['_檔案產業'] = file_industry

        if '日期' in df.columns:
            df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
        if '发票金额' in df.columns:
            df['发票金额'] = pd.to_numeric(df['发票金额'], errors='coerce').fillna(0)
        else:
            df['发票金额'] = 0
        if 'HS编码' in df.columns:
            df['HS编码'] = df['HS编码'].astype(str).str.strip()
        else:
            df['HS编码'] = ''

        all_frames.append(df)
        load_log.append({'檔案': rel, '狀態': '✅ 載入', '筆數': len(df), '產業': file_industry})
        print(f'   ✅ {rel} → {len(df):,} 筆')

    except Exception as e:
        load_log.append({'檔案': rel, '狀態': f'❌ {str(e)[:40]}', '筆數': 0, '產業': ''})
        print(f'   ❌ {rel}: {str(e)[:50]}')

print(f'\n[3/8] 合併資料...')
master = pd.concat(all_frames, ignore_index=True, sort=False)
# 去除 OCEAN sheet 的資料（整理的來源檔本身已包含）
print(f'   合計: {len(master):,} 筆 | {master["_來源檔"].nunique()} 個檔案')

# ══════════════════════════════════════════════════════════════════════════════
# Step 3: 出口商彙總 + 產業分類
# ══════════════════════════════════════════════════════════════════════════════
print('[4/8] 分析出口商（客戶）產業...')

exp_grp = master.groupby('出口商').agg(
    總出貨票數=('申报号', 'count'),
    總金額=('发票金额', 'sum'),
    目的國清單=('目的国', lambda x: ' | '.join(sorted(set(v for v in x.dropna() if v not in ('nan', ''))))[:80]),
    目的國數=('目的国', 'nunique'),
    主要HS碼=('HS编码', lambda x: x.value_counts().index[0] if len(x) > 0 else ''),
    最後出貨日=('日期', 'max'),
    最早出貨日=('日期', 'min'),
    出口商英文=('出口商英文', 'first') if '出口商英文' in master.columns else ('出口商', 'first'),
    主要貿易方式=('贸易方式', lambda x: x.value_counts().index[0] if '贸易方式' in master.columns and len(x) > 0 else ''),
    涉及檔案數=('_來源檔', 'nunique'),
    _檔案產業=('_檔案產業', 'first'),
).reset_index()

# 產業分類邏輯：已研究 > HS碼推測 > 檔名推測
def classify(row):
    name = str(row['出口商']).strip()
    # 1. 查已研究名單（精確 + 前段匹配）
    if name in researched:
        info = researched[name]
        return '✅ 已研究', info['產業描述'], info['產業大類'], info
    # 前20字匹配
    for res_name, info in researched.items():
        if len(name) > 10 and len(res_name) > 10 and name[:25] == res_name[:25]:
            return '✅ 已研究', info['產業描述'], info['產業大類'], info
    # 2. HS碼推測
    hs_industry = guess_industry_from_hs(row.get('主要HS碼', ''))
    # 3. 檔名推測
    file_ind = row.get('_檔案產業', '')
    industry_desc = hs_industry or file_ind or ''
    macro = guess_macro_industry(industry_desc)
    return '🆕 待研究', industry_desc, macro, {}

results = []
for _, row in exp_grp.iterrows():
    status, ind_desc, ind_macro, res_info = classify(row)
    entry = {
        '出口商': row['出口商'],
        '研究狀態': status,
        '產業大類': ind_macro,
        '產業描述': ind_desc,
        '總出貨票數': int(row['總出貨票數']),
        '總金額_USD': row['總金額'],
        '目的國清單': row['目的國清單'],
        '目的國數': int(row['目的國數']),
        '主要HS碼': str(row['主要HS碼']).strip(),
        '最後出貨日': row['最後出貨日'],
        '最早出貨日': row['最早出貨日'],
        '涉及檔案數': int(row['涉及檔案數']),
    }
    # 填入已研究資料
    for k in ('國際名稱', '公司國籍', '代表人', '聯繫人', '電話', '地區', '地址', '網站', '聯繫狀態'):
        entry[k] = res_info.get(k, '')
    results.append(entry)

df_exp = pd.DataFrame(results)

# 重要度
df_exp['重要度'] = pd.cut(df_exp['總出貨票數'],
    bins=[0, 10, 30, 60, 150, 99999],
    labels=['⭐ 低', '⭐⭐ 中低', '⭐⭐⭐ 中', '⭐⭐⭐⭐ 高', '⭐⭐⭐⭐⭐ 極高'])
df_exp = df_exp.sort_values(['產業大類', '總出貨票數'], ascending=[True, False]).reset_index(drop=True)

already = df_exp[df_exp['研究狀態'] == '✅ 已研究']
new_exp = df_exp[df_exp['研究狀態'] == '🆕 待研究']
industry_counts = df_exp.groupby('產業大類').agg(
    客戶數=('出口商', 'count'),
    已研究=('研究狀態', lambda x: (x == '✅ 已研究').sum()),
    待研究=('研究狀態', lambda x: (x == '🆕 待研究').sum()),
    總票數=('總出貨票數', 'sum'),
    總金額=('總金額_USD', 'sum'),
).sort_values('總票數', ascending=False).reset_index()

print(f'   出口商總數: {len(df_exp):,} 家')
print(f'   ✅ 已研究: {len(already):,} 家')
print(f'   🆕 待研究: {len(new_exp):,} 家')
print(f'   產業大類: {df_exp["產業大類"].nunique()} 種')

# ══════════════════════════════════════════════════════════════════════════════
# 樣式輔助
# ══════════════════════════════════════════════════════════════════════════════
def hdr(ws, row, col, val, bg='1F4E79', fg='FFFFFF', bold=True, size=10, align='center'):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def cel(ws, row, col, val, bold=False, align='left', fmt=None, color='000000', size=10):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=color, size=size)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False)
    if fmt:
        c.number_format = fmt
    return c

def thin_border():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

def stripe(ws, r1, r2, c1, c2, alt='EBF3FB'):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            cc = ws.cell(r, c)
            if r % 2 == 0:
                cc.fill = PatternFill('solid', start_color=alt)
            cc.border = thin_border()

def col_w(ws, d):
    for c, w in d.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def banner(ws, merge, text, bg='1F4E79', size=14, height=36):
    ws.merge_cells(merge)
    start = merge.split(':')[0]
    row_n = int(''.join(filter(str.isdigit, start)))
    c = ws[start]
    c.value = text
    c.font = Font(name='Arial', bold=True, size=size, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row_n].height = height

def section_hdr(ws, row, ncols, text, bg='2E5090'):
    ws.merge_cells(f'A{row}:{get_column_letter(ncols)}{row}')
    c = ws[f'A{row}']
    c.value = text
    c.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22

# ══════════════════════════════════════════════════════════════════════════════
# 建立工作簿
# ══════════════════════════════════════════════════════════════════════════════
print('[5/8] 建立 Excel 工作簿...')
wb = openpyxl.Workbook()
today = pd.Timestamp.now().strftime('%Y-%m-%d')
date_min = master['日期'].min().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'
date_max = master['日期'].max().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'
total_usd = master['发票金额'].sum()

# ────────────────────────────────────────────────────────────────────────────
# Sheet 1: 📊 總覽儀表板
# ────────────────────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = '📊 總覽儀表板'
ws1.sheet_view.showGridLines = False

banner(ws1, 'A1:P1', '🏭 越南出口商（客戶）產業分類總表 — Kodai DATA 整合分析', bg='1F3864', size=18, height=46)
banner(ws1, 'A2:P2', f'整合 {len([x for x in load_log if "✅" in x["狀態"]])} 個資料檔   |   資料期間: {date_min} ~ {date_max}   |   製表: {today}', bg='2E5090', size=10, height=20)

# KPI cards
kpis = [
    ('A4','D5','🏭 出口商（客戶）總數', f'{len(df_exp):,}', '1F3864'),
    ('E4','H5','✅ 已研究客戶', f'{len(already):,}', '375623'),
    ('I4','L5','🆕 待研究客戶', f'{len(new_exp):,}', 'C55A11'),
    ('M4','P5','🏷️ 產業大類數', f'{df_exp["產業大類"].nunique()}', '7030A0'),
]
for s, e, lbl, val, col in kpis:
    ws1.merge_cells(f'{s}:{e}')
    c = ws1[s]
    c.value = f'{lbl}\n{val}'
    c.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=col)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
for r in [4,5]: ws1.row_dimensions[r].height = 48

kpis2 = [
    ('A6','D7','📋 總出貨票數', f'{len(master):,}', '2E75B6'),
    ('E6','H7','💰 總金額(USD)', f'${total_usd:,.0f}', '4472C4'),
    ('I6','L7','🌍 目的國數', f'{master["目的国"].nunique() if "目的国" in master.columns else "N/A"}', '70AD47'),
    ('M6','P7','📁 資料檔數', f'{master["_來源檔"].nunique()} 個', '5B9BD5'),
]
for s, e, lbl, val, col in kpis2:
    ws1.merge_cells(f'{s}:{e}')
    c = ws1[s]
    c.value = f'{lbl}\n{val}'
    c.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=col)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
for r in [6,7]: ws1.row_dimensions[r].height = 42

# 產業大類統計表
section_hdr(ws1, 9, 8, '🏷️ 產業大類分布（客戶數 / 已研究 / 待研究 / 出貨票數）')
for ci, h in enumerate(['產業大類', '客戶總數', '✅已研究', '🆕待研究', '研究率%', '總出貨票數', '總金額(USD)', '佔比%'], 1):
    hdr(ws1, 10, ci, h, bg='1F3864', size=10)
ws1.row_dimensions[10].height = 24

total_clients = len(df_exp)
total_tickets = df_exp['總出貨票數'].sum()
total_usd_all = df_exp['總金額_USD'].sum()
for ri, row in industry_counts.iterrows():
    r = 11 + ri
    cel(ws1, r, 1, row['產業大類'], bold=True)
    cel(ws1, r, 2, int(row['客戶數']), align='center', bold=True)
    cel(ws1, r, 3, int(row['已研究']), align='center', color='375623', bold=True)
    cel(ws1, r, 4, int(row['待研究']), align='center', color='C55A11')
    rate = row['已研究'] / row['客戶數'] if row['客戶數'] > 0 else 0
    cel(ws1, r, 5, rate, align='center', fmt='0%')
    cel(ws1, r, 6, int(row['總票數']), align='center')
    cel(ws1, r, 7, row['總金額'], align='right', fmt='"$"#,##0')
    share = row['總金額'] / total_usd_all if total_usd_all > 0 else 0
    cel(ws1, r, 8, share, align='center', fmt='0.0%')
    if r % 2 == 0:
        for c in range(1, 9):
            ws1.cell(r, c).fill = PatternFill('solid', start_color='DCE6F1')
    for c in range(1, 9):
        ws1.cell(r, c).border = thin_border()

# 合計行
total_r = 11 + len(industry_counts)
hdr(ws1, total_r, 1, '合計', bg='1F3864', size=10)
cel(ws1, total_r, 2, total_clients, align='center', bold=True)
cel(ws1, total_r, 3, len(already), align='center', color='375623', bold=True)
cel(ws1, total_r, 4, len(new_exp), align='center', color='C55A11', bold=True)
cel(ws1, total_r, 5, len(already)/total_clients if total_clients else 0, align='center', fmt='0%', bold=True)
cel(ws1, total_r, 6, int(total_tickets), align='center', bold=True)
cel(ws1, total_r, 7, total_usd_all, align='right', fmt='"$"#,##0', bold=True)
for c in range(1, 9):
    ws1.cell(total_r, c).border = thin_border()

# Top 20 出口商
top20_start_row = total_r + 3
section_hdr(ws1, top20_start_row, 16, '🏆 TOP 20 出口商（依出貨票數）', bg='2E5090')
top20_hdrs = ['排名', '研究狀態', '出口商名稱', '產業大類', '總出貨票數', '總金額(USD)', '目的國', '最後出貨日', '重要度']
for ci, h in enumerate(top20_hdrs, 1):
    hdr(ws1, top20_start_row+1, ci, h, bg='2E5090', size=10)
ws1.row_dimensions[top20_start_row+1].height = 24

top20 = df_exp.sort_values('總出貨票數', ascending=False).head(20).reset_index(drop=True)
for ri, row in top20.iterrows():
    r = top20_start_row + 2 + ri
    s_color = '375623' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    cel(ws1, r, 1, ri+1, align='center', bold=True)
    cel(ws1, r, 2, row['研究狀態'], align='center', bold=True, color=s_color)
    cel(ws1, r, 3, str(row['出口商'])[:55])
    cel(ws1, r, 4, str(row['產業大類']))
    cel(ws1, r, 5, int(row['總出貨票數']), align='center', bold=True)
    cel(ws1, r, 6, row['總金額_USD'], align='right', fmt='"$"#,##0')
    cel(ws1, r, 7, str(row['目的國清單'])[:30])
    d = row['最後出貨日']
    cel(ws1, r, 8, d.date() if pd.notna(d) else '', fmt='YYYY-MM-DD')
    cel(ws1, r, 9, str(row['重要度']), align='center')

stripe(ws1, top20_start_row+2, top20_start_row+21, 1, 9)

col_w(ws1, {1:6, 2:12, 3:55, 4:22, 5:10, 6:16, 7:28, 8:14, 9:16,
            10:2, 11:8, 12:8, 13:10, 14:16, 15:12, 16:10})

ws1.merge_cells('A{0}:P{0}'.format(top20_start_row+23))
note = ws1[f'A{top20_start_row+23}']
note.value = '📌 分頁：📊總覽 → 🏷️產業分類總表 → ✅已研究 → 🆕待研究 → 🏷️各產業明細 → 📋原始名單 → 📁檔案清單'
note.font = Font(name='Arial', size=9, color='7F7F7F', italic=True)

# ────────────────────────────────────────────────────────────────────────────
# Sheet 2: 🏷️ 產業分類總表（所有客戶）
# ────────────────────────────────────────────────────────────────────────────
print('[6/8] 建立產業分類總表...')
ws2 = wb.create_sheet('🏷️ 產業分類總表')
ws2.sheet_view.showGridLines = False
banner(ws2, f'A1:R1', f'🏷️ 出口商（客戶）產業分類總表   共 {len(df_exp):,} 家客戶（依產業大類排序）', bg='1F3864', size=14, height=32)

h2 = ['排名', '研究狀態', '產業大類', '產業描述', '出口商名稱（越南文）', '國際名稱',
      '公司國籍', '總出貨票數', '總金額(USD)', '目的國', '最後出貨日',
      '重要度', '代表人', '電話', '地區', '地址', '網站', '聯繫狀態']
for ci, h in enumerate(h2, 1):
    hdr(ws2, 2, ci, h, bg='1F3864', size=9)
ws2.row_dimensions[2].height = 26

cur_sector = None
row_num = 3
for ri, row in df_exp.iterrows():
    sector = row['產業大類']
    # 插入產業分組標題
    if sector != cur_sector:
        cur_sector = sector
        cnt = (df_exp['產業大類'] == sector).sum()
        already_cnt = ((df_exp['產業大類'] == sector) & (df_exp['研究狀態'] == '✅ 已研究')).sum()
        ws2.merge_cells(f'A{row_num}:R{row_num}')
        c = ws2[f'A{row_num}']
        c.value = f'  {sector}   ({cnt} 家客戶 | ✅ 已研究 {already_cnt} 家 | 🆕 待研究 {cnt-already_cnt} 家)'
        c.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
        c.fill = PatternFill('solid', start_color='2F5496')
        c.alignment = Alignment(horizontal='left', vertical='center')
        ws2.row_dimensions[row_num].height = 20
        row_num += 1

    s_color = '375623' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    rank = ri + 1
    cel(ws2, row_num, 1, rank, align='center', bold=True)
    cel(ws2, row_num, 2, row['研究狀態'], align='center', bold=True, color=s_color)
    cel(ws2, row_num, 3, str(row['產業大類']))
    cel(ws2, row_num, 4, str(row['產業描述'])[:60], size=9)
    cel(ws2, row_num, 5, str(row['出口商'])[:60])
    cel(ws2, row_num, 6, str(row.get('國際名稱', ''))[:40])
    cel(ws2, row_num, 7, str(row.get('公司國籍', '')), align='center')
    cel(ws2, row_num, 8, int(row['總出貨票數']), align='center', bold=True)
    cel(ws2, row_num, 9, row['總金額_USD'], align='right', fmt='"$"#,##0')
    cel(ws2, row_num, 10, str(row['目的國清單'])[:35])
    d = row['最後出貨日']
    cel(ws2, row_num, 11, d.date() if pd.notna(d) else '', fmt='YYYY-MM-DD')
    cel(ws2, row_num, 12, str(row['重要度']), align='center')
    cel(ws2, row_num, 13, str(row.get('代表人', ''))[:20])
    cel(ws2, row_num, 14, str(row.get('電話', ''))[:20])
    cel(ws2, row_num, 15, str(row.get('地區', ''))[:15])
    addr = str(row.get('地址', ''))
    cel(ws2, row_num, 16, addr[:40] if addr != 'nan' else '', size=8)
    cel(ws2, row_num, 17, str(row.get('網站', ''))[:30])
    cel(ws2, row_num, 18, str(row.get('聯繫狀態', '')), align='center')
    if row_num % 2 == 0:
        for c in range(1, 19):
            if ws2.cell(row_num, c).fill.start_color.rgb in ('00000000', 'FFFFFFFF', ''):
                ws2.cell(row_num, c).fill = PatternFill('solid', start_color='EBF3FB')
    for c in range(1, 19):
        ws2.cell(row_num, c).border = thin_border()
    row_num += 1

ws2.freeze_panes = 'E3'
ws2.auto_filter.ref = f'A2:R2'
col_w(ws2, {1:6, 2:12, 3:22, 4:55, 5:55, 6:38, 7:10, 8:10,
            9:16, 10:35, 11:14, 12:16, 13:20, 14:20, 15:15, 16:40, 17:30, 18:12})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 3: ✅ 已研究客戶
# ────────────────────────────────────────────────────────────────────────────
ws3 = wb.create_sheet('✅ 已研究客戶')
ws3.sheet_view.showGridLines = False
banner(ws3, f'A1:Q1', f'✅ 已研究出口商（客戶）完整資料   共 {len(already):,} 家', bg='375623', size=14, height=32)

h3 = ['排名', '產業大類', '產業描述', '出口商名稱', '國際名稱', '公司國籍',
      '總出貨票數', '總金額(USD)', '目的國', '最後出貨日', '重要度',
      '代表人', '聯繫人', '電話', '地區', '地址', '網站', '聯繫狀態']
for ci, h in enumerate(h3, 1):
    hdr(ws3, 2, ci, h, bg='375623', size=9)
ws3.row_dimensions[2].height = 26

sorted_already = already.sort_values('總出貨票數', ascending=False).reset_index(drop=True)
for ri, row in sorted_already.iterrows():
    r = 3 + ri
    cel(ws3, r, 1, ri+1, align='center', bold=True)
    cel(ws3, r, 2, str(row['產業大類']))
    cel(ws3, r, 3, str(row['產業描述'])[:60], size=9)
    cel(ws3, r, 4, str(row['出口商'])[:60])
    cel(ws3, r, 5, str(row.get('國際名稱', ''))[:40])
    cel(ws3, r, 6, str(row.get('公司國籍', '')), align='center')
    cel(ws3, r, 7, int(row['總出貨票數']), align='center', bold=True)
    cel(ws3, r, 8, row['總金額_USD'], align='right', fmt='"$"#,##0')
    cel(ws3, r, 9, str(row['目的國清單'])[:35])
    d = row['最後出貨日']
    cel(ws3, r, 10, d.date() if pd.notna(d) else '', fmt='YYYY-MM-DD')
    cel(ws3, r, 11, str(row['重要度']), align='center')
    cel(ws3, r, 12, str(row.get('代表人', ''))[:20])
    cel(ws3, r, 13, str(row.get('聯繫人', ''))[:20])
    cel(ws3, r, 14, str(row.get('電話', ''))[:20])
    cel(ws3, r, 15, str(row.get('地區', ''))[:15])
    addr = str(row.get('地址', ''))
    cel(ws3, r, 16, addr[:45] if addr != 'nan' else '', size=8)
    cel(ws3, r, 17, str(row.get('網站', ''))[:30])
    cel(ws3, r, 18, str(row.get('聯繫狀態', '')), align='center')

if len(sorted_already) > 0:
    stripe(ws3, 3, 2+len(sorted_already), 1, 18, alt='E2EFDA')
ws3.freeze_panes = 'D3'
ws3.auto_filter.ref = f'A2:R{2+len(sorted_already)}'

ws3.conditional_formatting.add(f'G3:G{2+len(sorted_already)}',
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='A9D18E',
                   end_type='max', end_color='375623'))

col_w(ws3, {1:6, 2:22, 3:55, 4:55, 5:38, 6:10, 7:10, 8:16, 9:35,
            10:14, 11:16, 12:20, 13:20, 14:20, 15:15, 16:45, 17:30, 18:12})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 4: 🆕 待研究客戶
# ────────────────────────────────────────────────────────────────────────────
ws4 = wb.create_sheet('🆕 待研究客戶')
ws4.sheet_view.showGridLines = False
banner(ws4, f'A1:M1', f'🆕 待研究出口商（客戶）名單   共 {len(new_exp):,} 家（依出貨票數排序）', bg='C55A11', size=14, height=32)

h4 = ['排名', '產業大類', '推測產業', '出口商名稱', '總出貨票數', '總金額(USD)',
      '目的國', '最後出貨日', '重要度', '主要HS碼', '目的國數', '聯繫人（待填）', '備註']
for ci, h in enumerate(h4, 1):
    hdr(ws4, 2, ci, h, bg='C55A11', size=9)
ws4.row_dimensions[2].height = 26

sorted_new = new_exp.sort_values('總出貨票數', ascending=False).reset_index(drop=True)
for ri, row in sorted_new.iterrows():
    r = 3 + ri
    cel(ws4, r, 1, ri+1, align='center', bold=True)
    cel(ws4, r, 2, str(row['產業大類']))
    cel(ws4, r, 3, str(row['產業描述'])[:50], size=9)
    cel(ws4, r, 4, str(row['出口商'])[:60])
    cel(ws4, r, 5, int(row['總出貨票數']), align='center', bold=True)
    cel(ws4, r, 6, row['總金額_USD'], align='right', fmt='"$"#,##0')
    cel(ws4, r, 7, str(row['目的國清單'])[:35])
    d = row['最後出貨日']
    cel(ws4, r, 8, d.date() if pd.notna(d) else '', fmt='YYYY-MM-DD')
    cel(ws4, r, 9, str(row['重要度']), align='center')
    cel(ws4, r, 10, str(row['主要HS碼'])[:12])
    cel(ws4, r, 11, int(row['目的國數']), align='center')

if len(sorted_new) > 0:
    stripe(ws4, 3, 2+len(sorted_new), 1, 13, alt='FCE4D6')
ws4.freeze_panes = 'D3'
ws4.auto_filter.ref = f'A2:M{2+len(sorted_new)}'

if len(sorted_new) > 0:
    ws4.conditional_formatting.add(f'E3:E{2+len(sorted_new)}',
        ColorScaleRule(start_type='min', start_color='FCE4D6',
                       mid_type='percentile', mid_value=50, mid_color='F4B183',
                       end_type='max', end_color='C55A11'))

col_w(ws4, {1:6, 2:22, 3:48, 4:55, 5:10, 6:16, 7:35, 8:14, 9:16, 10:14, 11:8, 12:20, 13:25})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 5: 🏷️ 各產業明細（按產業分頁）
# ────────────────────────────────────────────────────────────────────────────
ws5 = wb.create_sheet('🏷️ 各產業明細')
ws5.sheet_view.showGridLines = False
banner(ws5, 'A1:J1', '🏷️ 各產業出口商明細（每個產業列出前20家）', bg='7030A0', size=14, height=32)

SECTOR_COLORS = {
    '🐟 水產/海鮮': '1F4E79',
    '🌾 農產品': '375623',
    '🌿 澱粉/木薯': '375623',
    '☕ 咖啡/茶葉': '7B3F00',
    '💡 電子/電機': '4472C4',
    '📡 通訊設備': '4472C4',
    '⚙️ 機械設備': '404040',
    '🔧 鋼鐵/金屬': '5A5A5A',
    '🧴 塑膠/橡膠': '7030A0',
    '👕 紡織/服裝': 'C55A11',
    '👟 鞋類': 'C55A11',
    '🪑 家具/木材': '833C00',
    '🧪 化工/化學': '9B2D30',
    '💊 醫藥/醫療': 'E26B0A',
    '🍱 食品加工': 'E26B0A',
    '🚗 汽車零件': '404040',
    '🔬 光學/精密': '4472C4',
    '🏭 其他製造/貿易': '595959',
    '❓ 未分類': '808080',
}

cur_row = 3
for sector in df_exp['產業大類'].unique():
    sector_df = df_exp[df_exp['產業大類'] == sector].sort_values('總出貨票數', ascending=False).head(20)
    if len(sector_df) == 0:
        continue

    bg_color = SECTOR_COLORS.get(sector, '2F5496')
    ws5.merge_cells(f'A{cur_row}:J{cur_row}')
    sc = ws5[f'A{cur_row}']
    already_n = (sector_df['研究狀態'] == '✅ 已研究').sum()
    total_n = (df_exp['產業大類'] == sector).sum()
    sc.value = f'  {sector}   (共 {total_n} 家 | ✅已研究 {already_n} | 🆕待研究 {total_n-already_n})  — 顯示前20家'
    sc.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    sc.fill = PatternFill('solid', start_color=bg_color)
    sc.alignment = Alignment(horizontal='left', vertical='center')
    ws5.row_dimensions[cur_row].height = 22
    cur_row += 1

    for ci, h in enumerate(['排名', '研究狀態', '出口商名稱', '產業描述', '總出貨票數', '總金額(USD)', '目的國', '最後出貨日', '重要度', '聯繫狀態'], 1):
        hdr(ws5, cur_row, ci, h, bg=bg_color, size=9)
    cur_row += 1

    for subi, srow in sector_df.reset_index(drop=True).iterrows():
        s_color = '375623' if srow['研究狀態'] == '✅ 已研究' else 'C55A11'
        cel(ws5, cur_row, 1, subi+1, align='center')
        cel(ws5, cur_row, 2, srow['研究狀態'], align='center', bold=True, color=s_color)
        cel(ws5, cur_row, 3, str(srow['出口商'])[:55])
        cel(ws5, cur_row, 4, str(srow['產業描述'])[:50], size=8)
        cel(ws5, cur_row, 5, int(srow['總出貨票數']), align='center', bold=True)
        cel(ws5, cur_row, 6, srow['總金額_USD'], align='right', fmt='"$"#,##0')
        cel(ws5, cur_row, 7, str(srow['目的國清單'])[:30])
        d = srow['最後出貨日']
        cel(ws5, cur_row, 8, d.date() if pd.notna(d) else '', fmt='YYYY-MM-DD')
        cel(ws5, cur_row, 9, str(srow['重要度']), align='center')
        cel(ws5, cur_row, 10, str(srow.get('聯繫狀態', '')), align='center')
        if cur_row % 2 == 0:
            for c in range(1, 11):
                ws5.cell(cur_row, c).fill = PatternFill('solid', start_color='F2F2F2')
        for c in range(1, 11):
            ws5.cell(cur_row, c).border = thin_border()
        cur_row += 1
    cur_row += 2

col_w(ws5, {1:6, 2:12, 3:55, 4:50, 5:10, 6:16, 7:30, 8:14, 9:16, 10:12})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 6: 📋 原始研究名單
# ────────────────────────────────────────────────────────────────────────────
ws6 = wb.create_sheet('📋 原始研究名單')
ws6.sheet_view.showGridLines = False
banner(ws6, 'A1:O1', f'📋 原始已研究名單（來自完整表格）   共 {len(researched):,} 筆', bg='404040', size=13, height=28)

h6 = ['公司全名', '國際名稱', '公司國籍', '產業大類', '產業描述（完整）', '票數',
      '代表人', '聯繫人', '電話', '地區', '地址', '網站', '聯繫狀態']
for ci, h in enumerate(h6, 1):
    hdr(ws6, 2, ci, h, bg='404040', size=9)
ws6.row_dimensions[2].height = 22

res_list = sorted(researched.values(), key=lambda x: str(x.get('公司全名', '')))
for ri, info in enumerate(res_list):
    r = 3 + ri
    cel(ws6, r, 1, info['公司全名'][:60])
    cel(ws6, r, 2, info['國際名稱'][:45])
    cel(ws6, r, 3, info['公司國籍'], align='center')
    cel(ws6, r, 4, info['產業大類'])
    cel(ws6, r, 5, info['產業描述'][:80], size=8)
    cel(ws6, r, 6, str(info['票數']))
    cel(ws6, r, 7, info['代表人'][:20])
    cel(ws6, r, 8, info['聯繫人'][:20])
    cel(ws6, r, 9, info['電話'][:20])
    cel(ws6, r, 10, info['地區'][:15])
    addr = info['地址']
    cel(ws6, r, 11, addr[:45] if addr not in ('nan', '') else '', size=8)
    cel(ws6, r, 12, info['網站'][:30])
    cel(ws6, r, 13, info['聯繫狀態'], align='center')

if len(res_list) > 0:
    stripe(ws6, 3, 2+len(res_list), 1, 13)
ws6.auto_filter.ref = f'A2:M{2+len(res_list)}'
ws6.freeze_panes = 'B3'
col_w(ws6, {1:55, 2:40, 3:10, 4:22, 5:70, 6:8, 7:20, 8:20, 9:20, 10:15, 11:45, 12:30, 13:12})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 7: 📁 資料檔清單
# ────────────────────────────────────────────────────────────────────────────
ws7 = wb.create_sheet('📁 資料檔清單')
ws7.sheet_view.showGridLines = False
banner(ws7, 'A1:E1', '📁 整合資料檔清單', bg='404040', size=13, height=28)
for ci, h in enumerate(['檔案路徑', '狀態', '筆數', '推測產業'], 1):
    hdr(ws7, 2, ci, h, bg='404040', size=10)
ws7.row_dimensions[2].height = 22

for ri, log in enumerate(load_log):
    r = 3 + ri
    cel(ws7, r, 1, log['檔案'][:70], size=8)
    s = log['狀態']
    s_color = '375623' if '✅' in s else ('C55A11' if '❌' in s else '7F7F7F')
    cel(ws7, r, 2, s, color=s_color)
    cel(ws7, r, 3, int(log['筆數']) if log['筆數'] else 0, align='right', fmt='#,##0')
    cel(ws7, r, 4, log['產業'])
    if r % 2 == 0:
        for c in range(1, 5):
            ws7.cell(r, c).fill = PatternFill('solid', start_color='F2F2F2')
    for c in range(1, 5):
        ws7.cell(r, c).border = thin_border()

col_w(ws7, {1:65, 2:18, 3:10, 4:28})

# ══════════════════════════════════════════════════════════════════════════════
# 儲存
# ══════════════════════════════════════════════════════════════════════════════
out_name = f'Kodai客戶產業分類總表_{pd.Timestamp.now().strftime("%Y%m%d")}.xlsx'
out_path = os.path.join(OUT_DIR, out_name)
print(f'[7/8] 儲存: {out_path}')
wb.save(out_path)
print(f'[8/8] 完成！')

print(f"""
╔════════════════════════════════════════════════════════╗
║  ✅ Kodai客戶產業分類總表 建立完成！
╠════════════════════════════════════════════════════════╣
║  輸出: {out_name}
║
║  📊 統計摘要
║  ──────────────────────────────────────────────────
║  出口商（客戶）總數: {len(df_exp):,} 家
║    ✅ 已研究: {len(already):,} 家
║    🆕 待研究: {len(new_exp):,} 家
║  產業大類: {df_exp['產業大類'].nunique()} 種
║
║  各產業分布:""")
for _, row in industry_counts.iterrows():
    print(f'║    {str(row["產業大類"]):<22} {int(row["客戶數"]):>5} 家  (已研究 {int(row["已研究"]):>3} / 待研究 {int(row["待研究"]):>3})')
print('╚════════════════════════════════════════════════════════╝')
