"""
海關資料總表 — 整合所有資料檔，建立進口商（客戶）總表
用法: python consolidate_all.py
輸出: 海關客戶總表_YYYYMMDD.xlsx
"""
import sys, io, os, re
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import warnings
warnings.filterwarnings('ignore')

# ══════════════════════════════════════════════════════════════════════════════
# 設定：所有要整合的海關資料檔
# ══════════════════════════════════════════════════════════════════════════════
DL = r'C:\Users\kun83\Downloads'
DESK = r'C:\Users\kun83\Desktop\EXCEL分析'

# (檔案路徑, 產品分類, 方向: VN出口=EXP / VN進口=IMP)
CUSTOMS_FILES = [
    # ── 木薯澱粉 ──────────────────────────────────────────────────────────────
    (f'{DL}/Tapioca-2026-20FEB-MAR.xls',                    '木薯澱粉(Tapioca)',  'EXP'),
    # ── 冷凍水產 ──────────────────────────────────────────────────────────────
    (f'{DL}/HS03 Frozen 26FEB export  1.xls',               '冷凍水產',           'EXP'),
    (f'{DL}/USA-20Frozen-2026FEB-MAR.xls',                  '冷凍水產(美國)',      'EXP'),
    (f'{DL}/Portugal-20Data-2025Mar-26FEB.xls',             '冷凍(葡萄牙)',       'EXP'),
    (f'{DL}/Spain-20Frozen-2025Jul-26FEB.xls',              '冷凍(西班牙)',       'EXP'),
    (f'{DL}/Frozen Italy 25 Nov-26Jan.xls',                 '冷凍(義大利)',       'EXP'),
    (f'{DL}/Frozen Japan 26Jan .xls',                       '冷凍(日本)',         'EXP'),
    (f'{DL}/Frozen Seafood Export Data DEC 2025.xls',       '冷凍水產(DEC)',      'SKIP'),  # 摘要格式
    (f'{DL}/Surimi Export Data SEP-NOV 2025.xls',           '魚漿Surimi',        'SKIP'),  # 摘要格式
    # ── 台灣相關 ──────────────────────────────────────────────────────────────
    (f'{DL}/Taiwan Exp Data 26FEB 2.xls',                   '台灣出口',           'EXP'),
    (f'{DL}/Taiwan Export Data 2025 AUG.xls',               '台灣出口(AUG)',      'EXP'),
    (f'{DL}/FEB Taiwan-VN import data.xls',                 '台灣→越南進口',      'IMP'),
    (f'{DL}/FEB Taiwan-VN import data (1).xls',             '台灣→越南進口2',     'SKIP'),  # 摘要格式
    # ── 農產品 ────────────────────────────────────────────────────────────────
    (f'{DL}/Banana Exp Data 26 Jan.xls',                    '香蕉',               'EXP'),
    (f'{DL}/Durian Cargo Jan 26.xls',                       '榴蓮',               'EXP'),
    (f'{DL}/Fruit Cargo Export Data in Nov 2025 Kun Sort.xls', '水果',            'EXP'),
    # ── 其他 ─────────────────────────────────────────────────────────────────
    (f'{DL}/Fish Meal Export Data May-Nov 2025.xls',        '魚粉',               'EXP'),
    (f'{DL}/KUANG TAI JUN-AUG DATA EXP.xls',               '廣泰(鋼材)',         'EXP'),
    (f'{DL}/普惠醫工 Export Data 9-11月2025年 .xls',        '普惠醫工',           'EXP'),
]

# 已研究過的公司名單（用來標記）
RESEARCHED_FILES = [
    # 公司資訊整理
    (f'{DL}/公司資訊_前110間 整理.xlsx', '公司名稱'),
    # 章魚魷魚工具 已研究名單
    (f'{DESK}/海關資料分析工具_章魚魷魚Oct2025.xlsx', '出口商名稱'),
]

# ══════════════════════════════════════════════════════════════════════════════
# 讀取已研究名單
# ══════════════════════════════════════════════════════════════════════════════
print('[1/8] 讀取已研究名單...')
researched_names = set()
for fpath, col_name in RESEARCHED_FILES:
    if not os.path.exists(fpath):
        print(f'   ⚠ 找不到: {os.path.basename(fpath)}')
        continue
    try:
        sheets = pd.ExcelFile(fpath).sheet_names
        # 找含 col_name 的 sheet
        for sname in sheets:
            try:
                df_r = pd.read_excel(fpath, sheet_name=sname, header=0)
                if col_name in df_r.columns:
                    names = df_r[col_name].dropna().astype(str).str.strip()
                    researched_names.update(names)
                    print(f'   ✅ {os.path.basename(fpath)} [{sname}] → {len(names)} 筆')
                    break
                elif len(sheets) == 1:
                    # 單sheet但欄位不對，試第一個非空欄
                    for c in df_r.columns:
                        if df_r[c].dtype == object:
                            names = df_r[c].dropna().astype(str).str.strip()
                            researched_names.update(names)
                            print(f'   ✅ {os.path.basename(fpath)} [col:{c}] → {len(names)} 筆')
                            break
                    break
            except Exception:
                continue
    except Exception as e:
        print(f'   ❌ {os.path.basename(fpath)}: {e}')

print(f'   → 已研究名單合計: {len(researched_names)} 筆')

# ══════════════════════════════════════════════════════════════════════════════
# 讀取所有海關資料並合併
# ══════════════════════════════════════════════════════════════════════════════
print('[2/8] 讀取海關資料...')
all_frames = []
load_log = []

for fpath, product, direction in CUSTOMS_FILES:
    fname = os.path.basename(fpath)
    if direction == 'SKIP':
        print(f'   ⏭ {fname} (摘要格式，略過)')
        load_log.append({'檔案': fname, '產品': product, '狀態': '略過(摘要格式)', '筆數': 0})
        continue
    if not os.path.exists(fpath):
        print(f'   ⚠ 找不到: {fname}')
        load_log.append({'檔案': fname, '產品': product, '狀態': '找不到檔案', '筆數': 0})
        continue
    try:
        # 找表頭行
        raw = pd.read_excel(fpath, sheet_name=0, header=None, nrows=10)
        hrow = None
        for i in range(10):
            row_str = ' '.join([str(v) for v in raw.iloc[i] if pd.notna(v)])
            if '日期' in row_str or '申报' in row_str:
                hrow = i
                break
        if hrow is None:
            print(f'   ❌ {fname}: 找不到表頭')
            load_log.append({'檔案': fname, '產品': product, '狀態': '表頭格式不符', '筆數': 0})
            continue

        df = pd.read_excel(fpath, sheet_name=0, header=hrow)
        df.columns = [str(c).strip() for c in df.columns]

        # 統一欄位名稱
        col_map = {}
        for c in df.columns:
            cl = c.lower()
            if '日期' in c: col_map[c] = '日期'
            elif '申报号' in c or '申報號' in c: col_map[c] = '申报号'
            elif '进口商' in c and '地址' not in c and '英文' not in c and '越南' not in c: col_map[c] = '进口商'
            elif '进口商（越南语' in c: col_map[c] = '进口商'  # IMP格式
            elif '进口商英文' in c: col_map[c] = '进口商英文'
            elif '进口商地址' in c or '进口商地址越语' in c: col_map[c] = '进口商地址'
            elif '目的国' in c or '目的國' in c: col_map[c] = '目的国'
            elif '出口商' in c and '英文' not in c and 'ID' not in c and '地址' not in c: col_map[c] = '出口商'
            elif '出口商英文' in c: col_map[c] = '出口商英文'
            elif '出口商ID' in c or '税务代码' in c or '出口国' in c: pass
            elif 'HS编码' in c or 'HS碼' in c: col_map[c] = 'HS编码'
            elif '发票金额' in c or '金額' in c: col_map[c] = '发票金额（美元）'
            elif '数量' in c and '单位' not in c: col_map[c] = '数量'
            elif '单价' in c or '單價' in c: col_map[c] = '单价'
            elif '贸易方式' in c or '貿易方式' in c: col_map[c] = '贸易方式'
        df = df.rename(columns=col_map)

        # 確保必要欄位存在
        for need in ['进口商', '日期', '发票金额（美元）']:
            if need not in df.columns:
                df[need] = None

        df['_產品'] = product
        df['_方向'] = direction
        df['_來源檔'] = fname

        # 清理
        df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
        df['发票金额（美元）'] = pd.to_numeric(df.get('发票金额（美元）'), errors='coerce').fillna(0)
        df['数量'] = pd.to_numeric(df.get('数量'), errors='coerce').fillna(0) if '数量' in df.columns else 0
        df['单价'] = pd.to_numeric(df.get('单价'), errors='coerce').fillna(0) if '单价' in df.columns else 0
        if 'HS编码' in df.columns:
            df['HS编码'] = df['HS编码'].astype(str).str.strip()
        else:
            df['HS编码'] = ''
        df['进口商'] = df['进口商'].astype(str).str.strip()
        df = df[df['进口商'].notna() & (df['进口商'] != 'nan') & (df['进口商'] != '')].copy()

        all_frames.append(df)
        rows = len(df)
        print(f'   ✅ {fname} [{direction}] → {rows:,} 筆')
        load_log.append({'檔案': fname, '產品': product, '方向': direction, '狀態': '✅ 載入成功', '筆數': rows})

    except Exception as e:
        print(f'   ❌ {fname}: {e}')
        load_log.append({'檔案': fname, '產品': product, '狀態': f'❌ 錯誤: {str(e)[:50]}', '筆數': 0})

print(f'\n[3/8] 合併資料...')
master = pd.concat(all_frames, ignore_index=True, sort=False)
print(f'   合計: {len(master):,} 筆原始資料')
print(f'   涵蓋 {master["_來源檔"].nunique()} 個檔案')

# ══════════════════════════════════════════════════════════════════════════════
# 建立進口商（客戶）總表
# ══════════════════════════════════════════════════════════════════════════════
print('[4/8] 分析進口商（客戶）...')

# 每個進口商的彙總
cust = master.groupby('进口商').agg(
    交易筆數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    涉及產品類別=('_產品', lambda x: ' | '.join(sorted(set(x.dropna())))),
    產品類別數=('_產品', 'nunique'),
    目的國清單=('目的国', lambda x: ' | '.join(sorted(set(v for v in x.dropna() if v != 'nan')))),
    目的國數=('目的国', 'nunique'),
    主要HS碼=('HS编码', lambda x: x.value_counts().index[0] if len(x) > 0 and x.value_counts().index[0] != 'nan' else ''),
    最早交易日=('日期', 'min'),
    最後交易日=('日期', 'max'),
    主要貿易方式=('贸易方式', lambda x: x.value_counts().index[0] if '贸易方式' in master.columns and len(x) > 0 else ''),
    出口商清單=('出口商', lambda x: ' | '.join(sorted(set(v for v in x.dropna() if v != 'nan'))[:5])),
    進口商地址=('进口商地址', 'first'),
    資料方向=('_方向', 'first'),
).reset_index()

# 重要度分級
cust['重要度'] = pd.cut(
    cust['交易筆數'],
    bins=[0, 5, 15, 30, 60, 99999],
    labels=['⭐ 低', '⭐⭐ 中低', '⭐⭐⭐ 中', '⭐⭐⭐⭐ 高', '⭐⭐⭐⭐⭐ 極高']
)

# 標記已研究
def check_researched(name):
    name = str(name).strip()
    if name in researched_names:
        return '✅ 已研究'
    # 部分匹配（去除常見前綴）
    for r in researched_names:
        if len(name) > 10 and len(r) > 10:
            if name[:20] == r[:20]:
                return '✅ 已研究'
    return '🆕 待追蹤'

cust['研究狀態'] = cust['进口商'].apply(check_researched)
cust = cust.sort_values('交易筆數', ascending=False).reset_index(drop=True)

already = cust[cust['研究狀態'] == '✅ 已研究']
new_cust = cust[cust['研究狀態'] == '🆕 待追蹤']

print(f'   進口商總數: {len(cust):,} 家')
print(f'   已研究: {len(already):,} 家')
print(f'   待追蹤: {len(new_cust):,} 家')

# ══════════════════════════════════════════════════════════════════════════════
# 樣式輔助函數
# ══════════════════════════════════════════════════════════════════════════════
def hdr(ws, row, col, val, bg='1F4E79', fg='FFFFFF', bold=True, size=10, align='center'):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def cell(ws, row, col, val, bold=False, align='left', num_fmt=None, color='000000', size=10):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=color, size=size)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False)
    if num_fmt:
        c.number_format = num_fmt
    return c

def thin():
    s = Side(style='thin', color='D0D0D0')
    return Border(left=s, right=s, top=s, bottom=s)

def table_style(ws, r1, r2, c1, c2, alt='EBF3FB'):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cc = ws.cell(row=r, column=c)
            if r % 2 == 0:
                if not (cc.fill and cc.fill.fgColor and cc.fill.fgColor.rgb not in ('00000000', 'FFFFFFFF', '')):
                    cc.fill = PatternFill('solid', start_color=alt)
            cc.border = thin()

def col_w(ws, widths):
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def banner(ws, merge, text, bg='1F4E79', size=14, height=36):
    ws.merge_cells(merge)
    start = merge.split(':')[0]
    row_num = int(''.join(filter(str.isdigit, start)))
    c = ws[start]
    c.value = text
    c.font = Font(name='Arial', bold=True, size=size, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row_num].height = height

def section(ws, row, cols, text, color='1F4E79'):
    ws.merge_cells(f'A{row}:{get_column_letter(cols)}{row}')
    c = ws[f'A{row}']
    c.value = text
    c.font = Font(name='Arial', bold=True, size=12, color=color)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22

# ══════════════════════════════════════════════════════════════════════════════
# 建立工作簿
# ══════════════════════════════════════════════════════════════════════════════
print('[5/8] 建立 Excel 工作簿...')
wb = openpyxl.Workbook()
today_str = pd.Timestamp.now().strftime('%Y-%m-%d')
total_usd = master['发票金额（美元）'].sum()
date_min = master['日期'].min().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'
date_max = master['日期'].max().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'

# ============================================================
# Sheet 1: 📊 總覽儀表板
# ============================================================
ws1 = wb.active
ws1.title = '📊 總覽儀表板'
ws1.sheet_view.showGridLines = False

banner(ws1, 'A1:O1', '🌐 海關資料客戶總表 — 全部資料整合儀表板', bg='1F3864', size=18, height=46)
banner(ws1, 'A2:O2',
       f'整合 {len([x for x in load_log if x.get("狀態","").startswith("✅")])} 個資料檔   |   資料期間: {date_min} ~ {date_max}   |   製表日期: {today_str}',
       bg='2E5090', size=10, height=20)

# KPI cards
kpis = [
    ('A4','C5','📋 總交易筆數', f'{len(master):,}', '2E75B6'),
    ('D4','F5','🏪 客戶（進口商）數', f'{len(cust):,}', '375623'),
    ('G4','I5','✅ 已研究客戶', f'{len(already):,}', '1F7A4D'),
    ('J4','L5','🆕 待追蹤客戶', f'{len(new_cust):,}', 'C55A11'),
    ('M4','O5','💰 總金額(USD)', f'${total_usd:,.0f}', '4472C4'),
]
for start, end, label, val, color in kpis:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val}'
    c.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
for r in [4, 5]:
    ws1.row_dimensions[r].height = 46

kpis2 = [
    ('A6','C7','🌍 目的國數', f'{master["目的国"].nunique() if "目的国" in master.columns else "N/A"}', '7030A0'),
    ('D6','F7','🏭 出口商（越南廠）數', f'{master["出口商"].nunique() if "出口商" in master.columns else "N/A"}', '404040'),
    ('G6','I7','📦 資料檔案數', f'{master["_來源檔"].nunique()} 個', '5B9BD5'),
    ('J6','L7','📅 最新資料日期', date_max, '70AD47'),
    ('M6','O7','⭐⭐⭐⭐⭐ 極高重要度客戶', f'{(cust["重要度"]=="⭐⭐⭐⭐⭐ 極高").sum()} 家', 'FF0000' if (cust["重要度"]=="⭐⭐⭐⭐⭐ 極高").sum() > 0 else '404040'),
]
for start, end, label, val, color in kpis2:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val}'
    c.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
for r in [6, 7]:
    ws1.row_dimensions[r].height = 42

# Top 20 客戶
section(ws1, 9, 10, '🏆 TOP 20 客戶（進口商）— 依交易筆數排序')
t20_h = ['排名', '研究狀態', '客戶名稱（進口商）', '涉及產品', '目的國', '交易筆數', '總金額(USD)', '最後交易日', '重要度', '資料方向']
for ci, h in enumerate(t20_h, 1):
    hdr(ws1, 10, ci, h, bg='2E5090', size=10)
ws1.row_dimensions[10].height = 24

for ri, row in cust.head(20).iterrows():
    r = 11 + ri
    s_color = '1F7A4D' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    cell(ws1, r, 1, ri+1, align='center', bold=True)
    cell(ws1, r, 2, row['研究狀態'], align='center', bold=True, color=s_color)
    cell(ws1, r, 3, str(row['进口商'])[:55])
    cell(ws1, r, 4, str(row['涉及產品類別'])[:35])
    cell(ws1, r, 5, str(row['目的國清單'])[:25])
    cell(ws1, r, 6, int(row['交易筆數']), align='center', bold=True)
    cell(ws1, r, 7, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    d = row['最後交易日']
    cell(ws1, r, 8, d.date() if pd.notna(d) else '', num_fmt='YYYY-MM-DD')
    cell(ws1, r, 9, str(row['重要度']), align='center')
    cell(ws1, r, 10, '越南出口' if row['資料方向']=='EXP' else '越南進口', align='center')

table_style(ws1, 11, 30, 1, 10)

# 產品類別統計（右側）
prod_stat = master.groupby('_產品').agg(
    交易筆數=('申报号', 'count'),
    客戶數=('进口商', 'nunique'),
    總金額=('发票金额（美元）', 'sum'),
).sort_values('交易筆數', ascending=False).reset_index()

ws1.merge_cells('L9:O9')
c_s = ws1['L9']
c_s.value = '📦 各產品類別統計'
c_s.font = Font(name='Arial', bold=True, size=12, color='7030A0')
c_s.alignment = Alignment(horizontal='left', vertical='center')

for ci, h in enumerate(['產品類別', '交易筆數', '客戶數', '總金額(USD)'], 12):
    hdr(ws1, 10, ci, h, bg='7030A0', size=10)

for ri, row in prod_stat.iterrows():
    r = 11 + ri
    cell(ws1, r, 12, str(row['_產品']))
    cell(ws1, r, 13, int(row['交易筆數']), align='center')
    cell(ws1, r, 14, int(row['客戶數']), align='center')
    cell(ws1, r, 15, row['總金額'], align='right', num_fmt='"$"#,##0')

table_style(ws1, 11, 10+len(prod_stat), 12, 15, alt='F3E6FF')

col_w(ws1, {1:6, 2:12, 3:48, 4:32, 5:22, 6:10, 7:16, 8:14, 9:16, 10:10,
            11:2, 12:22, 13:10, 14:8, 15:16})

ws1.merge_cells('A33:O33')
note = ws1['A33']
note.value = '📌 分頁說明：📊總覽 → 🏪客戶總表(所有) → ✅已研究 → 🆕待追蹤 → 📦產品分析 → 📁整合原始資料 → 📋資料檔清單'
note.font = Font(name='Arial', size=9, color='7F7F7F', italic=True)
note.alignment = Alignment(horizontal='left')

# ============================================================
# Sheet 2: 🏪 客戶總表（全部）
# ============================================================
print('[6/8] 建立客戶總表...')
ws2 = wb.create_sheet('🏪 客戶總表(全部)')
ws2.sheet_view.showGridLines = False
banner(ws2, f'A1:R1', f'🏪 進口商（客戶）完整總表   共 {len(cust):,} 家客戶（整合 {master["_來源檔"].nunique()} 個資料檔）', bg='1F3864', size=14, height=32)

h2 = ['排名', '研究狀態', '重要度', '客戶名稱（進口商）',
      '涉及產品類別', '產品類別數', '目的國', '目的國數',
      '交易筆數', '總金額(USD)',
      '最早交易日', '最後交易日',
      '主要HS碼', '主要貿易方式', '資料方向',
      '出口商清單(越南廠)', '進口商地址', '備註']
for ci, h in enumerate(h2, 1):
    hdr(ws2, 2, ci, h, bg='1F3864', size=9)
ws2.row_dimensions[2].height = 26

for ri, row in cust.iterrows():
    r = 3 + ri
    s_color = '1F7A4D' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    cell(ws2, r, 1, ri+1, align='center', bold=True)
    cell(ws2, r, 2, row['研究狀態'], align='center', bold=True, color=s_color)
    cell(ws2, r, 3, str(row['重要度']), align='center')
    cell(ws2, r, 4, str(row['进口商'])[:65])
    cell(ws2, r, 5, str(row['涉及產品類別'])[:60])
    cell(ws2, r, 6, int(row['產品類別數']), align='center')
    cell(ws2, r, 7, str(row['目的國清單'])[:40])
    cell(ws2, r, 8, int(row['目的國數']), align='center')
    cell(ws2, r, 9, int(row['交易筆數']), align='center', bold=True)
    cell(ws2, r, 10, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    d1 = row['最早交易日']
    d2 = row['最後交易日']
    cell(ws2, r, 11, d1.date() if pd.notna(d1) else '', num_fmt='YYYY-MM-DD')
    cell(ws2, r, 12, d2.date() if pd.notna(d2) else '', num_fmt='YYYY-MM-DD')
    cell(ws2, r, 13, str(row['主要HS碼'])[:15])
    cell(ws2, r, 14, str(row['主要貿易方式']))
    cell(ws2, r, 15, '越南出口' if row['資料方向']=='EXP' else '越南進口', align='center')
    cell(ws2, r, 16, str(row['出口商清單'])[:60])
    addr = str(row.get('進口商地址', ''))
    cell(ws2, r, 17, addr[:55] if addr != 'nan' else '', size=9)

table_style(ws2, 3, 2+len(cust), 1, 18)
ws2.freeze_panes = 'D3'
ws2.auto_filter.ref = f'A2:R{2+len(cust)}'

ws2.conditional_formatting.add(f'I3:I{2+len(cust)}',
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='BDD7EE',
                   end_type='max', end_color='1F3864'))

col_w(ws2, {1:6, 2:12, 3:16, 4:58, 5:50, 6:8, 7:38, 8:8,
            9:10, 10:16, 11:14, 12:14, 13:14, 14:12, 15:10,
            16:55, 17:50, 18:25})

# ============================================================
# Sheet 3: ✅ 已研究
# ============================================================
ws3 = wb.create_sheet('✅ 已研究客戶')
ws3.sheet_view.showGridLines = False
banner(ws3, f'A1:N1', f'✅ 已研究客戶名單   共 {len(already):,} 家', bg='375623', size=14, height=32)

h3 = ['排名', '重要度', '客戶名稱（進口商）', '涉及產品類別', '目的國',
      '交易筆數', '總金額(USD)', '最後交易日',
      '主要HS碼', '資料方向', '出口商清單', '進口商地址', '聯繫人', '備註']
for ci, h in enumerate(h3, 1):
    hdr(ws3, 2, ci, h, bg='375623', size=9)
ws3.row_dimensions[2].height = 26

for ri, row in already.sort_values('交易筆數', ascending=False).reset_index(drop=True).iterrows():
    r = 3 + ri
    cell(ws3, r, 1, ri+1, align='center', bold=True)
    cell(ws3, r, 2, str(row['重要度']), align='center')
    cell(ws3, r, 3, str(row['进口商'])[:65])
    cell(ws3, r, 4, str(row['涉及產品類別'])[:55])
    cell(ws3, r, 5, str(row['目的國清單'])[:35])
    cell(ws3, r, 6, int(row['交易筆數']), align='center', bold=True)
    cell(ws3, r, 7, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    d2 = row['最後交易日']
    cell(ws3, r, 8, d2.date() if pd.notna(d2) else '', num_fmt='YYYY-MM-DD')
    cell(ws3, r, 9, str(row['主要HS碼'])[:15])
    cell(ws3, r, 10, '越南出口' if row['資料方向']=='EXP' else '越南進口', align='center')
    cell(ws3, r, 11, str(row['出口商清單'])[:55])
    addr = str(row.get('進口商地址', ''))
    cell(ws3, r, 12, addr[:50] if addr != 'nan' else '', size=9)

if len(already) > 0:
    table_style(ws3, 3, 2+len(already), 1, 14, alt='E2EFDA')
ws3.freeze_panes = 'C3'
ws3.auto_filter.ref = f'A2:N{2+len(already)}'
col_w(ws3, {1:6, 2:16, 3:58, 4:50, 5:35, 6:10, 7:16, 8:14, 9:14, 10:10, 11:55, 12:50, 13:20, 14:25})

# ============================================================
# Sheet 4: 🆕 待追蹤
# ============================================================
ws4 = wb.create_sheet('🆕 待追蹤客戶')
ws4.sheet_view.showGridLines = False
banner(ws4, f'A1:N1', f'🆕 待追蹤客戶名單   共 {len(new_cust):,} 家 — 依重要度排序', bg='C55A11', size=14, height=32)

h4 = ['排名', '重要度', '客戶名稱（進口商）', '涉及產品類別', '目的國',
      '交易筆數', '總金額(USD)', '最後交易日',
      '主要HS碼', '資料方向', '進口商地址', '聯繫人', '電話/郵件', '備註/進度']
for ci, h in enumerate(h4, 1):
    hdr(ws4, 2, ci, h, bg='C55A11', size=9)
ws4.row_dimensions[2].height = 26

for ri, row in new_cust.sort_values('交易筆數', ascending=False).reset_index(drop=True).iterrows():
    r = 3 + ri
    cell(ws4, r, 1, ri+1, align='center', bold=True)
    cell(ws4, r, 2, str(row['重要度']), align='center')
    cell(ws4, r, 3, str(row['进口商'])[:65])
    cell(ws4, r, 4, str(row['涉及產品類別'])[:55])
    cell(ws4, r, 5, str(row['目的國清單'])[:35])
    cell(ws4, r, 6, int(row['交易筆數']), align='center', bold=True)
    cell(ws4, r, 7, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    d2 = row['最後交易日']
    cell(ws4, r, 8, d2.date() if pd.notna(d2) else '', num_fmt='YYYY-MM-DD')
    cell(ws4, r, 9, str(row['主要HS碼'])[:15])
    cell(ws4, r, 10, '越南出口' if row['資料方向']=='EXP' else '越南進口', align='center')
    addr = str(row.get('進口商地址', ''))
    cell(ws4, r, 11, addr[:50] if addr != 'nan' else '', size=9)

if len(new_cust) > 0:
    table_style(ws4, 3, 2+len(new_cust), 1, 14, alt='FCE4D6')
ws4.freeze_panes = 'C3'
ws4.auto_filter.ref = f'A2:N{2+len(new_cust)}'

if len(new_cust) > 0:
    ws4.conditional_formatting.add(f'F3:F{2+len(new_cust)}',
        ColorScaleRule(start_type='min', start_color='FCE4D6',
                       mid_type='percentile', mid_value=50, mid_color='F4B183',
                       end_type='max', end_color='C55A11'))

col_w(ws4, {1:6, 2:16, 3:58, 4:50, 5:35, 6:10, 7:16, 8:14, 9:14, 10:10, 11:50, 12:20, 13:24, 14:28})

# ============================================================
# Sheet 5: 📦 產品分析
# ============================================================
ws5 = wb.create_sheet('📦 產品分析')
ws5.sheet_view.showGridLines = False
banner(ws5, 'A1:H1', '📦 各產品類別客戶分布分析', bg='7030A0', size=14, height=32)

cur_row = 3
for prod_name, prod_df in master.groupby('_產品'):
    prod_df = prod_df.copy()
    prod_df['进口商'] = prod_df['进口商'].astype(str).str.strip()
    prod_df = prod_df[prod_df['进口商'] != 'nan']

    imp_stat = prod_df.groupby('进口商').agg(
        交易筆數=('申报号', 'count'),
        總金額_USD=('发票金额（美元）', 'sum'),
        目的國=('目的国', lambda x: ' | '.join(sorted(set(v for v in x.dropna() if v != 'nan')))),
        最後交易日=('日期', 'max'),
    ).sort_values('交易筆數', ascending=False).reset_index()

    ws5.merge_cells(f'A{cur_row}:H{cur_row}')
    sc = ws5[f'A{cur_row}']
    sc.value = f'📦 {prod_name}   —   {len(imp_stat):,} 家客戶 | {len(prod_df):,} 筆交易 | ${prod_df["发票金额（美元）"].sum():,.0f}'
    sc.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    sc.fill = PatternFill('solid', start_color='7030A0')
    sc.alignment = Alignment(horizontal='left', vertical='center')
    ws5.row_dimensions[cur_row].height = 22
    cur_row += 1

    for ci, h in enumerate(['排名', '進口商名稱', '目的國', '交易筆數', '總金額(USD)', '最後交易日', '研究狀態'], 1):
        hdr(ws5, cur_row, ci, h, bg='9B59B6', size=9)
    cur_row += 1

    for ri, row in imp_stat.head(20).iterrows():
        status = '✅' if str(row['进口商']) in researched_names else '🆕'
        cell(ws5, cur_row, 1, ri+1, align='center')
        cell(ws5, cur_row, 2, str(row['进口商'])[:55])
        cell(ws5, cur_row, 3, str(row['目的國'])[:30])
        cell(ws5, cur_row, 4, int(row['交易筆數']), align='center', bold=True)
        cell(ws5, cur_row, 5, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
        d = row['最後交易日']
        cell(ws5, cur_row, 6, d.date() if pd.notna(d) else '', num_fmt='YYYY-MM-DD')
        cell(ws5, cur_row, 7, status, align='center')
        if cur_row % 2 == 0:
            for c in range(1, 8):
                ws5.cell(cur_row, c).fill = PatternFill('solid', start_color='F3E6FF')
        cur_row += 1
    cur_row += 2

col_w(ws5, {1:6, 2:55, 3:30, 4:10, 5:16, 6:14, 7:8})

# ============================================================
# Sheet 6: 📁 整合原始資料（摘要）
# ============================================================
print('[7/8] 寫入整合資料...')
ws6 = wb.create_sheet('📁 整合原始資料')
ws6.sheet_view.showGridLines = False
banner(ws6, 'A1:R1', f'📁 所有海關原始資料整合   共 {len(master):,} 筆', bg='404040', size=13, height=28)

rh = ['來源檔', '產品', '日期', '申报号', '進口商', '目的國',
      '出口商', 'HS編碼', '數量', '金額(USD)', '單價', '貿易方式', '進口商地址']
for ci, h in enumerate(rh, 1):
    hdr(ws6, 2, ci, h, bg='404040', size=9)
ws6.row_dimensions[2].height = 20

# 只寫前10000筆避免太大
write_df = master.reset_index(drop=True)
if len(write_df) > 10000:
    print(f'   (原始資料 {len(write_df):,} 筆，只寫入前 10,000 筆到此分頁)')
    write_df = write_df.head(10000)

for ri, row in write_df.iterrows():
    r = 3 + ri
    cell(ws6, r, 1, str(row['_來源檔'])[:30], size=8)
    cell(ws6, r, 2, str(row['_產品']), size=8)
    d = row['日期']
    cell(ws6, r, 3, d.date() if pd.notna(d) else '', num_fmt='YYYY-MM-DD', size=8)
    cell(ws6, r, 4, str(row.get('申报号', '')), size=8)
    cell(ws6, r, 5, str(row['进口商'])[:50], size=8)
    targ = str(row.get('目的国', ''))
    cell(ws6, r, 6, targ if targ != 'nan' else '', size=8)
    exp = str(row.get('出口商', ''))
    cell(ws6, r, 7, exp[:40] if exp != 'nan' else '', size=8)
    hs = str(row.get('HS编码', ''))
    cell(ws6, r, 8, hs if hs != 'nan' else '', size=8)
    cell(ws6, r, 9, row.get('数量', 0), align='right', num_fmt='#,##0', size=8)
    cell(ws6, r, 10, row.get('发票金额（美元）', 0), align='right', num_fmt='"$"#,##0', size=8)
    cell(ws6, r, 11, row.get('单价', 0), align='right', num_fmt='#,##0.00', size=8)
    tm = str(row.get('贸易方式', ''))
    cell(ws6, r, 12, tm if tm != 'nan' else '', size=8)
    addr = str(row.get('进口商地址', ''))
    cell(ws6, r, 13, addr[:40] if addr != 'nan' else '', size=8)

ws6.auto_filter.ref = f'A2:M{2+len(write_df)}'
ws6.freeze_panes = 'E3'
col_w(ws6, {1:28, 2:20, 3:12, 4:16, 5:45, 6:16, 7:38, 8:14, 9:12, 10:14, 11:10, 12:10, 13:40})

# ============================================================
# Sheet 7: 📋 資料檔清單
# ============================================================
ws7 = wb.create_sheet('📋 資料檔清單')
ws7.sheet_view.showGridLines = False
banner(ws7, 'A1:F1', '📋 整合資料檔清單', bg='404040', size=13, height=28)

for ci, h in enumerate(['檔案名稱', '產品分類', '方向', '狀態', '載入筆數'], 1):
    hdr(ws7, 2, ci, h, bg='404040', size=10)
ws7.row_dimensions[2].height = 24

for ri, log in enumerate(load_log):
    r = 3 + ri
    cell(ws7, r, 1, log.get('檔案', ''))
    cell(ws7, r, 2, log.get('產品', ''))
    cell(ws7, r, 3, log.get('方向', ''))
    status = log.get('狀態', '')
    s_color = '1F7A4D' if '✅' in status else ('C55A11' if '❌' in status else '7F7F7F')
    cell(ws7, r, 4, status, color=s_color)
    n = log.get('筆數', 0)
    cell(ws7, r, 5, int(n) if n else 0, align='right', num_fmt='#,##0')

table_style(ws7, 3, 2+len(load_log), 1, 5)
col_w(ws7, {1:50, 2:22, 3:12, 4:20, 5:12})

# ══════════════════════════════════════════════════════════════════════════════
# 儲存
# ══════════════════════════════════════════════════════════════════════════════
out_name = f'海關客戶總表_{pd.Timestamp.now().strftime("%Y%m%d")}.xlsx'
out_path = os.path.join(DESK, out_name)
print(f'[8/8] 儲存: {out_path}')
wb.save(out_path)

print(f"""
╔══════════════════════════════════════════════════════╗
║  ✅ 完成！
╠══════════════════════════════════════════════════════╣
║  輸出：{out_name}
║
║  📊 統計摘要
║  ─────────────────────────────────────────────────
║  整合資料檔：{master['_來源檔'].nunique()} 個
║  總交易筆數：{len(master):,} 筆
║  客戶（進口商）：{len(cust):,} 家
║    ✅ 已研究：{len(already):,} 家
║    🆕 待追蹤：{len(new_cust):,} 家
║  涉及產品類別：{master['_產品'].nunique()} 種
║  目的國數：{master['目的国'].nunique() if '目的国' in master.columns else 'N/A'} 個
║  總金額(USD)：${total_usd:,.0f}
╚══════════════════════════════════════════════════════╝
""")
