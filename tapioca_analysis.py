"""
海關資料分析工具 - 木薯澱粉 (Tapioca) 進口商客戶分析
用法: python tapioca_analysis.py <xls檔案路徑>
若不傳參數，預設使用 Tapioca-2026-20FEB-MAR.xls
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

# ── 參數處理 ─────────────────────────────────────────────────────────────────
if len(sys.argv) > 1:
    SRC = sys.argv[1]
else:
    SRC = r'C:/Users/kun83/Downloads/Tapioca-2026-20FEB-MAR.xls'

if not os.path.exists(SRC):
    print(f'[錯誤] 找不到檔案: {SRC}')
    sys.exit(1)

print(f'[1/7] 讀取資料: {os.path.basename(SRC)}')

# ── 讀取資料 ─────────────────────────────────────────────────────────────────
df_raw = pd.read_excel(SRC, sheet_name=0, header=None)

# 找表頭行 (含 '日期' 的那一行)
header_row = None
for i in range(min(10, len(df_raw))):
    row_vals = [str(v) for v in df_raw.iloc[i] if pd.notna(v)]
    if any('日期' in v or '申报' in v for v in row_vals):
        header_row = i
        break

if header_row is None:
    print('[錯誤] 找不到表頭行，請確認檔案格式')
    sys.exit(1)

df = pd.read_excel(SRC, sheet_name=0, header=header_row)
df.columns = [str(c).strip() for c in df.columns]

# 清理資料
df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
df['发票金额（美元）'] = pd.to_numeric(df.get('发票金额（美元）', pd.Series(dtype=float)), errors='coerce').fillna(0)
df['数量'] = pd.to_numeric(df.get('数量', pd.Series(dtype=float)), errors='coerce').fillna(0)
df['单价'] = pd.to_numeric(df.get('单价', pd.Series(dtype=float)), errors='coerce').fillna(0)
df['重量'] = pd.to_numeric(df.get('重量', pd.Series(dtype=float)), errors='coerce').fillna(0)
if 'HS编码' in df.columns:
    df['HS_clean'] = df['HS编码'].astype(str).str.strip()
else:
    df['HS_clean'] = ''

# 統一進口商名稱（去除多餘空白）
df['进口商'] = df['进口商'].astype(str).str.strip()
df['出口商'] = df['出口商'].astype(str).str.strip()
df['目的国'] = df['目的国'].astype(str).str.strip()
df = df[df['进口商'].notna() & (df['进口商'] != 'nan') & (df['进口商'] != '')].copy()

date_range = ''
if df['日期'].notna().any():
    d_min = df['日期'].min().strftime('%Y-%m-%d')
    d_max = df['日期'].max().strftime('%Y-%m-%d')
    date_range = f'{d_min} ~ {d_max}'

fname_base = os.path.splitext(os.path.basename(SRC))[0]
print(f'   資料期間: {date_range}  |  總筆數: {len(df):,}')

# ── 進口商（客戶）彙總 ────────────────────────────────────────────────────────
print('[2/7] 分析進口商（客戶）...')
imp = df.groupby('进口商').agg(
    交易次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    平均單價=('单价', 'mean'),
    總數量_KG=('数量', 'sum'),
    目的國數=('目的国', 'nunique'),
    目的國清單=('目的国', lambda x: ' / '.join(sorted(set(x.dropna())))),
    HS碼清單=('HS_clean', lambda x: ' / '.join(sorted(set(v for v in x if v and v != 'nan'))[:5])),
    主要HS碼=('HS_clean', lambda x: x.value_counts().index[0] if len(x) > 0 else ''),
    最後交易日=('日期', 'max'),
    最早交易日=('日期', 'min'),
    主要貿易方式=('贸易方式', lambda x: x.value_counts().index[0] if len(x) > 0 else ''),
    進口商地址=('进口商地址', 'first'),
).reset_index()

imp['重要度'] = pd.cut(
    imp['交易次數'],
    bins=[0, 5, 15, 30, 60, 99999],
    labels=['⭐ 低', '⭐⭐ 中低', '⭐⭐⭐ 中', '⭐⭐⭐⭐ 高', '⭐⭐⭐⭐⭐ 極高']
)
imp['追蹤狀態'] = '🆕 待追蹤'  # 預設，使用者可自行修改
imp = imp.sort_values('交易次數', ascending=False).reset_index(drop=True)

# ── 出口商彙總 ────────────────────────────────────────────────────────────────
exp = df.groupby('出口商').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    客戶數=('进口商', 'nunique'),
    目的國數=('目的国', 'nunique'),
    目的國清單=('目的国', lambda x: ' / '.join(sorted(set(x.dropna())))),
    主要HS碼=('HS_clean', lambda x: x.value_counts().index[0] if len(x) > 0 else ''),
    最後出貨日=('日期', 'max'),
    出口商英文=('出口商英文', 'first') if '出口商英文' in df.columns else ('出口商', 'first'),
    出口商ID=('出口商ID', 'first') if '出口商ID' in df.columns else ('出口商', 'first'),
).reset_index()
exp = exp.sort_values('出貨次數', ascending=False).reset_index(drop=True)

# ── 目的國報告 ─────────────────────────────────────────────────────────────
country_rpt = df.groupby('目的国').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    出口商數=('出口商', 'nunique'),
    進口商數=('进口商', 'nunique'),
).sort_values('總金額_USD', ascending=False).reset_index()
country_rpt['金額佔比%'] = country_rpt['總金額_USD'] / country_rpt['總金額_USD'].sum() * 100

# ── HS碼報告 ───────────────────────────────────────────────────────────────
hs_rpt = df.groupby('HS_clean').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    出口商數=('出口商', 'nunique'),
    進口商數=('进口商', 'nunique'),
).sort_values('總金額_USD', ascending=False).reset_index()
hs_rpt = hs_rpt[hs_rpt['HS_clean'] != 'nan'].copy()

# ── 月份趨勢 ──────────────────────────────────────────────────────────────
df['月份'] = df['日期'].dt.to_period('M').astype(str)
monthly = df.groupby('月份').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    進口商數=('进口商', 'nunique'),
).sort_index().reset_index()

# ── 貿易方式報告 ─────────────────────────────────────────────────────────────
trade_rpt = df.groupby('贸易方式').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
).sort_values('出貨次數', ascending=False).reset_index()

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
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

def table_style(ws, r1, r2, c1, c2, alt='EBF3FB'):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cc = ws.cell(row=r, column=c)
            if r % 2 == 0:
                cc.fill = PatternFill('solid', start_color=alt)
            cc.border = thin()

def col_w(ws, widths):
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def banner(ws, merge_range, text, bg='1F4E79', size=14):
    ws.merge_cells(merge_range)
    start_cell = merge_range.split(':')[0]
    c = ws[start_cell]
    c.value = text
    c.font = Font(name='Arial', bold=True, size=size, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    return c

def section_title(ws, row, merge_end_col, text, color='1F4E79'):
    ws.merge_cells(f'A{row}:{get_column_letter(merge_end_col)}{row}')
    c = ws[f'A{row}']
    c.value = text
    c.font = Font(name='Arial', bold=True, size=12, color=color)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22

# ══════════════════════════════════════════════════════════════════════════════
# 建立工作簿
# ══════════════════════════════════════════════════════════════════════════════
print('[3/7] 建立 Excel 工作簿...')
wb = openpyxl.Workbook()

# ============================================================
# Sheet 1: 📊 總覽儀表板
# ============================================================
ws1 = wb.active
ws1.title = '📊 總覽儀表板'
ws1.sheet_view.showGridLines = False
ws1.row_dimensions[1].height = 44
ws1.row_dimensions[2].height = 22

banner(ws1, 'A1:N1', f'🌿 木薯澱粉 (Tapioca) 海關資料 — 客戶分析儀表板', bg='1F4E79', size=18)
banner(ws1, 'A2:N2', f'資料來源：{fname_base}   |   期間：{date_range}   |   分析日期：{pd.Timestamp.now().strftime("%Y-%m-%d")}', bg='2E75B6', size=10)

# KPI Cards row 1
kpis1 = [
    ('A4', 'D5', '📋 總交易筆數', f'{len(df):,}', '2E75B6'),
    ('E4', 'H5', '🏪 進口商（客戶）數', f'{imp["进口商"].nunique():,}', '1F7A4D'),
    ('I4', 'L5', '🏭 出口商（越南廠商）數', f'{exp["出口商"].nunique():,}', '7030A0'),
    ('M4', 'N5', '🌍 目的國數', f'{df["目的国"].nunique():,}', '4472C4'),
]
for start, end, label, val, color in kpis1:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val}'
    c.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws1.row_dimensions[4].height = 48
ws1.row_dimensions[5].height = 48

kpis2 = [
    ('A6', 'D7', '💰 總金額 (USD)', f'${df["发票金额（美元）"].sum():,.0f}', 'C55A11'),
    ('E6', 'H7', '📦 總數量 (KG)', f'{df["数量"].sum():,.0f}', '375623'),
    ('I6', 'L7', '📅 資料最新日期', df['日期'].max().strftime('%Y-%m-%d') if df['日期'].notna().any() else 'N/A', '404040'),
    ('M6', 'N7', '💲 平均單價', f'${df["单价"][df["单价"]>0].mean():.3f}', '7030A0'),
]
for start, end, label, val, color in kpis2:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val}'
    c.font = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws1.row_dimensions[6].height = 48
ws1.row_dimensions[7].height = 48

# Top 15 進口商（客戶）
section_title(ws1, 9, 8, '🏆 TOP 15 進口商（客戶）— 依交易次數排序')
top15_hdrs = ['排名', '進口商名稱', '目的國', '交易次數', '總金額(USD)', '主要HS碼', '重要度', '追蹤狀態']
for ci, h in enumerate(top15_hdrs, 1):
    hdr(ws1, 10, ci, h, bg='2E75B6', size=10)
ws1.row_dimensions[10].height = 24

top15 = imp.head(15).reset_index(drop=True)
for ri, row in top15.iterrows():
    r = 11 + ri
    cell(ws1, r, 1, ri + 1, align='center', bold=True)
    cell(ws1, r, 2, str(row['进口商'])[:50])
    cell(ws1, r, 3, str(row['目的國清單'])[:25])
    cell(ws1, r, 4, int(row['交易次數']), align='center', bold=True)
    cell(ws1, r, 5, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws1, r, 6, str(row['主要HS碼'])[:12])
    cell(ws1, r, 7, str(row['重要度']), align='center')
    cell(ws1, r, 8, str(row['追蹤狀態']), align='center', color='C55A11', bold=True)

table_style(ws1, 11, 25, 1, 8)

# Top 10 目的國 (cols 10-14)
ws1.merge_cells('J9:N9')
c = ws1['J9']
c.value = '🌍 TOP 10 目的國 — 依金額'
c.font = Font(name='Arial', bold=True, size=12, color='4472C4')
c.alignment = Alignment(horizontal='left', vertical='center')

country_hdrs = ['目的國', '出貨次數', '總金額(USD)', '金額佔比%', '進口商數']
for ci, h in enumerate(country_hdrs, 10):
    hdr(ws1, 10, ci, h, bg='4472C4', size=10)

for ri, row in country_rpt.head(10).iterrows():
    r = 11 + ri
    cell(ws1, r, 10, str(row['目的国']))
    cell(ws1, r, 11, int(row['出貨次數']), align='center')
    cell(ws1, r, 12, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws1, r, 13, row['金額佔比%'] / 100, align='center', num_fmt='0.0%')
    cell(ws1, r, 14, int(row['進口商數']), align='center')

table_style(ws1, 11, 20, 10, 14)

col_w(ws1, {1:6, 2:42, 3:22, 4:10, 5:16, 6:14, 7:16, 8:12,
            9:2, 10:24, 11:10, 12:16, 13:10, 14:10})

ws1.merge_cells('A27:N27')
note = ws1['A27']
note.value = '📌 本工具共6個分頁：📊總覽儀表板 → 🏪進口商分析 → 🆕待追蹤名單 → 🏭出口商分析 → 📈統計報告 → 📁原始資料'
note.font = Font(name='Arial', size=9, color='7F7F7F', italic=True)
note.alignment = Alignment(horizontal='left', vertical='center')

# ============================================================
# Sheet 2: 🏪 進口商分析（客戶分析）
# ============================================================
print('[4/7] 建立進口商分析...')
ws2 = wb.create_sheet('🏪 進口商分析')
ws2.sheet_view.showGridLines = False

ws2.row_dimensions[1].height = 32
banner(ws2, f'A1:P1', f'🏪 進口商（客戶）完整分析表   共 {len(imp):,} 家客戶', size=14)

hdrs2 = ['排名', '追蹤狀態', '重要度', '進口商名稱', '目的國',
          '交易次數', '總金額(USD)', '平均單價(USD)',
          '總數量(KG)', '目的國數', '主要HS碼', 'HS碼清單',
          '主要貿易方式', '最早交易日', '最後交易日', '進口商地址']
for ci, h in enumerate(hdrs2, 1):
    hdr(ws2, 2, ci, h, size=10)
ws2.row_dimensions[2].height = 26

for ri, row in imp.iterrows():
    r = 3 + ri
    track_color = '1F7A4D' if row['追蹤狀態'] == '✅ 已聯繫' else 'C55A11'
    cell(ws2, r, 1, ri + 1, align='center', bold=True)
    cell(ws2, r, 2, str(row['追蹤狀態']), align='center', bold=True, color=track_color)
    cell(ws2, r, 3, str(row['重要度']), align='center')
    cell(ws2, r, 4, str(row['进口商'])[:60])
    cell(ws2, r, 5, str(row['目的國清單'])[:30])
    cell(ws2, r, 6, int(row['交易次數']), align='center', bold=True)
    cell(ws2, r, 7, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws2, r, 8, round(row['平均單價'], 4) if pd.notna(row['平均單價']) else 0, align='right', num_fmt='"$"#,##0.0000')
    cell(ws2, r, 9, row['總數量_KG'], align='right', num_fmt='#,##0')
    cell(ws2, r, 10, int(row['目的國數']), align='center')
    cell(ws2, r, 11, str(row['主要HS碼'])[:15])
    cell(ws2, r, 12, str(row['HS碼清單'])[:40])
    cell(ws2, r, 13, str(row['主要貿易方式']))
    d_min = row['最早交易日']
    d_max = row['最後交易日']
    cell(ws2, r, 14, d_min.date() if pd.notna(d_min) else '', num_fmt='YYYY-MM-DD')
    cell(ws2, r, 15, d_max.date() if pd.notna(d_max) else '', num_fmt='YYYY-MM-DD')
    addr = str(row.get('進口商地址', ''))
    cell(ws2, r, 16, addr[:60] if addr != 'nan' else '')

table_style(ws2, 3, 2 + len(imp), 1, 16)
ws2.freeze_panes = 'D3'
ws2.auto_filter.ref = f'A2:P{2+len(imp)}'

ws2.conditional_formatting.add(
    f'F3:F{2+len(imp)}',
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='BDD7EE',
                   end_type='max', end_color='1F4E79'))

col_w(ws2, {1:6, 2:12, 3:16, 4:52, 5:28, 6:10, 7:16, 8:16,
            9:14, 10:8, 11:14, 12:38, 13:14, 14:14, 15:14, 16:50})

# ============================================================
# Sheet 3: 🆕 待追蹤名單
# ============================================================
ws3 = wb.create_sheet('🆕 待追蹤名單')
ws3.sheet_view.showGridLines = False

new_track = imp.copy()
ws3.row_dimensions[1].height = 32
banner(ws3, f'A1:M1',
       f'🆕 待追蹤進口商名單   共 {len(new_track):,} 家 — 依重要度排序，優先聯繫高星級客戶',
       bg='C55A11', size=14)

hdrs3 = ['排名', '重要度', '進口商名稱', '目的國', '交易次數',
          '總金額(USD)', '主要HS碼', '最後交易日', '進口商地址', '聯繫人', '電話', '郵件', '備註/進度']
for ci, h in enumerate(hdrs3, 1):
    hdr(ws3, 2, ci, h, bg='C55A11', size=10)
ws3.row_dimensions[2].height = 26

for ri, row in new_track.iterrows():
    r = 3 + ri
    cell(ws3, r, 1, ri + 1, align='center', bold=True)
    cell(ws3, r, 2, str(row['重要度']), align='center')
    cell(ws3, r, 3, str(row['进口商'])[:60])
    cell(ws3, r, 4, str(row['目的國清單'])[:30])
    cell(ws3, r, 5, int(row['交易次數']), align='center', bold=True)
    cell(ws3, r, 6, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws3, r, 7, str(row['主要HS碼'])[:15])
    d_max = row['最後交易日']
    cell(ws3, r, 8, d_max.date() if pd.notna(d_max) else '', num_fmt='YYYY-MM-DD')
    addr = str(row.get('進口商地址', ''))
    cell(ws3, r, 9, addr[:50] if addr != 'nan' else '')
    # 聯繫人/電話/郵件/備註 留空讓使用者填寫

table_style(ws3, 3, 2 + len(new_track), 1, 13, alt='FCE4D6')
ws3.freeze_panes = 'C3'
ws3.auto_filter.ref = f'A2:M{2+len(new_track)}'

ws3.conditional_formatting.add(
    f'E3:E{2+len(new_track)}',
    ColorScaleRule(start_type='min', start_color='FCE4D6',
                   mid_type='percentile', mid_value=50, mid_color='F4B183',
                   end_type='max', end_color='C55A11'))

col_w(ws3, {1:6, 2:16, 3:52, 4:28, 5:10, 6:16, 7:14, 8:14,
            9:46, 10:18, 11:18, 12:24, 13:30})

# ============================================================
# Sheet 4: 🏭 出口商分析
# ============================================================
ws4 = wb.create_sheet('🏭 出口商分析')
ws4.sheet_view.showGridLines = False
ws4.row_dimensions[1].height = 32
banner(ws4, f'A1:L1', f'🏭 出口商（越南廠商）分析表   共 {len(exp):,} 家出口商', bg='375623', size=14)

hdrs4 = ['排名', '出口商名稱（越南文）', '出口商英文', '出口商ID', '出貨次數',
          '總金額(USD)', '客戶數', '目的國數', '目的國清單', '主要HS碼', '最後出貨日']
for ci, h in enumerate(hdrs4, 1):
    hdr(ws4, 2, ci, h, bg='375623', size=10)
ws4.row_dimensions[2].height = 26

for ri, row in exp.iterrows():
    r = 3 + ri
    cell(ws4, r, 1, ri + 1, align='center', bold=True)
    cell(ws4, r, 2, str(row['出口商'])[:50])
    exp_en = str(row.get('出口商英文', ''))
    cell(ws4, r, 3, exp_en[:40] if exp_en != 'nan' else '')
    exp_id = str(row.get('出口商ID', ''))
    cell(ws4, r, 4, exp_id if exp_id != 'nan' else '')
    cell(ws4, r, 5, int(row['出貨次數']), align='center', bold=True)
    cell(ws4, r, 6, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws4, r, 7, int(row['客戶數']), align='center')
    cell(ws4, r, 8, int(row['目的國數']), align='center')
    cell(ws4, r, 9, str(row['目的國清單'])[:60])
    cell(ws4, r, 10, str(row['主要HS碼'])[:15])
    d_max = row['最後出貨日']
    cell(ws4, r, 11, d_max.date() if pd.notna(d_max) else '', num_fmt='YYYY-MM-DD')

table_style(ws4, 3, 2 + len(exp), 1, 11, alt='E2EFDA')
ws4.freeze_panes = 'C3'
ws4.auto_filter.ref = f'A2:K{2+len(exp)}'

ws4.conditional_formatting.add(
    f'E3:E{2+len(exp)}',
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='A9D18E',
                   end_type='max', end_color='375623'))

col_w(ws4, {1:6, 2:50, 3:38, 4:14, 5:10, 6:16, 7:8, 8:8, 9:55, 10:14, 11:14})

# ============================================================
# Sheet 5: 📈 統計報告
# ============================================================
print('[5/7] 建立統計報告...')
ws5 = wb.create_sheet('📈 統計報告')
ws5.sheet_view.showGridLines = False
ws5.row_dimensions[1].height = 32
banner(ws5, 'A1:H1', '📈 海關資料統計報告', bg='4472C4', size=14)

# A. 月份趨勢
section_title(ws5, 3, 6, '📅 A. 月份趨勢', color='4472C4')
m_hdrs = ['月份', '出貨次數', '總金額(USD)', '進口商數（當月）']
for ci, h in enumerate(m_hdrs, 1):
    hdr(ws5, 4, ci, h, bg='4472C4', size=10)
for ri, row in monthly.iterrows():
    r = 5 + ri
    cell(ws5, r, 1, str(row['月份']))
    cell(ws5, r, 2, int(row['出貨次數']), align='center')
    cell(ws5, r, 3, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws5, r, 4, int(row['進口商數']), align='center')
table_style(ws5, 5, 4 + len(monthly), 1, 4)
total_r_m = 5 + len(monthly)
hdr(ws5, total_r_m, 1, '合計', bg='4472C4', size=10)
cell(ws5, total_r_m, 2, int(monthly['出貨次數'].sum()), align='center', bold=True)
cell(ws5, total_r_m, 3, monthly['總金額_USD'].sum(), align='right', num_fmt='"$"#,##0', bold=True)

# B. 目的國
sec_b = total_r_m + 3
section_title(ws5, sec_b, 8, '🌍 B. 目的國別分析', color='4472C4')
c_hdrs = ['目的國', '出貨次數', '次數佔比%', '總金額(USD)', '金額佔比%', '出口商數', '進口商數']
for ci, h in enumerate(c_hdrs, 1):
    hdr(ws5, sec_b + 1, ci, h, bg='4472C4', size=10)
for ri, row in country_rpt.iterrows():
    r = sec_b + 2 + ri
    cell(ws5, r, 1, str(row['目的国']))
    cell(ws5, r, 2, int(row['出貨次數']), align='center')
    cell(ws5, r, 3, row['出貨次數'] / country_rpt['出貨次數'].sum(), align='center', num_fmt='0.0%')
    cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws5, r, 5, row['金額佔比%'] / 100, align='center', num_fmt='0.0%')
    cell(ws5, r, 6, int(row['出口商數']), align='center')
    cell(ws5, r, 7, int(row['進口商數']), align='center')
table_style(ws5, sec_b + 2, sec_b + 1 + len(country_rpt), 1, 7)
total_r_c = sec_b + 2 + len(country_rpt)
hdr(ws5, total_r_c, 1, '合計', bg='4472C4', size=10)
cell(ws5, total_r_c, 2, int(country_rpt['出貨次數'].sum()), align='center', bold=True)
cell(ws5, total_r_c, 4, country_rpt['總金額_USD'].sum(), align='right', num_fmt='"$"#,##0', bold=True)

# C. HS碼
sec_c = total_r_c + 3
section_title(ws5, sec_c, 8, '🔖 C. HS編碼別分析 (Top 15)', color='7030A0')
hs_hdrs = ['HS編碼', '出貨次數', '次數佔比%', '總金額(USD)', '金額佔比%', '出口商數', '進口商數']
for ci, h in enumerate(hs_hdrs, 1):
    hdr(ws5, sec_c + 1, ci, h, bg='7030A0', size=10)
hs_total_usd = hs_rpt['總金額_USD'].sum()
for ri, row in hs_rpt.head(15).iterrows():
    r = sec_c + 2 + ri
    cell(ws5, r, 1, str(row['HS_clean']))
    cell(ws5, r, 2, int(row['出貨次數']), align='center')
    cell(ws5, r, 3, row['出貨次數'] / hs_rpt['出貨次數'].sum(), align='center', num_fmt='0.0%')
    cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    cell(ws5, r, 5, row['總金額_USD'] / hs_total_usd if hs_total_usd > 0 else 0, align='center', num_fmt='0.0%')
    cell(ws5, r, 6, int(row['出口商數']), align='center')
    cell(ws5, r, 7, int(row['進口商數']), align='center')
table_style(ws5, sec_c + 2, sec_c + 1 + min(15, len(hs_rpt)), 1, 7, alt='F3E6FF')

# D. 貿易方式
sec_d = sec_c + 2 + min(15, len(hs_rpt)) + 3
section_title(ws5, sec_d, 8, '🚢 D. 貿易方式分析', color='1F7A4D')
t_hdrs = ['貿易方式', '出貨次數', '佔比%', '總金額(USD)']
for ci, h in enumerate(t_hdrs, 1):
    hdr(ws5, sec_d + 1, ci, h, bg='1F7A4D', size=10)
for ri, row in trade_rpt.iterrows():
    r = sec_d + 2 + ri
    cell(ws5, r, 1, str(row['贸易方式']))
    cell(ws5, r, 2, int(row['出貨次數']), align='center')
    cell(ws5, r, 3, row['出貨次數'] / trade_rpt['出貨次數'].sum(), align='center', num_fmt='0.0%')
    cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
table_style(ws5, sec_d + 2, sec_d + 1 + len(trade_rpt), 1, 4, alt='E2EFDA')

col_w(ws5, {1:24, 2:10, 3:10, 4:18, 5:10, 6:10, 7:10, 8:10})

# ============================================================
# Sheet 6: 📁 原始資料
# ============================================================
print('[6/7] 寫入原始資料...')
ws6 = wb.create_sheet('📁 原始資料')
ws6.sheet_view.showGridLines = False
ws6.row_dimensions[1].height = 28
banner(ws6, 'A1:S1', '📁 原始海關資料', bg='404040', size=13)

raw_hdrs = ['日期', '申报号', '進口商', '進口商地址', '目的國',
            '出口商', '出口商英文', '出口商ID', '出口國', 'HS編碼',
            '商品描述', '數量', '數量單位', '重量(KG)', '金額(USD)',
            '單價', '金額單位', '貿易方式', '付款方式', '海關代碼']
for ci, h in enumerate(raw_hdrs, 1):
    hdr(ws6, 2, ci, h, bg='404040', size=9)
ws6.row_dimensions[2].height = 22

col_map = {
    '日期': '日期', '申报号': '申报号', '進口商': '进口商', '進口商地址': '进口商地址',
    '目的國': '目的国', '出口商': '出口商', '出口商英文': '出口商英文', '出口商ID': '出口商ID',
    '出口國': '出口国', 'HS編碼': 'HS_clean', '商品描述': '商品描述',
    '數量': '数量', '數量單位': '数量单位', '重量(KG)': '重量', '金額(USD)': '发票金额（美元）',
    '單價': '单价', '金額單位': '金额单位', '貿易方式': '贸易方式', '付款方式': '付款方式', '海關代碼': '海关代码'
}

for ri, row in df.reset_index(drop=True).iterrows():
    r = 3 + ri
    for ci, (display, src_col) in enumerate(col_map.items(), 1):
        val = row.get(src_col, '')
        if src_col == '日期':
            cell(ws6, r, ci, val.date() if pd.notna(val) else '', num_fmt='YYYY-MM-DD')
        elif src_col in ('发票金额（美元）', '数量', '重量', '单价'):
            cell(ws6, r, ci, val if pd.notna(val) else 0, align='right', num_fmt='#,##0.00')
        elif src_col == '商品描述':
            txt = str(val)
            # 只取 #& 前的英文部分
            if '#&' in txt:
                txt = txt.split('#&')[0].strip()
            cell(ws6, r, ci, txt[:80], size=9)
        else:
            v = str(val) if pd.notna(val) else ''
            cell(ws6, r, ci, v[:60] if len(v) > 60 else v, size=9)

ws6.auto_filter.ref = f'A2:T{2+len(df)}'
ws6.freeze_panes = 'C3'
col_w(ws6, {1:12, 2:16, 3:40, 4:40, 5:18, 6:40, 7:32, 8:14,
            9:14, 10:14, 11:55, 12:12, 13:12, 14:12, 15:14,
            16:10, 17:10, 18:10, 19:10, 20:14})

# ── 儲存 ─────────────────────────────────────────────────────────────────────
print('[7/7] 儲存檔案...')
out_name = f'海關分析_{fname_base}.xlsx'
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), out_name)
wb.save(out_path)
print(f'\n✅ 完成！輸出檔案：{out_path}')
print(f'   分頁：{wb.sheetnames}')
print(f'\n📊 摘要：')
print(f'   進口商（客戶）數：{len(imp):,} 家')
print(f'   出口商數：{len(exp):,} 家')
print(f'   目的國數：{df["目的国"].nunique():,} 個')
print(f'   總交易筆數：{len(df):,} 筆')
print(f'   總金額（USD）：${df["发票金额（美元）"].sum():,.0f}')
