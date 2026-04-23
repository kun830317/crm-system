import pandas as pd
import openpyxl
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ── Load source data ────────────────────────────────────────────────────────
src = r'C:/Users/kun83/Desktop/Kodai/DATA/開發名單/整理/海鮮/Frozen Octopus Squid export data Oct 2025 Kun Sort Information.xls'
ocean = pd.read_excel(src, sheet_name='OCEAN', header=1)
ai_df = pd.read_excel(src, sheet_name='AI', header=0)

ocean['日期'] = pd.to_datetime(ocean['日期'], errors='coerce')
ocean['发票金额（美元）'] = pd.to_numeric(ocean['发票金额（美元）'], errors='coerce').fillna(0)
ocean['数量'] = pd.to_numeric(ocean['数量'], errors='coerce').fillna(0)
ocean['单价'] = pd.to_numeric(ocean['单价'], errors='coerce').fillna(0)

ai_names = set(ai_df['搜尋名稱'].dropna().str.strip())

# ── Exporter aggregation ────────────────────────────────────────────────────
exp = ocean.groupby('出口商').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    平均單價_USD=('单价', 'mean'),
    目的國數=('目的国', 'nunique'),
    目的國清單=('目的国', lambda x: ' / '.join(sorted(set(x.dropna())))),
    HS編碼清單=('HS编码', lambda x: ' / '.join(sorted(set(str(v).strip() for v in x.dropna()))[:5])),
    主要HS碼=('HS编码', lambda x: str(x.value_counts().index[0]).strip() if len(x) > 0 else ''),
    最後出貨日=('日期', 'max'),
    主要貿易方式=('贸易方式', lambda x: x.value_counts().index[0] if len(x) > 0 else ''),
    出口商英文=('出口商英文', 'first'),
    出口商ID=('出口商ID', 'first'),
).reset_index()

exp['研究狀態'] = exp['出口商'].apply(lambda x: '✅ 已研究' if str(x).strip() in ai_names else '🆕 待開發')
exp['重要度'] = pd.cut(exp['出貨次數'],
    bins=[0, 10, 30, 60, 100, 9999],
    labels=['⭐ 低', '⭐⭐ 中低', '⭐⭐⭐ 中', '⭐⭐⭐⭐ 高', '⭐⭐⭐⭐⭐ 極高'])
exp = exp.sort_values('出貨次數', ascending=False).reset_index(drop=True)

already = exp[exp['研究狀態'] == '✅ 已研究'].copy()
new_dev = exp[exp['研究狀態'] == '🆕 待開發'].copy()

# Merge AI info into already researched
ai_clean = ai_df.copy()
ai_clean['搜尋名稱'] = ai_clean['搜尋名稱'].str.strip()
already = already.merge(
    ai_clean[['搜尋名稱','公司全名','國際名稱','公司國籍','代表人','地區','地址','聯繫人','電話','網站']],
    left_on='出口商', right_on='搜尋名稱', how='left')

# ── Destination country report ──────────────────────────────────────────────
country_rpt = ocean.groupby('目的国').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    出口商數=('出口商', 'nunique'),
    進口商數=('进口商', 'nunique'),
).sort_values('總金額_USD', ascending=False).reset_index()
country_rpt['佔比_%'] = country_rpt['總金額_USD'] / country_rpt['總金額_USD'].sum() * 100

# ── HS code report ──────────────────────────────────────────────────────────
ocean['HS_clean'] = ocean['HS编码'].astype(str).str.strip()
hs_rpt = ocean.groupby('HS_clean').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
    出口商數=('出口商', 'nunique'),
).sort_values('總金額_USD', ascending=False).reset_index()
hs_rpt.rename(columns={'HS_clean': 'HS編碼'}, inplace=True)

# ── Trade method report ─────────────────────────────────────────────────────
trade_rpt = ocean.groupby('贸易方式').agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
).sort_values('出貨次數', ascending=False).reset_index()

# ── Styles helpers ──────────────────────────────────────────────────────────
def hdr(ws, row, col, val, bg='1F4E79', fg='FFFFFF', bold=True, size=11, align='center'):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def data_cell(ws, row, col, val, bold=False, align='left', num_fmt=None, color=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, color=color or '000000', size=10)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False)
    if num_fmt:
        c.number_format = num_fmt
    return c

def thin_border():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

def apply_table_style(ws, start_row, end_row, start_col, end_col,
                      alt_bg='EBF3FB', border=True):
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if r % 2 == 0:
                cell.fill = PatternFill('solid', start_color=alt_bg)
            if border:
                cell.border = thin_border()

def set_col_width(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

def freeze(ws, cell):
    ws.freeze_panes = cell

# ── Build workbook ──────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

# ============================================================
# Sheet 1: 總覽儀表板
# ============================================================
ws1 = wb.active
ws1.title = '📊 總覽儀表板'
ws1.sheet_view.showGridLines = False

# Title banner
ws1.row_dimensions[1].height = 40
ws1.merge_cells('A1:L1')
t = ws1['A1']
t.value = '🐙 冷凍章魚/魷魚 出口海關資料分析儀表板'
t.font = Font(name='Arial', bold=True, size=18, color='FFFFFF')
t.fill = PatternFill('solid', start_color='1F4E79')
t.alignment = Alignment(horizontal='center', vertical='center')

ws1.row_dimensions[2].height = 20
ws1.merge_cells('A2:L2')
sub = ws1['A2']
sub.value = f'資料來源：越南海關出口資料 Oct 2025   |   分析日期：{pd.Timestamp.now().strftime("%Y-%m-%d")}'
sub.font = Font(name='Arial', size=10, color='FFFFFF')
sub.fill = PatternFill('solid', start_color='2E75B6')
sub.alignment = Alignment(horizontal='center', vertical='center')

# KPI cards row 1
kpis = [
    ('A4', 'D5', '📋 總交易筆數', len(ocean), '2E75B6'),
    ('E4', 'H5', '🏭 出口商家數', exp['出口商'].nunique(), '1F7A4D'),
    ('I4', 'L5', '🌍 目的國數量', ocean['目的国'].nunique(), '7030A0'),
]
for start, end, label, val, color in kpis:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val:,}'
    c.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws1.row_dimensions[4].height = 50
    ws1.row_dimensions[5].height = 50

kpis2 = [
    ('A6', 'D7', '✅ 已研究出口商', len(already), '375623'),
    ('E6', 'H7', '🆕 待開發出口商', len(new_dev), 'C55A11'),
    ('I6', 'L7', '💰 總出口金額(USD)', f"${ocean['发票金额（美元）'].sum():,.0f}", '4472C4'),
]
for start, end, label, val, color in kpis2:
    ws1.merge_cells(f'{start}:{end}')
    c = ws1[start]
    c.value = f'{label}\n{val}'
    c.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=color)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws1.row_dimensions[6].height = 50
    ws1.row_dimensions[7].height = 50

# Section: Top 10 exporters table
ws1.row_dimensions[9].height = 22
ws1.merge_cells('A9:F9')
s1 = ws1['A9']
s1.value = '🏆 TOP 10 出口商 (依出貨次數)'
s1.font = Font(name='Arial', bold=True, size=12, color='1F4E79')
s1.alignment = Alignment(horizontal='left', vertical='center')

top10_hdrs = ['排名', '出口商名稱', '出口商英文', '出貨次數', '總金額(USD)', '研究狀態']
for ci, h in enumerate(top10_hdrs, 1):
    hdr(ws1, 10, ci, h, bg='2E75B6', size=10)

top10 = exp.head(10).reset_index(drop=True)
for ri, row in top10.iterrows():
    r = 11 + ri
    status_color = '375623' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    data_cell(ws1, r, 1, ri + 1, align='center', bold=True)
    data_cell(ws1, r, 2, str(row['出口商'])[:45])
    data_cell(ws1, r, 3, str(row['出口商英文'])[:35] if pd.notna(row['出口商英文']) else '')
    data_cell(ws1, r, 4, int(row['出貨次數']), align='center', bold=True)
    data_cell(ws1, r, 5, row['總金額_USD'], align='right', num_fmt='"$"#,##0.00')
    c = data_cell(ws1, r, 6, row['研究狀態'], align='center', bold=True, color=status_color)

apply_table_style(ws1, 11, 20, 1, 6)

# Section: Top 10 destination countries
ws1.merge_cells('H9:L9')
s2 = ws1['H9']
s2.value = '🌍 TOP 10 目的國 (依金額)'
s2.font = Font(name='Arial', bold=True, size=12, color='1F4E79')
s2.alignment = Alignment(horizontal='left', vertical='center')

country_hdrs = ['目的國', '出貨次數', '總金額(USD)', '佔比%']
for ci, h in enumerate(country_hdrs, 8):
    hdr(ws1, 10, ci, h, bg='2E75B6', size=10)

for ri, row in country_rpt.head(10).iterrows():
    r = 11 + ri
    data_cell(ws1, r, 8, row['目的国'])
    data_cell(ws1, r, 9, int(row['出貨次數']), align='center')
    data_cell(ws1, r, 10, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    data_cell(ws1, r, 11, row['佔比_%'] / 100, align='center', num_fmt='0.0%')

apply_table_style(ws1, 11, 20, 8, 11)

# Column widths for sheet1
set_col_width(ws1, {1:6, 2:40, 3:32, 4:10, 5:16, 6:12,
                     7:2, 8:22, 9:10, 10:16, 11:8, 12:2})

# Note row
ws1.row_dimensions[22].height = 18
ws1.merge_cells('A22:L22')
note = ws1['A22']
note.value = '📌 使用說明：本工具共6個分頁 | 📊總覽儀表板 → 📋出口商分析 → ✅已研究名單 → 🆕待開發名單 → 📈海關報告 → 📁原始資料'
note.font = Font(name='Arial', size=9, color='7F7F7F', italic=True)
note.alignment = Alignment(horizontal='left', vertical='center')

# ============================================================
# Sheet 2: 出口商分析
# ============================================================
ws2 = wb.create_sheet('📋 出口商分析')
ws2.sheet_view.showGridLines = False

ws2.merge_cells('A1:O1')
t2 = ws2['A1']
t2.value = '📋 出口商完整分析表  (共 267 家出口商)'
t2.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
t2.fill = PatternFill('solid', start_color='1F4E79')
t2.alignment = Alignment(horizontal='center', vertical='center')
ws2.row_dimensions[1].height = 30

hdrs2 = ['排名', '研究狀態', '重要度', '出口商名稱', '出口商英文',
         '出口商ID', '出貨次數', '總金額(USD)', '平均單價(USD)',
         '目的國數', '主要目的國清單', '主要HS碼', '主要貿易方式', '最後出貨日', '出口商ID重複?']
for ci, h in enumerate(hdrs2, 1):
    hdr(ws2, 2, ci, h, size=10)
ws2.row_dimensions[2].height = 28

exp_sorted = exp.sort_values('出貨次數', ascending=False).reset_index(drop=True)
for ri, row in exp_sorted.iterrows():
    r = 3 + ri
    status_fg = '1F7A4D' if row['研究狀態'] == '✅ 已研究' else 'C55A11'
    data_cell(ws2, r, 1, ri + 1, align='center', bold=True)
    c_status = data_cell(ws2, r, 2, row['研究狀態'], align='center', bold=True, color=status_fg)
    data_cell(ws2, r, 3, str(row['重要度']), align='center')
    data_cell(ws2, r, 4, str(row['出口商']))
    data_cell(ws2, r, 5, str(row['出口商英文']) if pd.notna(row['出口商英文']) else '')
    data_cell(ws2, r, 6, str(row['出口商ID']) if pd.notna(row['出口商ID']) else '')
    data_cell(ws2, r, 7, int(row['出貨次數']), align='center', bold=True)
    data_cell(ws2, r, 8, row['總金額_USD'], align='right', num_fmt='"$"#,##0.00')
    data_cell(ws2, r, 9, round(row['平均單價_USD'], 2), align='right', num_fmt='"$"#,##0.00')
    data_cell(ws2, r, 10, int(row['目的國數']), align='center')
    data_cell(ws2, r, 11, str(row['目的國清單'])[:80])
    data_cell(ws2, r, 12, str(row['主要HS碼'])[:20])
    data_cell(ws2, r, 13, str(row['主要貿易方式']))
    date_val = row['最後出貨日']
    data_cell(ws2, r, 14, date_val.date() if pd.notna(date_val) else '', num_fmt='YYYY-MM-DD')

apply_table_style(ws2, 3, 2 + len(exp_sorted), 1, 14)
freeze(ws2, 'D3')
set_col_width(ws2, {1:6, 2:12, 3:16, 4:45, 5:35, 6:14, 7:10,
                     8:16, 9:16, 10:8, 11:50, 12:16, 13:14, 14:14})

# Color scale on shipment count (col 7)
from openpyxl.formatting.rule import ColorScaleRule
ws2.conditional_formatting.add(
    f'G3:G{2+len(exp_sorted)}',
    ColorScaleRule(start_type='min', start_color='FFFFFF',
                   mid_type='percentile', mid_value=50, mid_color='BDD7EE',
                   end_type='max', end_color='1F4E79'))

# ============================================================
# Sheet 3: ✅ 已研究名單
# ============================================================
ws3 = wb.create_sheet('✅ 已研究名單')
ws3.sheet_view.showGridLines = False

ws3.merge_cells('A1:R1')
t3 = ws3['A1']
t3.value = f'✅ 已研究出口商名單  (共 {len(already)} 家 — 這些公司可跳過上網蒐尋)'
t3.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
t3.fill = PatternFill('solid', start_color='375623')
t3.alignment = Alignment(horizontal='center', vertical='center')
ws3.row_dimensions[1].height = 30

hdrs3 = ['排名', '出口商名稱', '出口商英文', '出貨次數', '總金額(USD)',
         '目的國清單', '主要HS碼', '最後出貨日',
         '公司全名', '國際名稱', '公司國籍', '代表人',
         '地區', '地址', '聯繫人', '電話', '網站']
for ci, h in enumerate(hdrs3, 1):
    hdr(ws3, 2, ci, h, bg='375623', size=10)
ws3.row_dimensions[2].height = 28

already_sorted = already.sort_values('出貨次數', ascending=False).reset_index(drop=True)
for ri, row in already_sorted.iterrows():
    r = 3 + ri
    data_cell(ws3, r, 1, ri + 1, align='center', bold=True)
    data_cell(ws3, r, 2, str(row['出口商']))
    data_cell(ws3, r, 3, str(row['出口商英文']) if pd.notna(row['出口商英文']) else '')
    data_cell(ws3, r, 4, int(row['出貨次數']), align='center', bold=True)
    data_cell(ws3, r, 5, row['總金額_USD'], align='right', num_fmt='"$"#,##0.00')
    data_cell(ws3, r, 6, str(row['目的國清單'])[:60])
    data_cell(ws3, r, 7, str(row['主要HS碼'])[:16])
    date_val = row['最後出貨日']
    data_cell(ws3, r, 8, date_val.date() if pd.notna(date_val) else '', num_fmt='YYYY-MM-DD')
    for ci2, col_name in enumerate(['公司全名', '國際名稱', '公司國籍', '代表人',
                                    '地區', '地址', '聯繫人', '電話', '網站'], 9):
        val = row.get(col_name, '')
        data_cell(ws3, r, ci2, str(val) if pd.notna(val) else '')

apply_table_style(ws3, 3, 2 + len(already_sorted), 1, 17, alt_bg='E2EFDA')
freeze(ws3, 'C3')
set_col_width(ws3, {1:6, 2:40, 3:32, 4:10, 5:16, 6:45,
                     7:14, 8:14, 9:38, 10:28, 11:12, 12:18,
                     13:14, 14:35, 15:16, 16:22, 17:28})

# ============================================================
# Sheet 4: 🆕 待開發名單
# ============================================================
ws4 = wb.create_sheet('🆕 待開發名單')
ws4.sheet_view.showGridLines = False

ws4.merge_cells('A1:M1')
t4 = ws4['A1']
t4.value = f'🆕 待開發出口商名單  (共 {len(new_dev)} 家 — 按重要度排序，優先開發高星級公司)'
t4.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
t4.fill = PatternFill('solid', start_color='C55A11')
t4.alignment = Alignment(horizontal='center', vertical='center')
ws4.row_dimensions[1].height = 30

hdrs4 = ['排名', '重要度', '出口商名稱', '出口商英文', '出口商ID',
         '出貨次數', '總金額(USD)', '平均單價(USD)',
         '目的國清單', '主要HS碼', '主要貿易方式', '最後出貨日', '備註/開發進度']
for ci, h in enumerate(hdrs4, 1):
    hdr(ws4, 2, ci, h, bg='C55A11', size=10)
ws4.row_dimensions[2].height = 28

new_sorted = new_dev.sort_values('出貨次數', ascending=False).reset_index(drop=True)
for ri, row in new_sorted.iterrows():
    r = 3 + ri
    data_cell(ws4, r, 1, ri + 1, align='center', bold=True)
    data_cell(ws4, r, 2, str(row['重要度']), align='center')
    data_cell(ws4, r, 3, str(row['出口商']))
    data_cell(ws4, r, 4, str(row['出口商英文']) if pd.notna(row['出口商英文']) else '')
    data_cell(ws4, r, 5, str(row['出口商ID']) if pd.notna(row['出口商ID']) else '')
    data_cell(ws4, r, 6, int(row['出貨次數']), align='center', bold=True)
    data_cell(ws4, r, 7, row['總金額_USD'], align='right', num_fmt='"$"#,##0.00')
    data_cell(ws4, r, 9, round(row['平均單價_USD'], 2), align='right', num_fmt='"$"#,##0.00')
    data_cell(ws4, r, 9, str(row['目的國清單'])[:60])
    data_cell(ws4, r, 10, str(row['主要HS碼'])[:16])
    data_cell(ws4, r, 11, str(row['主要貿易方式']))
    date_val = row['最後出貨日']
    data_cell(ws4, r, 12, date_val.date() if pd.notna(date_val) else '', num_fmt='YYYY-MM-DD')
    ws4.cell(row=r, column=13)  # blank notes column

apply_table_style(ws4, 3, 2 + len(new_sorted), 1, 13, alt_bg='FCE4D6')
freeze(ws4, 'C3')
set_col_width(ws4, {1:6, 2:16, 3:45, 4:35, 5:14, 6:10,
                     7:16, 8:16, 9:50, 10:16, 11:14, 12:14, 13:22})

ws4.conditional_formatting.add(
    f'F3:F{2+len(new_sorted)}',
    ColorScaleRule(start_type='min', start_color='FCE4D6',
                   mid_type='percentile', mid_value=50, mid_color='F4B183',
                   end_type='max', end_color='C55A11'))

# ============================================================
# Sheet 5: 📈 海關報告
# ============================================================
ws5 = wb.create_sheet('📈 海關報告')
ws5.sheet_view.showGridLines = False

ws5.merge_cells('A1:P1')
t5 = ws5['A1']
t5.value = '📈 海關資料統計報告'
t5.font = Font(name='Arial', bold=True, size=14, color='FFFFFF')
t5.fill = PatternFill('solid', start_color='4472C4')
t5.alignment = Alignment(horizontal='center', vertical='center')
ws5.row_dimensions[1].height = 30

# --- Section A: By country ---
ws5.merge_cells('A3:G3')
sa = ws5['A3']
sa.value = '🌍 A. 目的國別分析'
sa.font = Font(name='Arial', bold=True, size=12, color='4472C4')
sa.alignment = Alignment(horizontal='left', vertical='center')

c_hdrs = ['目的國', '出貨次數', '佔比%', '總金額(USD)', '金額佔比%', '出口商數', '進口商數']
for ci, h in enumerate(c_hdrs, 1):
    hdr(ws5, 4, ci, h, bg='4472C4', size=10)

for ri, row in country_rpt.iterrows():
    r = 5 + ri
    total_cnt = country_rpt['出貨次數'].sum()
    data_cell(ws5, r, 1, row['目的国'])
    data_cell(ws5, r, 2, int(row['出貨次數']), align='center')
    data_cell(ws5, r, 3, row['出貨次數'] / total_cnt, align='center', num_fmt='0.0%')
    data_cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    data_cell(ws5, r, 5, row['佔比_%'] / 100, align='center', num_fmt='0.0%')
    data_cell(ws5, r, 6, int(row['出口商數']), align='center')
    data_cell(ws5, r, 7, int(row['進口商數']), align='center')

apply_table_style(ws5, 5, 4 + len(country_rpt), 1, 7)
total_r = 5 + len(country_rpt)
hdr(ws5, total_r, 1, '合計', bg='4472C4', size=10, align='center')
data_cell(ws5, total_r, 2, int(country_rpt['出貨次數'].sum()), align='center', bold=True)
data_cell(ws5, total_r, 4, country_rpt['總金額_USD'].sum(), align='right', num_fmt='"$"#,##0', bold=True)

# --- Section B: By HS Code ---
sec_b_row = total_r + 3
ws5.merge_cells(f'A{sec_b_row}:G{sec_b_row}')
sb = ws5[f'A{sec_b_row}']
sb.value = '🔖 B. HS編碼別分析 (Top 15)'
sb.font = Font(name='Arial', bold=True, size=12, color='4472C4')
sb.alignment = Alignment(horizontal='left', vertical='center')

hs_hdrs = ['HS編碼', '出貨次數', '佔比%', '總金額(USD)', '金額佔比%', '出口商數']
for ci, h in enumerate(hs_hdrs, 1):
    hdr(ws5, sec_b_row + 1, ci, h, bg='7030A0', size=10)

hs_top = hs_rpt.head(15)
for ri, row in hs_top.iterrows():
    r = sec_b_row + 2 + ri
    total_cnt = hs_rpt['出貨次數'].sum()
    total_usd = hs_rpt['總金額_USD'].sum()
    data_cell(ws5, r, 1, str(row['HS編碼'])[:20])
    data_cell(ws5, r, 2, int(row['出貨次數']), align='center')
    data_cell(ws5, r, 3, row['出貨次數'] / total_cnt, align='center', num_fmt='0.0%')
    data_cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')
    data_cell(ws5, r, 5, row['總金額_USD'] / total_usd if total_usd > 0 else 0, align='center', num_fmt='0.0%')
    data_cell(ws5, r, 6, int(row['出口商數']), align='center')

apply_table_style(ws5, sec_b_row + 2, sec_b_row + 1 + len(hs_top), 1, 6, alt_bg='F3E6FF')

# --- Section C: By Trade Method ---
sec_c_row = sec_b_row + 2 + len(hs_top) + 3
ws5.merge_cells(f'A{sec_c_row}:G{sec_c_row}')
sc = ws5[f'A{sec_c_row}']
sc.value = '🚢 C. 貿易方式分析'
sc.font = Font(name='Arial', bold=True, size=12, color='4472C4')
sc.alignment = Alignment(horizontal='left', vertical='center')

trade_hdrs = ['貿易方式', '出貨次數', '佔比%', '總金額(USD)']
for ci, h in enumerate(trade_hdrs, 1):
    hdr(ws5, sec_c_row + 1, ci, h, bg='1F7A4D', size=10)

for ri, row in trade_rpt.iterrows():
    r = sec_c_row + 2 + ri
    data_cell(ws5, r, 1, str(row['贸易方式']))
    data_cell(ws5, r, 2, int(row['出貨次數']), align='center')
    data_cell(ws5, r, 3, row['出貨次數'] / trade_rpt['出貨次數'].sum(), align='center', num_fmt='0.0%')
    data_cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')

apply_table_style(ws5, sec_c_row + 2, sec_c_row + 1 + len(trade_rpt), 1, 4, alt_bg='E2EFDA')

# --- Section D: Importer Top 20 ---
imp_stats = ocean.groupby(['进口商', '目的国']).agg(
    出貨次數=('申报号', 'count'),
    總金額_USD=('发票金额（美元）', 'sum'),
).sort_values('出貨次數', ascending=False).reset_index().head(20)

sec_d_row = sec_c_row + 2 + len(trade_rpt) + 3
ws5.merge_cells(f'A{sec_d_row}:G{sec_d_row}')
sd = ws5[f'A{sec_d_row}']
sd.value = '🏪 D. TOP 20 進口商 (依出貨次數)'
sd.font = Font(name='Arial', bold=True, size=12, color='4472C4')
sd.alignment = Alignment(horizontal='left', vertical='center')

imp_hdrs = ['進口商名稱', '目的國', '出貨次數', '總金額(USD)']
for ci, h in enumerate(imp_hdrs, 1):
    hdr(ws5, sec_d_row + 1, ci, h, bg='2E75B6', size=10)

for ri, row in imp_stats.iterrows():
    r = sec_d_row + 2 + ri
    data_cell(ws5, r, 1, str(row['进口商'])[:45])
    data_cell(ws5, r, 2, str(row['目的国']))
    data_cell(ws5, r, 3, int(row['出貨次數']), align='center')
    data_cell(ws5, r, 4, row['總金額_USD'], align='right', num_fmt='"$"#,##0')

apply_table_style(ws5, sec_d_row + 2, sec_d_row + 1 + len(imp_stats), 1, 4)

set_col_width(ws5, {1:28, 2:10, 3:10, 4:18, 5:10, 6:10, 7:10})

# ============================================================
# Sheet 6: 📁 原始資料
# ============================================================
ws6 = wb.create_sheet('📁 原始資料')
ws6.sheet_view.showGridLines = False

ws6.merge_cells('A1:AH1')
t6 = ws6['A1']
t6.value = '📁 原始海關資料 (含研究狀態標記)'
t6.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
t6.fill = PatternFill('solid', start_color='404040')
t6.alignment = Alignment(horizontal='center', vertical='center')
ws6.row_dimensions[1].height = 28

# Build research status map
status_map = {str(n).strip(): '✅ 已研究' for n in ai_names}

raw_cols = ['研究狀態', '日期', '申报号', '进口商', '目的国', '出口商', '出口商英文',
            '出口商ID', 'HS编码', '商品描述', '数量', '重量', '发票金额（美元）', '单价',
            '贸易方式', '付款方式', '海关名称', '起运港', '目的港', '运输方式', '承运人']

for ci, h in enumerate(raw_cols, 1):
    hdr(ws6, 2, ci, h, bg='404040', size=10)
ws6.row_dimensions[2].height = 24

ocean_raw = ocean.reset_index(drop=True)
for ri, row in ocean_raw.iterrows():
    r = 3 + ri
    exp_name = str(row.get('出口商', '')).strip()
    status = status_map.get(exp_name, '🆕 待開發')
    status_color = '1F7A4D' if status == '✅ 已研究' else 'C55A11'

    c = data_cell(ws6, r, 1, status, align='center', bold=True, color=status_color)
    date_val = row['日期']
    data_cell(ws6, r, 2, date_val.date() if pd.notna(date_val) else '', num_fmt='YYYY-MM-DD')
    data_cell(ws6, r, 3, str(row.get('申报号', '')))
    data_cell(ws6, r, 4, str(row.get('进口商', ''))[:45])
    data_cell(ws6, r, 5, str(row.get('目的国', '')))
    data_cell(ws6, r, 6, str(row.get('出口商', ''))[:45])
    data_cell(ws6, r, 7, str(row.get('出口商英文', ''))[:35] if pd.notna(row.get('出口商英文')) else '')
    data_cell(ws6, r, 8, str(row.get('出口商ID', '')) if pd.notna(row.get('出口商ID')) else '')
    data_cell(ws6, r, 9, str(row.get('HS编码', '')).strip())
    data_cell(ws6, r, 10, str(row.get('商品描述', ''))[:50])
    data_cell(ws6, r, 11, row.get('数量', 0), align='right', num_fmt='#,##0.00')
    data_cell(ws6, r, 12, row.get('重量', 0), align='right', num_fmt='#,##0.00')
    data_cell(ws6, r, 13, row.get('发票金额（美元）', 0), align='right', num_fmt='"$"#,##0.00')
    data_cell(ws6, r, 14, row.get('单价', 0), align='right', num_fmt='"$"#,##0.00')
    data_cell(ws6, r, 15, str(row.get('贸易方式', '')))
    data_cell(ws6, r, 16, str(row.get('付款方式', '')) if pd.notna(row.get('付款方式')) else '')
    data_cell(ws6, r, 17, str(row.get('海关名称', '')) if pd.notna(row.get('海关名称')) else '')
    data_cell(ws6, r, 18, str(row.get('起运港', '')) if pd.notna(row.get('起运港')) else '')
    data_cell(ws6, r, 19, str(row.get('目的港', '')) if pd.notna(row.get('目的港')) else '')
    data_cell(ws6, r, 20, str(row.get('运输方式', '')) if pd.notna(row.get('运输方式')) else '')
    data_cell(ws6, r, 21, str(row.get('承运人', '')) if pd.notna(row.get('承运人')) else '')

# Auto-filter
ws6.auto_filter.ref = f'A2:U{2+len(ocean_raw)}'
freeze(ws6, 'B3')
set_col_width(ws6, {1:12, 2:12, 3:16, 4:35, 5:16, 6:40, 7:32, 8:14,
                     9:16, 10:40, 11:12, 12:12, 13:16, 14:12, 15:10,
                     16:12, 17:18, 18:14, 19:14, 20:14, 21:18})

# ── Save ────────────────────────────────────────────────────────────────────
out = r'C:/Users/kun83/Desktop/EXCEL分析/海關資料分析工具_章魚魷魚Oct2025.xlsx'
wb.save(out)
print('SAVED:', out)
print(f'Sheets: {wb.sheetnames}')
