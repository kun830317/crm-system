"""
╔══════════════════════════════════════════════════════╗
║  全部海關資料 一鍵分析工具                           ║
║  設定好資料夾路徑後，點兩下 .bat 就能執行            ║
╚══════════════════════════════════════════════════════╝

【使用說明】
  1. 修改下方 SCAN_FOLDERS 加入/移除資料夾
  2. 修改 RESEARCH_FILES 指向您的已研究名單
  3. 執行後自動輸出 Excel 報告到 OUTPUT_FOLDER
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
# ★ 使用者設定區（這裡可以自行新增/移除資料夾）
# ══════════════════════════════════════════════════════════════════════════════

SCAN_FOLDERS = [
    # 要掃描的資料夾（會自動掃描所有子資料夾）
    r'C:\Users\kun83\Desktop\Kodai\DATA',
    r'C:\Users\kun83\Downloads',
    # 如果有其他資料夾，在下面加一行：
    # r'C:\Users\kun83\Desktop\其他資料夾',
]

RESEARCH_FILES = [
    # 已研究名單的檔案路徑與 sheet 名稱
    # 格式: (檔案路徑, sheet名稱 或 None代表自動偵測)
    (r'C:\Users\kun83\Desktop\Kodai\DATA\開發名單\整理\越南出口台灣 整理 排名 紀錄 最初的開始.xls', '完整表格'),
    (r'C:\Users\kun83\Desktop\Kodai\DATA\開發名單\整理\海鮮\Frozen Octopus Squid export data Oct 2025 Kun Sort Information.xls', 'AI'),
    (r'C:\Users\kun83\Desktop\EXCEL分析\海關資料分析工具_章魚魷魚Oct2025.xlsx', '✅ 已研究名單'),
    (r'C:\Users\kun83\Downloads\公司資訊_前110間 整理.xlsx', None),
]

OUTPUT_FOLDER = r'C:\Users\kun83\Desktop\EXCEL分析'

# ══════════════════════════════════════════════════════════════════════════════
# 要跳過的檔案關鍵字（非海關資料的 Excel）
# ══════════════════════════════════════════════════════════════════════════════
SKIP_KEYWORDS = [
    'booking', 'schedule', 'rate', 'tariff', 'charge', 'local charge',
    'surcharge', 'weekly report', 'paking list', 'pack', 'vgm', 'si ',
    'global_port', 'outscraper', 'vinbizlink', 'sourcing', 'vietnam_compan',
    '財富自由', '散貨運費', '試算', 'kun weekly', 'sitc', 'tsl reefer',
    '活頁簿', 'book1', 'cnc rh',
    # 輸出結果本身（避免讀自己）
    'kodai客戶', '海關分析', '海關客戶總表', '全部分析結果',
    '海關費率', '海關資料分析工具',
]

# ══════════════════════════════════════════════════════════════════════════════
# HS碼 → 產業對照
# ══════════════════════════════════════════════════════════════════════════════
HS_INDUSTRY = {
    '03': '🐟 水產/海鮮', '16': '🐟 水產/海鮮(加工)',
    '08': '🍌 水果/農產品', '07': '🥦 蔬菜',
    '09': '☕ 咖啡/胡椒', '21': '🍵 茶/食品',
    '11': '🌿 澱粉/木薯', '17': '🍬 糖/甜味劑',
    '20': '🥫 蔬果加工', '15': '🫒 植物油',
    '23': '🐄 飼料/魚粉', '10': '🌾 穀物',
    '72': '🔧 鋼鐵', '73': '🔩 鋼鐵製品',
    '74': '🔩 銅製品', '76': '🏗 鋁製品',
    '85': '💡 電子/電氣', '84': '⚙️ 機械設備',
    '87': '🚗 汽車零件', '90': '🔬 光學/精密儀器',
    '64': '👟 鞋類', '61': '👕 針織服裝',
    '62': '👗 梭織服裝', '63': '🧣 紡織製品',
    '94': '🪑 家具', '44': '🪵 木材/木製品',
    '39': '🧴 塑膠製品', '40': '🧴 橡膠製品',
    '29': '🧪 化工', '30': '💊 醫藥',
    '48': '📄 紙張/紙品',
}
FILENAME_INDUSTRY = {
    'frozen': '🐟 水產/海鮮', 'seafood': '🐟 水產/海鮮',
    'octopus': '🐟 水產/海鮮', 'squid': '🐟 水產/海鮮',
    'shrimp': '🐟 水產/海鮮', 'tuna': '🐟 水產/海鮮',
    'pangasius': '🐟 水產/海鮮', 'surimi': '🐟 水產/海鮮',
    'fish meal': '🐄 飼料/魚粉', 'fish_meal': '🐄 飼料/魚粉',
    'banana': '🍌 香蕉', 'durian': '🍈 榴蓮',
    'fruit': '🍌 水果/農產品', 'cashew': '🌰 腰果',
    'coffee': '☕ 咖啡', 'pepper': '🌶 胡椒',
    'tapioca': '🌿 木薯澱粉', 'asparagus': '🥦 蘆筍',
    'cabbage': '🥬 高麗菜', 'tea': '🍵 茶葉',
    'steel': '🔧 鋼鐵', 'stainless': '🔧 不銹鋼',
    'hs08': '🍌 水果/農產品', 'hs03': '🐟 水產/海鮮',
    'hs code 16': '🐟 水產/海鮮(加工)',
}
INDUSTRY_MACRO = [
    (['電子', '電氣', '半導體', '電腦', '手機', '通訊'], '💡 電子/電機'),
    (['海鮮', '水產', '冷凍魚', '魚', '蝦', '章魚', '魷魚', '鮪魚', '鯰魚', '魚漿'], '🐟 水產/海鮮'),
    (['飼料', '魚粉'], '🐄 飼料/魚粉'),
    (['咖啡', '胡椒', '腰果'], '☕ 咖啡/農產品'),
    (['茶', '茶葉'], '☕ 茶葉'),
    (['木薯', '澱粉', 'tapioca'], '🌿 澱粉/木薯'),
    (['農產', '蔬果', '蔬菜', '水果', '香蕉', '榴蓮', '蘆筍'], '🌾 農產品'),
    (['鋼', '鐵', '不鏽', '金屬', '銅', '鋁'], '🔧 鋼鐵/金屬'),
    (['機械', '設備', '工業機'], '⚙️ 機械設備'),
    (['塑膠', '橡膠', '樹脂'], '🧴 塑膠/橡膠'),
    (['服裝', '紡織', '成衣', '布料', '針織', '梭織'], '👕 紡織/服裝'),
    (['鞋', '鞋類'], '👟 鞋類'),
    (['家具', '木材', '木製', '木頭', '竹'], '🪑 家具/木材'),
    (['化工', '化學'], '🧪 化工/化學'),
    (['醫藥', '醫療', '藥品'], '💊 醫藥/醫療'),
    (['食品', '飲料', '糖', '澱粉'], '🍱 食品加工'),
    (['光學', '精密', '儀器'], '🔬 光學/精密'),
    (['汽車', '車輛', '零件', '摩托'], '🚗 汽車零件'),
]

def guess_macro(text):
    if not text or str(text) in ('nan', ''):
        return '❓ 未分類'
    t = str(text).lower()
    for kws, macro in INDUSTRY_MACRO:
        if any(kw.lower() in t for kw in kws):
            return macro
    return '🏭 其他製造/貿易'

def hs_to_industry(hs):
    h = str(hs).strip()[:2]
    return HS_INDUSTRY.get(h, '')

def fname_to_industry(fname):
    fl = fname.lower()
    for kw, ind in FILENAME_INDUSTRY.items():
        if kw in fl:
            return ind
    return ''

# ══════════════════════════════════════════════════════════════════════════════
# Step 1: 讀取所有已研究名單
# ══════════════════════════════════════════════════════════════════════════════
print('=' * 60)
print('  全部海關資料一鍵分析工具')
print('=' * 60)
print()
print('[1/7] 讀取已研究名單...')

researched = {}  # name -> info dict

for fpath, sheet_hint in RESEARCH_FILES:
    if not os.path.exists(fpath):
        print(f'   ⚠ 找不到: {os.path.basename(fpath)}')
        continue
    fname = os.path.basename(fpath)
    try:
        xls = pd.ExcelFile(fpath)
        sheets = xls.sheet_names

        # 1) 完整表格（自定義格式，col9~col18）
        if sheet_hint == '完整表格' or '完整表格' in sheets:
            sname = '完整表格'
            raw = pd.read_excel(fpath, sheet_name=sname, header=None)
            count = 0
            for i in range(1, len(raw)):
                row = raw.iloc[i]
                company = str(row.iloc[11]).strip() if pd.notna(row.iloc[11]) else ''
                if not company or company in ('nan', '公司全名', ''):
                    continue
                ind_desc = str(row.iloc[13]).strip() if pd.notna(row.iloc[13]) else ''
                if ind_desc == 'nan': ind_desc = ''
                researched[company] = {
                    '公司全名': company,
                    '國際名稱': str(row.iloc[12]).strip() if pd.notna(row.iloc[12]) else '',
                    '公司國籍': str(row.iloc[10]).strip() if pd.notna(row.iloc[10]) else '',
                    '產業描述': ind_desc,
                    '產業大類': guess_macro(ind_desc),
                    '代表人': str(row.iloc[14]).strip() if pd.notna(row.iloc[14]) else '',
                    '聯繫人': str(row.iloc[15]).strip() if pd.notna(row.iloc[15]) else '',
                    '電話': str(row.iloc[16]).strip() if pd.notna(row.iloc[16]) else '',
                    '地區': str(row.iloc[17]).strip() if pd.notna(row.iloc[17]) else '',
                    '地址': str(row.iloc[18]).strip() if pd.notna(row.iloc[18]) else '',
                    '網站': str(row.iloc[19]).strip() if pd.notna(row.iloc[19]) else '',
                    '聯繫狀態': str(row.iloc[5]).strip() if pd.notna(row.iloc[5]) else '',
                    '來源': fname,
                }
                count += 1
            print(f'   ✅ {fname} [完整表格] → {count} 筆')

        # 2) AI sheet（章魚魷魚格式）
        elif sheet_hint == 'AI' or 'AI' in sheets:
            df_ai = pd.read_excel(fpath, sheet_name='AI', header=0)
            count = 0
            name_col = df_ai.columns[0]
            for _, row in df_ai.iterrows():
                company = str(row.get(name_col, row.iloc[0])).strip()
                if not company or company in ('nan', '搜尋名稱', ''):
                    continue
                if company not in researched:
                    researched[company] = {
                        '公司全名': company,
                        '國際名稱': str(row.get('國際名稱', '')).strip(),
                        '公司國籍': str(row.get('公司國籍', '')).strip(),
                        '產業描述': '🐟 水產/海鮮',
                        '產業大類': '🐟 水產/海鮮',
                        '代表人': str(row.get('代表人', '')).strip(),
                        '聯繫人': str(row.get('聯繫人', '')).strip(),
                        '電話': str(row.get('電話', '')).strip(),
                        '地區': str(row.get('地區', '')).strip(),
                        '地址': str(row.get('地址', '')).strip(),
                        '網站': str(row.get('網站', '')).strip(),
                        '聯繫狀態': '',
                        '來源': fname,
                    }
                    count += 1
            print(f'   ✅ {fname} [AI] → {count} 筆')

        # 3) 已研究名單 sheet（章魚魷魚工具格式）
        elif sheet_hint and sheet_hint in sheets:
            df_r = pd.read_excel(fpath, sheet_name=sheet_hint, header=1)
            count = 0
            name_col = '出口商名稱' if '出口商名稱' in df_r.columns else df_r.columns[1]
            for _, row in df_r.iterrows():
                company = str(row.get(name_col, '')).strip()
                if not company or company in ('nan', ''):
                    continue
                if company not in researched:
                    researched[company] = {
                        '公司全名': company,
                        '國際名稱': str(row.get('國際名稱', '')).strip(),
                        '公司國籍': str(row.get('公司國籍', '')).strip(),
                        '產業描述': '',
                        '產業大類': '❓ 未分類',
                        '代表人': str(row.get('代表人', '')).strip(),
                        '聯繫人': str(row.get('聯繫人', '')).strip(),
                        '電話': str(row.get('電話', '')).strip(),
                        '地區': str(row.get('地區', '')).strip(),
                        '地址': str(row.get('地址', '')).strip(),
                        '網站': str(row.get('網站', '')).strip(),
                        '聯繫狀態': '',
                        '來源': fname,
                    }
                    count += 1
            print(f'   ✅ {fname} [{sheet_hint}] → {count} 筆')

        # 4) 其他（嘗試找公司名稱欄）
        else:
            df_r = pd.read_excel(fpath, sheet_name=0, header=0)
            name_col = None
            for c in df_r.columns:
                if '公司' in str(c) or '名稱' in str(c) or 'Company' in str(c):
                    name_col = c
                    break
            if name_col:
                count = 0
                for _, row in df_r.iterrows():
                    company = str(row[name_col]).strip()
                    if not company or company in ('nan', ''):
                        continue
                    if company not in researched:
                        researched[company] = {
                            '公司全名': company,
                            '國際名稱': '', '公司國籍': '',
                            '產業描述': '', '產業大類': '❓ 未分類',
                            '代表人': '', '聯繫人': '', '電話': '',
                            '地區': '', '地址': '', '網站': '',
                            '聯繫狀態': '', '來源': fname,
                        }
                        count += 1
                print(f'   ✅ {fname} → {count} 筆')

    except Exception as e:
        print(f'   ❌ {fname}: {str(e)[:60]}')

print(f'   → 已研究名單合計: {len(researched):,} 家')

# ══════════════════════════════════════════════════════════════════════════════
# Step 2: 掃描所有資料夾，讀取標準格式海關資料
# ══════════════════════════════════════════════════════════════════════════════
print()
print('[2/7] 掃描所有 Excel 檔案...')

all_custom_files = []
skip_count = 0

for folder in SCAN_FOLDERS:
    if not os.path.exists(folder):
        print(f'   ⚠ 資料夾不存在: {folder}')
        continue
    for root, dirs, files in os.walk(folder):
        for fname in files:
            if not (fname.endswith('.xls') or fname.endswith('.xlsx')):
                continue
            if fname.startswith('~$'):
                continue
            fl = fname.lower()
            if any(kw in fl for kw in SKIP_KEYWORDS):
                skip_count += 1
                continue
            all_custom_files.append((os.path.join(root, fname), folder, fname))

print(f'   找到 {len(all_custom_files)} 個候選檔案（跳過 {skip_count} 個非海關檔案）')

all_frames = []
load_log = []

for fpath, base_folder, fname in all_custom_files:
    rel = fpath[len(base_folder):].lstrip(os.sep)
    try:
        raw = pd.read_excel(fpath, sheet_name=0, header=None, nrows=8)
        # 找表頭行
        hrow = None
        for i in range(8):
            row_str = ' '.join([str(v) for v in raw.iloc[i] if pd.notna(v)])
            if ('出口商' in row_str or '进口商' in row_str) and '日期' in row_str:
                hrow = i
                break
        if hrow is None:
            load_log.append({'資料夾': base_folder, '檔案': rel, '狀態': '略過(非標準格式)', '筆數': 0})
            continue

        df = pd.read_excel(fpath, sheet_name=0, header=hrow)
        df.columns = [str(c).strip() for c in df.columns]

        # 統一欄位名稱
        rename = {}
        for c in df.columns:
            cs = c.strip()
            if '出口商' in cs and 'ID' not in cs and '英文' not in cs and '地址' not in cs and '国' not in cs:
                rename[c] = '出口商'
            elif '出口商英文' in cs: rename[c] = '出口商英文'
            elif '进口商' in cs and '地址' not in cs and '英文' not in cs and '越南' not in cs: rename[c] = '进口商'
            elif '进口商（越南语' in cs: rename[c] = '进口商'
            elif '目的国' in cs or '目的國' in cs: rename[c] = '目的国'
            elif 'HS' in cs and ('编码' in cs or '碼' in cs): rename[c] = 'HS编码'
            elif '发票金额' in cs or ('金額' in cs and '美元' in cs): rename[c] = '金额_USD'
            elif '日期' in cs: rename[c] = '日期'
            elif '申报号' in cs: rename[c] = '申报号'
            elif '贸易方式' in cs or '貿易方式' in cs: rename[c] = '贸易方式'
            elif '数量' in cs and '单位' not in cs: rename[c] = '数量'
            elif '单价' in cs: rename[c] = '单价'
        df = df.rename(columns=rename)

        # 需要至少有出口商欄位
        if '出口商' not in df.columns:
            load_log.append({'資料夾': base_folder, '檔案': rel, '狀態': '略過(無出口商欄)', '筆數': 0})
            continue

        df['出口商'] = df['出口商'].astype(str).str.strip()
        df = df[df['出口商'].notna() & (df['出口商'] != 'nan') & (df['出口商'] != '')].copy()

        if '日期' in df.columns:
            df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
        for num_col in ['金额_USD', '数量', '单价']:
            if num_col in df.columns:
                df[num_col] = pd.to_numeric(df[num_col], errors='coerce').fillna(0)
            else:
                df[num_col] = 0
        if 'HS编码' in df.columns:
            df['HS编码'] = df['HS编码'].astype(str).str.strip()
        else:
            df['HS编码'] = ''
        if '进口商' not in df.columns:
            df['进口商'] = ''
        if '目的国' not in df.columns:
            df['目的国'] = ''

        df['_來源資料夾'] = os.path.basename(base_folder)
        df['_來源檔'] = rel
        df['_檔案產業'] = fname_to_industry(fname.lower())

        all_frames.append(df)
        load_log.append({'資料夾': base_folder, '檔案': rel, '狀態': '✅ 載入', '筆數': len(df)})

    except Exception as e:
        load_log.append({'資料夾': base_folder, '檔案': rel, '狀態': f'❌ {str(e)[:40]}', '筆數': 0})

loaded = [x for x in load_log if '✅' in x['狀態']]
print(f'   成功載入: {len(loaded)} 個檔案')
skipped = [x for x in load_log if '略過' in x['狀態']]
print(f'   略過(非標準): {len(skipped)} 個')
errors = [x for x in load_log if '❌' in x['狀態']]
print(f'   錯誤: {len(errors)} 個')

# ══════════════════════════════════════════════════════════════════════════════
# Step 3: 合併 + 去重
# ══════════════════════════════════════════════════════════════════════════════
print()
print('[3/7] 合併資料並去除重複...')
master = pd.concat(all_frames, ignore_index=True, sort=False)
print(f'   合併前: {len(master):,} 筆')

# 去除完全重複的申报号（同一票海關單只算一次）
if '申报号' in master.columns:
    master['申报号'] = master['申报号'].astype(str).str.strip()
    before = len(master)
    master = master.drop_duplicates(subset=['申报号', '出口商'], keep='first')
    print(f'   去重後: {len(master):,} 筆（移除 {before-len(master):,} 筆重複）')

date_min = master['日期'].min().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'
date_max = master['日期'].max().strftime('%Y-%m-%d') if master['日期'].notna().any() else 'N/A'
total_usd = master['金额_USD'].sum()
print(f'   資料期間: {date_min} ~ {date_max}')
print(f'   總金額: ${total_usd:,.0f} USD')

# ══════════════════════════════════════════════════════════════════════════════
# Step 4: 出口商彙總 + 產業分類
# ══════════════════════════════════════════════════════════════════════════════
print()
print('[4/7] 分析出口商並分類產業...')

grp = master.groupby('出口商').agg(
    總出貨票數=('申报号', 'count') if '申报号' in master.columns else ('出口商', 'count'),
    總金額_USD=('金额_USD', 'sum'),
    進口商數=('进口商', 'nunique'),
    目的國清單=('目的国', lambda x: ' | '.join(sorted(set(v for v in x.dropna() if v not in ('nan',''))))[:80]),
    目的國數=('目的国', 'nunique'),
    主要HS碼=('HS编码', lambda x: x.value_counts().index[0] if len(x)>0 and x.value_counts().index[0] not in ('nan','') else ''),
    最後出貨日=('日期', 'max'),
    最早出貨日=('日期', 'min'),
    涉及檔案數=('_來源檔', 'nunique'),
    來源資料夾=('_來源資料夾', lambda x: ' | '.join(sorted(set(x.dropna())))),
    _檔案產業=('_檔案產業', 'first'),
).reset_index()

# 為每家出口商分類
rows = []
for _, row in grp.iterrows():
    name = str(row['出口商']).strip()

    # 查已研究（精確 + 前25字匹配）
    res_info = researched.get(name)
    if not res_info:
        for rn, ri in researched.items():
            if len(name) > 10 and len(rn) > 10 and name[:25] == rn[:25]:
                res_info = ri
                break

    status = '✅ 已研究' if res_info else '🆕 待研究'

    if res_info:
        ind_desc = res_info.get('產業描述', '')
        ind_macro = res_info.get('產業大類', '❓ 未分類')
    else:
        # 推測：HS碼 > 檔名
        ind_desc = hs_to_industry(row.get('主要HS碼', '')) or row.get('_檔案產業', '')
        ind_macro = guess_macro(ind_desc) if ind_desc else '❓ 未分類'

    entry = {
        '出口商': name,
        '研究狀態': status,
        '產業大類': ind_macro,
        '產業描述': ind_desc,
        '總出貨票數': int(row['總出貨票數']),
        '總金額_USD': row['總金額_USD'],
        '進口商數': int(row['進口商數']),
        '目的國清單': row['目的國清單'],
        '目的國數': int(row['目的國數']),
        '主要HS碼': str(row['主要HS碼']).strip(),
        '最後出貨日': row['最後出貨日'],
        '最早出貨日': row['最早出貨日'],
        '涉及檔案數': int(row['涉及檔案數']),
        '來源資料夾': row['來源資料夾'],
    }
    for k in ('國際名稱','公司國籍','代表人','聯繫人','電話','地區','地址','網站','聯繫狀態'):
        entry[k] = res_info.get(k, '') if res_info else ''
    rows.append(entry)

df_exp = pd.DataFrame(rows)
df_exp['重要度'] = pd.cut(df_exp['總出貨票數'],
    bins=[0,10,30,60,150,99999],
    labels=['⭐ 低','⭐⭐ 中低','⭐⭐⭐ 中','⭐⭐⭐⭐ 高','⭐⭐⭐⭐⭐ 極高'])
df_exp = df_exp.sort_values(['產業大類','總出貨票數'], ascending=[True,False]).reset_index(drop=True)

already_df = df_exp[df_exp['研究狀態'] == '✅ 已研究']
new_df = df_exp[df_exp['研究狀態'] == '🆕 待研究']

industry_stat = df_exp.groupby('產業大類').agg(
    客戶數=('出口商','count'),
    已研究=('研究狀態', lambda x: (x=='✅ 已研究').sum()),
    待研究=('研究狀態', lambda x: (x=='🆕 待研究').sum()),
    總票數=('總出貨票數','sum'),
    總金額=('總金額_USD','sum'),
).sort_values('總票數', ascending=False).reset_index()

print(f'   出口商總數: {len(df_exp):,} 家')
print(f'   ✅ 已研究: {len(already_df):,} 家')
print(f'   🆕 待研究: {len(new_df):,} 家')
print(f'   產業大類: {df_exp["產業大類"].nunique()} 種')

# ══════════════════════════════════════════════════════════════════════════════
# 樣式輔助函數
# ══════════════════════════════════════════════════════════════════════════════
def H(ws, row, col, val, bg='1F3864', fg='FFFFFF', sz=10, align='center', bold=True):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, size=sz, color=fg)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def C(ws, row, col, val, bold=False, align='left', fmt=None, color='000000', sz=10):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name='Arial', bold=bold, size=sz, color=color)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False)
    if fmt: c.number_format = fmt
    return c

def TB():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)

def stripe(ws, r1, r2, c1, c2, alt='EBF3FB'):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            cc = ws.cell(r, c)
            if r % 2 == 0:
                cc.fill = PatternFill('solid', start_color=alt)
            cc.border = TB()

def W(ws, d):
    for c, w in d.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def banner(ws, merge, text, bg='1F3864', sz=14, h=36):
    ws.merge_cells(merge)
    st = merge.split(':')[0]
    rn = int(''.join(filter(str.isdigit, st)))
    c = ws[st]
    c.value = text
    c.font = Font(name='Arial', bold=True, size=sz, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[rn].height = h

def sec_hdr(ws, row, ncols, text, bg='2F5496'):
    ws.merge_cells(f'A{row}:{get_column_letter(ncols)}{row}')
    c = ws[f'A{row}']
    c.value = text
    c.font = Font(name='Arial', bold=True, size=11, color='FFFFFF')
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22

# ══════════════════════════════════════════════════════════════════════════════
# 建立 Excel 報告
# ══════════════════════════════════════════════════════════════════════════════
print()
print('[5/7] 建立 Excel 報告...')
wb = openpyxl.Workbook()
today = pd.Timestamp.now().strftime('%Y-%m-%d')

# ────────────────────────────────────────────────────────────────────────────
# Sheet 1: 📊 總覽儀表板
# ────────────────────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = '📊 總覽儀表板'
ws1.sheet_view.showGridLines = False

banner(ws1,'A1:Q1', '🌐 全部海關資料 一鍵分析報告', bg='1F3864', sz=20, h=50)
banner(ws1,'A2:Q2',
    f'掃描資料夾: {len(SCAN_FOLDERS)} 個  |  資料期間: {date_min} ~ {date_max}  |  製表日期: {today}',
    bg='2E5090', sz=10, h=20)

# KPI 卡片
kpis = [
    ('A4','D5','🏭 出口商（客戶）總數', f'{len(df_exp):,}','1F3864'),
    ('E4','H5','✅ 已研究', f'{len(already_df):,}','375623'),
    ('I4','L5','🆕 待研究', f'{len(new_df):,}','C55A11'),
    ('M4','P5','🏷️ 產業大類數', f'{df_exp["產業大類"].nunique()}','7030A0'),
    ('Q4','Q5','📁 資料檔數', f'{master["_來源檔"].nunique()}','5B9BD5'),
]
for s,e,lbl,val,col in kpis:
    ws1.merge_cells(f'{s}:{e}')
    c = ws1[s]
    c.value = f'{lbl}\n{val}'
    c.font = Font(name='Arial',bold=True,size=12,color='FFFFFF')
    c.fill = PatternFill('solid',start_color=col)
    c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
for r in [4,5]: ws1.row_dimensions[r].height = 46

kpis2 = [
    ('A6','D7','📋 總出貨票數(去重後)', f'{len(master):,}','2E75B6'),
    ('E6','H7','💰 總金額(USD)', f'${total_usd:,.0f}','4472C4'),
    ('I6','L7','🌍 目的國數', f'{master["目的国"].nunique() if "目的国" in master.columns else "N/A"}','70AD47'),
    ('M6','P7','📅 最新資料日期', date_max,'404040'),
    ('Q6','Q7','研究覆蓋率', f'{len(already_df)/max(len(df_exp),1):.0%}','375623'),
]
for s,e,lbl,val,col in kpis2:
    ws1.merge_cells(f'{s}:{e}')
    c = ws1[s]
    c.value = f'{lbl}\n{val}'
    c.font = Font(name='Arial',bold=True,size=11,color='FFFFFF')
    c.fill = PatternFill('solid',start_color=col)
    c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
for r in [6,7]: ws1.row_dimensions[r].height = 42

# 產業統計表
sec_hdr(ws1, 9, 9, '🏷️ 產業大類分布 — 客戶數 / 研究狀態 / 出貨量')
for ci,h in enumerate(['產業大類','客戶總數','✅已研究','🆕待研究','研究率','總出貨票數','總金額(USD)','佔總金額%','平均票數/客戶'],1):
    H(ws1, 10, ci, h, bg='1F3864', sz=10)
ws1.row_dimensions[10].height = 24

total_usd_all = df_exp['總金額_USD'].sum()
for ri, row in industry_stat.iterrows():
    r = 11 + ri
    rate = row['已研究']/max(row['客戶數'],1)
    avg_t = row['總票數']/max(row['客戶數'],1)
    C(ws1,r,1,row['產業大類'],bold=True)
    C(ws1,r,2,int(row['客戶數']),align='center',bold=True)
    C(ws1,r,3,int(row['已研究']),align='center',color='375623',bold=True)
    C(ws1,r,4,int(row['待研究']),align='center',color='C55A11')
    C(ws1,r,5,rate,align='center',fmt='0%')
    C(ws1,r,6,int(row['總票數']),align='center')
    C(ws1,r,7,row['總金額'],align='right',fmt='"$"#,##0')
    C(ws1,r,8,row['總金額']/max(total_usd_all,1),align='center',fmt='0.0%')
    C(ws1,r,9,round(avg_t,1),align='center')
    if r%2==0:
        for c in range(1,10): ws1.cell(r,c).fill=PatternFill('solid',start_color='DCE6F1')
    for c in range(1,10): ws1.cell(r,c).border=TB()

total_row = 11+len(industry_stat)
H(ws1,total_row,1,'合計',bg='1F3864',sz=10)
C(ws1,total_row,2,len(df_exp),align='center',bold=True)
C(ws1,total_row,3,len(already_df),align='center',color='375623',bold=True)
C(ws1,total_row,4,len(new_df),align='center',color='C55A11',bold=True)
C(ws1,total_row,5,len(already_df)/max(len(df_exp),1),align='center',fmt='0%',bold=True)
C(ws1,total_row,6,int(df_exp['總出貨票數'].sum()),align='center',bold=True)
C(ws1,total_row,7,total_usd_all,align='right',fmt='"$"#,##0',bold=True)
for c in range(1,10): ws1.cell(total_row,c).border=TB()

# Top 20
t20_row = total_row + 3
sec_hdr(ws1, t20_row, 9, '🏆 TOP 20 出口商（依出貨票數）', bg='2E5090')
for ci,h in enumerate(['排名','研究狀態','出口商名稱','產業大類','票數','金額(USD)','目的國','最後出貨日','重要度'],1):
    H(ws1,t20_row+1,ci,h,bg='2E5090',sz=10)
ws1.row_dimensions[t20_row+1].height=24

top20 = df_exp.sort_values('總出貨票數',ascending=False).head(20).reset_index(drop=True)
for ri,row in top20.iterrows():
    r = t20_row+2+ri
    sc = '375623' if row['研究狀態']=='✅ 已研究' else 'C55A11'
    C(ws1,r,1,ri+1,align='center',bold=True)
    C(ws1,r,2,row['研究狀態'],align='center',bold=True,color=sc)
    C(ws1,r,3,str(row['出口商'])[:55])
    C(ws1,r,4,str(row['產業大類']))
    C(ws1,r,5,int(row['總出貨票數']),align='center',bold=True)
    C(ws1,r,6,row['總金額_USD'],align='right',fmt='"$"#,##0')
    C(ws1,r,7,str(row['目的國清單'])[:30])
    d=row['最後出貨日']
    C(ws1,r,8,d.date() if pd.notna(d) else '',fmt='YYYY-MM-DD')
    C(ws1,r,9,str(row['重要度']),align='center')

stripe(ws1, t20_row+2, t20_row+21, 1, 9)
W(ws1,{1:6,2:12,3:55,4:22,5:10,6:16,7:30,8:14,9:16,10:2,11:2,12:2,13:2,14:2,15:2,16:2,17:2})

# ────────────────────────────────────────────────────────────────────────────
# Sheet 2: 🏷️ 產業分類總表
# ────────────────────────────────────────────────────────────────────────────
print('[6/7] 寫入各分頁...')
ws2 = wb.create_sheet('🏷️ 產業分類總表')
ws2.sheet_view.showGridLines = False
banner(ws2,f'A1:R1',f'🏷️ 出口商產業分類總表   共 {len(df_exp):,} 家（依產業 → 票數排序）',bg='1F3864',sz=14,h=32)

h2=['排名','研究狀態','產業大類','產業描述','出口商名稱','國際名稱','公司國籍',
    '總出貨票數','總金額(USD)','進口商數','目的國','最後出貨日',
    '重要度','代表人','電話','地區','地址','聯繫狀態']
for ci,h in enumerate(h2,1): H(ws2,2,ci,h,bg='1F3864',sz=9)
ws2.row_dimensions[2].height=26

cur_sector = None
rn = 3
for ri, row in df_exp.iterrows():
    sec = row['產業大類']
    if sec != cur_sector:
        cur_sector = sec
        cnt = (df_exp['產業大類']==sec).sum()
        a_cnt = ((df_exp['產業大類']==sec)&(df_exp['研究狀態']=='✅ 已研究')).sum()
        ws2.merge_cells(f'A{rn}:R{rn}')
        c=ws2[f'A{rn}']
        c.value=f'  {sec}   ({cnt}家 | ✅已研究 {a_cnt} | 🆕待研究 {cnt-a_cnt})'
        c.font=Font(name='Arial',bold=True,size=11,color='FFFFFF')
        c.fill=PatternFill('solid',start_color='2F5496')
        c.alignment=Alignment(horizontal='left',vertical='center')
        ws2.row_dimensions[rn].height=20
        rn+=1
    sc='375623' if row['研究狀態']=='✅ 已研究' else 'C55A11'
    C(ws2,rn,1,ri+1,align='center',bold=True)
    C(ws2,rn,2,row['研究狀態'],align='center',bold=True,color=sc)
    C(ws2,rn,3,str(row['產業大類']))
    C(ws2,rn,4,str(row['產業描述'])[:60],sz=9)
    C(ws2,rn,5,str(row['出口商'])[:60])
    C(ws2,rn,6,str(row.get('國際名稱',''))[:40])
    C(ws2,rn,7,str(row.get('公司國籍','')),align='center')
    C(ws2,rn,8,int(row['總出貨票數']),align='center',bold=True)
    C(ws2,rn,9,row['總金額_USD'],align='right',fmt='"$"#,##0')
    C(ws2,rn,10,int(row['進口商數']),align='center')
    C(ws2,rn,11,str(row['目的國清單'])[:35])
    d=row['最後出貨日']
    C(ws2,rn,12,d.date() if pd.notna(d) else '',fmt='YYYY-MM-DD')
    C(ws2,rn,13,str(row['重要度']),align='center')
    C(ws2,rn,14,str(row.get('代表人',''))[:20])
    C(ws2,rn,15,str(row.get('電話',''))[:20])
    C(ws2,rn,16,str(row.get('地區',''))[:15])
    addr=str(row.get('地址',''))
    C(ws2,rn,17,addr[:40] if addr!='nan' else '',sz=8)
    C(ws2,rn,18,str(row.get('聯繫狀態','')),align='center')
    if rn%2==0:
        for c in range(1,19):
            if ws2.cell(rn,c).fill.start_color.rgb in ('00000000','FFFFFFFF',''):
                ws2.cell(rn,c).fill=PatternFill('solid',start_color='EBF3FB')
    for c in range(1,19): ws2.cell(rn,c).border=TB()
    rn+=1

ws2.freeze_panes='E3'
ws2.auto_filter.ref=f'A2:R2'
W(ws2,{1:6,2:12,3:22,4:55,5:55,6:38,7:10,8:10,9:16,10:8,11:35,12:14,13:16,14:20,15:20,16:15,17:40,18:12})

# Sheet 3: ✅ 已研究
ws3=wb.create_sheet('✅ 已研究')
ws3.sheet_view.showGridLines=False
banner(ws3,f'A1:Q1',f'✅ 已研究出口商   共 {len(already_df):,} 家',bg='375623',sz=14,h=32)
h3=['排名','產業大類','產業描述','出口商名稱','國際名稱','公司國籍','總出貨票數','總金額(USD)',
    '目的國','最後出貨日','重要度','代表人','聯繫人','電話','地區','地址','網站','聯繫狀態']
for ci,h in enumerate(h3,1): H(ws3,2,ci,h,bg='375623',sz=9)
ws3.row_dimensions[2].height=26

sorted_a=already_df.sort_values('總出貨票數',ascending=False).reset_index(drop=True)
for ri,row in sorted_a.iterrows():
    r=3+ri
    C(ws3,r,1,ri+1,align='center',bold=True)
    C(ws3,r,2,str(row['產業大類']))
    C(ws3,r,3,str(row['產業描述'])[:60],sz=9)
    C(ws3,r,4,str(row['出口商'])[:60])
    C(ws3,r,5,str(row.get('國際名稱',''))[:40])
    C(ws3,r,6,str(row.get('公司國籍','')),align='center')
    C(ws3,r,7,int(row['總出貨票數']),align='center',bold=True)
    C(ws3,r,8,row['總金額_USD'],align='right',fmt='"$"#,##0')
    C(ws3,r,9,str(row['目的國清單'])[:35])
    d=row['最後出貨日']
    C(ws3,r,10,d.date() if pd.notna(d) else '',fmt='YYYY-MM-DD')
    C(ws3,r,11,str(row['重要度']),align='center')
    C(ws3,r,12,str(row.get('代表人',''))[:20])
    C(ws3,r,13,str(row.get('聯繫人',''))[:20])
    C(ws3,r,14,str(row.get('電話',''))[:20])
    C(ws3,r,15,str(row.get('地區',''))[:15])
    addr=str(row.get('地址',''))
    C(ws3,r,16,addr[:45] if addr!='nan' else '',sz=8)
    C(ws3,r,17,str(row.get('網站',''))[:30])
    C(ws3,r,18,str(row.get('聯繫狀態','')),align='center')

if len(sorted_a)>0:
    stripe(ws3,3,2+len(sorted_a),1,18,alt='E2EFDA')
ws3.freeze_panes='D3'
ws3.auto_filter.ref=f'A2:R{2+len(sorted_a)}'
W(ws3,{1:6,2:22,3:55,4:55,5:38,6:10,7:10,8:16,9:35,10:14,11:16,12:20,13:20,14:20,15:15,16:45,17:30,18:12})

# Sheet 4: 🆕 待研究
ws4=wb.create_sheet('🆕 待研究')
ws4.sheet_view.showGridLines=False
banner(ws4,f'A1:M1',f'🆕 待研究出口商   共 {len(new_df):,} 家（依票數排序）',bg='C55A11',sz=14,h=32)
h4=['排名','產業大類','推測產業','出口商名稱','總出貨票數','總金額(USD)',
    '目的國','最後出貨日','重要度','主要HS碼','進口商數','聯繫人（待填）','備註']
for ci,h in enumerate(h4,1): H(ws4,2,ci,h,bg='C55A11',sz=9)
ws4.row_dimensions[2].height=26

sorted_n=new_df.sort_values('總出貨票數',ascending=False).reset_index(drop=True)
for ri,row in sorted_n.iterrows():
    r=3+ri
    C(ws4,r,1,ri+1,align='center',bold=True)
    C(ws4,r,2,str(row['產業大類']))
    C(ws4,r,3,str(row['產業描述'])[:50],sz=9)
    C(ws4,r,4,str(row['出口商'])[:60])
    C(ws4,r,5,int(row['總出貨票數']),align='center',bold=True)
    C(ws4,r,6,row['總金額_USD'],align='right',fmt='"$"#,##0')
    C(ws4,r,7,str(row['目的國清單'])[:35])
    d=row['最後出貨日']
    C(ws4,r,8,d.date() if pd.notna(d) else '',fmt='YYYY-MM-DD')
    C(ws4,r,9,str(row['重要度']),align='center')
    C(ws4,r,10,str(row['主要HS碼'])[:12])
    C(ws4,r,11,int(row['進口商數']),align='center')

if len(sorted_n)>0:
    stripe(ws4,3,2+len(sorted_n),1,13,alt='FCE4D6')
ws4.freeze_panes='D3'
ws4.auto_filter.ref=f'A2:M{2+len(sorted_n)}'
W(ws4,{1:6,2:22,3:48,4:55,5:10,6:16,7:35,8:14,9:16,10:14,11:8,12:22,13:25})

# Sheet 5: 📁 資料檔清單
ws5=wb.create_sheet('📁 資料檔清單')
ws5.sheet_view.showGridLines=False
banner(ws5,'A1:F1','📁 整合資料檔清單',bg='404040',sz=13,h=28)
for ci,h in enumerate(['資料夾','檔案路徑','狀態','筆數'],1):
    H(ws5,2,ci,h,bg='404040',sz=10)
ws5.row_dimensions[2].height=22

for ri,log in enumerate(load_log):
    r=3+ri
    C(ws5,r,1,log['資料夾'],sz=8)
    C(ws5,r,2,log['檔案'][:70],sz=8)
    s=log['狀態']
    sc='375623' if '✅' in s else ('C55A11' if '❌' in s else '808080')
    C(ws5,r,3,s,color=sc,sz=9)
    C(ws5,r,4,int(log['筆數']) if log['筆數'] else 0,align='right',fmt='#,##0')
    if r%2==0:
        for c in range(1,5): ws5.cell(r,c).fill=PatternFill('solid',start_color='F2F2F2')
    for c in range(1,5): ws5.cell(r,c).border=TB()

W(ws5,{1:35,2:65,3:18,4:10})

# ══════════════════════════════════════════════════════════════════════════════
# 儲存
# ══════════════════════════════════════════════════════════════════════════════
out_name = f'全部分析結果_{pd.Timestamp.now().strftime("%Y%m%d_%H%M")}.xlsx'
out_path = os.path.join(OUTPUT_FOLDER, out_name)
print(f'[7/7] 儲存: {out_path}')
wb.save(out_path)

print(f"""
╔════════════════════════════════════════════════════════╗
║  ✅ 全部分析完成！
╠════════════════════════════════════════════════════════╣
║  輸出: {out_name}
║  位置: {OUTPUT_FOLDER}
║
║  📊 統計摘要
║  ─────────────────────────────────────────────────
║  掃描資料夾: {len(SCAN_FOLDERS)} 個
║  載入檔案數: {len(loaded)} 個
║  總出貨票數(去重): {len(master):,} 筆
║  資料期間: {date_min} ~ {date_max}
║  總金額(USD): ${total_usd:,.0f}
║
║  出口商總數: {len(df_exp):,} 家
║    ✅ 已研究: {len(already_df):,} 家 ({len(already_df)/max(len(df_exp),1):.0%})
║    🆕 待研究: {len(new_df):,} 家
║  產業大類: {df_exp['產業大類'].nunique()} 種
╚════════════════════════════════════════════════════════╝
""")
