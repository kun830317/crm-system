import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import pandas as pd, warnings, os
warnings.filterwarnings('ignore')

BASE = r'C:\Users\kun83\Desktop\Kodai\DATA'

all_files = []
for root, dirs, files in os.walk(BASE):
    for f in files:
        if f.endswith('.xls') or f.endswith('.xlsx'):
            all_files.append(os.path.join(root, f))

print(f'共 {len(all_files)} 個檔案\n')
for fpath in all_files:
    rel = fpath[len(BASE):].lstrip(os.sep)
    try:
        raw = pd.read_excel(fpath, sheet_name=0, header=None, nrows=8)
        hrow = None
        for i in range(8):
            row_str = ' '.join([str(v) for v in raw.iloc[i] if pd.notna(v)])
            if '进口商' in row_str or '日期' in row_str:
                hrow = i
                break
        if hrow is not None:
            df_full = pd.read_excel(fpath, sheet_name=0, header=hrow)
            cols = [str(c).strip() for c in df_full.columns if not str(c).startswith('Unnamed')][:5]
            print(f'CUSTOM|{len(df_full)}|{rel}|{cols}')
        else:
            r0 = [str(v)[:25] for v in raw.iloc[0] if pd.notna(v)][:4]
            r1 = [str(v)[:25] for v in raw.iloc[1] if pd.notna(v)][:4] if len(raw) > 1 else []
            print(f'OTHER |{rel}|r0:{r0}|r1:{r1}')
    except Exception as e:
        print(f'ERROR |{rel}|{str(e)[:60]}')
