#!/usr/bin/env python3
"""Auto-download Stockfish for Windows"""
import urllib.request
import zipfile
import os
import sys
import shutil
from pathlib import Path

# Stockfish 17 Windows x86-64 AVX2
URL = "https://github.com/official-stockfish/Stockfish/releases/download/sf_17/stockfish-windows-x86-64-avx2.zip"
DEST = Path(__file__).parent / "stockfish.exe"

def download():
    if DEST.exists():
        print(f"✓ stockfish.exe 已存在：{DEST}")
        return True

    print("下載 Stockfish 17...")
    zip_path = Path(__file__).parent / "stockfish_tmp.zip"

    try:
        def progress(count, block, total):
            pct = int(count * block * 100 / total)
            print(f"\r  進度：{min(pct, 100):3d}%", end='', flush=True)

        urllib.request.urlretrieve(URL, zip_path, reporthook=progress)
        print()

        print("解壓縮...")
        with zipfile.ZipFile(zip_path, 'r') as z:
            names = z.namelist()
            exe = next((n for n in names if n.endswith('.exe') and 'stockfish' in n.lower()), None)
            if not exe:
                raise FileNotFoundError("ZIP 內找不到 stockfish.exe")
            with z.open(exe) as src, open(DEST, 'wb') as dst:
                shutil.copyfileobj(src, dst)

        zip_path.unlink(missing_ok=True)
        print(f"✓ 已安裝到：{DEST}")
        return True

    except Exception as e:
        print(f"\n✗ 下載失敗：{e}")
        if zip_path.exists():
            zip_path.unlink()
        return False

if __name__ == '__main__':
    sys.exit(0 if download() else 1)
