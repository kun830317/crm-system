# -*- coding: utf-8 -*-
import os, shutil, sys
sys.stdout = __import__('io').TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

src = r"C:\Users\kun83\Desktop\Kodai\DATA"
dst = r"C:\Users\kun83\Desktop\Kodai\海關資料_整理"
os.makedirs(dst, exist_ok=True)

copied = 0

for root, dirs, files in os.walk(src):
    # 不進入目的資料夾
    rel = os.path.relpath(root, src)
    if rel.startswith('海關資料_整理'):
        dirs.clear()
        continue

    for f in files:
        if f.startswith('~$'):
            continue
        ext = os.path.splitext(f)[1].lower()
        if ext not in ('.xls', '.xlsx'):
            continue

        src_path = os.path.join(root, f)
        dst_path = os.path.join(dst, f)

        # 若檔名衝突，加父資料夾前綴
        if os.path.exists(dst_path):
            parent = os.path.basename(root)
            name, ext2 = os.path.splitext(f)
            dst_path = os.path.join(dst, f"{parent}_{f}")

        # 還是衝突就加編號
        counter = 1
        while os.path.exists(dst_path):
            name2, ext2 = os.path.splitext(f)
            parent = os.path.basename(root)
            dst_path = os.path.join(dst, f"{parent}_{name2}_{counter}{ext2}")
            counter += 1

        shutil.copy2(src_path, dst_path)
        copied += 1
        print(f"[{copied:3d}] {os.path.basename(dst_path)}")

print(f"\n完成！共複製 {copied} 個檔案")
print(f"位置：{dst}")
