#!/usr/bin/env python3
"""写真フォルダの一覧を作る（撮影日時・向き・サイズ）。旅程と照らして写真を場所ごとに振り分ける下準備。
使い方: python3 photo-index.py 写真フォルダ [出力.json]
"""
import sys, json, os
from PIL import Image, ExifTags, ImageOps

TAGS = {v: k for k, v in ExifTags.TAGS.items()}
folder = sys.argv[1]
out = sys.argv[2] if len(sys.argv) > 2 else None
rows = []
for name in sorted(os.listdir(folder)):
    if not name.lower().endswith(('.jpg', '.jpeg', '.png', '.heic', '.webp')):
        continue
    path = os.path.join(folder, name)
    try:
        im = Image.open(path)
        exif = im.getexif()
        dt = exif.get(TAGS['DateTimeOriginal']) or exif.get_ifd(0x8769).get(TAGS['DateTimeOriginal']) or exif.get(TAGS['DateTime'])
        im2 = ImageOps.exif_transpose(im)
        w, h = im2.size
        rows.append({'file': name, 'datetime': dt, 'width': w, 'height': h,
                     'orientation': 'yoko' if w > h * 1.1 else ('tate' if h > w * 1.1 else 'square')})
    except Exception as e:
        rows.append({'file': name, 'error': str(e)})
rows.sort(key=lambda r: r.get('datetime') or '9999')
for r in rows:
    print(f"{r.get('datetime') or '日時不明':20} {r.get('orientation','?'):6} {r['file']}")
if out:
    json.dump(rows, open(out, 'w'), ensure_ascii=False, indent=1)
