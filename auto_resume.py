"""
📄 自慢できる履歴書自動化サンプル
- テキストファイルから前半（志望動機・自己PR）と後半（希望職種など）を
  Excelの指定セルに転記
- 顔写真など画像は今回は不要
- Excelテンプレートを使う (厚生労働省履歴書様式例A4)
- DL: https://jsite.mhlw.go.jp/aomori-roudoukyoku/news_topics/topics/_00051.html
- 作成後のファイルはタイムスタンプ付きで保存
  -input_file
  -output_dir
"""


import os
from datetime import datetime
import openpyxl
from openpyxl.styles import Alignment

# -----------------------------
# ファイルパス設定
# -----------------------------
input_file = "input/resume_blank.xlsx"
txt_file = "input/sample.txt"
output_dir = "output"

output_file = "resume_"
name = "yamada_"  # 例: 山田太郎
fileName = output_file + name

os.makedirs(output_dir, exist_ok=True)

# -----------------------------
# TXTファイル読み込み
# -----------------------------
try:
    with open(txt_file, 'r', encoding='utf-8') as f:
        lines = f.readlines()
except FileNotFoundError:
    print(f"{txt_file} が見つかりません。")
    exit()

# -----------------------------
# Excelテンプレート読み込み
# -----------------------------
try:
    wb = openpyxl.load_workbook(input_file)
    ws = wb.active
except FileNotFoundError:
    print(f"{input_file} が見つかりません。")
    exit()

# -----------------------------
# セクションごとに分割（"END"で区切る）
# -----------------------------
sections = []
current = []

for line in lines:
    if line.strip() == "END":
        sections.append(current)
        current = []
    else:
        current.append(line.rstrip())

# -----------------------------
# 前半：志望動機・自己PR（まとめてL33セル）
# -----------------------------
if len(sections) >= 1:
    ws['L33'] = "\n".join(sections[0])
    ws['L33'].alignment = Alignment(wrap_text=True, vertical='top')

# -----------------------------
# 後半：希望職種/勤務地/収入/勤務時間など（L46～セル縦に）
# -----------------------------
if len(sections) >= 2:
    for idx, line in enumerate(sections[1], start=46):
        ws.cell(row=idx, column=12, value=line)  # L列=12列目

# -----------------------------
# 日付をG3セルに自動入力
# -----------------------------
today = datetime.today()
ws['G3'] = today.strftime('%Y年%m月%d日現在')
ws['G3'].alignment = Alignment(horizontal='right')

# -----------------------------
# 保存（タイムスタンプ付き）
# -----------------------------
timestamp = today.strftime('%Y%m%d%H%M%S')
fileName = f"{fileName}_{timestamp}.xlsx"
output_file = os.path.join(output_dir, fileName)
wb.save(output_file)

print(f"✅ 履歴書作成完了: {output_file}")
