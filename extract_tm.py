import os
import shutil
from tkinter import Tk, filedialog
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

# ========= 設定 =========
TEMPLATE_PATH = r"C:\Users\june2\Desktop\研究関連\Tm Analyzer-SHIMADZU.xlsx"
SHEET_NAME = None   # 例: "TmGraph" に固定する場合は文字列指定
START_ROW = 2
END_ROW = 82        # ← 吸光度を入れる範囲は2〜82行目
START_COL_LETTER = 'B'   # B列から（B〜K = 最大10列）
MAX_SERIES = 10
LABEL_START_LETTER = 'M' # M1, N1, ... にラベル
# =======================

def next_col(col_letter, offset):
    base = column_index_from_string(col_letter)
    return get_column_letter(base + offset)

def parse_absorbance_from_txt(path):
    """1行ずつ手動パース。カンマで分割し右側をfloat化。非数値は捨てる。"""
    vals = []
    with open(path, 'r', encoding='utf-8', errors='ignore') as f:
        for line in f:
            line = line.replace('\ufeff', '').strip()
            if not line:
                continue
            parts = [p.strip() for p in line.split(',')]
            if len(parts) < 2:
                continue
            try:
                v = float(parts[1])
                vals.append(v)
            except ValueError:
                continue
    return vals

# --- 1️⃣ txtファイルをGUIで選択 ---
root = Tk()
root.withdraw()
txt_paths = filedialog.askopenfilenames(
    title="Tm測定結果のtxtファイルを選択（複数可）",
    filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
)
if not txt_paths:
    print("❌ ファイル未選択。終了します。")
    raise SystemExit
print("✅ 選択:", txt_paths)

# --- 2️⃣ 出力ファイル末尾を指定 ---
suffix_user = input("出力ファイル名の末尾（例: 20251108 や test など）: ").strip() or "output"

# --- 3️⃣ 元テンプレートをコピーして出力ファイル作成 ---
base_dir = os.path.dirname(TEMPLATE_PATH)
base_name = os.path.splitext(os.path.basename(TEMPLATE_PATH))[0]
output_path = os.path.join(base_dir, f"{base_name}-tm-{suffix_user}.xlsx")

shutil.copy2(TEMPLATE_PATH, output_path)
print(f"✅ テンプレートをコピーしました: {output_path}")

# --- 4️⃣ コピーしたExcelを開く ---
wb = load_workbook(output_path)
ws = wb[SHEET_NAME] if SHEET_NAME and SHEET_NAME in wb.sheetnames else wb.active

# --- 5️⃣ B2〜K82 のデータ部分だけクリア（B83〜の基準値や数式は保持） ---
for col_idx in range(column_index_from_string('B'), column_index_from_string('K') + 1):
    col_letter = get_column_letter(col_idx)
    for r in range(START_ROW, END_ROW + 1):
        ws[f"{col_letter}{r}"].value = None

print("🧹 データ範囲(B2〜K82)をクリアしました。")

# --- 6️⃣ 各txtを上詰めで書き込み + ラベルをM1〜にセット ---
max_rows = END_ROW - START_ROW + 1
for i, path in enumerate(txt_paths):
    if i >= MAX_SERIES:
        print(f"⚠️ 最大{MAX_SERIES}本なのでスキップ: {path}")
        break

    vals = parse_absorbance_from_txt(path)
    col_letter = next_col(START_COL_LETTER, i)

    # 吸光度をB2〜B82などに上詰めで書き込み
    for idx, v in enumerate(vals[:max_rows]):
        ws[f"{col_letter}{START_ROW + idx}"].value = v

    # ラベル（M1, N1, ...）にファイル名（拡張子なし）
    label_col = next_col(LABEL_START_LETTER, i)
    ws[f"{label_col}1"].value = os.path.splitext(os.path.basename(path))[0]

print("✅ 吸光度データをB2〜K82に反映しました。")

# --- 7️⃣ 保存 ---
wb.save(output_path)
print(f"🎉 出力完了: {output_path}")
