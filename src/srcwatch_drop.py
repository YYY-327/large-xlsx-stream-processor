import json
import time
from datetime import datetime
from pathlib import Path

from src.jsonl_to_xlsx import jsonl_to_xlsx
from src.transform import transform_jsonl
from src.xlsx_to_jsonl import xlsx_to_jsonl

BASE_DIR = Path(__file__).resolve().parent.parent
DROP_DIR = BASE_DIR / "drop_here"
ARCHIVE_DIR = BASE_DIR / "data" / "input_archive"
BACKUP_DIR = BASE_DIR / "data" / "backup"
OUTPUT_DIR = BASE_DIR / "data" / "output"


# ==========================================
# 在這裡直接修改你的資料處理規則（加註、分類、運算）
# ==========================================
def edit_row_rule(row: dict) -> dict:
    # 1. 數值運算範例（請把欄位名稱改成你 Excel 的實際欄名）
    qty = float(row.get("數量") or 0)
    price = float(row.get("單價") or 0)
    subtotal = round(qty * price, 2)

    # 2. 分類範例
    if subtotal >= 10000:
        category = "高價值"
    elif subtotal >= 2000:
        category = "中價值"
    else:
        category = "一般"

    # 3. 加註新欄位或修改現有欄位
    row["小計金額"] = subtotal
    row["自動分類"] = category
    row["處理時間"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return row


def is_file_ready(file_path: Path, wait_sec: float = 1.5) -> bool:
    """確認檔案已經複製/拖曳完成，避免 Excel 還在寫入時就讀取"""
    try:
        size_1 = file_path.stat().st_size
        if size_1 == 0:
            return False
        time.sleep(wait_sec)
        size_2 = file_path.stat().st_size
        return size_1 == size_2
    except OSError:
        return False


def process_xlsx_file(xlsx_path: Path) -> None:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = xlsx_path.stem

    raw_jsonl = BACKUP_DIR / f"{stem}_{timestamp}_raw.jsonl"
    proc_jsonl = BACKUP_DIR / f"{stem}_{timestamp}_processed.jsonl"
    out_xlsx = OUTPUT_DIR / f"{stem}_processed.xlsx"
    archived_xlsx = ARCHIVE_DIR / f"{stem}_{timestamp}.xlsx"

    print(f"\n=== 偵測到新檔案：{xlsx_path.name} ===")
    n_raw = xlsx_to_jsonl(xlsx_path, raw_jsonl, batch_size=5000)
    print(f"[1/3] 備份原始資料：{n_raw} 筆 -> {raw_jsonl.name}")

    n_proc = transform_jsonl(raw_jsonl, proc_jsonl, edit_row_rule)
    print(f"[2/3] 完成欄位運算與分類：{n_proc} 筆 -> {proc_jsonl.name}")

    n_out = jsonl_to_xlsx(proc_jsonl, out_xlsx)
    print(f"[3/3] 匯出結果檔案：{n_out} 筆 -> {out_xlsx}")

    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
    xlsx_path.replace(archived_xlsx)
    print(f"[完成] 原檔已移至歸檔：{archived_xlsx.name}（可隨時拖曳新檔進 drop_here）")


def watch_folder(poll_interval: float = 2.0) -> None:
    DROP_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("==========================================")
    print("Excel 自動拋移處理程式已啟動")
    print(f"請直接把 .xlsx 檔案拖曳或丟進：{DROP_DIR}")
    print("按 Ctrl + C 可停止監聽")
    print("==========================================")

    try:
        while True:
            for item in DROP_DIR.iterdir():
                if not item.is_file():
                    continue
                if item.name.startswith("~$"):
                    continue  # 略過 Excel 暫存檔
                if item.suffix.lower() != ".xlsx":
                    continue

                if is_file_ready(item):
                    process_xlsx_file(item)

            time.sleep(poll_interval)
    except KeyboardInterrupt:
        print("\n已停止監聽。")


if __name__ == "__main__":
    watch_folder()