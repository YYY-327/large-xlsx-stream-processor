from src.jsonl_to_xlsx import jsonl_to_xlsx
from src.transform import sample_business_rule, transform_jsonl
from src.xlsx_to_jsonl import xlsx_to_jsonl


def run_pipeline(input_xlsx: str, output_xlsx: str) -> None:
    raw_jsonl = "data/backup/raw_backup.jsonl"
    processed_jsonl = "data/backup/processed_backup.jsonl"

    n_raw = xlsx_to_jsonl(input_xlsx, raw_jsonl, batch_size=5000)
    print(f"1. 已備份原始資料：{n_raw} 筆 -> {raw_jsonl}")

    n_proc = transform_jsonl(raw_jsonl, processed_jsonl, sample_business_rule)
    print(f"2. 已完成欄位運算與分類：{n_proc} 筆 -> {processed_jsonl}")

    n_out = jsonl_to_xlsx(processed_jsonl, output_xlsx)
    print(f"3. 已匯出最終 XLSX：{n_out} 筆 -> {output_xlsx}")


if __name__ == "__main__":
    run_pipeline("data/input/source.xlsx", "data/output/result.xlsx")
