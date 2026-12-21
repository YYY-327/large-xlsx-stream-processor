import json
from pathlib import Path
from openpyxl import load_workbook


def xlsx_to_jsonl(
    xlsx_path: str | Path,
    jsonl_path: str | Path,
    sheet_name: str | None = None,
    batch_size: int = 5000,
) -> int:
    xlsx_path = Path(xlsx_path)
    jsonl_path = Path(jsonl_path)
    jsonl_path.parent.mkdir(parents=True, exist_ok=True)

    wb = load_workbook(filename=xlsx_path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active

    rows_iter = ws.iter_rows(values_only=True)
    headers = next(rows_iter, None)
    if not headers:
        wb.close()
        return 0

    clean_headers = [
        str(h).strip() if h is not None else f"col_{idx}"
        for idx, h in enumerate(headers)
    ]

    total_written = 0
    buffer: list[str] = []

    try:
        with jsonl_path.open("w", encoding="utf-8") as f:
            for row in rows_iter:
                # 跳過全空列
                if all(cell is None for cell in row):
                    continue

                record = {
                    clean_headers[i]: (row[i] if i < len(row) else None)
                    for i in range(len(clean_headers))
                }
                buffer.append(json.dumps(record, ensure_ascii=False))

                if len(buffer) >= batch_size:
                    f.write("\n".join(buffer) + "\n")
                    total_written += len(buffer)
                    buffer.clear()

            if buffer:
                f.write("\n".join(buffer) + "\n")
                total_written += len(buffer)
                buffer.clear()
    finally:
        wb.close()

    return total_written
