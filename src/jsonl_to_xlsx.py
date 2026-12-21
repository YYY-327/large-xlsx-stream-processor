import json
from pathlib import Path
from openpyxl import Workbook


def jsonl_to_xlsx(
    jsonl_path: str | Path,
    xlsx_path: str | Path,
    sheet_name: str = "Result",
) -> int:
    jsonl_path = Path(jsonl_path)
    xlsx_path = Path(xlsx_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title=sheet_name)

    headers: list[str] = []
    row_count = 0

    with jsonl_path.open("r", encoding="utf-8") as fin:
        for line in fin:
            line = line.strip()
            if not line:
                continue
            record = json.loads(line)

            if not headers:
                headers = list(record.keys())
                ws.append(headers)

            ws.append([record.get(h) for h in headers])
            row_count += 1

    wb.save(xlsx_path)
    wb.close()
    return row_count
