import json
from pathlib import Path
from typing import Callable


def transform_jsonl(
    src_jsonl: str | Path,
    dst_jsonl: str | Path,
    transform_fn: Callable[[dict], dict],
) -> int:
    src_path = Path(src_jsonl)
    dst_path = Path(dst_jsonl)
    dst_path.parent.mkdir(parents=True, exist_ok=True)

    count = 0
    with src_path.open("r", encoding="utf-8") as fin, dst_path.open(
        "w", encoding="utf-8"
    ) as fout:
        for line in fin:
            line = line.strip()
            if not line:
                continue
            row = json.loads(line)
            updated = transform_fn(row)
            fout.write(json.dumps(updated, ensure_ascii=False) + "\n")
            count += 1
    return count


# 範例規則：計算金額、分類等級、加註處理狀態
def sample_business_rule(row: dict) -> dict:
    qty = float(row.get("數量") or 0)
    price = float(row.get("單價") or 0)
    amount = round(qty * price, 2)

    if amount >= 10000:
        tier = "高價值訂單"
    elif amount >= 2000:
        tier = "中價值訂單"
    else:
        tier = "一般訂單"

    row["小計金額"] = amount
    row["訂單分類"] = tier
    row["備註"] = "已由批次程式計算"
    return row
