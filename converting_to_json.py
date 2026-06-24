import json
from pathlib import Path

import pandas as pd

INPUT_FOLDER = Path("output")
OUTPUT_FILE = Path("combined.json")

all_files = list(INPUT_FOLDER.glob("*.xlsx"))

if not all_files:
    raise FileNotFoundError(f"No xlsx files found in {INPUT_FOLDER.resolve()}")

dfs = []
for file_path in all_files:
    df = pd.read_excel(file_path)

    # Keep only the columns you need and rename them
    df = df[["request_transaction_id", "batch_id_from_cointab"]].rename(
        columns={
            "request_transaction_id": "transaction_id",
        }
    )

    dfs.append(df)

combined_df = pd.concat(dfs, ignore_index=True)

result = {
    "data": combined_df.to_dict(orient="records")
}

with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    json.dump(result, f, indent=2)

print(f"Saved JSON to {OUTPUT_FILE.resolve()}")
