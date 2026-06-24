import pandas as pd
from pathlib import Path


INPUT_FOLDER  = Path("output")
OUTPUT_FOLDER = Path(".")
OUTPUT_FILE = Path("combined_output.csv")

all_files = list(INPUT_FOLDER.glob("*.xlsx"))

df = pd.concat(
    [pd.read_excel(file,engine="openpyxl") for file in all_files],
    ignore_index=True
)

df.to_csv(
    OUTPUT_FOLDER/OUTPUT_FILE,
    index= False

)


