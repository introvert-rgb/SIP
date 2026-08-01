import os
import json
from docx import Document
import pandas as pd

input_folder = "data_docs"
output_folder = "excels"

os.makedirs(output_folder, exist_ok=True)

for filename in os.listdir(input_folder):
    if filename.endswith(".docx"):
        input_path = os.path.join(input_folder, filename)
        output_path = os.path.join(
            output_folder,
            os.path.splitext(filename)[0] + ".xlsx"
        )

        doc = Document(input_path)
        text = "\n".join(p.text for p in doc.paragraphs).strip()

        if not text.startswith("["):
            text = f"[{text}]"

        data = json.loads(text)

        pd.DataFrame(data).to_excel(output_path, index=False)

        print(f"Converted {filename} → {os.path.basename(output_path)}")