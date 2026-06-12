import json
import re
from pathlib import Path

from pypdf import PdfReader

pdf_path = Path("work/dimensionamentobiorreatorproducaobradyrhizobium.pdf")
reader = PdfReader(str(pdf_path))
pages = []
for idx, page in enumerate(reader.pages, start=1):
    text = page.extract_text() or ""
    pages.append({"page": idx, "text": text})

keywords = [
    "Tabela 1",
    "Tabela 2",
    "Tabela 3",
    "Tabela 4",
    "Tabela 5",
    "Tabela 8",
    "KLa",
    "Vtip",
    "265 rpm",
    "1,1",
]

hits = []
for page in pages:
    for kw in keywords:
        if kw.lower() in page["text"].lower():
            clean = re.sub(r"\s+", " ", page["text"])
            pos = clean.lower().find(kw.lower())
            start = max(0, pos - 450)
            end = min(len(clean), pos + 950)
            hits.append({"page": page["page"], "keyword": kw, "excerpt": clean[start:end]})

Path("work/pdf_key_excerpts.json").write_text(
    json.dumps(hits, ensure_ascii=False, indent=2),
    encoding="utf-8",
)
print(f"extracted {len(hits)} excerpts from {len(reader.pages)} pages")
