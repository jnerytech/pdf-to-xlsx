"""
Convert "Itens Patrimoniais Baixados.pdf" to Excel.

Column assignment rules (measured from PDF header row):
  Left-aligned (use x0):
    SE           x0 <  38
    Setor        38  <= x0 < 120
    Inicial      120 <= x0 < 150
    Final        150 <= x0 < 178
    Descrição    178 <= x0 < 484
    Ins.Genérica 484 <= x0 < 535
    Data+Tipo    535 <= x0 < 700   (merged token, split by regex)

  Right-aligned (use x1):
    Qtde         x0 >= 700 and x1 <= 730
    Depreciação  x0 >= 700 and 730 < x1 <= 790
    Valor        x0 >= 700 and x1 > 790
"""

import re
import pdfplumber
import pandas as pd
from collections import defaultdict

PDF_PATH = "Itens Patrimoniais Baixados.pdf"
OUTPUT_PATH = "Itens Patrimoniais Baixados.xlsx"

SE_RE = re.compile(r"^\d{1,3}$")
CLASSIF_RE = re.compile(r"Classificador:\s*(\S+)\s*-\s*(.+)")
DATE_TYPE_RE = re.compile(r"(\d{2}/\d{2}/\d{4})\s*(.*)")
SKIP_TOP_MAX = 108           # skip page header area (title + first column label row)
ROW_MERGE_TOL = 5            # pts — same row tolerance (pre-desc lines can be ~4pt above SE row)


def assign_col(word: dict) -> str | None:
    x0, x1 = word["x0"], word["x1"]

    # Right-aligned numeric columns
    if x0 >= 700:
        if x1 <= 730:
            return "Qtde"
        if x1 <= 790:
            return "Depreciação"
        return "Valor"

    # Left-aligned columns
    if x0 < 38:
        return "SE"
    if x0 < 120:
        return "Setor"
    if x0 < 150:
        return "Inicial"
    if x0 < 178:
        return "Final"
    if x0 < 484:
        return "Descrição"
    if x0 < 535:
        return "Ins. Genérica"
    if x0 < 700:
        return "Data+Tipo"
    return None


def group_words_into_rows(words: list) -> dict:
    """Group words by approximate vertical position."""
    rows: dict[float, dict] = {}
    for w in words:
        top = w["top"]
        matched = None
        for et in rows:
            if abs(et - top) <= ROW_MERGE_TOL:
                matched = et
                break
        if matched is None:
            matched = top
            rows[matched] = defaultdict(list)
        col = assign_col(w)
        if col:
            rows[matched][col].append(w["text"])
    return rows


def join(cell: dict, col: str) -> str:
    return " ".join(cell.get(col, [])).strip()


def main():
    records = []
    current_row: dict | None = None  # streaming: last seen main row
    current_classif = ""

    with pdfplumber.open(PDF_PATH) as pdf:
        total = len(pdf.pages)
        print(f"Processing {total} pages...")

        for page_idx, page in enumerate(pdf.pages):
            if page_idx % 50 == 0:
                print(f"  Page {page_idx + 1}/{total}  rows so far: {len(records)}")

            words = page.extract_words(x_tolerance=3, y_tolerance=3)

            # Find all classificador markers on this page (in top order)
            classif_by_top: list[tuple[float, str]] = []
            for w in words:
                if w["text"] == "Classificador:":
                    same = [
                        ww["text"] for ww in words
                        if abs(ww["top"] - w["top"]) <= ROW_MERGE_TOL
                    ]
                    cm = CLASSIF_RE.search(" ".join(same))
                    if cm:
                        label = f"{cm.group(1)} - {cm.group(2).strip()}"
                        classif_by_top.append((w["top"], label))
                        current_classif = label  # keep last as page default

            classif_by_top_sorted = sorted(classif_by_top)
            classif_tops = {t for t, _ in classif_by_top}

            def get_classif_at(top: float) -> str:
                result = current_classif
                for ct, name in classif_by_top_sorted:
                    if ct <= top:
                        result = name
                return result

            # Filter out page header and classificador header rows
            data_words = [
                w for w in words
                if w["top"] >= SKIP_TOP_MAX
                and not any(abs(w["top"] - ct) <= ROW_MERGE_TOL for ct in classif_tops)
            ]

            row_map = group_words_into_rows(data_words)

            for top in sorted(row_map):
                cell = row_map[top]
                se_text = join(cell, "SE")

                if not se_text or not SE_RE.match(se_text):
                    # ── Continuation / description-only row ────────────────
                    # Skip column-header rows ("SE", "Setor", etc.) and empty rows
                    if se_text in ("SE", ""):
                        continue
                    desc = join(cell, "Descrição")
                    if desc and current_row is not None:
                        if not desc.startswith("Total") and desc not in ("Descrição do Material", "do Material", "Material"):
                            current_row["_desc_parts"].append(desc)

                elif SE_RE.match(se_text):
                    # ── Main data row ──────────────────────────────────────
                    if current_row is not None:
                        records.append(current_row)

                    date_tipo_raw = join(cell, "Data+Tipo")
                    dm = DATE_TYPE_RE.search(date_tipo_raw)
                    data = dm.group(1) if dm else date_tipo_raw
                    tipo = dm.group(2).strip() if dm else ""

                    current_row = {
                        "Classificador": get_classif_at(top),
                        "SE": se_text,
                        "Setor": join(cell, "Setor"),
                        "Nº Inicial": join(cell, "Inicial"),
                        "Nº Final": join(cell, "Final"),
                        "_desc_parts": [join(cell, "Descrição")] if join(cell, "Descrição") else [],
                        "Ins. Genérica": join(cell, "Ins. Genérica"),
                        "Data": data,
                        "Tipo de Baixa": tipo,
                        "Qtde": join(cell, "Qtde"),
                        "Depreciação": join(cell, "Depreciação"),
                        "Valor": join(cell, "Valor"),
                    }


        # Flush last row
        if current_row is not None:
            records.append(current_row)

    # Build DataFrame
    for r in records:
        r["Descrição do Material"] = " ".join(r.pop("_desc_parts")).strip()

    df = pd.DataFrame(records, columns=[
        "Classificador", "SE", "Setor", "Nº Inicial", "Nº Final",
        "Descrição do Material", "Ins. Genérica", "Data", "Tipo de Baixa",
        "Qtde", "Depreciação", "Valor",
    ])

    # Numeric conversion
    df["Qtde"] = pd.to_numeric(df["Qtde"], errors="coerce")
    for col in ["Depreciação", "Valor"]:
        df[col] = (
            df[col]
            .str.replace(".", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df[col] = pd.to_numeric(df[col], errors="coerce")

    print(f"\nTotal rows: {len(df)}")
    df.to_excel(OUTPUT_PATH, index=False, engine="openpyxl")
    print(f"Saved → {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
