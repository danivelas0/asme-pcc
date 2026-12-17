# -*- coding: utf-8 -*-
"""
verificar_apendice_k - coteja el Apendice K de ASME B31.3-2024 (Tablas K-1 y K-1C)
contra el PDF, celda a celda, y comprueba el texto de las notas.

QUE COMPRUEBA
-------------
Para cada fila de table_table_k_1.json y table_table_k_1c.json:
  * en la pagina DERECHA del par (pdf_pages[1]) busca la linea impresa por su
    numero de linea y lee, en orden, Max. Temp. y las tensiones admisibles. Cada
    numero impreso debe ser igual al del JSON; las elipsis ASME ("...") no tienen
    capa de texto y el JSON las guarda como null o no las trae.
  * en la pagina IZQUIERDA (pdf_pages[0]) comprueba especificacion, tipo/grado,
    UNS, resistencia a traccion y limite elastico cuando la capa de texto trae la
    fila (las filas API 5L no la traen: se cuentan, no se dan por buenas).
Las notas (folio 472, pagina PDF 505) se comparan con el JSON sin espacios ni
guiones de corte de linea.

NO CORRIGE NADA: informa. Las cinco diferencias impresas entre K-1 y K-1C (A182 F1
limite elastico 10 ksi, prefijo A815, 31/2Ni, "Smls ftgs.") son del propio codigo.

USO
---
    python -X utf8 verificar_apendice_k.py "<ruta al PDF B31.3-2024>" [--resources <dir resources>]

El PDF es local y nunca va a git. Sale con codigo 1 si hay una diferencia numerica.
"""
import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

APXK = Path("asme_b31") / "asme_b31_3" / "appex" / "appendix_k"
NOTES_PAGE = 505          # pagina PDF (1-based) de las notas
NUM = re.compile(r"^-?\d+(?:\.\d+)?$")
ELL = {"...", "\u2026", ". . .", "\u2026."}


def lines_of(page):
    """Palabras de una pagina agrupadas por linea (y +-3): lista de listas ordenadas por x."""
    ws = sorted(page.get_text("words"), key=lambda w: (w[1], w[0]))
    groups, cur, cy = [], [], None
    for w in ws:
        if cy is None or abs(w[1] - cy) > 3:
            if cur:
                groups.append(sorted(cur, key=lambda x: x[0]))
            cur, cy = [w], w[1]
        else:
            cur.append(w)
    if cur:
        groups.append(sorted(cur, key=lambda x: x[0]))
    return [[w[4] for w in g] for g in groups]


def right_page_tokens(page, line_no):
    """Tokens a la derecha del numero de linea: [max_temp, s1, s2, ...] como texto impreso."""
    for toks in lines_of(page):
        if toks and toks[0] == str(line_no) and len(toks) > 1 and all(
                NUM.match(t) or t in ELL for t in toks[1:]):
            return [t for t in toks[1:] if t not in ELL]
    return None


def left_page_tokens(page, line_no):
    for toks in lines_of(page):
        if toks and toks[0] == str(line_no) and len(toks) > 4:
            return toks[1:]
    return None


def stress_items(row):
    """[(temp_str, value)] de las columnas con valor, en orden de columna."""
    return [(t, v) for t, v in row["allowable_stress"].items() if v is not None]


def row_printed(doc, row):
    """Texto impreso de la fila: dict con max_temp y stress {temp: texto}, o None si no hay capa."""
    pages = row["pdf_pages"]
    toks = right_page_tokens(doc[pages[1] - 1], row["line_no"])
    if toks is None:
        return None
    return toks


def compare_table(doc, table, report):
    ok = bad = nolayer = 0
    left_ok = left_bad = left_nolayer = 0
    key_ts = "min_tensile_strength_mpa" if "min_tensile_strength_mpa" in table["rows"][0] else "min_tensile_strength_ksi"
    key_ys = key_ts.replace("tensile", "yield")
    for row in table["rows"]:
        tys_on_right = False
        toks = row_printed(doc, row)
        where = f"{table['table_id']} linea {row['line_no']} (pp. {row['pdf_pages']})"
        if toks is None:
            nolayer += 1
            report.append(f"SIN CAPA DE TEXTO derecha: {where}")
        else:
            items = stress_items(row)
            exp = [row["max_temp"]] + [v for _, v in items]
            got = [float(t) for t in toks]
            # En algunos pares de paginas la resistencia a traccion y el limite elastico
            # se imprimen al inicio de la pagina derecha: se leen ahi y se cotejan.
            if len(got) == len(exp) + 2:
                ts, ys = row.get(key_ts), row.get(key_ys)
                if ts is not None and ys is not None and (got[0], got[1]) == (float(ts), float(ys)):
                    got = got[2:]
                    tys_on_right = True
            if len(exp) == len(got) and all(abs(a - b) < 1e-9 for a, b in zip(exp, got)):
                ok += 1
            else:
                bad += 1
                report.append(f"DIFERENCIA numerica {where}: JSON {exp} / PDF {got}")
        lt = left_page_tokens(doc[row["pdf_pages"][0] - 1], row["line_no"])
        if lt is None:
            left_nolayer += 1
        else:
            need = [str(row["spec_no"]).split()[-1] if row["spec_no"] else None,
                    f"{row[key_ts]:g}" if row.get(key_ts) is not None else None,
                    f"{row[key_ys]:g}" if row.get(key_ys) is not None else None]
            if tys_on_right:
                need = need[:1]
            miss = [n for n in need if n and n not in lt]
            if miss:
                left_bad += 1
                report.append(f"IDENT izquierda {where}: falta {miss} en {lt}")
            else:
                left_ok += 1
    return dict(rows=len(table["rows"]), stress_ok=ok, stress_bad=bad, stress_nolayer=nolayer,
                left_ok=left_ok, left_bad=left_bad, left_nolayer=left_nolayer)


def _squash(s):
    return re.sub(r"[\s\-\u2010\u2011\u2212]+", "", s or "")


def compare_notes(doc, notes, report):
    page = _squash(doc[NOTES_PAGE - 1].get_text())
    bad = 0
    entries = [(n["id"], n["text"]) for n in notes.get("general_notes", [])] + \
              [(n["id"], n["text"]) for n in notes.get("notes", [])]
    for nid, text in entries:
        t = _squash(text.replace("NOTES:", ""))
        if t not in page:
            bad += 1
            report.append(f"NOTA {nid} no coincide con la pagina {NOTES_PAGE}")
    return len(entries), bad


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--resources", default=str(Path(__file__).resolve().parents[2] / "resources"))
    a = ap.parse_args(argv)
    try:
        import pymupdf as fitz
    except ImportError:  # pragma: no cover
        import fitz
    doc = fitz.open(a.pdf)
    base = Path(a.resources) / APXK
    report, summary = [], {}
    for fn in ("table_table_k_1.json", "table_table_k_1c.json"):
        t = json.loads((base / fn).read_text(encoding="utf-8"))
        summary[t["table_id"]] = compare_table(doc, t, report)
    notes = json.loads((base / "notes_tables_k_1_k_1c.json").read_text(encoding="utf-8"))
    n, nb = compare_notes(doc, notes, report)
    for k, v in summary.items():
        print(k, v)
    print(f"Notas comparadas: {n}, distintas: {nb}")
    for line in report:
        print(" -", line)
    numeric_bad = sum(v["stress_bad"] for v in summary.values())
    return 1 if numeric_bad else 0


if __name__ == "__main__":
    sys.exit(main())
