# -*- coding: utf-8 -*-
"""
completar_apendice_k - repara la capa de ESTRUCTURA y TEXTO del Apendice K de
ASME B31.3 (Tablas K-1 y K-1C, notas e indice de especificaciones) en `resources/`.

POR QUE EXISTE ESTE SCRIPT
--------------------------
Los VALORES de K-1 y K-1C estaban bien: se cotejaron las 300 filas celda a celda
contra el PDF (verificar_apendice_k.py: 300/300, 0 diferencias numericas). Lo que
fallaba es la estructura de tres archivos auxiliares:

1. `notes_tables_k_1_k_1c.json`: las Notas (1)-(6) estaban bien, pero la tabla de
   equivalencias API 5L (X-grade / L-grade) quedo pegada al texto de la Nota (6);
   las Notas (7), (9), (10), (12), (13), (16) y (17) sobrevivian solo como
   fragmentos dentro de una lista falsa `api_5l_grade_equivalents`, y las Notas
   (8), (11), (14) y (15) faltaban. El texto completo esta en la pagina PDF 505
   (folio 472). Se reescribe aqui como TABLA LITERAL, cotejada contra esa pagina
   por `verificar_apendice_k.py`.
2. `spec_index_k.json`: la entrada `GENERAL` es la nota general de la pagina
   capturada como si fuera una especificacion. Se elimina.
3. `table_table_k_1c.json`: la clave `thick_ness_range_in` es un error de
   extraccion (-> `thickness_range_in`) y la tercera cabecera dice "K-1M", que no
   existe en este codigo (la pagina dice K-1C).

Ademas, cada fila de valores lleva ahora `printed`: el texto exacto de cada celda
numerica en el folio (`22.0` sigue siendo `22.0`), leido de la capa de texto del
PDF y cotejado con el valor. Los VALORES NO CAMBIAN.

CINCO RAREZAS DEL PROPIO CODIGO, QUE NO SE TOCAN
-----------------------------------------------
Se conservan como estan impresas y se declaran en `observaciones_del_codigo`:
1. K-1C, A182 F1: limite elastico impreso 10 ksi; K-1 imprime 275 MPa (= 40 ksi).
2. A334 Gr 3: K-1 imprime "31/2Ni" con barra ASCII y K-1C "31\u22152Ni" con barra de fraccion.
3. K-1C, A420 WPL3: "Smls ftgs." (sin punto).
4. A815 (tres filas): K-1 imprime "WP31803", "WP32205", "WP32750" y K-1C "WPS31803",
   "WPS32205", "WPS32750" (prefijo distinto en el mismo grado).

USO
---
    python -X utf8 completar_apendice_k.py --resources ..\\..\\..\\resources --pdf "<B31.3-2024.pdf>" [--dry-run]

Es idempotente. El PDF es local y no va a git; solo hace falta para `printed`.
"""
import argparse
import datetime
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[2] / "tools" / "b31_3_extractor"))
import verificar_apendice_k as ver  # noqa: E402

APXK = ver.APXK

GENERAL_NOTES = [
    ("(a)", "Notes (1) through (4) are referenced in column headings. Notes (5) through (17) are referenced in the Notes column for specific materials."),
    ("(b)", "The allowable stress values given in MPa as shown in Table K-1, and given in ksi as shown in Table K-1C, may be used."),
    ("(c)", "The following abbreviations are used in the Condition and Size or Thickness Range columns: ann., annealed; A.W., as worked; C.W., cold worked; H.W., hot worked; hex., hexagons; O.D., outside diameter; rd., rounds; rec., rectangles; rel., relieved; sq., squares; and str., stress."),
    ("(d)", "Except as provided in para. K323.3.1(a), samples representative of metallic piping components and their welds shall be Charpy V-notch impact tested in accordance with Table K323.3.1-1. Acceptance criteria are described in para. K323.3.5."),
    ("(e)", "A product analysis of the material shall be performed. See para. K323.1.5."),
    ("(f)", "Material defects may be repaired by welding only in accordance with para. K323.1.6."),
    ("(g)", "The following abbreviations are used in the Product Form column: ftgs., fittings; smls., seamless; and wld., welded."),
]

NOTES = [
    ("(1)", "See ASME BPVC, Section IX, Article II, QW-200.3 for a description of P-Number groupings. P-Numbers are indicated by number or by a number followed by a letter (e.g., 8, 5B, and 11A)."),
    ("(2)", "The stress values are allowable stresses in tension in accordance with para. K302.3.1(a). Stress values in shear and bearing are stated in para. K302.3.1(b); those in compression in para. K302.3.1(c)."),
    ("(3)", "The lower temperature limit for listed materials shall be in accordance with para. K323.2.2."),
    ("(4)", "The upper temperature limit for listed materials shall be in accordance with para. K323.2.1."),
    ("(5)", "Pipe and tubing shall be examined for longitudinal defects in accordance with Table K305.1.2-1."),
    ("(6)", "The pipe grades listed below, marked as either or both grades in accordance with API Specification 5L, shall be considered as equivalents and treated as listed materials."),
    ("(7)", "Galvanized pipe furnished to this specification is not permitted for pressure containing service. See para. K323.4.2(b)."),
    ("(8)", "If this grade is cold expanded, the most severely deformed portion of a representative sample shall be impact tested in accordance with para. K323.3."),
    ("(9)", "This steel may develop embrittlement in service above 260\u00b0C (500\u00b0F)."),
    ("(10)", "The stress values apply to any production specification level (PSL 1 or PSL 2), heat treatment condition, delivery condition, and service condition allowed for the applicable pipe strength level."),
    ("(11)", "No welding is permitted on this material."),
    ("(12)", "Stress values shown are for the lowest strength base material permitted by the specification to be used in the manufacture of this grade of fitting. If a higher strength base material is used, the higher stress values for that material may be used in design."),
    ("(13)", "Welds shall be of a design that permits fully interpretable radiographic examination; joint quality factor, Ej, shall be 1.00 in accordance with para. K302.3.4."),
    ("(14)", "Pipe furnished to this specification shall be supplied in the solution heat treated condition."),
    ("(15)", "This unstabilized grade of stainless steel increasingly tends to precipitate intergranular carbides as the carbon content increases above 0.03%. See also para. F323.4(c)(2)."),
    ("(16)", "For material thickness >130 mm (>5 in.), the specified minimum tensile strength is 450 MPa (65 ksi)."),
    ("(17)", "For material thickness >130 mm (>5 in.), the specified minimum tensile strength is 485 MPa (70 ksi)."),
]

API_5L = [("B", "L245"), ("X42", "L290"), ("X46", "L320"), ("X52", "L360"), ("X56", "L390"),
          ("X60", "L415"), ("X65", "L450"), ("X70", "L485"), ("X80", "L555")]

OBSERVACIONES = [
    "K-1C, A182 F1: el limite elastico minimo impreso es 10 ksi; K-1 imprime 275 MPa (= 40 ksi). Es una errata del propio codigo y se conserva como esta impresa.",
    "A334 Gr 3: K-1 imprime la composicion '31/2Ni' con barra ASCII y K-1C '31\u22152Ni' con barra de fraccion (la capa de texto del PDF lo trae asi).",
    "K-1C, A420 WPL3: forma de producto impresa 'Smls ftgs.' (sin punto).",
    "A815 (tres filas, UNS S31803, S32205, S32750): K-1 imprime los grados 'WP31803', 'WP32205' y 'WP32750, Cl. WP-S & WP-WX' y K-1C 'WPS31803', 'WPS32205' y 'WPS32750, Cl. WP-S & WP-WX': el prefijo del grado difiere entre las dos tablas.",
]
FOLIOS = {"notes_tables_k_1_k_1c.json": [472], "spec_index_k.json": [471],
          "table_table_k_1.json": list(range(474, 486)), "table_table_k_1c.json": list(range(486, 500))}


def cargar(p):
    return json.loads(p.read_text(encoding="utf-8"))


def guardar(p, doc):
    # LF explicito: el repo normaliza y el script es idempotente
    p.write_text(json.dumps(doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")


def sellar(doc, archivo, cambios):
    if not cambios:
        return
    prev = doc.get("extraction_amendments", {})
    notas = prev.get("changes", [])
    notas += [c for c in cambios if c not in notas]
    doc["extraction_amendments"] = {"script": "completar_apendice_k.py", "date": datetime.date.today().isoformat(),
                                    "pdf_folios": FOLIOS.get(archivo), "changes": notas}


def arreglar_notas(doc):
    cambios = []
    want_g = [{"id": i, "text": t} for i, t in GENERAL_NOTES]
    want_n = [{"id": i, "text": t} for i, t in NOTES]
    want_api = [{"x_grade": x, "l_grade": l} for x, l in API_5L]
    if doc.get("general_notes") != want_g:
        doc["general_notes"] = want_g
        cambios.append("Notas generales (a)-(g) reescritas desde la pagina PDF 505 (la (g) arrastraba 'NOTES:')")
    if doc.get("notes") != want_n:
        doc["notes"] = want_n
        cambios.append("Notas (1)-(17) completas; la tabla API 5L sale del texto de la Nota (6) y se recuperan (7)-(17)")
    if doc.get("api_5l_grade_equivalents") != want_api:
        doc["api_5l_grade_equivalents"] = want_api
        cambios.append("api_5l_grade_equivalents: 9 pares X-grade / L-grade (B/L245 a X80/L555), sin fragmentos de notas")
    return cambios


def arreglar_indice(doc):
    cambios = []
    for g in doc["groups"]:
        n = len(g["entries"])
        g["entries"] = [e for e in g["entries"] if e["spec_no"] != "GENERAL"]
        if len(g["entries"]) != n:
            cambios.append("Indice: se elimina la entrada GENERAL (era la nota general de la pagina)")
    total = sum(len(g["entries"]) for g in doc["groups"])
    if doc.get("entry_count") != total:
        doc["entry_count"] = total
        cambios.append("entry_count = %d" % total)
    return cambios


def arreglar_tabla(doc, archivo):
    cambios = []
    n = 0
    for r in doc["rows"]:
        if "thick_ness_range_in" in r:
            r["thickness_range_in"] = r.pop("thick_ness_range_in")
            n += 1
    if n:
        cambios.append("Clave thick_ness_range_in -> thickness_range_in en %d filas" % n)
    b = [x for x in doc["header_banners"] if "K-1M" not in x]
    if b != doc["header_banners"]:
        doc["header_banners"] = b
        cambios.append("Se elimina la cabecera 'K-1M' (no existe; la pagina dice K-1C)")
    if archivo == "table_table_k_1c.json" and doc.get("observaciones_del_codigo") != OBSERVACIONES:
        doc["observaciones_del_codigo"] = OBSERVACIONES
        cambios.append("observaciones_del_codigo: 4 rarezas impresas, conservadas")
    return cambios


def anadir_impreso(doc, pdf):
    """printed: texto exacto de cada celda numerica, leido del PDF y cotejado con el valor."""
    cambios, n = [], 0
    ts_key = [k for k in doc["rows"][0] if k.startswith("min_tensile_strength")][0]
    ys_key = ts_key.replace("tensile", "yield")
    for r in doc["rows"]:
        toks = ver.row_printed(pdf, r)
        if toks is None:
            raise SystemExit("sin capa de texto: %s linea %s" % (doc["table_id"], r["line_no"]))
        items = ver.stress_items(r)
        exp = [r["max_temp"]] + [v for _, v in items]
        pref = []
        if len(toks) == len(exp) + 2:
            pref, toks = toks[:2], toks[2:]
        if len(toks) != len(exp) or any(abs(float(t) - e) > 1e-9 for t, e in zip(toks, exp)):
            raise SystemExit("no coincide con el PDF: %s linea %s" % (doc["table_id"], r["line_no"]))
        left = ver.left_page_tokens(pdf[r["pdf_pages"][0] - 1], r["line_no"]) or []
        def txt(v, extra):
            for t in list(extra) + list(left):
                try:
                    if abs(float(t) - v) < 1e-9:
                        return t
                except ValueError:
                    pass
            return ("%g" % v)
        printed = {"max_temp": toks[0],
                   "min_tensile": txt(r[ts_key], pref[:1]), "min_yield": txt(r[ys_key], pref[1:2]),
                   "allowable_stress": {t: toks[i + 1] for i, (t, _) in enumerate(items)}}
        if r.get("printed") != printed:
            r["printed"] = printed
            n += 1
    if n:
        cambios.append("printed (texto impreso de cada celda numerica) en %d filas, cotejado con el PDF" % n)
    return cambios


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--resources", required=True, type=Path)
    ap.add_argument("--pdf", required=True, type=Path)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    pdf = fitz.open(str(a.pdf))
    base = a.resources / APXK
    total = 0
    for archivo in ("notes_tables_k_1_k_1c.json", "spec_index_k.json", "table_table_k_1.json", "table_table_k_1c.json"):
        doc = cargar(base / archivo)
        if archivo.startswith("notes"):
            cambios = arreglar_notas(doc)
        elif archivo.startswith("spec"):
            cambios = arreglar_indice(doc)
        else:
            cambios = arreglar_tabla(doc, archivo) + anadir_impreso(doc, pdf)
        print("=" * 70, "\n%s" % archivo)
        for c in cambios:
            print("  -", c)
        if not cambios:
            print("  ninguna (ya estaba corregido)")
        total += len(cambios)
        sellar(doc, archivo, cambios)
        if not a.dry_run:
            guardar(base / archivo, doc)
    print("\n%d correcciones%s." % (total, " (dry-run)" if a.dry_run else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
