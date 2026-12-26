#!/usr/bin/env python3
"""Adaptación reproducible de Bibliometric_analysis (1).ipynb.

No realiza una nueva búsqueda ni valida textos completos. Usa las asignaciones
de la matriz, no clasificación automática de resúmenes.
Ejecutar: python analisis_rsl_inclusion.py --matriz matriz.xlsx --salida resultados
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.metadata
import json
import re
import unicodedata
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import networkx as nx
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

EXCLUSIONES = (
    "F003", "F004", "F006", "F009", "F014", "F018", "F019", "F025",
    "F040", "F051", "F052", "F058", "F060", "F061", "F063", "F064",
    "F065", "F066", "F075", "F080", "F081", "F082",
)
INICIO, FIN = 2015, 2026
DIMENSIONES = ("Macrosistema", "Mesosistema", "Microsistema")
PALABRAS_EQUIVALENTES = {
    "labor market inclusion": "inclusión laboral",
    "labor inclusion": "inclusión laboral",
    "workplace inclusion": "inclusión laboral",
    "employment inclusion": "inclusión laboral",
    "people with disabilities": "personas con discapacidad",
    "persons with disabilities": "personas con discapacidad",
    "physical disability": "discapacidad física",
    "people with physical disabilities": "personas con discapacidad física",
    "remote work": "teletrabajo",
    "reasonable accommodation": "ajustes razonables",
    "reasonable accommodations": "ajustes razonables",
    "workplace accommodations": "ajustes en el lugar de trabajo",
    "employment of people with disabilities": "empleo de personas con discapacidad",
    "barriers to employment": "barreras al empleo",
    "tax incentives": "incentivos tributarios",
    "occupational health and safety management system": "SG-SST",
    "colombia": "Colombia",
}


def normalizar_titulo(value):
    """Solo cambios tipográficos: NFKC, espacios, mayúsculas y comillas límite.

    Preserva acentos, puntuación interna y contenido. No usa similitud semántica.
    """
    s = unicodedata.normalize("NFKC", str(value or ""))
    return re.sub(r"\s+", " ", s.strip().strip('"“”‘’')).strip().casefold()


def titulo_visible(value):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", str(value or "")).strip().strip('"“”‘’')).strip()


def normalizar_url(value):
    s = str(value or "").strip()
    if not s:
        return ""
    u = urlsplit(s)
    host = u.netloc.lower().removeprefix("www.")
    path = u.path.rstrip("/")
    if host in ("doi.org", "dx.doi.org"):
        return "doi:" + path.lstrip("/").casefold()
    return urlunsplit(("", host, path, u.query, ""))


def leer_hoja(wb, sheet):
    ws = wb[sheet]
    # Resolución de celdas combinadas sin alterar el original.
    anchors = {}
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                anchors[(r, c)] = (rng.min_row, rng.min_col)
    def val(r, c):
        ar, ac = anchors.get((r, c), (r, c))
        return ws.cell(ar, ac).value
    heads = [str(val(1, c) or f"Campo_{c}").strip() for c in range(1, ws.max_column + 1)]
    return pd.DataFrame([
        dict(zip(heads, [val(r, c) for c in range(1, ws.max_column + 1)]), fila_origen=r)
        for r in range(2, ws.max_row + 1) if val(r, 1) is not None
    ])


def tabla_frecuencias(docs, col):
    counts = docs[col].fillna("Sin dato").value_counts()
    return pd.DataFrame({
        col: counts.index, "Documentos únicos": counts.values,
        "% documentos únicos": counts.values / len(docs),
    })


def resumen_texto_status(text):
    s = str(text or "").strip()
    if not s or s.startswith("Resumen no disponible"):
        return "Sin resumen"
    if s.startswith(("Documento de repositorio", "Guía institucional", "Norma que", "Resolución que", "Documento de divulgación")):
        return "Síntesis editorial/institucional (no resumen de estudio)"
    return "Resumen indexado; no cotejado en texto completo"


def agrupar_asignaciones(rows, columns, n):
    frame = rows.groupby(columns, dropna=False).agg(
        Asignaciones=("ID documento", "size"),
        Documentos_unicos=("clave_titulo", "nunique"),
    ).reset_index().rename(columns={"Documentos_unicos": "Documentos únicos"})
    frame["% asignaciones"] = frame["Asignaciones"] / len(rows)
    frame["% documentos únicos"] = frame["Documentos únicos"] / n
    return frame


def escribir_tabla(wb, name, df):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None):
        values = []
        for value in row:
            if isinstance(value, np.generic):
                value = value.item()
            if pd.isna(value):
                value = None
            values.append(value)
        ws.append(values)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="234E70")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[1].height = 34
    for idx, column in enumerate(df.columns, 1):
        maxlen = max([len(str(column))] + [len(str(x or "")) for x in df[column].head(120)])
        ws.column_dimensions[get_column_letter(idx)].width = min(65, max(15, maxlen * 0.8))
        for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
            cell = row[0]
            if str(column).startswith("%") or str(column) == "Jaccard":
                cell.number_format = "0.0%"
            if str(column).startswith("ID ") or column == "clave_titulo":
                cell.number_format = "@"
            cell.alignment = Alignment(vertical="top", wrap_text=maxlen > 80)
    return ws


def crear_graficas(tables, out):
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 11})
    colors = ["#315E80", "#459D95", "#BA8852"]
    figures = out / "figuras"
    figures.mkdir(exist_ok=True)
    annual = tables["Frecuencia anual"]
    fig, ax = plt.subplots(figsize=(11, 4.5))
    ax.bar(annual["Año"], annual["Documentos únicos"], color=colors[0])
    ax.plot(annual["Año"], annual["Media móvil centrada 3 años"], color=colors[1], label="Media móvil centrada (3 años)")
    ax.set(xticks=annual["Año"], xlabel="Año", ylabel="Títulos únicos", title="Corpus documental por año (2015–2026)")
    ax.legend()
    fig.tight_layout()
    fig.savefig(figures / "01_titulos_por_anio.png", dpi=180)
    plt.close(fig)
    cats = tables["Categorías"].sort_values("Asignaciones")
    fig, ax = plt.subplots(figsize=(11, 5.5))
    labels = [str(x).replace(" e ", "\ne ") if len(str(x)) > 38 else str(x) for x in cats["Categoría de análisis"]]
    bars = ax.barh(labels, cats["Asignaciones"], color=colors[0])
    ax.bar_label(bars, padding=4)
    ax.set(xlabel="Asignaciones documento–categoría", title="Cobertura de las categorías de la matriz")
    fig.tight_layout()
    fig.savefig(figures / "02_categorias.png", dpi=180)
    plt.close(fig)
    co = tables["Coocurrencia categorías"]
    names = list(co.columns[1:])
    short = ["Normativo", "Capacitismo", "Territorial", "Organizacional", "Arquitectónica", "Ajustes", "Clima"]
    fig, ax = plt.subplots(figsize=(8, 6))
    im = ax.imshow(co.iloc[:, 1:].to_numpy(dtype=int), cmap="Blues")
    ax.set(xticks=range(len(names)), yticks=range(len(names)), xticklabels=short, yticklabels=short,
           title="Documentos compartidos por categorías")
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")
    for i in range(len(names)):
        for j in range(len(names)):
            v = int(co.iloc[i, j+1])
            ax.text(j, i, v, ha="center", va="center", color="white" if v > 32 else "black")
    fig.colorbar(im, ax=ax, label="Títulos únicos compartidos")
    fig.tight_layout()
    fig.savefig(figures / "03_coocurrencia.png", dpi=180)
    plt.close(fig)
    graph = nx.Graph()
    for i, name in enumerate(names):
        graph.add_node(short[i], size=int(co.iloc[i, i+1]))
    for i, j in combinations(range(len(names)), 2):
        weight = int(co.iloc[i, j+1])
        if weight:
            graph.add_edge(short[i], short[j], weight=weight)
    fig, ax = plt.subplots(figsize=(9, 7))
    pos = nx.spring_layout(graph, seed=42, weight="weight")
    nx.draw_networkx(graph, pos, ax=ax,
                     node_size=[400 + graph.nodes[n]["size"]*35 for n in graph],
                     node_color="#CFE1EA", edge_color="#97ACB8",
                     width=[0.4 + graph.edges[e]["weight"]/10 for e in graph.edges],
                     font_size=10)
    nx.draw_networkx_edge_labels(graph, pos, ax=ax,
                                edge_labels={e:graph.edges[e]["weight"] for e in graph.edges}, font_size=8)
    ax.set_title("Red de codificación compartida (no red causal)")
    ax.axis("off")
    fig.tight_layout()
    fig.savefig(figures / "04_red_categorias.png", dpi=180)
    plt.close(fig)


def run_analysis(source, output_dir, safety_helper=None):
    """Devuelve tablas y métricas; preserva el upload y escribe una copia depurada."""
    source, out = Path(source), Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    if safety_helper:
        import subprocess
        receipt = json.loads(subprocess.check_output(
            ["python3", str(safety_helper), "probe", str(source)], text=True))
        if not receipt["is_safe_for_default_load"]:
            raise RuntimeError("Libro no seguro para carga por defecto; usar lector acotado.")
    # El archivo de este paquete se probó seguro. Para otro XLSX se recomienda
    # proporcionar --safety-helper antes de abrirlo.
    wb = openpyxl.load_workbook(source, data_only=False)
    mat, reg = leer_hoja(wb, "Matriz documental"), leer_hoja(wb, "Registro de fuentes")
    mapcat = leer_hoja(wb, "Mapa de categorías")
    raw_rows, raw_sources = len(mat), len(reg)
    mat["clave_titulo"] = mat["Título"].map(normalizar_titulo)
    reg["clave_titulo"] = reg["Título"].map(normalizar_titulo)
    mat["url_normalizada"] = mat["Link verificable (DOI/URL)"].map(normalizar_url)
    reg["url_normalizada"] = reg["URL"].map(normalizar_url)
    assert reg["ID fuente"].is_unique and mat["ID documento"].is_unique
    assert set(EXCLUSIONES) <= set(reg["ID fuente"])
    title_index, url_index = defaultdict(set), defaultdict(set)
    for r in reg.to_dict("records"):
        title_index[r["clave_titulo"]].add(r["ID fuente"])
        if r["url_normalizada"]:
            url_index[r["url_normalizada"]].add(r["ID fuente"])
    matches, methods = [], []
    for r in mat.to_dict("records"):
        candidates = title_index[r["clave_titulo"]]
        method = "Título normalizado"
        if not candidates:
            candidates = url_index[r["url_normalizada"]]
            method = "DOI/URL (título discrepante; conserva título completo matriz)"
        assert len(candidates) == 1, f"Vínculo ambiguo o ausente: {r['ID documento']}"
        match = next(iter(candidates))
        if r["url_normalizada"] and url_index[r["url_normalizada"]]:
            assert match in url_index[r["url_normalizada"]], "Conflicto título/URL"
        matches.append(match)
        methods.append(method)
    mat["ID fuente"] = matches
    mat["Método de vínculo"] = methods
    red_registry = {wb["Registro de fuentes"].cell(int(r["fila_origen"]), 1).value
                    for r in reg.to_dict("records")
                    if wb["Registro de fuentes"].cell(int(r["fila_origen"]), 2).fill.fgColor.type == "rgb"
                    and wb["Registro de fuentes"].cell(int(r["fila_origen"]), 2).fill.fgColor.rgb[-6:] == "FF0000"}
    assert red_registry == set(EXCLUSIONES), "La lista explícita y los títulos rojos difieren."
    excluded = mat[mat["ID fuente"].isin(EXCLUSIONES)].copy()
    rows = mat[~mat["ID fuente"].isin(EXCLUSIONES)].copy()
    assert rows["Título"].notna().all() and rows["clave_titulo"].ne("").all()
    # General: solo título normalizado. No deduplicar usando autores, año o categoría.
    metadata = ["Autores", "Año de publicación", "Revista o fuente", "Idioma",
                "Link verificable (DOI/URL)", "Palabras clave", "Resumen",
                "Base de datos fuente", "Tipo de literatura", "Alcance poblacional"]
    conflicts = []
    for title, group in rows.groupby("clave_titulo"):
        for col in metadata:
            vals = group[col].fillna("").astype(str).unique()
            if len(vals) > 1:
                conflicts.append({"clave_titulo": title, "Campo": col, "Valores": " | ".join(vals)})
    assert not conflicts, "Metadatos discrepantes dentro de un título; revisar antes de deduplicar."
    docs = rows.drop_duplicates("clave_titulo", keep="first").copy()
    docs["Título"] = docs["Título"].map(titulo_visible)
    docs["N.º asignaciones"] = docs["clave_titulo"].map(rows.groupby("clave_titulo").size())
    docs["Dimensiones asignadas"] = docs["clave_titulo"].map(rows.groupby("clave_titulo")["Categoría sistémica"].apply(lambda s:"; ".join(sorted(set(s)))))
    docs["Categorías asignadas"] = docs["clave_titulo"].map(rows.groupby("clave_titulo")["Categoría de análisis"].apply(lambda s:"; ".join(sorted(set(s)))))
    docs["Estado resumen"] = docs["Resumen"].map(resumen_texto_status)
    docs = docs.sort_values("ID fuente")
    years = pd.to_numeric(docs["Año de publicación"], errors="raise").astype(int)
    assert years.between(INICIO, FIN).all()
    cats = list(mapcat["Categoría de análisis"])
    dims_map = dict(zip(mapcat["Categoría de análisis"], mapcat["Categoría sistémica"]))
    assert set(rows["Categoría de análisis"]) <= set(cats)
    assert all(dims_map[r["Categoría de análisis"]] == r["Categoría sistémica"] for r in rows.to_dict("records"))
    pair_duplicates = int(rows.duplicated(["clave_titulo", "Categoría de análisis"]).sum())
    # Preservar todas las filas/asignaciones para el análisis categorial.
    assert pair_duplicates == 0, "Hay asignaciones duplicadas documento–categoría; revisar."
    n = len(docs)
    annual = pd.DataFrame({"Año": range(INICIO, FIN+1)})
    counts = years.value_counts()
    annual["Documentos únicos"] = annual["Año"].map(counts).fillna(0).astype(int)
    annual["% documentos únicos"] = annual["Documentos únicos"]/n
    annual["Media móvil centrada 3 años"] = annual["Documentos únicos"].rolling(3, center=True).mean()
    dim = agrupar_asignaciones(rows, ["Categoría sistémica"], n).set_index("Categoría sistémica").reindex(DIMENSIONES).reset_index()
    cat = agrupar_asignaciones(rows, ["Categoría sistémica", "Categoría de análisis"], n).set_index("Categoría de análisis").reindex(cats).reset_index()
    sub = agrupar_asignaciones(rows, ["Categoría sistémica", "Categoría de análisis", "Subcategoría de análisis"], n)
    timecat = pd.crosstab(rows["Año de publicación"], rows["Categoría de análisis"]).reindex(index=range(INICIO, FIN+1), columns=cats, fill_value=0).reset_index()
    phy = docs[docs["Alcance poblacional"].eq("Enfoque directo en discapacidad física/motora")]
    phyrows = rows[rows["clave_titulo"].isin(phy["clave_titulo"])]
    sensitivity = cat[["Categoría de análisis", "Asignaciones", "Documentos únicos"]].copy()
    sensitivity["Documentos etiqueta física/motora"] = sensitivity["Categoría de análisis"].map(phyrows.groupby("Categoría de análisis")["clave_titulo"].nunique()).fillna(0).astype(int)
    sensitivity["% subcorpus físico/motor"] = sensitivity["Documentos etiqueta física/motora"]/len(phy) if len(phy) else 0
    membership = pd.crosstab(rows["clave_titulo"], rows["Categoría de análisis"]).reindex(columns=cats, fill_value=0).gt(0).astype(int)
    comat = membership.T @ membership
    co = comat.reset_index().rename(columns={"Categoría de análisis": "Categoría"})
    edges = []
    for a, b in combinations(cats, 2):
        joint, na, nb = int(comat.loc[a,b]), int(comat.loc[a,a]), int(comat.loc[b,b])
        edges.append({"Categoría A":a, "Categoría B":b, "Documentos compartidos":joint, "Jaccard":joint/(na+nb-joint) if na+nb-joint else 0})
    edges = pd.DataFrame(edges).sort_values(["Documentos compartidos","Categoría A"], ascending=[False,True])
    keywords = Counter()
    kw_audit = []
    for r in docs.to_dict("records"):
        literals = [x.strip() for x in str(r["Palabras clave"] or "").split(";") if x.strip()]
        harmonized = set()
        for term in literals:
            normalized = normalizar_titulo(term)
            mapped = PALABRAS_EQUIVALENTES.get(normalized, normalized)
            harmonized.add(mapped)
            kw_audit.append({"ID fuente":r["ID fuente"], "Término original":term, "Término de análisis":mapped})
        keywords.update(sorted(harmonized))
    kw = pd.DataFrame([{"Término":k, "Documentos con término":v, "% documentos únicos":v/n} for k,v in keywords.most_common()])
    dictionary = leer_hoja(wb, "Matriz booleana")
    orient = dictionary[["Categ. Sistémica", "Categoría de Análisis", "Subcategorías", "fila_origen"]].copy()
    orient["Subcategorías"] = orient["Subcategorías"].str.replace(r"^•\s*","",regex=True).str.strip()
    exclusion_table = reg[reg["ID fuente"].isin(EXCLUSIONES)][["ID fuente","Título","Año","URL"]].copy()
    exclusion_table["Asignaciones retiradas"] = exclusion_table["ID fuente"].map(excluded.groupby("ID fuente").size()).fillna(0).astype(int)
    exclusion_table["ID D retirados"] = exclusion_table["ID fuente"].map(excluded.groupby("ID fuente")["ID documento"].apply(lambda s:"; ".join(s)))
    exclusion_table["Motivo"] = "Exclusión explícita solicitada; título con relleno rojo"
    audit = [
        ("A001", "Conteo", "Todas", f"La nota manual dice 71 títulos/194 asignaciones. El archivo actual, con {len(EXCLUSIONES)} exclusiones, produce {n}/{len(rows)}.", "Usar conteos verificables; no nuevas exclusiones."),
        ("A002", "Título", "F074 / D196–D198", "Registro omite «Entre» al inicio; la matriz contiene el título completo. DOI idéntico.", "Vínculo por DOI; conservar título completo de la matriz."),
        ("A003", "Título", "F076 / D201–D204", "Comilla inicial en registro y tres filas, pero no D201.", "Normalización de comillas límite; un solo título."),
        ("A004", "Resumen", "F071", "Resumen general de libro/crisis educativa; no corresponde específicamente al capítulo sobre trabajo en casa y discapacidad.", "Mantener asignación solicitada; no usar como prueba sustantiva de la eficacia del teletrabajo."),
        ("A005", "Codificación", "Todas", "Existen 19 orientadoras en Matriz booleana, pero 8 etiquetas agregadas en la matriz depurada.", "Analizar etiquetas registradas; no desagregar por búsqueda automática."),
        ("A006", "Población", "F010; F076 y otras", "Las etiquetas poblacionales son heredadas de la matriz y no han sido validadas en texto completo.", "Conservar clasificación heredada; sensibilidad física/motora sin asumir población verificada."),
        ("A007", "Resumen", "Corpus retenido", "La disponibilidad y procedencia de los resúmenes se detalla en la tabla Disponibilidad resumen.", "No usar metadatos como sustituto de evaluación en texto completo."),
        ("A008", "Protocolo", "Metodología RSL", "Declara 8 bloques booleanos, pero 11 consultas y 792 registros en identificación; no adjunta exportación de cribado.", "No reconstruir ni certificar un flujo PRISMA completo."),
        ("A009", "Autoria", "Todas", "El campo autores mezcla instituciones, cadenas con comas, nombres fragmentados y punto y coma.", "Frecuencia de cadenas de autoría completas; no afirmar productividad individual ni red de coautoría."),
        ("A010", "Vigencia", "F083–F086 y corpus jurídico", "No se cotejan vigencia normativa, fecha exacta ni cambios posteriores a la búsqueda del 04/11/2026.", "No presentar las citas como asesoría jurídica actual."),
        ("A011", "Fuente de publicación", "Corpus retenido", f"{int(docs['Revista o fuente'].eq('OpenAlex').sum())} títulos tienen «OpenAlex» como revista o fuente. Es un índice, no una revista.", "Conservar dato y señalar fuente de publicación no resuelta; no ranking de revistas."),
    ]
    tables = {
        "Títulos únicos":docs.drop(columns=["url_normalizada"]),
        "Asignaciones analíticas":rows.drop(columns=["url_normalizada"]),
        "Frecuencia anual":annual,
        "Dimensiones":dim, "Categorías":cat, "Subcategorías":sub,
        "Categorías por año":timecat,
        "Categoría por alcance":agrupar_asignaciones(rows,["Categoría de análisis","Alcance poblacional"],n),
        "Literatura":tabla_frecuencias(docs,"Tipo de literatura"),
        "Alcance poblacional":tabla_frecuencias(docs,"Alcance poblacional"),
        "Idiomas":tabla_frecuencias(docs,"Idioma"),
        "Fuentes publicación":tabla_frecuencias(docs,"Revista o fuente"),
        "Cadenas autoría":tabla_frecuencias(docs,"Autores"),
        "Disponibilidad resumen":tabla_frecuencias(docs,"Estado resumen"),
        "Coocurrencia categorías":co, "Pares categorías":edges,
        "Palabras clave":kw, "Auditoría términos":pd.DataFrame(kw_audit),
        "Sensibilidad física":sensitivity,
        "Orientadoras originales":orient,
        "Exclusiones auditadas":exclusion_table,
        "Incidencias":pd.DataFrame(audit, columns=["Código","Tipo","Fuentes","Hallazgo","Tratamiento"]),
        "Datos faltantes":pd.DataFrame([{"Campo":c,"Documentos sin dato":int((docs[c].isna() | docs[c].fillna("").astype(str).str.strip().eq("")).sum())} for c in metadata]),
        "Diccionario términos":pd.DataFrame(list(PALABRAS_EQUIVALENTES.items()),columns=["Término normalizado","Equivalencia explícita"]),
    }
    # La copia conserva hojas, formatos, enlaces y comentarios del original.
    # Solo elimina fuentes solicitadas, actualiza conteos y añade tablas analíticas.
    for sheet, idcol, ids in [
        ("Matriz documental", 1, set(excluded["ID documento"])),
        ("Registro de fuentes", 1, set(EXCLUSIONES)),
    ]:
        ws = wb[sheet]
        for r in range(ws.max_row,1,-1):
            if ws.cell(r,idcol).value in ids:
                ws.delete_rows(r)
        # openpyxl mueve celdas pero no actualiza la referencia interna del
        # hipervínculo. Evitar enlaces en coordenadas antiguas/filas fantasma.
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink:
                    cell.hyperlink.ref = cell.coordinate
        ws.auto_filter.ref = ws.dimensions
    source_map = wb["Mapa de categorías"]
    countmap = dict(zip(cat["Categoría de análisis"], cat["Asignaciones"]))
    for r in range(2,source_map.max_row+1):
        source_map.cell(r,5,int(countmap[source_map.cell(r,2).value]))
    methodws = wb["Metodología RSL"]
    for r in range(2,methodws.max_row+1):
        if methodws.cell(r,1).value == "Verificación Manual":
            methodws.cell(r,2, f"Reanálisis: {n} títulos únicos, {len(rows)} asignaciones después de {len(EXCLUSIONES)} exclusiones explícitas. La nota previa (71/194) se conserva en Incidencias A001; no se certifica un nuevo cribado de texto completo.")
    methodws.append(["Reanálisis reproducible", "03/12/2026. General: título normalizado; categorías: asignaciones originales documento–categoría. Exclusiones: " + " ".join(EXCLUSIONES)])
    summary = {
        "filas_iniciales":raw_rows, "fuentes_iniciales":raw_sources,
        "titulos_normalizados_iniciales":int(mat["clave_titulo"].nunique()),
        "fuentes_excluidas":len(EXCLUSIONES), "asignaciones_excluidas":len(excluded),
        "titulos_unicos":n, "asignaciones":len(rows),
        "promedio_categorias_por_documento":len(rows)/n,
        "titulos_etiqueta_fisica":len(phy), "asignaciones_etiqueta_fisica":len(phyrows),
        "titulos_mas_de_una_categoria":int((docs["N.º asignaciones"]>1).sum()),
        "titulos_tres_dimensiones":int(docs["Dimensiones asignadas"].str.count(";").eq(2).sum()),
        "titulos_por_numero_categorias":{str(k):int(v) for k,v in docs["N.º asignaciones"].value_counts().sort_index().items()},
        "subcategorias_registradas":int(rows["Subcategoría de análisis"].nunique()),
        "subcategorias_orientadoras":len(orient),
        "sha256_fuente":hashlib.sha256(source.read_bytes()).hexdigest(),
        "versiones":{x:importlib.metadata.version(x) for x in ["pandas","openpyxl","numpy","matplotlib","networkx"]},
    }
    controls = pd.DataFrame([
        {"Indicador":k,"Valor":v} for k,v in summary.items() if not isinstance(v,dict)
    ])
    controls.loc[len(controls)] = ["Denominador análisis general",f"{n} títulos únicos"]
    controls.loc[len(controls)] = ["Denominador participación categorial",f"{len(rows)} asignaciones"]
    controls.loc[len(controls)] = ["Cobertura documental por categoría",f"Documentos asignados / {n}; las coberturas pueden sumar más de 100%"]
    tables = {"Control del análisis":controls, **tables}
    for name, frame in tables.items():
        escribir_tabla(wb,name,frame)
    chartsws = wb.create_sheet("Gráficas editables")
    chartsws["A1"] = "Gráficas nativas. Datos en Frecuencia anual, Categorías y Dimensiones."
    chartsws["A2"] = "Frecuencia/cobertura del corpus; no efecto, causalidad ni prevalencia nacional."
    for name,title,anchor,xcol,ycol,kind in [
        ("Frecuencia anual","Títulos únicos por año","A4",1,2,"line"),
        ("Categorías","Asignaciones por categoría","A21",1,3,"bar"),
        ("Dimensiones","Asignaciones por dimensión","A42",1,2,"bar"),
    ]:
        chart = LineChart() if kind=="line" else BarChart()
        if kind=="bar": chart.type = "bar"
        ws=wb[name]
        chart.title=title
        chart.add_data(Reference(ws,min_col=ycol,max_col=ycol,min_row=1,max_row=ws.max_row),titles_from_data=True)
        chart.set_categories(Reference(ws,min_col=xcol,min_row=2,max_row=ws.max_row))
        chart.width,chart.height=26,9
        chartsws.add_chart(chart,anchor)
    workbook_path = out/"matriz_depurada_y_resultados.xlsx"
    wb.save(workbook_path)
    csvdir = out/"tablas_csv"
    csvdir.mkdir(exist_ok=True)
    for name,frame in tables.items():
        slug = re.sub(r"[^a-z0-9]+","_",unicodedata.normalize("NFKD",name).encode("ascii","ignore").decode().lower()).strip("_")
        frame.to_csv(csvdir/f"{slug}.csv",index=False,encoding="utf-8-sig")
    crear_graficas(tables,out)
    (out/"metricas.json").write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding="utf-8")
    # Reabrir y verificar: conteos, exclusiones, sumas, tipos, enlaces y gráficos.
    check = openpyxl.load_workbook(workbook_path,data_only=False)
    assert check["Matriz documental"].max_row-1 == len(rows)
    assert check["Registro de fuentes"].max_row-1 == n
    assert not (set(c[0].value for c in check["Registro de fuentes"].iter_rows(min_row=2)) & set(EXCLUSIONES))
    assert tables["Categorías"]["Asignaciones"].sum()==len(rows)
    assert tables["Subcategorías"]["Asignaciones"].sum()==len(rows)
    assert tables["Dimensiones"]["Asignaciones"].sum()==len(rows)
    assert tables["Frecuencia anual"]["Documentos únicos"].sum()==n
    assert tables["Literatura"]["Documentos únicos"].sum()==n
    assert tables["Alcance poblacional"]["Documentos únicos"].sum()==n
    assert len(check["Gráficas editables"]._charts)==3
    for ws in check.worksheets:
        for row in ws:
            for cell in row:
                assert cell.value not in {"#REF!","#DIV/0!","#VALUE!","#NAME?","#NULL!"} if isinstance(cell.value,str) else True
    # Comprobar preservación de enlaces, comentarios y estilo por ID, no por fila.
    original = openpyxl.load_workbook(source,data_only=False)
    for sheet in ["Matriz documental","Registro de fuentes"]:
        src = {row[0].value:row for row in original[sheet].iter_rows(min_row=2)}
        for dstrow in check[sheet].iter_rows(min_row=2):
            source_row = src[dstrow[0].value]
            for old,new in zip(source_row,dstrow):
                assert old.value==new.value
                assert (old.hyperlink.target if old.hyperlink else None)==(new.hyperlink.target if new.hyperlink else None)
                assert (old.comment.text if old.comment else None)==(new.comment.text if new.comment else None)
                assert old._style==new._style
    validation = {"ok":True,"filas_matriz":len(rows),"titulos":n,"exclusiones":len(EXCLUSIONES),
                  "sumas_conciliadas":True,"hipervinculos_estilos_comentarios_preservados":True,
                  "graficas_nativas":3,"metadatos_consistentes":True,"asignaciones_duplicadas":pair_duplicates}
    (out/"validacion.json").write_text(json.dumps(validation,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps({"metricas":summary,"validacion":validation},ensure_ascii=False,indent=2))
    return tables, summary


if __name__ == "__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--matriz",required=True,type=Path)
    parser.add_argument("--salida",type=Path,default=Path("resultados"))
    parser.add_argument("--safety-helper",type=Path,required=True,
                        help="Ruta al helper xlsx_safe_open.py; prueba obligatoria antes de cargar XLSX.")
    args=parser.parse_args()
    run_analysis(args.matriz,args.salida,args.safety_helper)
