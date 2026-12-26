#!/usr/bin/env python3
"""Análisis descriptivo de la matriz original; no altera las fuentes ni codifica PDF."""
import sys
import json
import re
import hashlib
import importlib.metadata
from pathlib import Path
from collections import Counter
from itertools import combinations

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import numpy as np
import networkx as nx
import openpyxl

ROOT = Path("/data/workspace/skywork/common_workspace")
SESSION = ROOT / ".skywork/runtime/sessions/01a23e43-8ab9-7454-b0fe-cb728520488a"
OUT = SESSION / "jaccard_lift64"
OUT.mkdir(exist_ok=True)
sys.path.insert(0, str(ROOT / "artifacts/bibliometria_actualizada_64"))
from analisis_bibliometrico import (EXCLUSIONES, PALABRAS_EQUIVALENTES,
                                    normalizar_titulo, normalizar_url, leer_hoja,
                                    resumen_texto_status)
from mapeo_bibliometrico import EQUIVALENCIAS, CAT_ORDER, SHORT

SRC = ROOT / "uploaded_files/matriz_revision_sistematica_inclusion_discapacidad_colombia_2015_2026 vfrd (3)-1359f59b8aba8c3b.xlsx"
BIB = ROOT / "uploaded_files/Bibliografia_APA7_corpus_completo_64_documentos-e9d7cbbf495c95f2.md"
# La misma fuente ya superó xlsx_safe_open.probe; no se modifica el XLSX.
w = openpyxl.load_workbook(SRC, data_only=False)
raw = leer_hoja(w, "Matriz documental")
reg = leer_hoja(w, "Registro de fuentes")
refs = json.loads((SESSION / "bibliografia64_referencias.json").read_text())
refbody = BIB.read_text().split("## Referencias\n", 1)[1].split("## Notas de control bibliográfico", 1)[0]
assert set(x.strip() for x in refbody.strip().split("\n\n")) == set(refs.values())
assert len(reg) == 86 and len(raw) == 221
assert reg["ID fuente"].is_unique
titlemap = {normalizar_titulo(r["Título"]): r["ID fuente"] for r in reg.to_dict("records")}
urlmap = {normalizar_url(r["URL"]): r["ID fuente"] for r in reg.to_dict("records")}
raw["ID fuente"] = [
    titlemap.get(normalizar_titulo(r["Título"])) or urlmap.get(normalizar_url(r["Link verificable (DOI/URL)"]))
    for r in raw.to_dict("records")
]
assert raw["ID fuente"].notna().all()
rows = raw[~raw["ID fuente"].isin(EXCLUSIONES)].copy()
docs = rows.drop_duplicates("ID fuente").sort_values("ID fuente").copy()
assert len(docs) == 64 and len(rows) == 173
assert set(docs["ID fuente"]) == set(refs)
assert not rows.duplicated(["ID fuente", "Categoría de análisis"]).any()
N, M = 64, 173
docs["Año matriz"] = docs["Año de publicación"].astype(int)
docs["Año bibliografía"] = docs["ID fuente"].map({k: int(re.search(r"\((20\d\d)\)", v).group(1)) for k, v in refs.items()})
assert docs["Año bibliografía"].between(2015, 2026).all()
rows["Año bibliografía"] = rows["ID fuente"].map(docs.set_index("ID fuente")["Año bibliografía"])
docs["Periodo"] = docs["Año bibliografía"].map(lambda y: "2015–2018" if y <= 2018 else "2019–2022" if y <= 2022 else "2023–2026")
rows["Periodo"] = rows["ID fuente"].map(docs.set_index("ID fuente")["Periodo"])
tables = {}
def freq(col):
    s = docs[col].fillna("Sin dato").value_counts()
    return pd.DataFrame({col: s.index, "Fuentes": s.values, "Porcentaje del corpus": 100*s.values/N})

annual = pd.DataFrame({"Año": range(2015, 2027)})
for c, name in [("Año matriz", "Fuentes matriz"), ("Año bibliografía", "Fuentes")]:
    annual[name] = annual["Año"].map(docs[c].value_counts()).fillna(0).astype(int)
annual["Porcentaje del corpus"] = 100*annual["Fuentes"]/N
tables["anual"] = annual
tables["periodos"] = freq("Periodo").sort_values("Periodo")
tables["literatura"] = freq("Tipo de literatura")
tables["idiomas"] = freq("Idioma")
tables["alcance"] = freq("Alcance poblacional")
tables["indices"] = freq("Base de datos fuente")
docs["Estado resumen"] = docs["Resumen"].map(resumen_texto_status)
tables["resumen"] = freq("Estado resumen")
tables["fechas_corregidas"] = docs.loc[docs["Año matriz"].ne(docs["Año bibliografía"]),
    ["ID fuente", "Año matriz", "Año bibliografía"]].assign(**{"Porcentaje del corpus": 100/N})
inc = pd.crosstab(rows["ID fuente"], rows["Categoría de análisis"]).reindex(index=docs["ID fuente"], columns=CAT_ORDER, fill_value=0).gt(0).astype(int)
co = inc.T @ inc
cats = pd.DataFrame({"Categoría": CAT_ORDER, "Fuentes": np.diag(co)})
cats["Porcentaje del corpus"] = 100*cats["Fuentes"]/N
cats["Porcentaje de asignaciones"] = 100*cats["Fuentes"]/M
tables["categorias"] = cats
dim = rows.groupby("Categoría sistémica").agg(Asignaciones=("ID fuente", "size"), Fuentes=("ID fuente", "nunique")).reset_index()
dim["Porcentaje de asignaciones"] = 100*dim["Asignaciones"]/M
dim["Porcentaje del corpus"] = 100*dim["Fuentes"]/N
tables["dimensiones"] = dim
sub = rows.groupby("Subcategoría de análisis").size().sort_values(ascending=False).reset_index(name="Asignaciones")
sub["Porcentaje de asignaciones"] = 100*sub["Asignaciones"]/M
sub["Porcentaje del corpus"] = 100*sub["Asignaciones"]/N
tables["subcategorias"] = sub
breadth = inc.sum(axis=1).value_counts().sort_index()
tables["amplitud"] = pd.DataFrame({"Categorías por fuente": breadth.index, "Fuentes": breadth.values, "Porcentaje del corpus": 100*breadth.values/N})
dimsets = rows.groupby("ID fuente")["Categoría sistémica"].apply(lambda x: "; ".join(sorted(set(x))))
comb = dimsets.value_counts()
tables["combinaciones"] = pd.DataFrame({"Combinación": comb.index, "Fuentes": comb.values, "Porcentaje del corpus": 100*comb.values/N})

def pairs_table(sets, order=None):
    fs, ps = Counter(), Counter()
    for s in sets.values():
        fs.update(sorted(s))
        ps.update(combinations(sorted(s), 2))
    pairs = combinations(order, 2) if order else ps.keys()
    records = []
    for a, b in pairs:
        ab = ps[tuple(sorted((a,b)))]
        fa, fb = fs[a], fs[b]
        exp = fa*fb/N
        records.append({"A": a, "B": b, "nA": fa, "nB": fb, "Compartidas": ab,
                        "Porcentaje del corpus": 100*ab/N, "Esperadas": exp,
                        "Jaccard": ab/(fa+fb-ab), "Lift": ab/exp,
                        "P(B|A) porcentaje": 100*ab/fa, "P(A|B) porcentaje": 100*ab/fb})
    frame = pd.DataFrame(records).sort_values(["Compartidas", "A", "B"], ascending=[False, True, True])
    assert frame["Jaccard"].between(0,1).all()
    assert (frame["Compartidas"] <= frame[["nA","nB"]].min(axis=1)).all()
    return fs, frame
catsets = rows.groupby("ID fuente")["Categoría de análisis"].apply(set).to_dict()
_, edges = pairs_table(catsets, CAT_ORDER)
tables["pares_categorias"] = edges
kwsets, audit = {}, []
for r in docs.to_dict("records"):
    s = set()
    for rawterm in str(r["Palabras clave"] or "").split(";"):
        if not rawterm.strip():
            continue
        norm = normalizar_titulo(rawterm)
        stage1 = PALABRAS_EQUIVALENTES.get(norm, norm)
        term = EQUIVALENCIAS.get(stage1, stage1)
        s.add(term)
        audit.append({"ID fuente": r["ID fuente"], "Original": rawterm.strip(), "Normalizada": term})
    kwsets[r["ID fuente"]] = s
kwfreq, kwpairs = pairs_table(kwsets)
tables["palabras"] = pd.DataFrame([{"Término": k, "Fuentes": v, "Porcentaje del corpus": 100*v/N} for k,v in sorted(kwfreq.items(), key=lambda x:(-x[1],x[0]))])
tables["pares_palabras"] = kwpairs
tables["diccionario"] = pd.DataFrame(audit).drop_duplicates(["Original","Normalizada"]).drop(columns="ID fuente")
eligible = {k for k,v in kwfreq.items() if v >= 3}
kwedges = kwpairs[kwpairs["A"].isin(eligible) & kwpairs["B"].isin(eligible) & kwpairs["Compartidas"].ge(2)]
kg = nx.Graph()
kg.add_nodes_from(sorted(eligible))
for r in kwedges.to_dict("records"):
    kg.add_edge(r["A"], r["B"], weight=r["Compartidas"], lift=r["Lift"])
tables["pares_palabras_red"] = kwedges
tables["pares_palabras_lift"] = kwedges.sort_values(["Lift","Compartidas"], ascending=False).head(15)
tables["nodos_palabras"] = tables["palabras"][tables["palabras"]["Fuentes"].ge(3)].copy()
tables["nodos_palabras"].insert(0, "Nodo", [f"T{i:02d}" for i in range(1,len(eligible)+1)])
periodcat = pd.crosstab(rows["Categoría de análisis"], rows["Periodo"]).reindex(CAT_ORDER)
pcrows = []
for c in CAT_ORDER:
    for p in sorted(docs["Periodo"].unique()):
        count = int(periodcat.loc[c,p])
        base = int(docs["Periodo"].eq(p).sum())
        pcrows.append({"Categoría": c, "Periodo": p, "Fuentes": count,
                       "Porcentaje del periodo": 100*count/base})
tables["categorias_periodo"] = pd.DataFrame(pcrows)
phys = docs[docs["Alcance poblacional"].eq("Enfoque directo en discapacidad física/motora")]["ID fuente"]
tables["sensibilidad"] = cats[["Categoría","Fuentes","Porcentaje del corpus"]].copy()
tables["sensibilidad"]["Fuentes físicas/motoras"] = inc.loc[phys].sum().values
tables["sensibilidad"]["Porcentaje subcorpus físico/motor"] = 100*inc.loc[phys].sum().values/len(phys)
tables["fuentes_categoria"] = pd.DataFrame([{"Categoría": c, "Fuentes": len(s := set(rows.loc[rows["Categoría de análisis"].eq(c), "ID fuente"])),
                                            "Porcentaje del corpus": 100*len(s)/N, "Identificadores": ", ".join(sorted(s))} for c in CAT_ORDER])
triad = inc[["Marco Normativo e Incentivos de Ley","Imaginarios Sociales y Capacitismo","Gestión Organizacional Inclusiva"]].sum(axis=1).eq(3).sum()
cg = nx.Graph()
cg.add_nodes_from(CAT_ORDER)
for r in edges.to_dict("records"):
    cg.add_edge(r["A"],r["B"],weight=r["Compartidas"],lift=r["Lift"],jaccard=r["Jaccard"])
strength = dict(cg.degree(weight="weight"))
tables["nodos"] = pd.DataFrame([{"Categoría": c, "Fuentes": int(co.loc[c,c]), "Porcentaje del corpus": 100*co.loc[c,c]/N,
                              "Grado": cg.degree(c), "Fuerza": strength[c]} for c in CAT_ORDER]).sort_values("Fuerza",ascending=False)
stats = {
    "N":N,"M":M,"exclusiones":list(EXCLUSIONES),"sha256":hashlib.sha256(SRC.read_bytes()).hexdigest(),
    "media_ano":float(docs["Año bibliografía"].mean()),"mediana_ano":float(docs["Año bibliografía"].median()),
    "media_categorias":float(inc.sum(axis=1).mean()),"mediana_categorias":float(inc.sum(axis=1).median()),
    "multicategoria":int(inc.sum(axis=1).gt(1).sum()),"tridimensional":int(dimsets.str.count(";").eq(2).sum()),
    "triada":int(triad),"suma_pesos":int(edges["Compartidas"].sum()),
    "categorias_lift_mayor1":int(edges["Lift"].gt(1).sum()),"categorias_lift_menor1":int(edges["Lift"].lt(1).sum()),
    "terminos":len(kwfreq),"nodos_palabras":kg.number_of_nodes(),"aristas_palabras":kg.number_of_edges(),
    "densidad_palabras":nx.density(kg),"fisicas":len(phys),
    "versiones":{p:importlib.metadata.version(p) for p in ["pandas","numpy","openpyxl","matplotlib","networkx"]},
}
for name, t in tables.items():
    t.to_json(OUT/f"{name}.json", orient="records", force_ascii=False, indent=2)
    t.to_csv(OUT/f"{name}.csv",index=False,encoding="utf-8-sig")
(OUT/"metricas.json").write_text(json.dumps(stats,ensure_ascii=False,indent=2))

# Gráficas analíticas a partir de las tablas verificadas.
plt.rcParams.update({"font.family":"DejaVu Sans", "font.size":10})
figdir = OUT/"figuras"
figdir.mkdir(exist_ok=True)
def save(fig, name):
    fig.savefig(figdir/name,dpi=170,bbox_inches="tight")
    plt.close(fig)
fig,ax=plt.subplots(figsize=(11,4.5))
bars=ax.bar(annual["Año"],annual["Fuentes"],color="#245B77")
ax.bar_label(bars,padding=3)
ax.set(xticks=annual["Año"],ylabel="Fuentes únicas",xlabel="Año bibliográfico normalizado",title="Distribución temporal del corpus (N = 64)")
save(fig,"01_temporal.png")
fig,ax=plt.subplots(figsize=(11,5))
c=cats.sort_values("Fuentes")
bars=ax.barh([SHORT[CAT_ORDER.index(x)] for x in c["Categoría"]],c["Porcentaje del corpus"],color="#245B77")
ax.bar_label(bars,labels=[f"{n} · {p:.1f} %" for n,p in zip(c["Fuentes"],c["Porcentaje del corpus"])],padding=4)
ax.set(xlim=(0,106),xlabel="Porcentaje de las 64 fuentes",title="Cobertura documental por categoría (no excluyente)")
save(fig,"02_categorias.png")
fig,axs=plt.subplots(1,2,figsize=(12,4.5))
for ax,col,title,denom in [(axs[0],"Porcentaje del corpus","Cobertura documental",64),(axs[1],"Porcentaje de asignaciones","Distribución de asignaciones",173)]:
    bars=ax.bar(dim["Categoría sistémica"],dim[col],color=["#245B77","#418F82","#BC8553"])
    ax.bar_label(bars,labels=[f"{v:.1f} %" for v in dim[col]],padding=3)
    ax.set(ylim=(0,105 if denom==64 else 55),ylabel=f"Porcentaje · base {denom}",title=title)
save(fig,"03_dimensiones.png")
jm = np.zeros((7,7))
lm = np.full((7,7),np.nan)
for r in edges.to_dict("records"):
    i,j=CAT_ORDER.index(r["A"]),CAT_ORDER.index(r["B"])
    jm[i,j]=jm[j,i]=r["Jaccard"]
    lm[i,j]=lm[j,i]=r["Lift"]
np.fill_diagonal(jm,1)
for matrix,name,title,cmap,fmt,vmin,vmax in [(jm,"04_jaccard.png","Jaccard: proporción de fuentes compartidas","Blues",".2f",0,1),
                                           (lm,"05_lift.png","Lift: coocurrencia observada / esperada","RdBu_r",".2f",0,6)]:
    fig,ax=plt.subplots(figsize=(8.5,7))
    im=ax.imshow(matrix,cmap=cmap,vmin=vmin,vmax=vmax)
    ax.set(xticks=range(7),yticks=range(7),xticklabels=SHORT,yticklabels=SHORT,title=title)
    plt.setp(ax.get_xticklabels(),rotation=40,ha="right")
    for i in range(7):
        for j in range(7):
            v=matrix[i,j]
            ax.text(j,i,"—" if np.isnan(v) else format(v,fmt),ha="center",va="center",
                    color="white" if (name.startswith("04") and v>.65) or (name.startswith("05") and v>4.5) else "black")
    fig.colorbar(im,ax=ax,label="Índice" if name.startswith("04") else "Razón")
    save(fig,name)
fig,ax=plt.subplots(figsize=(11,8))
pos=nx.circular_layout(cg)
nx.draw_networkx_nodes(cg,pos,node_size=[550+co.loc[n,n]*35 for n in cg],node_color="#D6E7EE",ax=ax)
nx.draw_networkx_labels(cg,pos,labels=dict(zip(CAT_ORDER,SHORT)),font_size=10,ax=ax)
strong=[e for e in cg.edges if cg.edges[e]["lift"]>1]
weak=[e for e in cg.edges if cg.edges[e]["lift"]<=1]
for es,color,style in [(strong,"#247F74","solid"),(weak,"#B9BDC3","dashed")]:
    nx.draw_networkx_edges(cg,pos,edgelist=es,width=[.5+cg.edges[e]["weight"]/10 for e in es],edge_color=color,style=style,alpha=.75,ax=ax)
nx.draw_networkx_edge_labels(cg,pos,edge_labels={e:str(cg.edges[e]["weight"]) for e in cg.edges if cg.edges[e]["weight"]>=8},font_size=8,ax=ax)
ax.set_title("Red de categorías: tamaño = frecuencia; grosor = coocurrencia\nVerde: lift > 1 · Gris discontinuo: lift ≤ 1")
ax.axis("off")
save(fig,"06_red_categorias.png")
fig,ax=plt.subplots(figsize=(12,7))
top=tables["palabras"].head(20).iloc[::-1]
labels=[re.sub(r"(.{1,43})(?:\s+|$)",r"\1\n",x).strip() for x in top["Término"]]
bars=ax.barh(labels,top["Porcentaje del corpus"],color="#418F82")
ax.bar_label(bars,labels=[f"{n} · {p:.1f} %" for n,p in zip(top["Fuentes"],top["Porcentaje del corpus"])],padding=3)
ax.set(xlim=(0,80),xlabel="Porcentaje de las 64 fuentes",title="Veinte palabras clave normalizadas más frecuentes")
save(fig,"07_palabras.png")
# Todos los nodos elegibles se conservan, incluidos posibles aislados.
fig,ax=plt.subplots(figsize=(15,11))
pos=nx.spring_layout(kg,seed=42,k=.9,iterations=150,weight="weight")
nx.draw_networkx_nodes(kg,pos,node_size=[120+kwfreq[n]*20 for n in kg],node_color="#D6E7EE",ax=ax)
nx.draw_networkx_edges(kg,pos,width=[.2+kg.edges[e]["weight"]/12 for e in kg.edges],alpha=.25,edge_color="#245B77",ax=ax)
nodecodes = dict(zip(tables["nodos_palabras"]["Término"], tables["nodos_palabras"]["Nodo"]))
nx.draw_networkx_labels(kg,pos,labels=nodecodes,font_size=9,ax=ax)
ax.set_title(f"Red de palabras clave normalizadas · {kg.number_of_nodes()} nodos / {kg.number_of_edges()} aristas\nNodos: frecuencia ≥ 3 · Aristas: coocurrencia ≥ 2 · Base: 64 fuentes")
ax.text(.02,.02,"Los códigos T01–T31 se explican en la tabla de términos del informe.",
        transform=ax.transAxes, fontsize=10)
ax.axis("off")
save(fig,"08_red_palabras.png")
assert int(annual["Fuentes"].sum())==N
assert int(cats["Fuentes"].sum())==M
assert len(edges)==21 and int(edges["Compartidas"].sum())==192
assert int(tables["amplitud"]["Fuentes"].sum())==N
assert int(tables["combinaciones"]["Fuentes"].sum())==N
print(json.dumps(stats,ensure_ascii=False,indent=2))
print("\nFECHAS CORREGIDAS\n"+tables["fechas_corregidas"].to_string(index=False))
print("\nPARES CATEGORÍAS\n"+edges.to_string(index=False))
print("\nPALABRAS\n"+tables["palabras"].head(22).to_string(index=False))
