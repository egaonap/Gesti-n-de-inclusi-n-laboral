#!/usr/bin/env python3
"""Mapeo descriptivo complementario. Entrada: tablas verificadas del reanálisis RSL.

python mapeo_bibliometrico_inclusion.py --entrada tablas_csv --salida mapeo
No busca literatura ni cambia exclusiones/asignaciones.
"""
import argparse
import hashlib
import json
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import networkx as nx
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from analisis_bibliometrico import EXCLUSIONES
except ImportError:
    EXCLUSIONES = (
        "F003","F004","F006","F009","F014","F018","F019","F025","F040","F051",
        "F052","F058","F060","F061","F063","F064","F065","F066","F075","F080",
        "F081","F082",
    )
EXCLUSIONES = set(EXCLUSIONES)
# Equivalencias léxicas explícitas, sin recodificar categorías o resúmenes.
EQUIVALENCIAS = {
    "disability": "discapacidad", "social inclusion": "inclusión social",
    "labor law": "derecho laboral", "disability rights": "derechos de las personas con discapacidad",
    "disability employment legislation": "legislación de empleo y discapacidad",
    "disability discrimination": "discriminación por discapacidad",
    "right to work": "derecho al trabajo",
    "convention on the rights of persons with disabilities": "Convención sobre los Derechos de las Personas con Discapacidad",
    "public policy": "política pública", "workers' rights": "derechos de los trabajadores",
    "employment discrimination": "discriminación laboral", "unemployment": "desempleo",
    "accessibility": "accesibilidad", "women with disabilities": "mujeres con discapacidad",
    "inclusive employment": "empleo inclusivo",
    "corporate social responsibility": "responsabilidad social empresarial",
    "occupational health and safety": "seguridad y salud en el trabajo",
    "labor force participation": "participación laboral",
    "employment retention": "permanencia laboral",
    "universal design": "diseño universal",
    "workplace accessibility": "accesibilidad del lugar de trabajo",
    "workplace adaptation": "adaptación del puesto",
    "labor market": "mercado laboral",
    "employment protection": "protección del empleo",
    "motor impairment": "limitación motora",
    "gender and disability": "género y discapacidad",
    "occupational health": "salud laboral",
    "social protection": "protección social",
    "reinforced job stability": "estabilidad laboral reforzada",
    "tax benefits": "beneficios tributarios",
    "barriers to inclusion": "barreras a la inclusión",
    "discriminatory attitudes": "actitudes discriminatorias",
    "disability awareness": "sensibilización sobre discapacidad",
    "organizational culture": "cultura organizacional",
    "reasonable adjustment": "ajustes razonables",
    "legal framework": "marco jurídico", "social exclusion": "exclusión social",
    "disability law": "derecho de discapacidad",
    "colombian labor law": "derecho laboral colombiano",
    "employment policy": "política de empleo",
    "access barriers": "barreras de acceso", "caregivers": "cuidadores",
    "disability inclusion": "inclusión de personas con discapacidad",
    "spain": "España", "working conditions": "condiciones de trabajo",
}
# Exclusión SOLO de la figura de términos, no de las tablas ni del corpus.
GENERICOS_FIGURA = {
    "Colombia", "discapacidad", "personas con discapacidad",
    "inclusión laboral", "empleo de personas con discapacidad",
    "personas con discapacidad física", "discapacidad física",
}
CAT_ORDER = [
    "Marco Normativo e Incentivos de Ley","Imaginarios Sociales y Capacitismo",
    "Cadena de Accesibilidad Territorial","Gestión Organizacional Inclusiva",
    "Accesibilidad Arquitectónica","Ajustes Razonables en el Puesto",
    "Dinámica Interpersonal y Clima Laboral",
]
SHORT = ["Normativo","Capacitismo","Territorial","Organizacional","Arquitectónica","Ajustes","Clima"]

def periodo(year):
    return "2015–2018" if year<=2018 else "2019–2022" if year<=2022 else "2023–2026"

def write_sheet(wb,name,frame):
    ws=wb.create_sheet(name)
    ws.append(list(frame.columns))
    for row in frame.itertuples(index=False,name=None):
        ws.append([None if pd.isna(v) else v.item() if isinstance(v,np.generic) else v for v in row])
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor="234E70")
        c.alignment=Alignment(wrap_text=True)
    for i,col in enumerate(frame.columns,1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(65,max(16,len(str(col))+3))
        for row in ws.iter_rows(min_row=2,min_col=i,max_col=i):
            c=row[0]
            c.alignment=Alignment(wrap_text=True,vertical="top")
            if str(col).startswith("%"): c.number_format="0.0%"
            elif col in ["Jaccard","Lift","Promedio anual","Media categorías"]: c.number_format="0.000"
    return ws

def main(entrada,salida):
    entrada,salida=Path(entrada),Path(salida)
    salida.mkdir(parents=True,exist_ok=True)
    read=lambda name:pd.read_csv(entrada/f"{name}.csv",encoding="utf-8-sig")
    docs=read("titulos_unicos")
    rows=read("asignaciones_analiticas")
    terms_audit=read("auditoria_terminos")
    assert len(docs)>0 and len(rows)>=len(docs)
    assert docs["clave_titulo"].is_unique and docs["ID fuente"].is_unique
    assert not (set(docs["ID fuente"]) & EXCLUSIONES)
    assert not rows.duplicated(["clave_titulo","Categoría de análisis"]).any()
    assert set(rows["clave_titulo"])==set(docs["clave_titulo"])
    n=len(docs)
    docs["Periodo"]=docs["Año de publicación"].map(periodo)
    rows["Periodo"]=rows["Año de publicación"].map(periodo)
    periods=docs.groupby("Periodo").size().rename("Títulos únicos").reset_index()
    periods["% corpus"]=periods["Títulos únicos"]/n
    periods["Promedio anual"]=periods["Títulos únicos"]/4
    lit_year=pd.crosstab(docs["Año de publicación"],docs["Tipo de literatura"]).reindex(range(2015,2027),fill_value=0).reset_index()
    cat_lit=pd.crosstab(rows["Categoría de análisis"],rows["Tipo de literatura"]).reindex(CAT_ORDER).reset_index()
    cat_period=pd.crosstab(rows["Categoría de análisis"],rows["Periodo"]).reindex(CAT_ORDER).reset_index()
    coverage=cat_period.copy()
    for col in coverage.columns[1:]:
        coverage[col]=coverage[col]/int(periods.set_index("Periodo").loc[col,"Títulos únicos"])
    coverage.columns=["Categoría"]+["% "+c for c in coverage.columns[1:]]
    breadth=docs["N.º asignaciones"].value_counts().sort_index().rename_axis("Categorías por título").reset_index(name="Títulos")
    breadth["% corpus"]=breadth["Títulos"]/n
    dimcomb=docs["Dimensiones asignadas"].value_counts().rename_axis("Combinación de dimensiones").reset_index(name="Títulos")
    dimcomb["% corpus"]=dimcomb["Títulos"]/n
    incidence=pd.crosstab(rows["clave_titulo"],rows["Categoría de análisis"]).reindex(columns=CAT_ORDER,fill_value=0).gt(0).astype(int)
    co=incidence.T@incidence
    edge_records=[]
    for a,b in combinations(CAT_ORDER,2):
        shared=int(co.loc[a,b]);fa=int(co.loc[a,a]);fb=int(co.loc[b,b])
        edge_records.append({"Categoría A":a,"Categoría B":b,"Compartidos":shared,
                             "Jaccard":shared/(fa+fb-shared),
                             "Lift":shared*n/(fa*fb)})
    edges=pd.DataFrame(edge_records).sort_values(["Compartidos","Categoría A"],ascending=[False,True])
    terms_audit["Término mapeo"]=terms_audit["Término de análisis"].map(lambda v:EQUIVALENCIAS.get(v,v))
    doc_terms=terms_audit.groupby("ID fuente")["Término mapeo"].apply(set).to_dict()
    frequencies=Counter()
    pairs=Counter()
    for termset in doc_terms.values():
        frequencies.update(sorted(termset))
        pairs.update(combinations(sorted(termset),2))
    termfreq=read("frecuencia_terminos_mapeo")
    eligible=set(termfreq.loc[termfreq["En figura"],"Término"])
    termpairs=read("coocurrencia_terminos")
    graph=nx.Graph()
    for term in sorted(eligible):graph.add_node(term,frequency=frequencies[term])
    for r in termpairs[termpairs["Arista figura"]].to_dict("records"):
        graph.add_edge(r["Término A"],r["Término B"],weight=r["Compartidos"])
    connected=[v for v in graph if graph.degree(v)>0]
    graph=graph.subgraph(connected).copy()
    sources=read("fuentes_publicacion")
    unresolved=int(sources.loc[sources["Revista o fuente"].eq("OpenAlex"),"Documentos únicos"].sum())
    cat_ids=rows.groupby("Categoría de análisis")["ID fuente"].apply(lambda s:"; ".join(sorted(s.unique()))).reindex(CAT_ORDER).reset_index(name="Fuentes F")
    triad=["Marco Normativo e Incentivos de Ley","Imaginarios Sociales y Capacitismo","Gestión Organizacional Inclusiva"]
    triangular=int(incidence[triad].sum(axis=1).eq(3).sum())
    stats={
        "N_titulos":n,"N_asignaciones":len(rows),"promedio_anual":n/12,
        "mediana_ano":float(docs["Año de publicación"].median()),
        "media_categorias":len(rows)/n,"mediana_categorias":float(docs["N.º asignaciones"].median()),
        "multicategoria":int(docs["N.º asignaciones"].gt(1).sum()),
        "triada_normativo_capacitismo_organizacional":triangular,
        "red_categorias_nodos":len(co),"red_categorias_aristas":int(edges["Compartidos"].gt(0).sum()),
        "pares_categorias_maximos":21,
        "terminos_distintos_armonizados":len(frequencies),"documentos_con_palabras_clave":len(doc_terms),
        "red_terminos_nodos_figura":graph.number_of_nodes(),"red_terminos_aristas_figura":graph.number_of_edges(),
        "fuente_publicacion_no_resuelta":unresolved,
        "umbral_nodos_terminos":3,"umbral_aristas_terminos":2,
        "sin_nueva_busqueda":True,"sin_nuevas_exclusiones":True,
    }
    definitions=pd.DataFrame([
        ["Unidad general",f"Título único; N={n}; exclusiones conservadas"],
        ["Unidad temática",f"Asignación original; N={len(rows)}; sin recodificar categorías"],
        ["Jaccard","Compartidos / (frecuencia A + frecuencia B − compartidos)"],
        ["Lift",f"Compartidos * {n} / (frecuencia A * frecuencia B); comparación descriptiva, no prueba estadística"],
        ["Periodos","Tres intervalos de cuatro años; 2026 no es año cerrado"],
        ["Palabras clave","Frecuencia binaria por título; diccionario adicional explícito"],
        ["Figura términos","Nodos presentes en >=3 títulos; aristas en >=2; descriptores genéricos omitidos solo de figura"],
        ["Causalidad","Aristas son codificación/léxico compartido; no mecanismos causales"],
        ["Revistas/autores","Campo fuente no homogéneo y autores sin desambiguar; no ranking de impacto"],
    ],columns=["Concepto","Definición"])
    tables={"Método":definitions,"Indicadores":pd.DataFrame(list(stats.items()),columns=["Indicador","Valor"]),
            "Periodos":periods,"Año y literatura":lit_year,"Categoría y literatura":cat_lit,
            "Categoría y periodo":cat_period,"Cobertura por periodo":coverage,
            "Amplitud temática":breadth,"Combinaciones sistémicas":dimcomb,
            "Coocurrencia categorías":co.reset_index(),"Pares de categorías":edges,
            "Frecuencia términos":termfreq,"Coocurrencia términos":termpairs,"Auditoría léxica":terms_audit,
            "Diccionario adicional":pd.DataFrame(list(EQUIVALENCIAS.items()),columns=["Origen","Equivalencia"]),
            "Fuentes por categoría":cat_ids,"Fuentes publicación":sources,
            "Dimensiones":read("dimensiones"),"Categorías":read("categorias"),
            "Subcategorías":read("subcategorias"),"Sensibilidad física":read("sensibilidad_fisica"),
            "Títulos base":docs,"Asignaciones base":rows}
    wb=openpyxl.Workbook()
    wb.remove(wb.active)
    for name,frame in tables.items():write_sheet(wb,name,frame)
    ws=wb.create_sheet("Gráficas editables")
    ws["A1"]="Indicadores del corpus; frecuencias de categorías no son impacto ni causalidad."
    for source,title,anchor,xcol,columns,kind in [
        ("Año y literatura","Títulos por año y literatura","A4",1,[2,3,4],"stack"),
        ("Categorías","Asignaciones por categoría","A23",1,[3],"bar"),
        ("Cobertura por periodo","Cobertura documental por periodos","A43",1,[2,3,4],"group"),
    ]:
        chart=BarChart();chart.type="bar" if kind!="stack" else "col"
        if kind=="stack":chart.grouping="stacked";chart.overlap=100
        chart.title=title
        sourcews=wb[source]
        for col in columns:
            chart.add_data(Reference(sourcews,min_col=col,max_col=col,min_row=1,max_row=sourcews.max_row),titles_from_data=True)
        chart.set_categories(Reference(sourcews,min_col=xcol,min_row=2,max_row=sourcews.max_row))
        chart.width=27;chart.height=10
        ws.add_chart(chart,anchor)
    wb.save(salida/"anexos_descriptivos_y_mapeo.xlsx")
    plt.rcParams.update({"font.family":"DejaVu Sans","font.size":10})
    fig,ax=plt.subplots(figsize=(10,5.3))
    values=coverage.iloc[:,1:].to_numpy()
    im=ax.imshow(values,vmin=0,vmax=1,cmap="Blues")
    ax.set(xticks=range(3),xticklabels=[f"{p}\nN={int(periods.set_index('Periodo').loc[p,'Títulos únicos'])}" for p in cat_period.columns[1:]],
           yticks=range(7),yticklabels=SHORT,title="Cobertura de categorías dentro de cada periodo")
    for i in range(7):
        for j in range(3):
            ax.text(j,i,f"{values[i,j]*100:.1f}%",ha="center",va="center",color="white" if values[i,j]>.55 else "black")
    fig.colorbar(im,ax=ax,label="Proporción de títulos del periodo")
    fig.tight_layout();fig.savefig(salida/"mapa_categorias_periodos.png",dpi=180);plt.close(fig)
    fig,ax=plt.subplots(figsize=(16,11))
    # Componentes separados y disposición circular para evitar etiquetas
    # solapadas. La posición no representa distancia semántica.
    positions={}
    components=sorted(nx.connected_components(graph),key=lambda nodes:(-len(nodes),sorted(nodes)))
    for index,nodes in enumerate(components):
        local=nx.circular_layout(sorted(nodes))
        center=(0,0) if index==0 else (2.7, .95-(index-1)*1.7)
        radius=1.25 if index==0 else .45
        for node,pos in local.items():positions[node]=pos*radius+np.array(center)
    import textwrap
    shortlabel={t:"\n".join(textwrap.wrap(t.replace("derechos de las personas con discapacidad","Derechos PcD").replace("Convención sobre los Derechos de las Personas con Discapacidad","CDPD").replace("legislación de empleo y discapacidad","Legislación empleo–discapacidad").replace("responsabilidad social empresarial","RSE").replace("discriminación por discapacidad","Discriminación PcD"),width=22)) for t in graph}
    nx.draw_networkx_nodes(graph,positions,ax=ax,node_size=[frequencies[t]*100 for t in graph],node_color="#CCE1E8",edgecolors="#326681")
    nx.draw_networkx_edges(graph,positions,ax=ax,width=[.35+graph.edges[e]["weight"]*.32 for e in graph.edges],edge_color="#92ACB6",alpha=.55)
    nx.draw_networkx_labels(graph,positions,ax=ax,labels=shortlabel,font_size=9,bbox={"facecolor":"white","edgecolor":"none","alpha":.75,"pad":.2})
    ax.set_title("Coocurrencia de términos registrados: vocabulario específico\nNodos ≥3 títulos; vínculos ≥2; tamaño = frecuencia documental",pad=20)
    ax.margins(.16)
    ax.axis("off");fig.tight_layout();fig.savefig(salida/"red_palabras_clave.png",dpi=180);plt.close(fig)
    csvdir=salida/"tablas";csvdir.mkdir(exist_ok=True)
    import unicodedata,re
    for name,frame in tables.items():
        slug=re.sub(r"[^a-z0-9]+","_",unicodedata.normalize("NFKD",name).encode("ascii","ignore").decode().lower()).strip("_")
        frame.to_csv(csvdir/f"{slug}.csv",index=False,encoding="utf-8-sig")
    (salida/"metricas_mapeo.json").write_text(json.dumps(stats,indent=2,ensure_ascii=False),encoding="utf-8")
    # Validación independiente por lectura de salida.
    check=openpyxl.load_workbook(salida/"anexos_descriptivos_y_mapeo.xlsx")
    assert check["Títulos base"].max_row-1==n
    assert check["Asignaciones base"].max_row-1==len(rows)
    assert periods["Títulos únicos"].sum()==n
    assert cat_lit.iloc[:,1:].to_numpy().sum()==len(rows)
    assert cat_period.iloc[:,1:].to_numpy().sum()==len(rows)
    assert dimcomb["Títulos"].sum()==n
    assert len(check["Gráficas editables"]._charts)==3
    assert all(f<=n for f in frequencies.values())
    assert all(c<=min(frequencies[a],frequencies[b]) for (a,b),c in pairs.items())
    for ws in check:
        for row in ws:
            for cell in row:
                if isinstance(cell.value,str):assert cell.value not in {"#REF!","#DIV/0!","#VALUE!","#NAME?","#NULL!"}
    hashes={p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in entrada.glob("*.csv")}
    (salida/"validacion_mapeo.json").write_text(json.dumps({"ok":True,"N":n,"asignaciones":len(rows),"tablas":len(tables),"graficos_nativos":3,"sha256_entradas":hashes},indent=2),encoding="utf-8")
    print(json.dumps(stats,indent=2,ensure_ascii=False))

if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--entrada",required=True,type=Path)
    parser.add_argument("--salida",required=True,type=Path)
    args=parser.parse_args();main(args.entrada,args.salida)
