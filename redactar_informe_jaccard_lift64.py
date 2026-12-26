#!/usr/bin/env python3
"""Redacción y composición DOCX nativa; tablas y figuras del recálculo auditado."""
import json
import re
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path("/data/workspace/skywork/common_workspace")
SESSION = ROOT/".skywork/runtime/sessions/01a23e43-8ab9-7454-b0fe-cb728520488a"
DATA = SESSION/"jaccard_lift64"
OUT = ROOT/"artifacts/Informe_bibliometrico_extenso_64_fuentes_Jaccard_Lift.docx"
read = lambda n: json.loads((DATA/f"{n}.json").read_text())
st = read("metricas")
refs = json.loads((SESSION/"bibliografia64_referencias.json").read_text())
bib = (ROOT/"uploaded_files/Bibliografia_APA7_corpus_completo_64_documentos-e9d7cbbf495c95f2.md").read_text()
bibrefs = [x.strip() for x in bib.split("## Referencias\n",1)[1].split("## Notas de control bibliográfico",1)[0].strip().split("\n\n")]
assert len(bibrefs)==64 and set(bibrefs)==set(refs.values())
abbrev = dict(zip(
    ["Marco Normativo e Incentivos de Ley","Imaginarios Sociales y Capacitismo","Cadena de Accesibilidad Territorial","Gestión Organizacional Inclusiva","Accesibilidad Arquitectónica","Ajustes Razonables en el Puesto","Dinámica Interpersonal y Clima Laboral"],
    ["NORM","IMG","TER","GEST","ARQ","AJU","CLI"]))
def num(v,d=1):
    return f"{v:.{d}f}".replace(".",",")
def pct(v):
    return num(v,1)+" %"

d = Document()
sec = d.sections[0]
sec.top_margin=sec.bottom_margin=Cm(2.0)
sec.left_margin=sec.right_margin=Cm(2.0)
sec.page_width=Cm(21.0)
sec.page_height=Cm(29.7)
normal=d.styles["Normal"]
normal.font.name="Arial"
normal.font.size=Pt(10.5)
normal.paragraph_format.line_spacing=1.15
normal.paragraph_format.space_after=Pt(7)
for s in ["Normal","Title","Subtitle","Heading 1","Heading 2","Heading 3"]:
    rpr=d.styles[s].element.get_or_add_rPr()
    fonts=OxmlElement("w:rFonts")
    for attr in ["ascii","hAnsi","eastAsia","cs"]:
        fonts.set(qn("w:"+attr),"Arial")
    rpr.append(fonts)
for s in ["Heading 1","Heading 2","Heading 3"]:
    d.styles[s].font.color.rgb=RGBColor.from_string("245B77")
    d.styles[s].paragraph_format.space_before=Pt(12)
    d.styles[s].paragraph_format.keep_with_next=True
d.styles["Heading 1"].font.size=Pt(15)
d.styles["Heading 2"].font.size=Pt(12)
header=sec.header.paragraphs[0]
header.text="Inclusión laboral y discapacidad en Colombia · Corpus de 64 fuentes"
header.style=d.styles["Caption"]
footer=sec.footer.paragraphs[0]
footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
footer.add_run("Página ")
field=OxmlElement("w:fldSimple"); field.set(qn("w:instr"),"PAGE"); footer._p.append(field)
table_count=0
figure_count=0

def h(text,level=1):
    d.add_heading(text,level=level)
def p(text):
    return d.add_paragraph(text)
def bullets(items):
    for text in items:
        d.add_paragraph(text,style="List Bullet")
def table(title,heads,records,note="",widths=None):
    global table_count
    table_count+=1
    caption=d.add_paragraph(f"Tabla {table_count}. {title}",style="Caption")
    caption.paragraph_format.keep_with_next=True
    assert any("porcentaje" in str(x).lower() or "%" in str(x) for x in heads),title
    t=d.add_table(rows=1, cols=len(heads))
    t.style="Light Shading Accent 1"
    t.autofit=False
    if widths is None:
        widths=[17.0/len(heads)]*len(heads)
    for cell,text,width in zip(t.rows[0].cells,heads,widths):
        cell.width=Cm(width)
        cell.text=str(text)
        for r in cell.paragraphs[0].runs:
            r.bold=True
            r.font.size=Pt(9)
    repeat=OxmlElement("w:tblHeader"); t.rows[0]._tr.get_or_add_trPr().append(repeat)
    for record in records:
        cells=t.add_row().cells
        for c,v,width in zip(cells,record,widths):
            c.width=Cm(width)
            c.text=str(v)
            for para in c.paragraphs:
                para.paragraph_format.space_after=Pt(3)
                para.paragraph_format.line_spacing=1.05
                for r in para.runs:
                    r.font.size=Pt(9)
        no_split=OxmlElement("w:cantSplit"); t.rows[-1]._tr.get_or_add_trPr().append(no_split)
    if note:
        q=p("Nota. "+note)
        for r in q.runs:
            r.italic=True; r.font.size=Pt(9)
    return t
def figure(name,caption,width=6.5):
    global figure_count
    figure_count+=1
    q=d.add_paragraph()
    q.alignment=WD_ALIGN_PARAGRAPH.CENTER
    q.add_run().add_picture(str(DATA/"figuras"/name),width=Inches(width))
    q.paragraph_format.keep_with_next=True
    d.add_paragraph(f"Figura {figure_count}. {caption}",style="Caption")
def freq_table(name,title,col):
    table(title,[col,"Fuentes","Porcentaje del corpus"],
          [[r[col],r["Fuentes"],pct(r["Porcentaje del corpus"])] for r in read(name)],
          "Denominador: 64 fuentes únicas.",[10.0,2.4,4.6])
def pair_table(records,title):
    table(title,["A","B","nA","nB","nAB","Porcentaje del corpus","Jaccard","Lift"],
          [[abbrev.get(r["A"],r["A"]),abbrev.get(r["B"],r["B"]),r["nA"],r["nB"],r["Compartidas"],
            pct(r["Porcentaje del corpus"]),num(r["Jaccard"],3),num(r["Lift"],3)] for r in records],
          "nAB: fuentes con ambas etiquetas. Porcentaje = 100 × nAB/64; Jaccard es una proporción y lift una razón, no porcentajes. Los redondeos no se usan para calcular.",[2.25,2.25,1,1,1,4,2.25,2.25])

p1=d.add_paragraph("INFORME BIBLIOMÉTRICO EXTENSO",style="Title")
p1.runs[0].font.color.rgb=RGBColor.from_string("245B77")
d.add_paragraph("Gestión de la diversidad e inclusión laboral de personas con discapacidad en Colombia, 2015–2026",style="Subtitle")
p("Versión recalculada con índice de Jaccard, lift y porcentajes explícitos en las tablas.")
p("Corpus: 64 fuentes únicas · 173 asignaciones temáticas · 7 categorías deductivas · 3 dimensiones sistémicas.")
p("Fecha del reanálisis: 21 de diciembre de 2026. Fecha de búsqueda consignada en la matriz: 4 de noviembre de 2026.")
p("Este informe caracteriza la documentación seleccionada, no la prevalencia de la inclusión en las empresas colombianas. La prioridad de la investigación es la discapacidad física; el corpus también conserva evidencia contextual sobre otras discapacidades.")
h("Resumen ejecutivo")
p("La matriz original contiene 86 fuentes y 221 asignaciones documento–categoría. Después de retirar las 22 fuentes señaladas por la investigadora, el corpus permanece en 64 fuentes y 173 asignaciones. Todas las estadísticas documentales y las redes se calculan con una observación por ID de fuente. Una fuente con varias categorías puede contribuir a diferentes coberturas y pares, pero no se convierte en varias publicaciones.")
p("Gestión Organizacional Inclusiva alcanza 56 fuentes (87,5 % del corpus), Marco Normativo e Incentivos de Ley 46 (71,9 %) e Imaginarios Sociales y Capacitismo 32 (50,0 %). Juntas reúnen 134 asignaciones, el 77,5 % de las 173. El mesosistema tiene la mayor cobertura documental (89,1 %), mientras que el macrosistema reúne la mayor proporción de asignaciones (45,1 %). La cobertura del microsistema es de 39,1 %.")
p("La red de categorías contiene siete nodos y los 21 pares posibles, con 192 contribuciones de pares. El vínculo más frecuente —normativa y gestión— comparte 40 fuentes, equivalentes al 62,5 % del corpus, y tiene Jaccard de 0,645. Sin embargo, su lift de 0,994 es prácticamente igual a uno: su gran volumen se explica en buena medida por la elevada presencia de ambas categorías. Por el contrario, territorial y arquitectónica presentan lift de 5,333, pero solo comparten dos documentos. Este resultado es una señal exploratoria frágil, no una asociación causal ni estadísticamente confirmada.")
p("La armonización léxica explícita identifica 272 términos distintos. La red de términos con frecuencia mínima de tres fuentes y coocurrencia mínima de dos contiene 31 nodos y 122 aristas. Colombia, personas con discapacidad e inclusión laboral son los términos más frecuentes. La normalización y los filtros explican las diferencias respecto de la versión anterior que no agrupaba traducciones y variantes.")
p("Solo 14 fuentes (21,9 %) conservan la etiqueta de enfoque directo en discapacidad física/motora. Las otras 50 (78,1 %) son contextuales según la matriz. En consecuencia, los hallazgos describen inclusión laboral y discapacidad con interés prioritario en discapacidad física, no 64 estudios exclusivos sobre esta población. El informe no sustituye la verificación de citas en texto completo.")
h("Contenido")
bullets(["1. Objetivo y alcance", "2. Fuentes y procedimiento", "3. Definiciones de Jaccard, lift y porcentajes",
         "4. Depuración y composición del corpus", "5. Distribución temporal", "6. Perfil documental",
         "7. Dimensiones, categorías y subcategorías", "8. Amplitud e integración sistémica",
         "9. Coocurrencia de categorías, Jaccard y lift", "10. Frecuencias y red de palabras clave",
         "11. Interpretación integrada y ejes complementarios", "12. Límites y calidad del análisis",
         "13. Conclusiones y recomendaciones", "14. Reproducibilidad y procedencia técnica",
         "15. Trazabilidad de categorías", "16. Referencias del corpus completo"])

h("1. Objetivo y alcance")
p("El objetivo general es analizar la gestión de la diversidad y la inclusión laboral de personas con discapacidad física mediante investigación documental, caracterizando fortalezas, debilidades, barreras, facilitadores y estrategias organizacionales identificadas en Colombia durante 2015–2026. Este componente bibliométrico describe la composición y la organización temática del corpus que sustenta esa investigación.")
bullets(["Describir el entorno normativo, las políticas y las barreras socioculturales mediante las categorías del macrosistema.",
         "Examinar la documentación sobre procesos, cultura e infraestructura organizacional mediante el mesosistema.",
         "Reconocer la presencia documental de ajustes razonables y relaciones laborales cotidianas mediante el microsistema."])
p("Se trata de bibliometría descriptiva y mapeo temático. No se calculan citas recibidas, índice h, cocitación, acoplamiento bibliográfico, impacto editorial ni colaboración internacional: los datos disponibles no sostienen esos indicadores. Tampoco se mide la eficacia de las estrategias de inclusión ni se infiere que su mención documental demuestre implementación real.")

h("2. Fuentes y procedimiento")
p("Se utilizaron la matriz original de revisión sistemática, el informe bibliométrico reorganizado previo y la bibliografía completa seleccionada por la investigadora. Las hojas Matriz documental, Registro de fuentes, Mapa de categorías y Metodología RSL permiten reconstruir las unidades, las exclusiones y las etiquetas. El cuaderno Bibliometric_analysis adjunto se usa como antecedente técnico de la adaptación, no se ejecuta literalmente con variables de otra investigación.")
p("La correspondencia entre filas de la matriz e IDs F se resuelve mediante título normalizado y, cuando el título difiere, DOI/URL normalizado. Se conservan los 22 IDs de exclusión de la solicitud original. El análisis bibliográfico utiliza una fuente única por ID; la matriz binaria fuente–categoría indica presencia con uno y ausencia de etiqueta con cero. Se verifica que no existan duplicados fuente–categoría.")
p("Las 173 asignaciones se mantienen sin recodificar por búsquedas automáticas de palabras. La ausencia de una etiqueta en la matriz no demuestra ausencia del fenómeno en el documento. Para las redes, la coocurrencia es la presencia conjunta de dos categorías o dos términos dentro de una fuente, no dentro de una cita, párrafo o unidad de significado.")
p("La versión temporal principal utiliza los años normalizados de la bibliografía aportada. Esto corrige F007, F021, F033 y F039. Se conserva una columna comparativa con los años de la matriz para hacer visible el efecto. Los títulos, autores y datos editoriales completos se presentan en las 64 referencias; no se vuelven a extraer de índices menos precisos.")
p("La armonización de palabras clave aplica el diccionario explícito de la adaptación precedente, ampliado con equivalencias declaradas de traducción. Cada término normalizado se cuenta una sola vez por fuente. No se aplica clasificación semántica automática, lematización ni inferencia de conceptos ausentes.")

h("3. Definiciones de Jaccard, lift y porcentajes")
h("3.1. Frecuencias y denominadores",2)
p("N = 64 es el número de fuentes únicas. M = 173 es el número de asignaciones fuente–categoría. Para una categoría A, nA es la cantidad de fuentes con esa categoría; para dos etiquetas A y B, nAB es la cantidad de fuentes que contienen ambas.")
bullets(["Porcentaje de cobertura documental de A = 100 × nA/64.",
         "Porcentaje de participación en las asignaciones = 100 × asignaciones de A/173.",
         "Porcentaje de coocurrencia del corpus = 100 × nAB/64.",
         "Porcentaje dentro de un periodo = 100 × fuentes de la categoría en ese periodo/fuentes únicas del periodo.",
         "Porcentaje dentro del subcorpus físico/motor = 100 × fuentes etiquetadas con la categoría y alcance físico/motor/14."])
p("Las coberturas de categorías y dimensiones se solapan y pueden sumar más de 100 %. Las distribuciones excluyentes —año, tipo de literatura, número de categorías por documento— suman 100 % antes del redondeo. Se presentan porcentajes con un decimal e índices con tres decimales; todos los cálculos se realizan con los valores sin redondear. Los valores de Jaccard y lift no se convierten en una misma escala.")
h("3.2. Índice de Jaccard",2)
p("J(A,B) = nAB / (nA + nB − nAB).")
p("Su denominador es la unión de fuentes con A o B. Jaccard varía entre cero y uno: cero indica que no comparten fuentes y uno indica conjuntos idénticos. Un Jaccard de 0,645 significa que el 64,5 % de las fuentes pertenecientes a la unión contiene las dos categorías; no significa que el 64,5 % del corpus total las contenga. El porcentaje del corpus se informa en otra columna.")
h("3.3. Lift",2)
p("EAB = nA × nB / 64; Lift(A,B) = nAB / EAB = nAB × 64 / (nA × nB).")
p("EAB es el número esperado de fuentes compartidas bajo independencia de las etiquetas dentro de este corpus. Lift mayor que uno indica coocurrencia por encima de esa referencia; menor que uno, por debajo; igual a uno, coincidencia con la expectativa. Es una razón adimensional, no una probabilidad, un porcentaje ni un riesgo relativo de inclusión laboral.")
p("Lift utiliza frecuencias marginales y puede elevarse mucho cuando ambas etiquetas son raras. Por ello se interpreta siempre junto con nA, nB, nAB y Jaccard. No se fijan rangos universales de asociación débil o fuerte, no se calculan valores p y no se declara significación estadística.")
h("3.4. Ejemplo y dirección de las relaciones",2)
p("En normativa–gestión, nA = 46, nB = 56 y nAB = 40. La unión es 62; Jaccard = 40/62 = 0,645. El número esperado es 46 × 56/64 = 40,25 y lift = 40/40,25 = 0,994. Es el vínculo más numeroso, pero no está especialmente sobrerrepresentado frente a la expectativa de independencia.")
p("Jaccard y lift son simétricos. En cambio, los porcentajes condicionales son direccionales: gestión aparece en el 87,0 % de las fuentes con normativa (40/46), mientras que normativa aparece en el 71,4 % de las fuentes con gestión (40/56). No debe interpretarse una arista no dirigida como una cadena causal.")

h("4. Depuración y composición del corpus")
table("Conformación del corpus",["Etapa","Fuentes","Porcentaje de las 86 fuentes","Asignaciones","Porcentaje de las 221 asignaciones"],
      [["Registro inicial",86,pct(100),221,pct(100)],["Exclusiones solicitadas",22,pct(100*22/86),48,pct(100*48/221)],
       ["Corpus retenido",64,pct(100*64/86),173,pct(100*173/221)]],
      "Las 48 asignaciones retiradas pertenecen a los 22 documentos excluidos. Las asignaciones no son publicaciones adicionales.",[4.8,1.6,3.7,2.1,4.8])
p("IDs excluidos: "+", ".join(st["exclusiones"])+".")
p("Se retiene el 74,4 % de las fuentes iniciales y el 78,3 % de las asignaciones iniciales. Es un recuento de depuración del archivo, no un flujo PRISMA completo. La hoja metodológica menciona 792 registros de descubrimiento y una nota manual de 71 títulos/194 asignaciones, pero no aporta el registro de cribado necesario para conciliar todas esas etapas. No se reconstruyen motivos o decisiones individuales que no estén disponibles.")

h("5. Distribución temporal")
table("Fuentes por año: matriz y bibliografía normalizada",["Año","Fuentes en la matriz","Fuentes normalizadas","Porcentaje del corpus"],
      [[r["Año"],r["Fuentes matriz"],r["Fuentes"],pct(r["Porcentaje del corpus"])] for r in read("anual")]+[["Total",64,64,"100,0 %"]],
      "El porcentaje se calcula con la columna normalizada y N = 64. Las fuentes se reubican por año; no se incorporan ni eliminan documentos.",[2.0,4.6,4.8,5.6])
figure("01_temporal.png","Frecuencia anual calculada con los años de la bibliografía seleccionada.")
table("Correcciones de año aplicadas",["ID fuente","Año en matriz","Año bibliográfico","Porcentaje del corpus"],
      [[r["ID fuente"],r["Año matriz"],r["Año bibliografía"],pct(r["Porcentaje del corpus"])] for r in read("fechas_corregidas")],
      "Cada documento equivale a 1/64 del corpus. Las razones de las discrepancias se documentan en la bibliografía seleccionada.",[3.0,4.0,4.4,5.6])
p("Con esta normalización, 2021, 2022 y 2025 reúnen ocho fuentes cada uno (12,5 % por año). La media del año bibliográfico es 2021,23 y la mediana, 2021. La frecuencia media de los 12 años incluidos es de 5,33 fuentes. No se observa una trayectoria estrictamente creciente; las oscilaciones no pueden atribuirse a reformas legales, a la pandemia o a cambios nacionales de productividad sin datos adicionales.")
freq_table("periodos","Distribución por intervalos de cuatro años","Periodo")
p("El periodo 2019–2022 concentra 29 fuentes (45,3 %), frente a 14 (21,9 %) en 2015–2018 y 21 (32,8 %) en 2023–2026. Estos porcentajes describen el corpus seleccionado. El último intervalo incluye 2026 con cobertura parcial según la fecha de búsqueda del 4 de noviembre; este reanálisis de diciembre no constituye una actualización de búsqueda.")

h("6. Perfil documental")
freq_table("literatura","Tipo de literatura registrado en la matriz","Tipo de literatura")
p("La distribución combina 31 fuentes académicas, 29 de literatura gris y cuatro institucionales. El tipo registrado ayuda a describir heterogeneidad, no establece una jerarquía automática de calidad. Una tesis puede aportar evidencia situada y un documento institucional puede definir procedimientos, pero no son equivalentes a una evaluación empírica de resultados. La bibliografía final se mantiene como una sola lista alfabética, sin divisiones por tipo.")
freq_table("idiomas","Idioma de publicación registrado","Idioma")
p("Las 62 fuentes en español (96,9 %) y dos en inglés (3,1 %) reflejan el contexto y los registros seleccionados. Las palabras clave en inglés no convierten el documento en una publicación en inglés.")
freq_table("alcance","Alcance poblacional heredado de la matriz","Alcance poblacional")
p("Las etiquetas de alcance no se recodifican a partir de los títulos o de los términos. En particular, no se transforma una fuente contextual en evidencia física/motora por contener una palabra relacionada. El predominio contextual requiere diferenciar las conclusiones transferibles de las que exigen comprobación específica en personas con discapacidad física.")
freq_table("indices","Fuente de descubrimiento o registro","Base de datos fuente")
p("OpenAlex es una plataforma de descubrimiento e indexación, no la revista de publicación. Ocho fuentes (12,5 %) lo tienen también en el campo Revista o fuente de la matriz: ese campo no es adecuado para un ranking homogéneo de revistas. Se utilizan las referencias normalizadas para consultar su identidad editorial, sin mezclar revistas, repositorios e instituciones en un indicador de impacto.")
freq_table("resumen","Disponibilidad y tipo de resumen según el campo de la matriz","Estado resumen")
p("El rótulo de 58 resúmenes indexados describe su procedencia en la matriz, no una auditoría actual de lectura de todos los PDF ni una negación de verificaciones realizadas en fases cualitativas anteriores. La cobertura textual debe registrarse documento por documento. F029 conserva metadatos bibliográficos, pero el archivo disponible es un aviso de acceso restringido.")

h("7. Dimensiones, categorías y subcategorías")
table("Distribución sistémica",["Dimensión","Fuentes distintas","Porcentaje del corpus","Asignaciones","Porcentaje de asignaciones"],
      [[r["Categoría sistémica"],r["Fuentes"],pct(r["Porcentaje del corpus"]),r["Asignaciones"],pct(r["Porcentaje de asignaciones"])] for r in read("dimensiones")],
      "Bases: 64 fuentes y 173 asignaciones. Las fuentes pueden aparecer en varias dimensiones.",[3.5,2.5,3.5,2.5,5.0])
figure("03_dimensiones.png","Diferencia entre cobertura de fuentes y distribución de asignaciones por dimensión.")
p("La mayor cobertura del mesosistema, 57 fuentes, no contradice las 78 asignaciones del macrosistema. Una fuente puede tener dos categorías macrosistémicas y producir dos asignaciones dentro de esa dimensión. Los datos sugieren una organización documental centrada en el entorno regulatorio y en la gestión, con menor densidad relativa de experiencias cotidianas del puesto y de las relaciones laborales.")
table("Categorías deductivas y sus dos porcentajes",["Categoría","Fuentes / asignaciones","Porcentaje del corpus","Porcentaje de asignaciones"],
      [[r["Categoría"],r["Fuentes"],pct(r["Porcentaje del corpus"]),pct(r["Porcentaje de asignaciones"])] for r in sorted(read("categorias"),key=lambda x:-x["Fuentes"])],
      "En este archivo no hay duplicados fuente–categoría; por ello las frecuencias de fuentes y asignaciones por categoría coinciden, pero sus porcentajes tienen denominadores distintos.",[8.2,2.5,3.15,3.15])
figure("02_categorias.png","Cobertura documental no excluyente de las siete categorías.")
p("Gestión, normativa e imaginarios concentran el núcleo del mapa. Las categorías de ajustes y clima tienen 16 y 13 fuentes; arquitectura y territorial, seis y cuatro. La baja frecuencia de una categoría indica escasa cobertura en este registro, no menor importancia de la accesibilidad ni ausencia del problema en Colombia.")
table("Subcategorías agregadas disponibles",["Subcategoría registrada","Asignaciones","Porcentaje de asignaciones","Porcentaje del corpus"],
      [[r["Subcategoría de análisis"],r["Asignaciones"],pct(r["Porcentaje de asignaciones"]),pct(r["Porcentaje del corpus"])] for r in read("subcategorias")],
      "Se conservan las ocho etiquetas agregadas. No equivalen a todas las subcategorías orientadoras del instrumento.",[8.5,2.0,3.5,3.0])
p("La etiqueta compartida de ergonomía, tecnologías de asistencia, teletrabajo y adaptación del puesto no permite separar sus frecuencias individuales. De igual modo, reclutamiento, políticas y gestión aparecen agrupados. Desagregarlos exigiría una nueva codificación trazable en texto completo. La etiqueta Inclusión laboral y participación social corresponde a una única asignación dentro de Gestión Organizacional Inclusiva; su ubicación debe revisarse metodológicamente, sin eliminarla de forma no autorizada.")

h("8. Amplitud temática e integración sistémica")
freq_records=read("amplitud")
table("Número de categorías por fuente",["Categorías por fuente","Fuentes","Porcentaje del corpus"],
      [[r["Categorías por fuente"],r["Fuentes"],pct(r["Porcentaje del corpus"])] for r in freq_records],
      "Cada fuente se cuenta una sola vez. Promedio: 173/64 = 2,703 categorías; mediana: tres.",[7,4,6])
p("Un total de 54 documentos (84,4 %) está asignado a más de una categoría. Seis fuentes alcanzan cinco categorías, pero ninguna tiene seis o siete. Esta amplitud caracteriza el sistema de clasificación; no demuestra interdisciplinariedad, triangulación metodológica ni calidad integral de cada estudio.")
table("Combinaciones de dimensiones por fuente",["Combinación","Fuentes","Porcentaje del corpus"],
      [[r["Combinación"],r["Fuentes"],pct(r["Porcentaje del corpus"])] for r in read("combinaciones")],
      "Combinaciones excluyentes. No se registra la combinación exclusiva macrosistema–microsistema.",[10,2.5,4.5])
p("La combinación macrosistema–mesosistema aparece en 26 fuentes (40,6 %) y las tres dimensiones en 22 (34,4 %). La matriz permite una lectura transversal de normas, gestión y experiencias, pero esa coasignación no prueba que los documentos analicen empíricamente las interacciones entre niveles. Una combinación ausente tampoco demuestra una brecha científica universal.")
table("Cobertura categorial por periodo",["Categoría","Periodo","Fuentes","Porcentaje del periodo"],
      [[abbrev[r["Categoría"]],r["Periodo"],r["Fuentes"],pct(r["Porcentaje del periodo"])] for r in read("categorias_periodo")],
      "Bases por periodo: 14 fuentes (2015–2018), 29 (2019–2022) y 21 (2023–2026). Abreviaturas definidas en la sección 9.",[4.3,4.7,2.5,5.5])
p("En los tres intervalos, la cobertura normativa pasa de 64,3 % a 72,4 % y 76,2 %; imaginarios, de 42,9 % a 44,8 % y 61,9 %. Ajustes razonables alcanza 47,6 % en el último periodo frente a 21,4 % y 10,3 % en los anteriores. Gestión está presente en las 21 fuentes del último intervalo. Son cambios en la composición documental, no tasas de implementación empresarial ni tendencias poblacionales confirmadas.")

h("9. Red de coocurrencia de categorías, Jaccard y lift")
p("Abreviaturas: NORM = Marco Normativo e Incentivos de Ley; IMG = Imaginarios Sociales y Capacitismo; TER = Cadena de Accesibilidad Territorial; GEST = Gestión Organizacional Inclusiva; ARQ = Accesibilidad Arquitectónica; AJU = Ajustes Razonables en el Puesto; CLI = Dinámica Interpersonal y Clima Laboral.")
p("La red no dirigida tiene siete nodos, 21 de 21 aristas posibles y densidad de 1,000 (100,0 % de los pares posibles). La suma de coocurrencias es 192 contribuciones de pares, no 192 documentos. Una fuente con cinco categorías contribuye a diez pares. El umbral para reconocer una arista es una sola fuente compartida; por eso la densidad completa no equivale a integración conceptual robusta.")
pair_table(read("pares_categorias"),"Los 21 pares de categorías: frecuencia, porcentaje, Jaccard y lift")
figure("04_jaccard.png","Mapa de calor de Jaccard. La diagonal es uno por identidad de cada conjunto consigo mismo, no una arista adicional.")
figure("05_lift.png","Mapa de calor de lift entre categorías. La diagonal se omite porque la comparación consigo misma no constituye asociación entre categorías.")
h("9.1. Volumen y similitud del núcleo documental",2)
p("Normativa–gestión comparte 40 fuentes (62,5 %), imaginarios–gestión 28 (43,8 %) y normativa–imaginarios 24 (37,5 %). Sus Jaccard son 0,645, 0,467 y 0,444. El núcleo normativo-organizacional-cultural describe el mayor volumen de codificación conjunta. Veinte fuentes (31,3 % del corpus) tienen simultáneamente las tres etiquetas; esa intersección triple no debe confundirse con la suma de los tres pares.")
p("Los lifts de esos vínculos son 0,994, 1,000 y 1,043. Esto matiza la interpretación anterior: el triángulo es dominante por volumen, pero las categorías son tan frecuentes que su coocurrencia no supera de forma marcada la expectativa marginal. No hay contradicción entre Jaccard elevado y lift cercano a uno; responden preguntas distintas.")
h("9.2. Integración organizacional y relaciones del microsistema",2)
p("Gestión–ajustes comparte 15 fuentes (23,4 %), Jaccard 0,263 y lift 1,071. Gestión–clima comparte 13 (20,3 %), Jaccard 0,232 y lift 1,143. Las 13 fuentes con clima también tienen gestión; sin embargo, el Jaccard es moderado porque solo 13 de las 56 fuentes con gestión incorporan clima. La inclusión completa del conjunto pequeño en el grande no implica conjuntos equivalentes.")
p("Imaginarios–clima y ajustes–clima presentan lift de 1,231, con ocho y cuatro fuentes compartidas, respectivamente. Estas asociaciones pueden orientar la lectura cualitativa de cómo cultura, apoyo y adaptación se conectan, pero no prueban que una intervención en una dimensión produzca mejoras en otra.")
h("9.3. Accesibilidad: asociación relativa alta con pocos documentos",2)
p("Territorial–arquitectónica tiene nA = 4, nB = 6 y nAB = 2 (3,1 % del corpus). Su unión es ocho y Jaccard = 0,250. Bajo independencia se esperaban 0,375 fuentes compartidas, por lo que lift = 5,333. Las fuentes compartidas son F011 y F012. El primer documento aborda transporte en Bucaramanga y el segundo el acceso a derechos; esa coincidencia indica un punto de articulación documental, no evidencia de una cadena de accesibilidad resuelta.")
p("Territorial–clima tiene dos fuentes compartidas, F010 y F011, Jaccard 0,133 y lift 2,462. En ambos ejemplos, la baja frecuencia marginal hace que el lift sea sensible a pocos registros. Si territorial–arquitectónica perdiera una coocurrencia manteniendo sus marginales, su lift pasaría de 5,333 a 2,667: es una ilustración de sensibilidad, no un resultado observado adicional.")
p("Territorial–imaginarios presenta lift de 0,500, con una fuente compartida frente a dos esperadas. Territorial–gestión tiene lift de 0,857. Estos valores indican coetiquetado por debajo de la referencia dentro de la matriz; no implican incompatibilidad sustantiva entre accesibilidad, gestión y cultura.")
figure("06_red_categorias.png","Red ponderada de categorías. Grosor: nAB; tamaño: frecuencia documental; color/estilo: lift por encima o no de uno.")
table("Frecuencia y fuerza de los nodos",["Categoría","Fuentes","Porcentaje del corpus","Grado","Fuerza ponderada"],
      [[abbrev[r["Categoría"]],r["Fuentes"],pct(r["Porcentaje del corpus"]),r["Grado"],r["Fuerza"]] for r in read("nodos")],
      "Grado: número de categorías conectadas. Fuerza: suma de nAB en sus aristas. No se interpreta como influencia científica.",[4,2.5,4.5,2,4])
p("Todos los nodos tienen grado seis, por lo que el grado no discrimina centralidad en esta red completa. Gestión tiene fuerza 105, normativa 93 e imaginarios 74. Esa diferencia expresa volumen de pares incidentes, condicionado por sus frecuencias y por la amplitud de codificación. No se usa centralidad de intermediación para afirmar liderazgo conceptual.")
p(f"En los 21 pares, {st['categorias_lift_mayor1']} tienen lift mayor que uno, {st['categorias_lift_menor1']} menor que uno y dos igual a uno. Esto es una clasificación descriptiva con valores sin redondear; no un conteo de asociaciones estadísticamente significativas.")

h("10. Frecuencias y red de palabras clave")
h("10.1. Normalización y universo de términos",2)
p("El universo normalizado comprende 272 términos. Se unifican explícitamente labor market inclusion, labor inclusion, workplace inclusion y employment inclusion como inclusión laboral; people/persons with disabilities como personas con discapacidad; physical disability como discapacidad física; remote work como teletrabajo; y variantes declaradas de reasonable accommodation/adjustment como ajustes razonables. Se traducen también disability, labor law, public policy y otros términos del diccionario. No se equiparan conceptos distintos por proximidad temática.")
p("Cada fuente aporta como máximo una ocurrencia por término normalizado. Así, inclusión laboral aparece en 33 fuentes, discapacidad en 15 y ajustes razonables en nueve. Estas frecuencias no se obtienen sumando sin control todas las variantes: cuando una fuente contiene varias equivalencias se cuenta una sola vez. Se mantiene la separación entre términos como inclusión laboral, empleo inclusivo y empleo de personas con discapacidad cuando no forman parte de una equivalencia declarada.")
table("Términos de la red y frecuencia documental",["Nodo","Palabra clave normalizada","Fuentes","Porcentaje del corpus"],
      [[r["Nodo"],r["Término"],r["Fuentes"],pct(r["Porcentaje del corpus"])] for r in read("nodos_palabras")],
      "Se muestran todos los términos con frecuencia ≥ 3, sin omitir empates. Los códigos identifican los nodos de la figura de red; no son códigos cualitativos.",[1.7,9.2,1.8,4.3])
figure("07_palabras.png","Veinte términos normalizados más frecuentes. Los empates restantes se conservan en la tabla completa de nodos.")
p("Colombia está presente en 41 fuentes (64,1 %), personas con discapacidad en 34 (53,1 %) e inclusión laboral en 33 (51,6 %). Discapacidad física aparece en diez (15,6 %), cifra diferente de las 14 fuentes etiquetadas como alcance directo físico/motor: palabras clave y clasificación poblacional son variables distintas.")
h("10.2. Red y pares de mayor coocurrencia",2)
p("Para la red se retienen nodos con frecuencia ≥ 3 y aristas con nAB ≥ 2. No se elimina Colombia ni otros términos generales de esta figura. Se obtienen 31 nodos y 122 aristas de 465 posibles, con densidad 0,262 (26,2 %). Esta densidad corresponde al universo filtrado, no al conjunto de 272 términos. El umbral es una decisión de legibilidad; los términos raros permanecen en el universo calculado, aunque no aparecen como nodos.")
pair_table(read("pares_palabras_red")[:15],"Quince pares de palabras clave de mayor coocurrencia")
p("Colombia–personas con discapacidad comparte 22 fuentes (34,4 %), Jaccard 0,415 y lift 1,010. Es el vínculo de mayor volumen, pero prácticamente coincide con la expectativa marginal. Inclusión laboral–personas con discapacidad comparte 20 (31,3 %), Jaccard 0,426 y lift 1,141. Colombia–inclusión laboral tiene 17 fuentes (26,6 %) y lift 0,804: un vínculo frecuente puede quedar por debajo de la referencia de independencia.")
p("Derechos de las personas con discapacidad–personas con discapacidad comparte nueve fuentes (14,1 %) y lift 1,694. Derecho laboral–empleo de personas con discapacidad comparte seis (9,4 %) y lift 1,778. Estos pares revelan concentraciones terminológicas relativas que complementan el volumen, sin medir la profundidad del análisis jurídico o de la implementación organizacional.")
figure("08_red_palabras.png","Red de términos normalizados con códigos de nodo para evitar superposición de etiquetas. La tabla de términos proporciona sus nombres completos.")
h("10.3. Pares de mayor lift dentro de la red filtrada",2)
pair_table(read("pares_palabras_lift"),"Quince pares de mayor lift: únicamente aristas con nAB ≥ 2 y nodos con frecuencia ≥ 3")
p("Marco jurídico–política pública alcanza lift 9,600 con tres fuentes compartidas (4,7 %). Su Jaccard de 0,500 muestra que tres de las seis fuentes de la unión contienen ambos términos; aun así, el soporte absoluto es pequeño. SG-SST–ajustes razonables alcanza lift 4,741 con dos fuentes (3,1 %), lo que señala un foco para verificar la articulación entre gestión de riesgos y adaptación del puesto.")
p("La tabla no es un ranking universal de importancia: se limita a la red filtrada y los lifts más altos suelen corresponder a pocos documentos. No se excluyen términos genéricos de las tablas, no se detectan comunidades con un algoritmo de agrupamiento y no se atribuyen nombres a clústeres que no fueron calculados.")

h("11. Interpretación integrada y ejes complementarios")
h("11.1. Lectura macrosistémica",2)
p("La cobertura de normativa e imaginarios permite formular una pregunta documental central: cómo se vinculan los marcos de protección y los sesgos o representaciones con la organización del trabajo. La alta coocurrencia con gestión ubica ese problema en el núcleo del corpus, pero el lift cercano a uno impide presentarlo como una asociación extraordinaria. La revisión cualitativa debe distinguir reconocimiento de derechos, conocimiento empresarial y aplicación comprobada.")
p("Para la investigación, la fortaleza documental es la amplitud de referentes normativos; la debilidad es que frecuencia de referencias no equivale a cumplimiento. Como orientación para el análisis, conviene separar barreras de interpretación jurídica, uso de incentivos y actitudes de contratación. El informe no afirma tasas de conocimiento de beneficios, porcentajes de nómina certificada ni efectos de la estabilidad reforzada porque no se han agregado datos empíricos comparables de esas variables.")
h("11.2. Lectura mesosistémica",2)
p("Gestión Organizacional Inclusiva está presente en la mayor parte del corpus y sirve como eje de conexión con procesos, cultura, infraestructura y condiciones del puesto. Sin embargo, arquitectura y territorial tienen baja cobertura. Esto aconseja revisar si la documentación privilegia políticas declaradas frente a la continuidad material del desplazamiento y del acceso al lugar de trabajo.")
p("El alto lift territorial–arquitectónica ofrece un punto de revisión situado, no una conclusión general. La cadena vivienda–transporte–edificio–puesto exige distinguir barreras externas a la empresa de ajustes bajo control organizacional. Las frecuencias permiten localizar documentos relevantes, pero no describen inclinaciones de rampas, tiempos de viaje, autonomía física o cobertura de transporte adaptado en Colombia.")
h("11.3. Lectura microsistémica",2)
p("Ajustes y clima aparecen en una cuarta parte y una quinta parte del corpus, respectivamente. Que todas las fuentes con clima también tengan gestión sugiere que el registro sitúa la experiencia interpersonal dentro de la organización. No demuestra que existan mecanismos eficaces de apoyo ni igualdad de ascenso. La síntesis de experiencias debe contrastar las políticas con voces, situaciones y citas textuales verificadas.")
table("Sensibilidad según la etiqueta física/motora",["Categoría","Fuentes del corpus","Porcentaje del corpus","Fuentes físicas/motoras","Porcentaje del subcorpus"],
      [[abbrev[r["Categoría"]],r["Fuentes"],pct(r["Porcentaje del corpus"]),r["Fuentes físicas/motoras"],pct(r["Porcentaje subcorpus físico/motor"])] for r in read("sensibilidad")],
      "Bases: 64 y 14 fuentes. La etiqueta poblacional es heredada; no es una nueva verificación de la población en texto completo.",[3.0,3.0,3.3,3.5,4.2])
p("La cobertura territorial y arquitectónica asciende a 21,4 % dentro del subcorpus físico/motor, frente a 6,3 % y 9,4 % en el corpus completo. Gestión sigue siendo dominante (78,6 %), mientras que clima registra 14,3 %. Es una sensibilidad de clasificación, no una comparación estadística entre poblaciones independientes.")
h("11.4. Ejes complementarios candidatos, no categorías emergentes confirmadas",2)
p("Los títulos de las referencias permiten reconocer ejes que pueden enriquecer la codificación posterior: interseccionalidad de género y discapacidad; sostenibilidad económica de la inclusión; permanencia y protección del empleo; y articulación territorial de la accesibilidad. Se presentan como candidatos o ejes de lectura, no como categorías emergentes validadas mediante nuevas unidades de significado.")
bullets(["Género y discapacidad: Pineda Duque y Luna Ruiz (2018) y Muñoz Guerrero y Jaramillo Ocampo (2024) permiten localizar documentos centrados en mujeres. El segundo, F029, mantiene la limitación de acceso textual.",
         "Dimensión económica: Betancur Mesa (2022) aborda impactos financieros en una empresa del sector servicios, según el título de su referencia. No se infieren ahorros, costos o rentabilidad sin extraer los resultados pertinentes.",
         "Permanencia y protección: Castaño González y Escudero Pulgarín (2018) y Pinzón Macias (2026) permiten ubicar estabilidad reforzada y reubicación como asuntos documentales. Se conserva F044 con su identidad correcta.",
         "Articulación territorial: González Jiménez y Rodríguez Amado (2016) y Toro-Hernández et al. (2020) ayudan a localizar transporte y activos comunitarios. No se reasignan categorías a partir del título."])
p("Estos ejemplos se sustentan en las identidades bibliográficas aportadas, no en citas nuevas extraídas de los PDF. No se añade una tabla de prevalencia de categorías emergentes ni se modifican las 173 asignaciones. Para confirmarlas se requiere cita exacta, página o sección, código breve y justificación, conforme al protocolo de la investigación.")

h("12. Límites y calidad del análisis")
bullets(["Corpus seleccionado, no exhaustividad demostrada. La matriz refleja las fuentes y decisiones registradas; no se certifica cobertura de toda la producción colombiana.",
         "Periodo parcial. La búsqueda termina el 4 de noviembre de 2026. El recálculo de diciembre no incorpora publicaciones posteriores.",
         "Etiquetas heredadas. La clasificación de dimensiones, categorías, subcategorías y población no se valida de nuevo en cada texto completo.",
         "Diferencia entre fuentes, asignaciones y citas. Las 64 fuentes bibliométricas no equivalen al subconjunto de 24 fuentes que anteriormente aportaba 56 unidades de significado verificadas. Ese último recuento describe la matriz cualitativa de aquella fase, no limita el corpus bibliométrico ni acredita codificación completa de los 64 documentos.",
         "Disponibilidad textual. F029 tiene acceso restringido; F039 tuvo un PDF local mal identificado en una fase anterior. Para referencias se utiliza su identidad editorial corregida, sin incorporar citas del documento equivocado. F044 conserva el archivo correcto aportado posteriormente.",
         "No independencia de decisiones de clasificación. Las categorías pueden estar relacionadas por el propio diseño deductivo; lift no elimina ese condicionamiento.",
         "Inestabilidad en conjuntos pequeños. Lifts elevados con dos o tres documentos deben tratarse como señales exploratorias. No hay pruebas de significación, intervalos de confianza ni ajuste por comparaciones múltiples.",
         "Normalización terminológica parcial. El diccionario explícito reduce variantes, pero no resuelve todos los sinónimos ni garantiza equivalencia conceptual perfecta.",
         "Densidad dependiente del umbral. Una red completa con umbral de una coocurrencia no es prueba de fuerte integración; la red de palabras depende de frecuencia ≥ 3 y coocurrencia ≥ 2.",
         "Metadatos heterogéneos. No se desambiguan autores ni afiliaciones; no se calculan productividad individual, redes internacionales o impacto editorial.",
         "Normativa histórica. La presencia de leyes o resoluciones dentro del corpus no prueba vigencia actual ni reemplaza asesoría jurídica. Se evita afirmar obligaciones vigentes sin cotejo normativo independiente.",
         "Calidad de evidencia no ponderada. Todas las fuentes cuentan una vez en las frecuencias; no se aplica una evaluación homogénea de calidad ni se sintetizan tamaños de efecto."])
p("La estrategia original también presenta diferencias entre los bloques declarados y los códigos de asignación: B8 aparece vinculado a clima sin la misma trazabilidad en Estrategia normalizada, y B2 no registra asignaciones retenidas. Estos puntos deben documentarse, no resolverse mediante recodificación implícita.")

h("13. Conclusiones y recomendaciones")
p("Primera conclusión: el corpus verificable tras las exclusiones es de 64 fuentes y 173 asignaciones. La bibliografía completa y el análisis se refieren al mismo conjunto de IDs. Las cuatro correcciones temporales cambian la distribución anual, pero no las frecuencias categoriales ni las redes.")
p("Segunda conclusión: la gestión organizacional, la normativa y los imaginarios constituyen el núcleo de mayor cobertura y coocurrencia. Jaccard confirma un alto solapamiento relativo de normativa y gestión, pero lift muestra que su volumen es cercano al esperado. La centralidad descriptiva no debe confundirse con asociación excepcional, eficacia o causalidad.")
p("Tercera conclusión: los vínculos de accesibilidad pueden tener gran asociación relativa y escaso soporte absoluto. Territorial–arquitectónica es el ejemplo más claro: lift 5,333, pero solo dos fuentes. La prioridad razonable es revisar esas fuentes y fortalecer la extracción sobre la cadena de accesibilidad, no elevar el hallazgo a una regularidad nacional.")
p("Cuarta conclusión: el microsistema está menos cubierto que el macro y el meso. Para responder al objetivo sobre experiencias laborales, es necesario diferenciar testimonios, condiciones del puesto, apoyo cotidiano, permanencia y oportunidades de desarrollo. La bibliometría identifica dónde mirar; las citas verificadas sostienen las afirmaciones cualitativas.")
p("Quinta conclusión: las palabras clave normalizadas convergen con el núcleo de derechos, empleo y gestión, aunque sus asociaciones no son una validación independiente, porque se derivan de las mismas fuentes. Se deben conservar diccionario, umbrales y conteos marginales para hacer comparables versiones futuras.")
h("Recomendaciones para la continuación documental",2)
bullets(["Construir una ficha por fuente que distinga metadatos comprobados, texto accesible, lectura completa, citas verificadas y estado de codificación.",
         "Mantener separados corpus bibliográfico (64), asignaciones temáticas (173) y unidades de significado de la matriz cualitativa. No usar un mismo porcentaje para esas tres unidades.",
         "Revisar las fuentes de alta asociación relativa y bajo soporte, indicando IDs y páginas al integrar sus hallazgos.",
         "Desagregar las subcategorías solo mediante una nueva extracción documentada, con reglas claras y control de doble codificación.",
         "Validar los ejes emergentes candidatos a partir de evidencia textual; no deducirlos de centralidades ni convertir palabras clave en hallazgos empíricos.",
         "Actualizar la búsqueda si se desea cubrir todo 2026. Registrar la fecha y los documentos incorporados antes de recalcular indicadores.",
         "Aplicar una valoración de calidad adecuada a cada diseño y separar normas, análisis conceptuales y estudios empíricos cuando se sintetice evidencia, sin dividir necesariamente la bibliografía alfabética."])

h("14. Reproducibilidad y procedencia técnica")
p("El reanálisis reutiliza la lógica del código adaptado previamente: vinculación de registros, exclusiones por ID, deduplicación, matriz binaria y conteo de coocurrencias. Se añadieron lift para cada par, denominadores porcentuales explícitos, comparación de años y armonización terminológica declarada. Las figuras se generan exclusivamente con las tablas auditadas y un valor fijo de semilla (42) para los diseños de red.")
p("El cuaderno Bibliometric_analysis proporcionado constituye un antecedente de programación y visualización. Su contexto original corresponde a modelación de enfermedades de cultivos y variables climáticas; no se transfieren sus conclusiones ni sus modelos a la investigación de inclusión laboral. El repositorio indicado previamente por la investigadora es https://github.com/agrocompuepidemlab/Climate-driven-modelling-potato-crop-diseases-Approach-to-evidence-based-decision-system. Esta procedencia técnica se distingue del corpus documental de 64 fuentes.")
p("Skywork.ai se emplea como apoyo computacional y de redacción: ejecución del análisis, control de conteos, elaboración de tablas y figuras y composición del informe. Las decisiones de alcance, pertinencia, interpretación y validación de citas corresponden a la investigadora. El uso de la plataforma no garantiza por sí mismo exhaustividad, exactitud de metadatos ni lectura del texto íntegro.")
p("Controles realizados: igualdad entre IDs retenidos y referencias; 64 fuentes únicas; 173 pares fuente–categoría sin duplicación; 21 pares de categorías; suma de pesos 192; frecuencias anuales conciliadas con 64; frecuencias de categoría y subcategoría conciliadas con 173; índices Jaccard entre cero y uno; coocurrencias no superiores a sus marginales.")
p("Identificador SHA-256 de la matriz analizada: "+st["sha256"]+".")
p("Entorno de cálculo: "+", ".join(k+" "+v for k,v in st["versiones"].items())+". El original se conserva sin modificaciones. Los porcentajes de las tablas identifican siempre su base; los resultados son deterministas salvo variaciones de composición editorial.")

h("15. Trazabilidad de las categorías")
table("Fuentes incluidas en cada categoría",["Categoría","Fuentes","Porcentaje del corpus","Identificadores F"],
      [[abbrev[r["Categoría"]],r["Fuentes"],pct(r["Porcentaje del corpus"]),r["Identificadores"]] for r in read("fuentes_categoria")],
      "Las listas se solapan. Cada ID puede buscarse en el Registro de fuentes de la matriz original; no son 173 documentos distintos.",[2.0,1.5,3.2,10.3])

h("16. Referencias del corpus completo")
p("Lista única alfabética de 64 referencias en APA 7, sin separar literatura académica, gris e institucional. Se reproduce la bibliografía seleccionada. La inclusión de una referencia no acredita codificación de su texto íntegro. Algunos campos secundarios pendientes —editores o paginación de capítulos, tipo de trabajo o abreviaturas de apellidos— conservan las limitaciones ya documentadas.")
for ref in bibrefs:
    q=d.add_paragraph()
    q.paragraph_format.left_indent=Cm(1.27)
    q.paragraph_format.first_line_indent=Cm(-1.27)
    q.paragraph_format.line_spacing=2
    q.paragraph_format.space_after=Pt(5)
    parts=re.split(r"(\*[^*]+\*)",ref)
    for part in parts:
        r=q.add_run(part.strip("*") if part.startswith("*") and part.endswith("*") else part)
        r.italic=part.startswith("*") and part.endswith("*")
        r.font.size=Pt(10)
p("Control editorial: se priorizan portadas y registros editoriales según la bibliografía seleccionada. F007 se registra en 2025, F021 en 2025, F033 en 2021 y F039 en 2021. F074 conserva 2025 pese al encabezado alternativo de 2026. F071 mantiene volumen III conforme al registro editorial y documenta la discrepancia con el extracto. Los capítulos F012 y F050 y algunas entradas de repositorio conservan campos secundarios por completar; no se inventan metadatos.")
d.core_properties.title="Informe bibliométrico extenso: inclusión laboral y discapacidad en Colombia — Jaccard y lift"
d.core_properties.subject="64 fuentes, 173 asignaciones; porcentajes y redes de categorías y palabras clave"
d.core_properties.author="Investigación documental"
d.core_properties.keywords="inclusión laboral, discapacidad, Colombia, Jaccard, lift, bibliometría"
d.save(OUT)
check=Document(OUT)
assert len(check.tables)==table_count
assert len(check.inline_shapes)==8
assert table_count>=20
for t in check.tables:
    assert any("porcentaje" in c.text.lower() or "%" in c.text for c in t.rows[0].cells)
texts=[p.text for p in check.paragraphs]
assert sum(x.startswith("Aristizábal Gómez, K. V.") for x in texts)==1
assert all(re.sub(r"\*([^*]+)\*",r"\1",ref) in texts for ref in bibrefs)
report={"docx":str(OUT),"tablas":table_count,"figuras":len(check.inline_shapes),"referencias":64,
        "palabras_aproximadas":sum(len(p.text.split()) for p in check.paragraphs)+sum(len(c.text.split()) for t in check.tables for r in t.rows for c in r.cells),
        "porcentaje_en_todas_las_tablas":True}
(DATA/"validacion_informe.json").write_text(json.dumps(report,ensure_ascii=False,indent=2))
print(json.dumps(report,ensure_ascii=False,indent=2))
