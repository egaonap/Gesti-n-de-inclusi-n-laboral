# Código reproducible del análisis bibliométrico

## Inclusión laboral y discapacidad en Colombia, 2015–2026

Este paquete contiene el código utilizado para recalcular el análisis final del corpus documental de 64 fuentes, después de aplicar las 22 exclusiones especificadas. Produce frecuencias, porcentajes, coocurrencias, índice de Jaccard, lift y gráficas.

## Archivos

- `recalcular_jaccard_lift64.py`: script principal empleado en el recálculo final.
- `analisis_bibliometrico.py`: módulo auxiliar para lectura, normalización y reglas de exclusión.
- `mapeo_bibliometrico.py`: módulo auxiliar con la armonización explícita de palabras clave y el orden de categorías.
- `redactar_informe_jaccard_lift64.py`: script de composición del informe extenso en Word, a partir de los resultados ya calculados.
- `requirements.txt`: dependencias de Python.

## Fuente de entrada

El script principal está configurado para trabajar con la matriz Excel:

`matriz_revision_sistematica_inclusion_discapacidad_colombia_2015_2026 vfrd (3).xlsx`

Para ejecutarlo fuera del entorno original, ajuste en `recalcular_jaccard_lift64.py` las constantes `ROOT`, `SESSION`, `SRC` y `BIB` para apuntar a sus propias carpetas.

El script también valida la correspondencia entre los 64 IDs retenidos y un archivo JSON de referencias normalizadas llamado `bibliografia64_referencias.json`. Este JSON se generó durante la normalización bibliográfica. Si se ejecuta el análisis fuera del entorno de la investigación, conserve ese archivo en la carpeta de sesión indicada o adapte la validación a su ubicación.

## Ejecución

Instale las dependencias:

```bash
python -m pip install -r requirements.txt
```

Ejecute el recálculo:

```bash
python recalcular_jaccard_lift64.py
```

Después, si desea reconstruir el informe Word:

```bash
python redactar_informe_jaccard_lift64.py
```

## Criterios incorporados

- Corpus inicial: 86 fuentes y 221 asignaciones.
- Exclusiones: F003, F004, F006, F009, F014, F018, F019, F025, F040, F051, F052, F058, F060, F061, F063, F064, F065, F066, F075, F080, F081 y F082.
- Corpus final: 64 fuentes y 173 asignaciones fuente–categoría.
- Categorías: marco normativo, imaginarios/capacitismo, accesibilidad territorial, gestión organizacional, accesibilidad arquitectónica, ajustes razonables y clima laboral.
- Jaccard: `nAB / (nA + nB - nAB)`.
- Lift: `(nAB × N) / (nA × nB)`.

## Interpretación responsable

Los índices describen relaciones de coetiquetado dentro de la matriz. No representan citación, causalidad, impacto científico, eficacia de estrategias de inclusión ni pruebas de significación estadística. Las asociaciones con pocos documentos compartidos requieren lectura cautelosa, aunque el lift sea alto.
