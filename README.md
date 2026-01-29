# ARG LNB Históricos — exportador a CSV

Este proyecto toma la planilla `LIGA NACIONAL-Jugadores.xlsx` (con múltiples solapas) y genera CSVs “limpios” para usarlos como *sources* (por ejemplo en NotebookLM).

## Requisitos

- Python 3.9+ (incluido en macOS)
- No requiere dependencias externas (no usa `pandas` / `openpyxl`)

## Uso

```bash
python3 scripts/export_csv_sources.py --input "LIGA NACIONAL-Jugadores.xlsx" --out-dir out
```

Salida:

- `out/sheets/*.csv`: un CSV por solapa (mismo contenido, nombres descriptivos).
- `out/normalized/*.csv`: tablas “long/normalizadas” útiles para consultas.
- `out/notebooklm/*.csv`: carpeta “plana” lista para subir, con nombres descriptivos (y `Resultados` unificado en `resultados_lnb.csv`).
- `out/manifest.json`: lista de archivos generados + conteos.
- `out/validation.json`: validación estructural del bundle `out/notebooklm/` (columnas/filas).
- `out/sheets_validation.json`: validación estructural de `out/sheets/` (columnas/filas).

Para NotebookLM, normalmente conviene subir `out/normalized/*.csv` (y/o los `out/sheets/*.csv` si querés mantener el formato original).

Si querés definir otro destino para esa carpeta “plana”:

```bash
python3 scripts/export_csv_sources.py --bundle-dir out/para_subir
```

## Notas de limpieza

- Recorta espacios, normaliza whitespace y elimina filas/columnas vacías.
- Normaliza nombres de columnas a `snake_case` ASCII (sin tildes).
- Convierte seriales de Excel a fecha ISO (`YYYY-MM-DD`) en columnas conocidas (`nacio`, `fecha`).
