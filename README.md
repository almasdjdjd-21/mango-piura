# Mango de Piura
### Producción y cosecha por región y mes, 2019–2023

![Tablero](https://almasdjdjd-21.github.io/img/tablero-03.webp)

**Pregunta:** ¿cuánto mango produce Piura, en qué meses se cosecha y qué pasó con El Niño 2023?

**Fuente:** **MIDAGRI – SIEA**, anuarios de producción agrícola 2019–2023 (cuadros de mango por región y mes).

## Hallazgos
- Piura aporta el **69,6 %** del mango del Perú (2019–2023); le siguen Lambayeque (12,6 %) y Áncash (8,0 %).
- Diciembre y enero concentran el **74 %** de la cosecha de Piura.
- En oct-dic 2023, año de El Niño costero, la cosecha **cayó 78 %** frente a 2022 y el precio en chacra pasó de **S/ 0,80 a S/ 4,23** por kilo. Los datos muestran que ambas cosas coincidieron; el análisis no aísla otras causas.

## Cómo lo hice
| Paso | Archivo | Qué hace |
|---|---|---|
| 1 | `scripts/p01_descargar.py` | Descarga los 5 anuarios del MIDAGRI. |
| 2 | `scripts/p02_procesar.py` + `sql/indicadores.sql` | Extrae el mango por región y mes, arma la base **SQLite** (`mango.db`) y crea las vistas y controles en **SQL**. |
| 3 | `scripts/p03_excel.py` | Arma el Excel **con fórmulas** y hoja de controles (8 hojas). |
| 4 | `scripts/p04_powerbi.py` | Genera el tablero de Power BI (6 páginas): mapa, calendario de calor y pictogramas. |
| 5 | `scripts/p05_graficos_web.py` | Genera los gráficos de la tarjeta del portafolio (mapa del Perú, calendario y pictogramas). |

## Archivos
- `sql/indicadores.sql`: vistas (catálogos, hechos mensuales y anuales, participación) y controles.
- `data/processed/mango.db`: base SQLite lista para consultar.
- `excel/Mango_Piura_Produccion_Cosecha.xlsx`: el libro de Excel.
- `powerbi/`: proyecto de Power BI (.pbip).
- `docs/dashboard-powerbi.md`: qué explicar en cada página.

## Ver en línea
- [Tablero de Power BI](https://app.powerbi.com/view?r=eyJrIjoiZGVlZGIzZmItOGYxNS00N2M0LWFiOWEtZjgzOTI1YWFhYzQxIiwidCI6ImI0YTQwNTQ1LTc3NzktNGIzOC1hZmY3LTFmMTczOGY4MDg0MCIsImMiOjR9)
- [Tarjeta del proyecto en mi portafolio](https://almasdjdjd-21.github.io/#proyectos)

## Repetirlo
```bash
pip install openpyxl pillow
python scripts/p01_descargar.py
python scripts/p02_procesar.py
python scripts/p03_excel.py
powershell -File scripts/recalcular.ps1
python scripts/p04_powerbi.py
```
### Abrir el tablero en Power BI Desktop
1. Abre el archivo `.pbip` de la carpeta `powerbi/`.
2. En **Transformar datos → Editar parámetros**, cambia `CarpetaDatos` por la ruta de tu carpeta `data/processed/` (con `\` al final).
3. Pulsa **Actualizar**.

---

**Autor:** Emir Alonso Martinez Sanchez · Analista financiero y de datos
· [Portafolio](https://almasdjdjd-21.github.io) · [Perfil de GitHub](https://github.com/almasdjdjd-21)
