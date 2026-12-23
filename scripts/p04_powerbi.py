"""
Paso 4 - Tablero de Power BI (proyecto .pbip) con los colores del portafolio.

Lee los CSV de data/processed y escribe powerbi/MangoPiura.pbip (6 páginas, barra lateral con menú y filtros).
La primera vez que se abre: Inicio -> Actualizar, y luego Archivo -> Guardar.
Uso: python scripts/p04_powerbi.py   (o --solo-informe para no tocar el modelo ni los datos)
     PAGINA=2 python scripts/p04_powerbi.py --solo-informe   (abre en otra página, para revisar)
"""
import json
import os
import shutil
import sys
import uuid
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
PROC = RAIZ / "data" / "processed"
PBI = RAIZ / "powerbi"
NOMBRE = "MangoPiura"
MODELO = PBI / f"{NOMBRE}.SemanticModel"
INFORME = PBI / f"{NOMBRE}.Report"
TEMA_BASE = RAIZ.parent / "Analisis Financiero Consumo Masivo" / "powerbi" / "tema-portafolio.json"

BEIGE, CARBON, GRIS = "#F5F1E4", "#2C2E2A", "#5F625A"
VERDE, ROJO, AMARILLO, AZUL, ROSA = "#8ED462", "#FF705D", "#F5E211", "#2BA0FF", "#EBC1FF"

# ---------------------------------------------------------------------------
# 1. Modelo de datos (modelo estrella: 2 tablas de hechos y 3 catálogos)
# ---------------------------------------------------------------------------
TABLAS = {
    "mensual": ("mensual.csv", {"anio": "entero", "mes_num": "entero", "mes": "texto", "mes_corto": "texto",
                                "fecha": "fecha", "campana": "texto", "region": "texto", "toneladas": "numero",
                                "precio_kg": "numero", "valor_chacra_soles": "numero"}),
    "anual": ("anual.csv", {"anio": "entero", "region": "texto", "produccion_t": "numero", "superficie_ha": "numero",
                            "rendimiento_t_ha": "numero", "precio_kg": "numero", "participacion": "numero"}),
    "regiones": ("regiones.csv", {"region": "texto", "orden": "entero", "grupo": "texto"}),
    "anios": ("anios.csv", {"anio": "entero", "condicion": "texto"}),
    "meses": ("meses.csv", {"mes_num": "entero", "mes": "texto", "mes_corto": "texto"}),
}
ORDEN = {("meses", "mes_corto"): "mes_num", ("meses", "mes"): "mes_num", ("regiones", "region"): "orden"}
OCULTAS = {"orden"}
RELACIONES = [("mensual", "region", "regiones", "region"), ("mensual", "anio", "anios", "anio"),
              ("mensual", "mes_num", "meses", "mes_num"), ("anual", "region", "regiones", "region"),
              ("anual", "anio", "anios", "anio")]
T, PCT, DEC1, SOL = "#,0", "0%", "#,0.0", "0.00"
MEDIDAS = [
    ("Producción (t)", "SUM(mensual[toneladas])", T),
    ("Producción Perú (t)", "CALCULATE([Producción (t)], ALL(regiones))", T),
    ("% del Perú", "DIVIDE([Producción (t)], [Producción Perú (t)])", PCT),
    ("Hectáreas cosechadas", "SUM(anual[superficie_ha])", T),
    ("Rendimiento (t/ha)", "DIVIDE(SUM(anual[produccion_t]), [Hectáreas cosechadas])", DEC1),
    ("Precio en chacra (S/ kg)", "DIVIDE(SUM(mensual[valor_chacra_soles]), "
                                 "CALCULATE(SUM(mensual[toneladas]), mensual[precio_kg] > 0)) / 1000", SOL),
    ("Producción dic-ene (t)", "CALCULATE([Producción (t)], meses[mes_num] IN {12, 1})", T),
    ("% en dic-ene", "DIVIDE([Producción dic-ene (t)], [Producción (t)])", PCT),
    ("Producción oct-dic (t)", "CALCULATE([Producción (t)], meses[mes_num] >= 10)", T),
    ("Precio oct-dic (S/ kg)", "CALCULATE([Precio en chacra (S/ kg)], meses[mes_num] >= 10)", SOL),
    ("Índice estacional", "DIVIDE([Producción (t)], CALCULATE([Producción (t)], ALL(meses))) * 12", "0.00"),
    ("Mes pico", 'VAR t = ADDCOLUMNS(VALUES(meses[mes]), "p", [Producción (t)]) '
                 "RETURN MAXX(TOPN(1, t, [p], DESC), meses[mes])", ""),
    ("Var. oct-dic 2023 vs 2022", "DIVIDE(CALCULATE([Producción oct-dic (t)], anios[anio] = 2023), "
                                  "CALCULATE([Producción oct-dic (t)], anios[anio] = 2022)) - 1", "+0%;-0%"),
    ("Precio oct-dic 2023", "CALCULATE([Precio oct-dic (S/ kg)], anios[anio] = 2023)", SOL),
    ("Precio oct-dic 2022", "CALCULATE([Precio oct-dic (S/ kg)], anios[anio] = 2022)", SOL),
    ("Var. producción 2023 vs 2022", "DIVIDE(CALCULATE([Producción (t)], anios[anio] = 2023), "
                                     "CALCULATE([Producción (t)], anios[anio] = 2022)) - 1", "+0%;-0%"),
    ("Rendimiento 2023 (t/ha)", "CALCULATE([Rendimiento (t/ha)], anios[anio] = 2023)", DEC1),
    ("Rendimiento 2022 (t/ha)", "CALCULATE([Rendimiento (t/ha)], anios[anio] = 2022)", DEC1),
    ("Regiones productoras", "CALCULATE(DISTINCTCOUNT(mensual[region]), mensual[toneladas] > 0)", T),
    # pictograma: un emoji de mango por cada 20 mil t cosechadas de octubre a diciembre
    ("Mangos oct-dic", "VAR t = [Producción oct-dic (t)] RETURN IF(t > 0, REPT(UNICHAR(129389), MAX(1, ROUND(t / 20000, 0))))", ""),
]
MAPA = PROC / "mapa_mango.png"   # la genera scripts/p05_graficos_web.py + web/mapa_powerbi.html


def tabla_modelo(nombre, archivo, columnas):
    tipos = {"texto": ("string", "type text"), "entero": ("int64", "Int64.Type"),
             "numero": ("double", "type number"), "fecha": ("dateTime", "type date")}
    cols, tipos_m = [], []
    for c, tipo in columnas.items():
        dt, tm = tipos[tipo]
        col = {"name": c, "dataType": dt, "sourceColumn": c, "summarizeBy": "none"}
        fmt = {"entero": "0", "numero": "#,0.0", "fecha": "mmm yyyy"}.get(tipo)
        if fmt:
            col["formatString"] = fmt
        if (nombre, c) in ORDEN:
            col["sortByColumn"] = ORDEN[(nombre, c)]
        if c in OCULTAS:
            col["isHidden"] = True
        cols.append(col)
        tipos_m.append(f'{{"{c}", {tm}}}')
    lista = "{" + ", ".join(f'"{c}"' for c in columnas) + "}"
    pasos = [
        "let",
        f'    Origen = Csv.Document(File.Contents(CarpetaDatos & "{archivo}"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
        "    Encabezados = Table.PromoteHeaders(Origen, [PromoteAllScalars = true]),",
        f"    Columnas = Table.SelectColumns(Encabezados, {lista}),",
        '    Vacios = Table.TransformColumns(Columnas, {}, each if _ = "" then null else _),',
        f'    Tipos = Table.TransformColumnTypes(Vacios, {{{", ".join(tipos_m)}}}, "en-US")',
        "in", "    Tipos"]
    return {"name": nombre, "columns": cols,
            "partitions": [{"name": nombre, "mode": "import", "source": {"type": "m", "expression": pasos}}]}


def modelo_bim():
    tablas = [tabla_modelo(n, a, c) for n, (a, c) in TABLAS.items()]
    medidas = []
    for n, e, f in MEDIDAS:
        m = {"name": n, "expression": e}
        if f:
            m["formatString"] = f
        medidas.append(m)
    tablas.append({
        "name": "Medidas",
        "columns": [{"name": "Columna", "dataType": "string", "sourceColumn": "Columna", "isHidden": True}],
        "partitions": [{"name": "Medidas", "mode": "import", "source": {"type": "m", "expression": [
            "let", "    Fuente = #table(type table [Columna = text], {})", "in", "    Fuente"]}}],
        "measures": medidas,
    })
    relaciones = [{"name": f"r{i}", "fromTable": a, "fromColumn": b, "toTable": c, "toColumn": d}
                  for i, (a, b, c, d) in enumerate(RELACIONES)]
    return {
        "compatibilityLevel": 1567,
        "model": {
            "culture": "es-ES", "defaultPowerBIDataSourceVersion": "powerBI_V3", "sourceQueryCulture": "es-ES",
            "dataAccessOptions": {"legacyRedirects": True, "returnErrorValuesAsNull": True},
            "tables": tablas, "relationships": relaciones,
            "expressions": [{"name": "CarpetaDatos", "kind": "m",
                             "expression": f'"{PROC}\\" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]'}],
            "annotations": [{"name": "__PBI_TimeIntelligenceEnabled", "value": "0"},
                            {"name": "PBI_QueryOrder", "value": json.dumps(["CarpetaDatos"] + list(TABLAS) + ["Medidas"])},
                            {"name": "PBIDesktopVersion", "value": "2.147.1085.0"}],
        },
    }


# ---------------------------------------------------------------------------
# 2. Informe (mismas piezas que el tablero del proyecto 01)
# ---------------------------------------------------------------------------
def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def color(hexa):
    return {"solid": {"color": lit(f"'{hexa}'")}}


def campo(ref):
    t, c = ref.split(".", 1)
    return t, c, ("medida" if t == "Medidas" else "columna")


_z = [0]


def contenedor(x, y, w, h, cuerpo, filtros="[]"):
    _z[0] += 1
    nombre = uuid.uuid5(uuid.NAMESPACE_DNS, f"mango{_z[0]}").hex[:20]
    cfg = {"name": nombre, "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": _z[0] * 100, "width": w, "height": h}}]}
    cfg.update(cuerpo)
    return {"x": x, "y": y, "z": _z[0] * 100, "width": w, "height": h,
            "config": json.dumps(cfg, ensure_ascii=False), "filters": filtros}


def filtro_igual(tabla, columna, valores, nombre):
    return {"name": nombre, "type": "Categorical", "howCreated": 1,
            "expression": {"Column": {"Expression": {"SourceRef": {"Entity": tabla}}, "Property": columna}},
            "filter": {"Version": 2, "From": [{"Name": "f", "Entity": tabla, "Type": 0}],
                       "Where": [{"Condition": {"In": {
                           "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "f"}}, "Property": columna}}],
                           "Values": [[{"Literal": {"Value": v}}] for v in valores]}}}]}}


def visual(tipo, x, y, w, h, roles, titulo=None, orden=None, extra=None, vc=None, nombres=None, descendente=False,
           filtros=None, anchos=None):
    alias, desde, select, proy = {}, [], [], {}
    for rol, refs in roles.items():
        proy[rol] = []
        for ref in refs:
            t, c, k = campo(ref)
            if t not in alias:
                alias[t] = f"t{len(alias)}"
                desde.append({"Name": alias[t], "Entity": t, "Type": 0})
            src = {"SourceRef": {"Source": alias[t]}}
            item = ({"Measure": {"Expression": src, "Property": c}, "Name": ref} if k == "medida"
                    else {"Column": {"Expression": src, "Property": c}, "Name": ref})
            if not any(s["Name"] == ref for s in select):
                select.append(item)
            proy[rol].append({"queryRef": ref, **({"active": True} if tipo == "slicer" else {})})
    sv = {"visualType": tipo, "projections": proy,
          "prototypeQuery": {"Version": 2, "From": desde, "Select": select}, "drillFilterOtherVisuals": True}
    if orden:
        t, c, k = campo(orden)
        if t not in alias:
            alias[t] = f"t{len(alias)}"
            desde.append({"Name": alias[t], "Entity": t, "Type": 0})
        src = {"SourceRef": {"Source": alias[t]}}
        expr = {"Measure": {"Expression": src, "Property": c}} if k == "medida" else {"Column": {"Expression": src, "Property": c}}
        sv["prototypeQuery"]["OrderBy"] = [{"Direction": 2 if descendente else 1, "Expression": expr}]
    if nombres:
        sv["columnProperties"] = {r: {"displayName": n} for r, n in nombres.items()}
    vco = {}
    if titulo:
        vco["title"] = [{"properties": {"show": lit("true"), "text": lit("'" + titulo.replace("'", "''") + "'"),
                                        "fontSize": lit("12D"), "fontColor": color(CARBON)}}]
    if vc:
        vco.update(vc)
    if vco:
        sv["vcObjects"] = vco
    obj = dict(extra or {})
    if anchos:
        obj["columnWidth"] = [{"properties": {"value": lit(f"{a}D")},
                               "selector": {"metadata": ref}} for ref, a in anchos.items()]
    if obj:
        sv["objects"] = obj
    return contenedor(x, y, w, h, {"singleVisual": sv}, json.dumps(filtros) if filtros else "[]")


SIN_MARGEN = {"title": [{"properties": {"show": lit("false")}}],
              "visualHeader": [{"properties": {"show": lit("false")}}],
              "padding": [{"properties": {"top": lit("0D"), "bottom": lit("0D"), "left": lit("4D"), "right": lit("4D")}}]}


def texto(x, y, w, h, contenido, tam="20pt", negrita=True, col=CARBON):
    estilo = {"fontSize": tam, "color": col, "fontFamily": "Segoe UI"}
    if negrita:
        estilo["fontWeight"] = "bold"
    parrafos = [{"textRuns": [{"value": linea, "textStyle": estilo}]} for linea in contenido.split("\n")]
    sv = {"visualType": "textbox", "drillFilterOtherVisuals": True,
          "objects": {"general": [{"properties": {"paragraphs": parrafos}}]},
          "vcObjects": {"background": [{"properties": {"show": lit("false")}}],
                        "border": [{"properties": {"show": lit("false")}}], **SIN_MARGEN}}
    return contenedor(x, y, w, h, {"singleVisual": sv})


def rectangulo(x, y, w, h, relleno, radio=0):
    sv = {"visualType": "textbox", "drillFilterOtherVisuals": True,
          "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}]},
          "vcObjects": {"background": [{"properties": {"show": lit("true"), "color": color(relleno),
                                                       "transparency": lit("0D")}}],
                        "border": [{"properties": {"show": lit("true" if radio else "false"), "color": color(relleno),
                                                   "radius": lit(f"{radio}D")}}],
                        **SIN_MARGEN}}
    return contenedor(x, y, w, h, {"singleVisual": sv})


def slicer(x, y, w, h, ref, titulo):
    extra = {"data": [{"properties": {"mode": lit("'Dropdown'")}}],
             "header": [{"properties": {"show": lit("true"), "text": lit(f"'{titulo}'"),
                                        "fontColor": color(VERDE), "textSize": lit("10D"),
                                        "fontFamily": lit("'Segoe UI'"), "bold": lit("true")}}],
             "items": [{"properties": {"fontColor": color(CARBON), "background": color(BEIGE), "textSize": lit("10D"),
                                       "fontFamily": lit("'Segoe UI'")}}]}
    vc = {"background": [{"properties": {"show": lit("false")}}], "border": [{"properties": {"show": lit("false")}}]}
    return visual("slicer", x, y, w, h, {"Values": [ref]}, extra=extra, vc=vc)


FUENTE = ("Fuente: MIDAGRI - SIEA, anuarios de producción agrícola 2019-2023 (cuadros de mango por región y mes). "
          "Cifras oficiales estimadas por las agencias agrarias. Elaboración propia.")
PAGINAS = ["Resumen", "¿Cuándo?", "¿Dónde?", "El Niño 2023", "Precio y cosecha", "Conclusión"]
SOLO_PIURA = filtro_igual("regiones", "region", ["'Piura'"], "soloPiura")


def barra_lateral(activa, region=False):
    v = [rectangulo(0, 0, 200, 720, CARBON)]
    v.append(texto(8, 6, 190, 50, "Mango de Piura", "14pt", True, BEIGE))
    v.append(texto(8, 40, 190, 40, "Producción y cosecha · 2019-2023", "9pt", False, "#C9C4B6"))
    for i, nombre in enumerate(PAGINAS):
        y = 84 + i * 34
        if nombre == activa:
            v.append(rectangulo(10, y, 180, 30, VERDE, 8))
        v.append(texto(16, y + 4, 172, 30, nombre, "10pt", nombre == activa, CARBON if nombre == activa else BEIGE))
    if activa != "Conclusión":
        v.append(slicer(10, 310, 180, 70, "anios.anio", "AÑO"))
        v.append(slicer(10, 388, 180, 70, "meses.mes", "MES"))
        if region:
            v.append(slicer(10, 466, 180, 70, "regiones.region", "REGIÓN"))
    v.append(texto(8, 600, 190, 70, "Piura = verde\nOtras regiones = azul\nEl Niño 2023 = rojo", "9pt", False, BEIGE))
    v.append(texto(8, 680, 190, 30, "Emir Martinez Sanchez", "8pt", False, "#C9C4B6"))
    return v


def encabezado(titulo, sub):
    return [texto(212, 0, 1050, 58, titulo, "18pt"),
            texto(212, 40, 1050, 42, sub, "10pt", False, GRIS),
            texto(212, 682, 1050, 38, FUENTE, "8pt", False, GRIS)]


def tarjeta(x, y, w, h, medida, etiqueta, borde, filtros=None):
    return visual("card", x, y, w, h, {"Values": [f"Medidas.{medida}"]},
                  vc={"border": [{"properties": {"show": lit("true"), "color": color(borde), "radius": lit("12D")}}],
                      "title": [{"properties": {"show": lit("false")}}],
                      "padding": [{"properties": {"top": lit("4D"), "bottom": lit("4D"), "left": lit("8D"), "right": lit("8D")}}]},
                  extra={"labels": [{"properties": {"color": color(CARBON), "fontSize": lit("28D"),
                                                    "labelDisplayUnits": lit("1D"), "fontFamily": lit("'Segoe UI'")}}],
                         "categoryLabels": [{"properties": {"show": lit("true"), "color": color(GRIS),
                                                            "fontSize": lit("10D")}}]},
                  nombres={f"Medidas.{medida}": etiqueta}, filtros=filtros)


def tarjetas(lista, filtros=None, y=78, alto=100):
    colores = [VERDE, AMARILLO, AZUL, ROJO]
    return [tarjeta(220 + i * 262, y, 248, alto, m, e, colores[i % 4], filtros) for i, (m, e) in enumerate(lista)]


def ejes(etiquetas=True, unidades="0D", leyenda=False):
    return {"labels": [{"properties": {"show": lit("true" if etiquetas else "false"), "fontSize": lit("9D"),
                                       "color": color(CARBON), "labelDisplayUnits": lit(unidades)}}],
            "legend": [{"properties": {"show": lit("true" if leyenda else "false"), "position": lit("'Top'")}}],
            "valueAxis": [{"properties": {"show": lit("false"), "gridlineShow": lit("false")}}],
            "categoryAxis": [{"properties": {"showAxisTitle": lit("false"), "fontSize": lit("9D"),
                                             "labelColor": color(CARBON)}}]}


def color_por(tabla, columna, valores_colores, defecto):
    puntos = [{"properties": {"fill": color(defecto)}}]
    for valor, c in valores_colores:
        puntos.append({"properties": {"fill": color(c)}, "selector": {"data": [{"scopeId": {"Comparison": {
            "ComparisonKind": 0,
            "Left": {"Column": {"Expression": {"SourceRef": {"Entity": tabla}}, "Property": columna}},
            "Right": {"Literal": {"Value": valor}}}}}]}})
    return puntos


def columnas(tipo, x, y, w, h, categoria, medida, titulo, colorear=None, defecto=VERDE, orden=None, descendente=False,
             filtros=None, unidades="0D", etiquetas=True):
    extra = ejes(etiquetas, unidades)
    extra["dataPoint"] = color_por(*colorear, defecto) if colorear else [{"properties": {"fill": color(defecto)}}]
    return visual(tipo, x, y, w, h, {"Category": [categoria], "Y": [f"Medidas.{medida}"]}, titulo,
                  orden=orden or categoria, descendente=descendente, extra=extra, filtros=filtros)


def lineas(x, y, w, h, categoria, medida, titulo, serie=None, col=VERDE, filtros=None):
    roles = {"Category": [categoria], "Y": [f"Medidas.{medida}"]}
    extra = ejes(False, leyenda=bool(serie))
    extra["valueAxis"] = [{"properties": {"show": lit("true"), "gridlineShow": lit("false"), "fontSize": lit("9D"),
                                          "labelDisplayUnits": lit("0D")}}]
    if serie:
        roles["Series"] = [serie]
    else:
        extra["dataPoint"] = [{"properties": {"fill": color(col)}}]
    return visual("lineChart", x, y, w, h, roles, titulo, orden=categoria, extra=extra, filtros=filtros)


def tabla(x, y, w, h, cols, titulo, nombres, orden=None, descendente=True, filtros=None, anchos=None, totales=False):
    return visual("tableEx", x, y, w, h, {"Values": cols}, titulo, orden=orden, descendente=descendente,
                  nombres=nombres, filtros=filtros, anchos=anchos,
                  extra={"total": [{"properties": {"totals": lit("true" if totales else "false")}}]})


def imagen(x, y, w, h, archivo):
    sv = {"visualType": "image", "drillFilterOtherVisuals": True,
          "objects": {"general": [{"properties": {"imageUrl": {"expr": {"ResourcePackageItem": {
              "PackageName": "RegisteredResources", "PackageType": 1, "ItemName": archivo}}}}}],
                      "imageScaling": [{"properties": {"imageScalingType": lit("'Fit'")}}]},
          "vcObjects": {"background": [{"properties": {"show": lit("false")}}], **SIN_MARGEN}}
    return contenedor(x, y, w, h, {"singleVisual": sv})


def calendario_calor(x, y, w, h, titulo, filtros=None):
    """Matriz año x mes con el fondo de cada celda pintado según las toneladas (blanco -> verde)."""
    medida = "Medidas.Producción (t)"
    regla = {"FillRule": {"Input": {"Measure": {"Expression": {"SourceRef": {"Entity": "Medidas"}},
                                                "Property": "Producción (t)"}},
                          # dentro de FillRule los valores van sin "expr" (si no, Power BI lo muestra pero no puede guardarlo)
                          "FillRule": {"linearGradient2": {"min": {"color": {"Literal": {"Value": "'#FFFFFF'"}}},
                                                           "max": {"color": {"Literal": {"Value": "'#5BAE3A'"}}},
                                                           "nullColoringStrategy": {"strategy": {"Literal": {"Value": "'asZero'"}}}}}}}
    extra = {"values": [{"properties": {"backColor": {"solid": {"color": {"expr": regla}}}},
                         "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": medida}}],
             "grid": [{"properties": {"textSize": lit("11D"), "rowPadding": lit("10D"),
                                      "gridVertical": lit("true"), "gridVerticalColor": color("#FFFFFF"),
                                      "gridHorizontal": lit("true"), "gridHorizontalColor": color("#FFFFFF")}}],
             "columnHeaders": [{"properties": {"fontColor": color(BEIGE), "backColor": color(CARBON), "fontSize": lit("10D")}}],
             "rowHeaders": [{"properties": {"fontColor": color(CARBON), "backColor": color(BEIGE), "fontSize": lit("10D")}}]}
    return visual("pivotTable", x, y, w, h, {"Rows": ["anios.anio"], "Columns": ["meses.mes_corto"], "Values": [medida]},
                  titulo, extra=extra, nombres={medida: "t"}, filtros=filtros)


def pictogramas(x, y, w, h, titulo, filtros=None):
    """Tabla con una fila por año: emojis de mango (1 = 20 mil t) y las toneladas de oct-dic."""
    cols = ["anios.anio", "Medidas.Mangos oct-dic", "Medidas.Producción oct-dic (t)"]
    extra = {"values": [{"properties": {"fontSize": lit("18D")}}],
             "columnHeaders": [{"properties": {"fontSize": lit("10D")}}],
             "total": [{"properties": {"totals": lit("false")}}]}
    return visual("tableEx", x, y, w, h, {"Values": cols}, titulo, orden="anios.anio", extra=extra,
                  nombres={"anios.anio": "Año", "Medidas.Mangos oct-dic": "Cada mango = 20 mil t",
                           "Medidas.Producción oct-dic (t)": "Toneladas oct-dic"},
                  anchos={"anios.anio": 70, "Medidas.Mangos oct-dic": 300, "Medidas.Producción oct-dic (t)": 120},
                  filtros=filtros)


def pagina(n, nombre, visuales, piura=True):
    filtros = [SOLO_PIURA] if piura else []
    return {"name": f"ReportSection{n:02d}", "displayName": nombre, "displayOption": 1, "width": 1280, "height": 720,
            "filters": json.dumps(filtros), "config": json.dumps({"objects": {"background": [{"properties": {
                "color": color(BEIGE), "transparency": lit("0D")}}],
                "outspace": [{"properties": {"color": color(BEIGE)}}]}}),
            "visualContainers": visuales}


CONCLUSION = (
    "1. Piura es el corazón del mango peruano: produjo entre 281 mil y 356 mil toneladas al año y aportó cerca "
    "del 70 % del mango del Perú en 2019-2023.\n\n"
    "2. La cosecha es muy estacional: diciembre y enero concentran el 74 % de todo lo cosechado en 5 años. De junio "
    "a agosto casi no hay mango.\n\n"
    "3. El Niño costero 2023 golpeó el inicio de la campaña: de octubre a diciembre de 2023 se cosecharon 36 mil "
    "toneladas, 78 % menos que en 2022. El rendimiento bajó de 15.8 a 10.7 t por hectárea.\n\n"
    "4. Cuando falta mango, el precio en chacra sube: en oct-dic 2023 el productor recibió S/ 4.23 por kg, más de "
    "cinco veces lo de 2022 (S/ 0.80). Menos volumen no significó necesariamente menos ingreso por kilo.\n\n"
    "Para una empresa agroexportadora: planificar compras, personal, transporte y caja en función de 2 meses pico, "
    "y tener un plan de contingencia climática (El Niño) que proteja la oferta y los contratos."
)


def paginas():
    p = []
    # 1. Resumen
    v = barra_lateral(PAGINAS[0]) + encabezado(
        "Mango de Piura: cuánto, dónde y cuándo",
        "Piura produce cerca de 7 de cada 10 kilos de mango del Perú, y casi todo se cosecha en diciembre y enero.")
    v += tarjetas([("Producción (t)", "Producción de Piura (t)"), ("% del Perú", "% del mango del Perú"),
                   ("Rendimiento (t/ha)", "Rendimiento (t/ha)"), ("% en dic-ene", "Cosechado en dic-ene")])
    v.append(lineas(220, 190, 680, 490, "mensual.fecha", "Producción (t)",
                    "Producción mensual de mango en Piura, 2019-2023 (t)"))
    v.append(columnas("barChart", 912, 190, 350, 490, "regiones.region", "Producción (t)",
                      "Producción por región (t) · Piura en verde", colorear=("regiones", "region", [("'Piura'", VERDE)]),
                      defecto=AZUL, orden="Medidas.Producción (t)", descendente=True, unidades="1000D"))
    p.append(pagina(1, PAGINAS[0], v, piura=False))
    # en la página 1 las tarjetas y la línea son de Piura; las barras comparan regiones
    for vis in v:
        cfg = json.loads(vis["config"])
        tipo = cfg.get("singleVisual", {}).get("visualType")
        if tipo in ("card", "lineChart"):
            vis["filters"] = json.dumps([SOLO_PIURA])

    # 2. ¿Cuándo?
    v = barra_lateral(PAGINAS[1]) + encabezado(
        "¿Cuándo se cosecha?", "Calendario de cosecha de Piura: diciembre y enero concentran casi tres cuartos del año; "
        "de junio a agosto casi no hay mango.")
    v += tarjetas([("Mes pico", "Mes con más cosecha"), ("% en dic-ene", "Cosechado en dic-ene"),
                   ("Producción dic-ene (t)", "Toneladas en dic-ene"), ("Producción (t)", "Producción total (t)")])
    v.append(calendario_calor(220, 190, 1042, 290, "Calendario de calor: toneladas por año y mes (más verde = más cosecha)"))
    v.append(columnas("columnChart", 220, 490, 520, 190, "meses.mes_corto", "Producción (t)",
                      "Producción por mes, suma 2019-2023 (t)", orden="meses.mes_corto", unidades="1000D"))
    v.append(lineas(752, 490, 510, 190, "meses.mes_corto", "Producción (t)",
                    "Cada año, mes a mes (t): el patrón se repite", serie="anios.anio"))
    p.append(pagina(2, PAGINAS[1], v))

    # 3. ¿Dónde?
    v = barra_lateral(PAGINAS[2], region=True) + encabezado(
        "¿Dónde se produce?", "Piura frente a las otras regiones productoras: volumen, hectáreas, rendimiento y precio.")
    v += tarjetas([("Producción Perú (t)", "Producción del Perú (t)"), ("Regiones productoras", "Regiones productoras"),
                   ("Rendimiento (t/ha)", "Rendimiento (t/ha)"), ("Precio en chacra (S/ kg)", "Precio en chacra (S/ por kg)")])
    v.append(rectangulo(220, 190, 420, 490, "#FFFFFF", 12))
    v.append(imagen(220, 190, 420, 490, MAPA.name))
    v.append(tabla(652, 190, 610, 490,
                   ["regiones.region", "Medidas.Producción (t)", "Medidas.% del Perú", "Medidas.Hectáreas cosechadas",
                    "Medidas.Rendimiento (t/ha)", "Medidas.Precio en chacra (S/ kg)"],
                   "Resumen por región",
                   {"regiones.region": "Región", "Medidas.Producción (t)": "Producción (t)",
                    "Medidas.% del Perú": "% Perú", "Medidas.Hectáreas cosechadas": "Hectáreas",
                    "Medidas.Rendimiento (t/ha)": "t/ha", "Medidas.Precio en chacra (S/ kg)": "S/ kg"},
                   orden="Medidas.Producción (t)", totales=True,
                   anchos={"regiones.region": 150, "Medidas.Producción (t)": 100, "Medidas.% del Perú": 66,
                           "Medidas.Hectáreas cosechadas": 84, "Medidas.Rendimiento (t/ha)": 60,
                           "Medidas.Precio en chacra (S/ kg)": 64}))
    p.append(pagina(3, PAGINAS[2], v, piura=False))

    # 4. El Niño 2023
    v = barra_lateral(PAGINAS[3]) + encabezado(
        "El Niño costero 2023", "El inicio de la campaña (octubre a diciembre) se desplomó en 2023 y el rendimiento por "
        "hectárea cayó. En rojo, el año con El Niño.")
    v += tarjetas([("Var. oct-dic 2023 vs 2022", "Cosecha oct-dic 2023 vs 2022"),
                   ("Var. producción 2023 vs 2022", "Producción anual 2023 vs 2022"),
                   ("Rendimiento 2023 (t/ha)", "Rendimiento 2023 (t/ha)"),
                   ("Rendimiento 2022 (t/ha)", "Rendimiento 2022 (t/ha)")])
    rojo23 = ("anios", "anio", [("2023L", ROJO)])
    v.append(pictogramas(220, 190, 520, 330, "Cosecha de octubre a diciembre en Piura, contada en mangos"))
    v.append(columnas("columnChart", 220, 530, 520, 150, "anios.anio", "Producción oct-dic (t)",
                      "Cosecha oct-dic por año (t) · 2023 en rojo", colorear=rojo23, unidades="1000D"))
    v.append(columnas("columnChart", 752, 190, 510, 240, "anios.anio", "Producción (t)",
                      "Producción anual (t)", colorear=rojo23, unidades="1000D"))
    v.append(columnas("columnChart", 752, 440, 510, 240, "anios.anio", "Rendimiento (t/ha)",
                      "Rendimiento (t por hectárea)", colorear=rojo23, defecto=AZUL))
    p.append(pagina(4, PAGINAS[3], v))

    # 5. Precio y cosecha
    v = barra_lateral(PAGINAS[4]) + encabezado(
        "Precio y cosecha", "Cuando hay poco mango el precio en chacra sube. En oct-dic 2023 el productor recibió "
        "más de 5 veces el precio de 2022.")
    v += tarjetas([("Precio oct-dic 2022", "Precio oct-dic 2022 (S/ kg)"), ("Precio oct-dic 2023", "Precio oct-dic 2023 (S/ kg)"),
                   ("Precio en chacra (S/ kg)", "Precio promedio ponderado"), ("Producción (t)", "Producción (t)")])
    v.append(lineas(220, 190, 1042, 240, "mensual.fecha", "Precio en chacra (S/ kg)",
                    "Precio en chacra mensual (S/ por kg)", col=ROJO))
    v.append(columnas("columnChart", 220, 440, 1042, 240, "mensual.fecha", "Producción (t)",
                      "Producción mensual (t)", unidades="1000D", etiquetas=False))
    p.append(pagina(5, PAGINAS[4], v))

    # 6. Conclusión
    v = barra_lateral(PAGINAS[5]) + encabezado("Conclusión", "Lo que dicen los datos y para qué le sirve a una empresa.")
    v += tarjetas([("% del Perú", "Piura: % del mango del Perú"), ("% en dic-ene", "Cosechado en dic-ene"),
                   ("Var. oct-dic 2023 vs 2022", "Oct-dic 2023 vs 2022"), ("Precio oct-dic 2023", "Precio oct-dic 2023 (S/ kg)")])
    v.append(rectangulo(220, 190, 1042, 490, "#FFFFFF", 12))
    v.append(texto(240, 202, 1000, 36, "Lo que dicen los números", "14pt"))
    v.append(texto(240, 240, 1000, 430, CONCLUSION, "11pt", False))
    p.append(pagina(6, PAGINAS[5], v))
    return p


def tema():
    t = json.loads(TEMA_BASE.read_text(encoding="utf-8"))
    t["name"] = "Portafolio Emir - Mango de Piura"
    t["dataColors"] = [VERDE, AZUL, AMARILLO, ROSA, ROJO, CARBON, "#C2BCAD", GRIS]
    t["visualStyles"]["textbox"] = {"*": {"title": [{"show": False}], "visualHeader": [{"show": False}],
                                          "padding": [{"top": 0, "bottom": 0, "left": 4, "right": 4}]}}
    t["visualStyles"]["tableEx"] = {"*": {
        "columnHeaders": [{"fontColor": {"solid": {"color": BEIGE}}, "backColor": {"solid": {"color": CARBON}},
                           "fontFamily": "Segoe UI Semibold", "fontSize": 10, "wordWrap": True}],
        "values": [{"fontColorPrimary": {"solid": {"color": CARBON}}, "backColorPrimary": {"solid": {"color": "#FFFFFF"}},
                    "fontColorSecondary": {"solid": {"color": CARBON}}, "backColorSecondary": {"solid": {"color": BEIGE}},
                    "fontSize": 10}],
        "grid": [{"gridVertical": False, "gridHorizontal": False, "rowPadding": 5}],
        "total": [{"fontColor": {"solid": {"color": CARBON}}, "backColor": {"solid": {"color": "#E3F5D8"}}}]}}
    return t


def informe():
    cfg = {"version": "5.43",
           "themeCollection": {"customTheme": {"name": "tema-portafolio.json", "version": "5.43", "type": 1}},
           "activeSectionIndex": int(os.environ.get("PAGINA", "0")), "defaultDrillFilterOtherVisuals": True,
           "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": 1}}
    return {"config": json.dumps(cfg), "layoutOptimization": 0,
            "resourcePackages": [{"resourcePackage": {"disabled": False, "name": "RegisteredResources", "type": 1,
                                                      "items": [{"name": "tema-portafolio.json",
                                                                 "path": "tema-portafolio.json", "type": 201},
                                                                {"name": MAPA.name, "path": MAPA.name, "type": 100}]}}],
            "sections": paginas()}


def escribir(ruta, contenido):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(contenido if isinstance(contenido, str) else json.dumps(contenido, ensure_ascii=False, indent=2),
                    encoding="utf-8")


def limpiar_formato_guardado():
    for carpeta in (INFORME / "definition", MODELO / "definition"):
        if carpeta.exists():
            shutil.rmtree(carpeta)
    cache = MODELO / ".pbi" / "cache.abf"
    if cache.exists():
        cache.unlink()


def main():
    if "--solo-informe" in sys.argv:
        if (INFORME / "definition").exists():
            shutil.rmtree(INFORME / "definition")
        escribir(INFORME / "report.json", informe())
        escribir(INFORME / "StaticResources" / "RegisteredResources" / "tema-portafolio.json", tema())
        shutil.copy(MAPA, INFORME / "StaticResources" / "RegisteredResources" / MAPA.name)
        print("Solo se regeneró el informe (páginas). El modelo y los datos guardados se conservan.")
        return
    limpiar_formato_guardado()
    escribir(PBI / f"{NOMBRE}.pbip", {"version": "1.0", "artifacts": [{"report": {"path": f"{NOMBRE}.Report"}}],
                                      "settings": {"enableAutoRecovery": True}})
    escribir(MODELO / "definition.pbism", {"version": "1.0", "settings": {}})
    escribir(MODELO / "model.bim", modelo_bim())
    escribir(INFORME / "definition.pbir", {"version": "1.0", "datasetReference": {"byPath": {"path": f"../{NOMBRE}.SemanticModel"}}})
    escribir(INFORME / "report.json", informe())
    escribir(INFORME / "StaticResources" / "RegisteredResources" / "tema-portafolio.json", tema())
    shutil.copy(MAPA, INFORME / "StaticResources" / "RegisteredResources" / MAPA.name)
    escribir(PBI / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
    print(f"Power BI generado -> powerbi/{NOMBRE}.pbip ({len(TABLAS)} tablas, {len(MEDIDAS)} medidas, {len(PAGINAS)} páginas)")


if __name__ == "__main__":
    main()
