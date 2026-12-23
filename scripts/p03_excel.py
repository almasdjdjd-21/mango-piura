"""Paso 3: Excel con fórmulas (todo se calcula desde las hojas de datos).

Crea excel/Mango_Piura_Produccion_Cosecha.xlsx. Después se abre con Excel para calcular y guardar
los valores (scripts/recalcular.ps1).
Uso: python scripts/p03_excel.py
"""
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill

RAIZ = Path(__file__).resolve().parent.parent
PROC = RAIZ / "data" / "processed"
SALIDA = RAIZ / "excel" / "Mango_Piura_Produccion_Cosecha.xlsx"
CORTE = (RAIZ / "data" / "raw" / "descarga.txt").read_text(encoding="utf-8")[:10]

CARBON, BEIGE, VERDE, ROJO = "2C2E2A", "F5F1E4", "8ED462", "FF705D"
F = "Segoe UI"
F_TIT, F_SUB = Font(name=F, size=16, bold=True), Font(name=F, italic=True, color="5F625A")
F_CAB, F_NOR, F_NEG = Font(name=F, bold=True, color="FFFFFF"), Font(name=F), Font(name=F, bold=True)
F_INPUT = Font(name=F, bold=True, color="1F4E9E")
R_CAB, R_TOT = PatternFill("solid", fgColor=CARBON), PatternFill("solid", fgColor="E3F5D8")
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic"]
ANIOS = list(range(2019, 2024))


def leer(nombre):
    with open(PROC / nombre, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def titulo(ws, t, s):
    ws["A1"], ws["A2"] = t, s
    ws["A1"].font, ws["A2"].font = F_TIT, F_SUB


def cabecera(ws, fila, nombres, col=1):
    for i, n in enumerate(nombres):
        c = ws.cell(fila, col + i, n)
        c.font, c.fill = F_CAB, R_CAB
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 30


def anchos(ws, lista):
    for i, a in enumerate(lista):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = a


# rangos de la hoja de datos mensuales (se fijan al escribirla)
M = {}


def hoja_datos_mensual(wb, filas):
    ws = wb.create_sheet("Datos mensuales")
    titulo(ws, "Datos mensuales", "1 fila = 1 región en 1 mes. Fuente: MIDAGRI - SIEA, anuarios 2019-2023.")
    cols = ["anio", "mes_num", "mes", "campana", "region", "toneladas", "precio_kg", "valor_chacra_soles"]
    cabecera(ws, 4, ["Año", "N.° mes", "Mes", "Campaña", "Región", "Producción (t)", "Precio chacra (S/ kg)",
                     "Valor en chacra (S/)"])
    for i, f in enumerate(filas, start=5):
        for j, c in enumerate(cols, start=1):
            v = f[c]
            if c in ("anio", "mes_num"):
                v = int(v)
            elif c in ("toneladas", "precio_kg", "valor_chacra_soles"):
                v = float(v) if v not in ("", None) else None
            ws.cell(i, j, v).font = F_NOR
        ws.cell(i, 6).number_format = "#,##0.0"
        ws.cell(i, 7).number_format = "0.00"
        ws.cell(i, 8).number_format = "#,##0"
    fin = 4 + len(filas)
    for k, col in zip(["anio", "mes", "region", "t", "precio", "valor"], "ABEFGH"):
        M[k] = f"'Datos mensuales'!${col}$5:${col}${fin}"
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:H{fin}"
    anchos(ws, [7, 8, 11, 10, 18, 14, 14, 16])


A = {}


def hoja_datos_anual(wb, filas):
    ws = wb.create_sheet("Datos anuales")
    titulo(ws, "Datos anuales", "Producción, hectáreas cosechadas, rendimiento y precio por región y año (MIDAGRI - SIEA).")
    cabecera(ws, 4, ["Año", "Región", "Producción (t)", "Hectáreas cosechadas", "Rendimiento (t/ha)", "Precio chacra (S/ kg)"])
    for i, f in enumerate(filas, start=5):
        vals = [int(f["anio"]), f["region"], float(f["produccion_t"]), float(f["superficie_ha"]),
                f"=IF(D{i}=0,\"\",C{i}/D{i})", float(f["precio_kg"]) if f["precio_kg"] else None]
        for j, v in enumerate(vals, start=1):
            ws.cell(i, j, v).font = F_NOR
        ws.cell(i, 3).number_format = ws.cell(i, 4).number_format = "#,##0"
        ws.cell(i, 5).number_format = "0.0"
        ws.cell(i, 6).number_format = "0.00"
    fin = 4 + len(filas)
    for k, col in zip(["anio", "region", "t", "ha"], "ABCD"):
        A[k] = f"'Datos anuales'!${col}$5:${col}${fin}"
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:F{fin}"
    anchos(ws, [7, 18, 14, 14, 13, 14])


def hoja_piura_mes(wb):
    ws = wb.create_sheet("Piura por mes", 1)
    titulo(ws, "Piura: producción de mango por mes (t)", "Calendario de cosecha. Más verde = más toneladas.")
    cabecera(ws, 4, ["Año"] + MESES + ["Total", "Dic + Ene (% del año)"])
    for r, anio in enumerate(ANIOS, start=5):
        ws.cell(r, 1, anio).font = F_NEG
        for m in range(12):
            c = ws.cell(r, 2 + m, f'=SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},$A{r},{M["mes"]},{m + 1})')
            c.number_format, c.font = "#,##0", F_NOR
        ws.cell(r, 14, f"=SUM(B{r}:M{r})").number_format = "#,##0"
        ws.cell(r, 14).font = F_NEG
        ws.cell(r, 15, f"=IF(N{r}=0,\"\",(B{r}+M{r})/N{r})").number_format = "0%"
    rt = 5 + len(ANIOS)
    ws.cell(rt, 1, "Total").font = F_NEG
    for col in range(2, 15):
        letra = ws.cell(1, col).column_letter
        c = ws.cell(rt, col, f"=SUM({letra}5:{letra}{rt - 1})")
        c.number_format, c.font, c.fill = "#,##0", F_NEG, R_TOT
    ri = rt + 1
    ws.cell(ri, 1, "Índice estacional").font = F_NEG
    for col in range(2, 14):
        letra = ws.cell(1, col).column_letter
        ws.cell(ri, col, f"={letra}{rt}/$N${rt}*12").number_format = "0.00"
    ws.cell(ri + 1, 1, "Índice > 1 = mes con más cosecha que un mes promedio.").font = F_SUB
    ws.conditional_formatting.add(f"B5:M{rt - 1}", ColorScaleRule(start_type="min", start_color="FFFFFF",
                                                                  end_type="max", end_color=VERDE))
    anchos(ws, [16] + [10] * 12 + [12, 14])
    return rt, ri


def hoja_regiones(wb, regiones):
    ws = wb.create_sheet("Regiones", 2)
    titulo(ws, "Producción de mango por región (t) y participación en el Perú", "Ordenadas por producción 2019-2023.")
    cabecera(ws, 4, ["Región"] + [str(a) for a in ANIOS] + ["Total 2019-2023", "% del Perú", "Rendimiento 2023 (t/ha)"])
    top = regiones[:12]
    for r, reg in enumerate(top, start=5):
        ws.cell(r, 1, reg).font = F_NEG if reg == "Piura" else F_NOR
        for j, anio in enumerate(ANIOS):
            ws.cell(r, 2 + j, f'=SUMIFS({A["t"]},{A["region"]},$A{r},{A["anio"]},{anio})').number_format = "#,##0"
        ws.cell(r, 7, f"=SUM(B{r}:F{r})").number_format = "#,##0"
        ws.cell(r, 8, f"=G{r}/SUM({A['t']})").number_format = "0.0%"
        ws.cell(r, 9, f'=IFERROR(SUMIFS({A["t"]},{A["region"]},$A{r},{A["anio"]},2023)/'
                      f'SUMIFS({A["ha"]},{A["region"]},$A{r},{A["anio"]},2023),"")').number_format = "0.0"
    rr = 5 + len(top)
    ws.cell(rr, 1, "Resto de regiones").font = F_NOR
    for j, anio in enumerate(ANIOS):
        letra = ws.cell(1, 2 + j).column_letter
        ws.cell(rr, 2 + j, f'=SUMIFS({A["t"]},{A["anio"]},{anio})-SUM({letra}5:{letra}{rr - 1})').number_format = "#,##0"
    ws.cell(rr, 7, f"=SUM(B{rr}:F{rr})").number_format = "#,##0"
    ws.cell(rr, 8, f"=G{rr}/SUM({A['t']})").number_format = "0.0%"
    rt = rr + 1
    ws.cell(rt, 1, "Perú").font = F_NEG
    for col in range(2, 9):
        letra = ws.cell(1, col).column_letter
        c = ws.cell(rt, col, f"=SUM({letra}5:{letra}{rr})")
        c.number_format, c.font, c.fill = ("0.0%" if col == 8 else "#,##0"), F_NEG, R_TOT
    anchos(ws, [20, 11, 11, 11, 11, 11, 15, 11, 14])
    return rt


def hoja_nino(wb):
    ws = wb.create_sheet("El Niño 2023", 3)
    titulo(ws, "El Niño costero 2023: inicio de campaña en Piura (octubre-diciembre)",
           "Comparación de cada año contra el anterior. El precio sube cuando falta mango.")
    cabecera(ws, 4, ["Año", "Producción oct-dic (t)", "Variación vs año anterior", "Precio promedio oct-dic (S/ kg)",
                     "Producción anual (t)", "Variación anual"])
    for r, anio in enumerate(ANIOS, start=5):
        ws.cell(r, 1, anio).font = F_NEG
        ws.cell(r, 2, f'=SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},$A{r},{M["mes"]},">=10")').number_format = "#,##0"
        ws.cell(r, 3, "" if r == 5 else f"=B{r}/B{r - 1}-1").number_format = "0%"
        ws.cell(r, 4, f'=IFERROR(SUMIFS({M["valor"]},{M["region"]},"Piura",{M["anio"]},$A{r},{M["mes"]},">=10")/'
                      f'SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},$A{r},{M["mes"]},">=10",{M["precio"]},">0")/1000,"")'
                ).number_format = "0.00"
        ws.cell(r, 5, f'=SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},$A{r})').number_format = "#,##0"
        ws.cell(r, 6, "" if r == 5 else f"=E{r}/E{r - 1}-1").number_format = "0%"
    for col in (3, 6):
        for r in range(6, 10):
            ws.cell(r, col).font = F_NOR
    ws["A12"] = "Lectura: en oct-dic 2023 la cosecha cayó con fuerza y el precio en chacra se multiplicó."
    ws["A12"].font = F_SUB
    anchos(ws, [8, 18, 16, 20, 18, 14])


def hoja_resumen(wb, fila_tot_piura, fila_ind, fila_peru):
    ws = wb.create_sheet("Resumen", 0)
    titulo(ws, "Mango de Piura: cuánto, dónde y cuándo", f"Datos oficiales MIDAGRI - SIEA 2019-2023. Descarga: {CORTE}.")
    ws["A4"], ws["B4"] = "Año a analizar:", 2023
    ws["A4"].font, ws["B4"].font = F_NEG, F_INPUT
    cabecera(ws, 6, ["Indicador", "Valor", "Cómo se calcula"])
    filas = [
        ("Producción de Piura (t)", f'=SUMIFS({A["t"]},{A["region"]},"Piura",{A["anio"]},$B$4)', "#,##0",
         "Suma de la producción anual de Piura en el año elegido."),
        ("Piura: % del mango del Perú", f'=B7/SUMIFS({A["t"]},{A["anio"]},$B$4)', "0.0%",
         "Producción de Piura ÷ producción del Perú."),
        ("Hectáreas cosechadas en Piura", f'=SUMIFS({A["ha"]},{A["region"]},"Piura",{A["anio"]},$B$4)', "#,##0",
         "Superficie cosechada en el año."),
        ("Rendimiento de Piura (t/ha)", "=B7/B9", "0.0", "Toneladas ÷ hectáreas cosechadas."),
        ("Variación vs año anterior", f'=B7/SUMIFS({A["t"]},{A["region"]},"Piura",{A["anio"]},$B$4-1)-1', "0%",
         "Producción del año ÷ la del año anterior − 1."),
        ("Mes pico de cosecha (2019-2023)",
         f"=INDEX('Piura por mes'!$B$4:$M$4,MATCH(MAX('Piura por mes'!$B${fila_ind}:$M${fila_ind}),'Piura por mes'!$B${fila_ind}:$M${fila_ind},0))",
         "@", "Mes con el índice estacional más alto."),
        ("% de la cosecha en dic + ene (2019-2023)", f"=('Piura por mes'!B{fila_tot_piura}+'Piura por mes'!M{fila_tot_piura})/'Piura por mes'!N{fila_tot_piura}",
         "0%", "Lo cosechado en diciembre y enero ÷ total de 5 años."),
        ("Precio en chacra de Piura (S/ por kg)",
         f'=IFERROR(SUMIFS({M["valor"]},{M["region"]},"Piura",{M["anio"]},$B$4)/SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},$B$4,{M["precio"]},">0")/1000,"")',
         "0.00", "Promedio ponderado por toneladas: valor en chacra ÷ toneladas con precio."),
    ]
    for i, (n, f, fmt, como) in enumerate(filas, start=7):
        ws.cell(i, 1, n).font = F_NEG
        c = ws.cell(i, 2, f)
        c.number_format, c.font = fmt, Font(name=F, size=12, bold=True)
        ws.cell(i, 3, como).font = F_SUB
    ws["A17"] = "Hallazgos"
    ws["A17"].font = Font(name=F, size=13, bold=True)
    notas = [
        "1. Piura produce cerca de 7 de cada 10 kilos de mango del Perú (hoja Regiones).",
        "2. La cosecha es muy estacional: diciembre y enero concentran casi tres cuartos del año (hoja Piura por mes).",
        "3. El Niño costero 2023 golpeó el inicio de campaña: oct-dic 2023 cayó cerca de 78 % frente a 2022 "
        "y el precio en chacra se multiplicó (hoja El Niño 2023).",
        "4. El rendimiento por hectárea bajó en 2023 aunque hubo más hectáreas cosechadas.",
    ]
    for i, t in enumerate(notas, start=18):
        ws.cell(i, 1, t).font = F_NOR
    anchos(ws, [42, 16, 70])


def hoja_controles(wb, fila_tot_piura, fila_peru):
    ws = wb.create_sheet("Controles")
    titulo(ws, "Controles de cuadre", "Si todo dice OK, las cifras del Excel cuadran con la fuente y con SQL.")
    cabecera(ws, 4, ["Control", "Calculado", "Esperado", "Diferencia", "Resultado"])
    ctrl = list(csv.DictReader(open(PROC / "controles.csv", encoding="utf-8-sig")))
    filas = []
    for c in ctrl:
        if c["control"].startswith("Suma de regiones"):
            filas.append((f"Suma de regiones = total nacional MIDAGRI {c['anio']}",
                          f'=SUMIFS({M["t"]},{M["anio"]},{c["anio"]})', float(c["publicado"])))
    for c in ctrl:
        if c["control"].startswith("Piura"):
            filas.append((f"Piura: 12 meses = cuadro anual {c['anio']}",
                          f'=SUMIFS({M["t"]},{M["region"]},"Piura",{M["anio"]},{c["anio"]})', float(c["publicado"])))
    filas.append(("Calendario Piura (hoja Piura por mes) = datos mensuales",
                  f"='Piura por mes'!N{fila_tot_piura}", f'=SUMIFS({M["t"]},{M["region"]},"Piura")'))
    filas.append(("Hoja Regiones: total Perú = datos anuales", f"='Regiones'!G{fila_peru}", f"=SUM({A['t']})"))
    for i, (n, calc, esp) in enumerate(filas, start=5):
        ws.cell(i, 1, n).font = F_NOR
        ws.cell(i, 2, calc).number_format = "#,##0.0"
        ws.cell(i, 3, esp).number_format = "#,##0.0"
        ws.cell(i, 4, f"=B{i}-C{i}").number_format = "#,##0.0"
        ws.cell(i, 5, f'=IF(ABS(D{i})<1,"OK","REVISAR")').font = F_NEG
    fin = 4 + len(filas)
    ws.cell(fin + 2, 1, "Controles en OK:").font = F_NEG
    ws.cell(fin + 2, 2, f'=COUNTIF(E5:E{fin},"OK")&" de "&COUNTA(E5:E{fin})').font = F_NEG
    anchos(ws, [52, 14, 14, 12, 11])


def hoja_leeme(wb):
    ws = wb.create_sheet("Léeme", 0)
    titulo(ws, "Mango de Piura: producción y cosecha 2019-2023", "Proyecto de portafolio - Emir Martinez Sanchez")
    filas = [
        ("Pregunta", "¿Cuánto mango produce Piura, cómo se compara con otras regiones, en qué meses se cosecha y qué pasó con El Niño 2023?"),
        ("Fuente", "MIDAGRI - SIEA, anuarios de producción agrícola 2019-2023 (cuadros de mango por región y mes)."),
        ("Resumen", "Indicadores clave. Cambia el año en la celda B4 (letra azul)."),
        ("Piura por mes", "Calendario de cosecha (año × mes) e índice estacional."),
        ("Regiones", "Producción por región y año, % del Perú y rendimiento."),
        ("El Niño 2023", "Inicio de campaña (oct-dic) año contra año, con precio en chacra."),
        ("Datos", "Hojas 'Datos mensuales' y 'Datos anuales': los datos limpios, sin fórmulas."),
        ("Controles", "Cuadres contra los totales publicados por MIDAGRI."),
        ("Nota", "Las cifras son estimaciones oficiales de las agencias agrarias. 2023 es el último anuario publicado."),
    ]
    for i, (a, b) in enumerate(filas, start=4):
        ws.cell(i, 1, a).font = F_NEG
        ws.cell(i, 2, b).font = F_NOR
        ws.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
    anchos(ws, [16, 100])


def main():
    mensual, anual = leer("mensual.csv"), leer("anual.csv")
    regiones = [r["region"] for r in leer("regiones.csv")]
    wb = Workbook()
    wb.remove(wb.active)
    hoja_datos_mensual(wb, mensual)
    hoja_datos_anual(wb, anual)
    fila_tot, fila_ind = hoja_piura_mes(wb)
    fila_peru = hoja_regiones(wb, regiones)
    hoja_nino(wb)
    hoja_resumen(wb, fila_tot, fila_ind, fila_peru)
    hoja_controles(wb, fila_tot, fila_peru)
    hoja_leeme(wb)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
    SALIDA.parent.mkdir(exist_ok=True)
    wb.save(SALIDA)
    print(f"Excel creado -> {SALIDA.relative_to(RAIZ)} ({len(mensual)} filas mensuales)")


if __name__ == "__main__":
    main()
