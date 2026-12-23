"""Paso 2: extrae el mango de los anuarios, arma la base SQLite y exporta los CSV.

Del anuario se leen 3 cuadros por año:
  - Producción mensual de mango, según región (t)
  - Precio promedio en chacra mensual, según región (S/ por kg)
  - Producción, superficie cosechada, rendimiento y precio anual, según región
Uso: python scripts/p02_procesar.py
"""
import csv
import re
import sqlite3
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
RAW, PROC = RAIZ / "data" / "raw", RAIZ / "data" / "processed"
ANIOS = range(2019, 2024)
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Setiembre", "Octubre",
         "Noviembre", "Diciembre"]
CORRIGE = {"higore de Dios": "Madre de Dios", "Ancash": "Áncash", "Apurimac": "Apurímac", "Huanuco": "Huánuco",
           "Junin": "Junín", "San Martin": "San Martín"}


def nombre_region(x):
    x = " ".join(str(x).split())
    return CORRIGE.get(x, x)


def numero(x):
    return float(x) if isinstance(x, (int, float)) else 0.0


def bloque(filas, patron, col_region=0, ncols=14):
    """Devuelve {region: [valores]} del cuadro cuyo título coincide con el patrón."""
    inicio = next(i for i, f in enumerate(filas) if any(isinstance(c, str) and re.search(patron, c, re.I) for c in f))
    cab = next(i for i in range(inicio, inicio + 6) if filas[i][col_region] == "Región")
    datos = {}
    for f in filas[cab + 1:]:
        r = f[col_region]
        if r is None:
            continue
        if isinstance(r, str) and r.startswith("Fuente"):
            break
        if isinstance(r, str) and r.strip():
            datos[nombre_region(r)] = [numero(v) for v in f[col_region + 1:col_region + ncols]]
    return datos


def leer_anio(anio):
    wb = openpyxl.load_workbook(RAW / f"datos_agricola_{anio}.xlsx", read_only=True, data_only=True)
    filas = [list(r) + [None] * 30 for r in wb["mango"].iter_rows(values_only=True)]
    prod = bloque(filas, r"Producción mensual de mango")
    precio = bloque(filas, r"Precio promedio en chacra mensual de mango")
    # el cuadro anual está en la columna Q (índice 16)
    anual = bloque(filas, r"Producción, superficie cosechada, rendimiento", col_region=16, ncols=5)
    return prod, precio, anual


def main():
    PROC.mkdir(parents=True, exist_ok=True)
    db = PROC / "mango.db"
    if db.exists():
        db.unlink()
    con = sqlite3.connect(db)
    con.executescript("""
        CREATE TABLE mensual (anio INTEGER, mes_num INTEGER, region TEXT, toneladas REAL, precio_kg REAL);
        CREATE TABLE anual (anio INTEGER, region TEXT, produccion_t REAL, superficie_ha REAL,
                            rendimiento_kg_ha REAL, precio_kg REAL);
        CREATE TABLE nacional_publicado (anio INTEGER, mes_num INTEGER, toneladas REAL);
    """)
    for anio in ANIOS:
        prod, precio, anual = leer_anio(anio)
        for region, valores in prod.items():
            total, meses = valores[0], valores[1:13]
            if abs(sum(meses) - total) > 1:
                print(f"  aviso {anio} {region}: meses {sum(meses):.1f} vs total {total:.1f}")
            if region == "Nacional":
                con.executemany("INSERT INTO nacional_publicado VALUES (?,?,?)",
                                [(anio, m + 1, v) for m, v in enumerate(meses)])
                continue
            pr = precio.get(region, [0] * 13)[1:13]
            con.executemany("INSERT INTO mensual VALUES (?,?,?,?,?)",
                            [(anio, m + 1, region, v, pr[m] if pr[m] > 0 else None) for m, v in enumerate(meses)])
        for region, (p, ha, rdto, pre) in ((r, v[:4]) for r, v in anual.items()):
            if region != "Nacional":
                con.execute("INSERT INTO anual VALUES (?,?,?,?,?,?)",
                            (anio, region, p, ha, rdto, pre if pre > 0 else None))
        print(f"{anio}: {len(prod) - 1} regiones, Piura {prod['Piura'][0]:,.0f} t")
    con.commit()

    con.executescript((RAIZ / "sql" / "indicadores.sql").read_text(encoding="utf-8"))
    exportar = {"mensual.csv": "SELECT * FROM v_mensual ORDER BY region, anio, mes_num",
                "anual.csv": "SELECT * FROM v_anual ORDER BY anio, produccion_t DESC",
                "regiones.csv": "SELECT * FROM v_regiones ORDER BY orden",
                "anios.csv": "SELECT * FROM v_anios",
                "meses.csv": "SELECT * FROM v_meses",
                "piura_estacionalidad.csv": "SELECT * FROM v_piura_estacionalidad",
                "piura_oct_dic.csv": "SELECT * FROM v_piura_oct_dic",
                "controles.csv": "SELECT * FROM v_controles"}
    for archivo, sql in exportar.items():
        cur = con.execute(sql)
        with open(PROC / archivo, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([d[0] for d in cur.description])
            w.writerows(cur.fetchall())
    print("Controles:")
    for fila in con.execute("SELECT * FROM v_controles"):
        print("  ", fila)
    con.close()


if __name__ == "__main__":
    main()
