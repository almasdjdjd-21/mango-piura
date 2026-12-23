"""Paso 1: descarga los anuarios agrícolas de MIDAGRI (SIEA), 2019-2023.

Fuente: https://siea.midagri.gob.pe/publicaciones/datos-y-estadisticas-agrarias/boletines-anuales/produccion-agricola
Los años 2019-2021 vienen en .xls antiguo: se convierten a .xlsx con Excel (Windows).
Uso: python scripts/p01_descargar.py
"""
import subprocess
import time
import urllib.request
from datetime import date
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
RAW = RAIZ / "data" / "raw"
BASE = "https://siea.midagri.gob.pe/files/datos_estadisticas/anuarios/agricola/"
ARCHIVOS = {2019: "datos_agricola_2019.xls", 2020: "datos_agricola_2020.xls", 2021: "datos_agricola_2021.xls",
            2022: "datos_agricola-2022.xlsx", 2023: "datos_agricola_2023.xlsx"}


def bajar(url, destino, intentos=3):
    for i in range(intentos):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (proyecto academico)"})
            with urllib.request.urlopen(req, timeout=300) as r:
                destino.write_bytes(r.read())
            if destino.stat().st_size > 500_000:
                return
        except Exception as e:   # el servidor del SIEA a veces corta la conexión
            print(f"  intento {i + 1} falló: {e}")
            time.sleep(5)
    raise RuntimeError(f"No se pudo descargar {url}")


def a_xlsx(xls, xlsx):
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;"
          f"$w=$x.Workbooks.Open('{xls}',0,$true);$w.SaveAs('{xlsx}',51);$w.Close($false);$x.Quit()")
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


def main():
    RAW.mkdir(parents=True, exist_ok=True)
    for anio, archivo in ARCHIVOS.items():
        final = RAW / f"datos_agricola_{anio}.xlsx"
        if final.exists():
            print(f"{anio}: ya descargado")
            continue
        temporal = RAW / archivo
        print(f"{anio}: descargando {archivo} ...")
        bajar(BASE + archivo, temporal)
        if temporal.suffix == ".xls":
            a_xlsx(temporal, final)
            temporal.unlink()
        else:
            temporal.rename(final)
    (RAW / "descarga.txt").write_text(f"{date.today().isoformat()}\nFuente: MIDAGRI - SIEA, anuarios de producción agrícola 2019-2023\n",
                                      encoding="utf-8")
    print("Listo.")


if __name__ == "__main__":
    main()
