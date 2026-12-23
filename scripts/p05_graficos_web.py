"""Genera los 3 gráficos de la tarjeta 03 del portafolio con datos reales (mango.db):
  - img/mango-mapa.svg  : mapa del Perú por región (participación 2019-2023)
  - web/tarjeta03_vistas.html : fragmento HTML con mapa + calendario de calor + pictogramas
Uso: python p05_graficos_web.py <geojson departamentos> <carpeta del portafolio>
"""
import json
import math
import sqlite3
import sys
import unicodedata
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
GEOJSON, PORTAFOLIO = Path(sys.argv[1]), Path(sys.argv[2])
VERDE, ROJO, CARBON, GRIS = "#8ED462", "#FF705D", "#2C2E2A", "#5F625A"

db = sqlite3.connect(RAIZ / "data" / "processed" / "mango.db")
reg = db.execute("SELECT region, SUM(produccion_t) FROM anual GROUP BY region").fetchall()
cal = {(a, m): t for a, m, t in db.execute("SELECT anio, mes_num, toneladas FROM mensual WHERE region='Piura'")}
octdic = {a: t for a, t in db.execute(
    "SELECT anio, SUM(toneladas) FROM mensual WHERE region='Piura' AND mes_num>=10 GROUP BY anio")}


def clave(t):
    t = unicodedata.normalize("NFD", t).encode("ascii", "ignore").decode().upper()
    return "LIMA" if t.startswith("LIMA") else t


prod = {}
for r, p in reg:
    prod[clave(r)] = prod.get(clave(r), 0) + (p or 0)
total = sum(prod.values())
pct = {k: v / total for k, v in prod.items()}


def mix(a, b, t):
    a, b = [int(a[i:i + 2], 16) for i in (1, 3, 5)], [int(b[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(a, b))


def es(x, dec=1):
    return f"{x:.{dec}f}".replace(".", ",")


# ---------- 1. Mapa ----------
geo = json.loads(GEOJSON.read_text(encoding="utf-8"))
anillos = lambda g: [g["coordinates"]] if g["type"] == "Polygon" else g["coordinates"]
lons = [x for f in geo["features"] for pol in anillos(f["geometry"]) for x, _ in pol[0]]
lats = [y for f in geo["features"] for pol in anillos(f["geometry"]) for _, y in pol[0]]
H, IZQ = 300, 96
k = math.cos(math.radians(-9.5))
esc = H / (max(lats) - min(lats))
W = (max(lons) - min(lons)) * k * esc + IZQ + 6
P = lambda x, y: ((x - min(lons)) * k * esc + IZQ, (max(lats) - y) * esc + 3)

caminos, centro = "", {}
for f in geo["features"]:
    dep = f["properties"]["NOMBDEP"]
    d, mayor = "", (0, None)
    for pol in anillos(f["geometry"]):
        for ring in pol:
            pts, prev = [], None
            for x, y in ring:
                q = tuple(round(v, 1) for v in P(x, y))
                if q != prev:
                    pts.append(q)
                    prev = q
            d += "M" + "L".join(f"{x:g},{y:g}" for x, y in pts) + "Z"
        pts = [P(x, y) for x, y in pol[0]]
        a = sum(pts[i][0] * pts[i - 1][1] - pts[i - 1][0] * pts[i][1] for i in range(len(pts))) / 2
        if abs(a) > abs(mayor[0]):
            mayor = (a, pts)
    a, pts = mayor
    cr = lambda i: pts[i][0] * pts[i - 1][1] - pts[i - 1][0] * pts[i][1]
    centro[dep] = (sum((pts[i][0] + pts[i - 1][0]) * cr(i) for i in range(len(pts))) / (6 * a),
                   sum((pts[i][1] + pts[i - 1][1]) * cr(i) for i in range(len(pts))) / (6 * a))
    p = pct.get(dep, 0)
    fill = VERDE if dep == "PIURA" else ("#E9E3D2" if p < .005 else mix("#D6ECFF", "#1677CC", min(1, (p / .13) ** .7)))
    trazo = f'stroke="{CARBON}" stroke-width="1.6"' if dep == "PIURA" else 'stroke="#fff" stroke-width=".6"'
    caminos += f'<path d="{d}" fill="{fill}" {trazo}/>'

notas = ""
for dep, nombre, ly in [("PIURA", "Piura", 48), ("LAMBAYEQUE", "Lambayeque", 92), ("ANCASH", "Áncash", 150)]:
    cx, cy = centro[dep]
    notas += (f'<line x1="{cx:.0f}" y1="{cy:.0f}" x2="{IZQ - 30}" y2="{ly - 4}" stroke="{GRIS}" stroke-width=".7"/>'
              f'<circle cx="{cx:.0f}" cy="{cy:.0f}" r="2" fill="{CARBON}"/>'
              f'<text x="{IZQ - 32}" y="{ly - 6}" text-anchor="end" font-size="10.5" fill="{GRIS}">{nombre}</text>'
              f'<text x="{IZQ - 32}" y="{ly + 9}" text-anchor="end" font-size="{15 if dep == "PIURA" else 13}" '
              f'font-weight="700" fill="{"#3d8f1f" if dep == "PIURA" else CARBON}">{es(pct[dep] * 100)} %</text>')
svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W:.0f} {H + 6}" font-family="Segoe UI, Arial, sans-serif">'
       f'<title>Mapa del Perú: participación de cada región en la producción de mango 2019-2023</title>'
       f'{caminos}{notas}</svg>')
(PORTAFOLIO / "img" / "mango-mapa.svg").write_text(svg, encoding="utf-8")

ranking = sorted(pct.items(), key=lambda kv: -kv[1])[:5]
NOM = {"PIURA": "Piura", "LAMBAYEQUE": "Lambayeque", "ANCASH": "Áncash", "CAJAMARCA": "Cajamarca", "ICA": "Ica",
       "LIMA": "Lima"}
lista = "".join(f'<li><span class="pto" style="background:{VERDE if d == "PIURA" else mix("#D6ECFF", "#1677CC", min(1, (p / .13) ** .7))}"></span>'
                f'{NOM.get(d, d.title())}<b>{es(p * 100)} %</b></li>' for d, p in ranking)
vista_mapa = f"""<figure class="vista activa" data-panel="region">
                  <figcaption>¿Dónde? Producción 2019-2023 por región (% del Perú)</figcaption>
                  <div class="mapa">
                    <img src="img/mango-mapa.svg" width="{W:.0f}" height="{H + 6}" alt="Mapa del Perú: Piura produce el {es(pct['PIURA'] * 100)} % del mango del país, Lambayeque {es(pct['LAMBAYEQUE'] * 100)} % y Áncash {es(pct['ANCASH'] * 100)} %." loading="lazy">
                    <ol class="ranking">{lista}</ol>
                  </div>
                </figure>"""

# ---------- 2. Calendario de calor ----------
MES = ["E", "F", "M", "A", "M", "J", "J", "A", "S", "O", "N", "D"]
mx = max(cal.values())
celdas = '<span></span>' + "".join(f"<span class=\"cab\">{m}</span>" for m in MES)
for a in range(2019, 2024):
    celdas += f'<span class="cab">{a}</span>'
    for m in range(1, 13):
        t = cal[(a, m)]
        f = (t / mx) ** .5
        nino = a == 2023 and m >= 10
        fondo = mix("#FFFFFF", ROJO, max(.3, f)) if nino else mix("#F4F1E8", "#3d8f1f", f)
        txt = f"{t / 1000:.0f}" if t >= 500 else ""
        clase = ' class="osc"' if f > .55 else ""
        celdas += f'<span{clase} style="background:{fondo}" title="{a}-{m:02d}: {t:,.0f} t">{txt}</span>'
vista_cal = f"""<figure class="vista" data-panel="mes">
                  <figcaption>¿Cuándo? Piura, miles de toneladas por mes</figcaption>
                  <div class="calor">{celdas}</div>
                  <p class="nota">Diciembre y enero: <b>74 %</b> de la cosecha. En rojo, oct-dic 2023 con El Niño.</p>
                </figure>"""

# ---------- 3. Pictogramas ----------
filas = ""
for a in range(2019, 2024):
    t = octdic[a]
    n = max(1, round(t / 20000))
    clase = "mg rojo" if a == 2023 else "mg"
    iconos = "".join(f'<svg class="{clase}" viewBox="0 0 44 56" aria-hidden="true"><use href="#mango-ico"/></svg>' for _ in range(n))
    filas += f'<div class="pic"><span>{a}{" · El Niño" if a == 2023 else ""}</span><div>{iconos}</div><b>{t / 1000:.0f} mil t</b></div>'
cae = (octdic[2023] / octdic[2022] - 1) * 100
vista_pic = f"""<figure class="vista" data-panel="nino">
                  <figcaption>El Niño: cosecha de oct-dic en Piura (cada mango = 20 mil t)</figcaption>
                  <svg width="0" height="0" class="oculto" aria-hidden="true"><symbol id="mango-ico" viewBox="0 0 44 56"><path d="M20 6C34 6 42 20 40 34C38 48 26 54 16 50C6 46 2 34 4 24C6 14 12 6 20 6Z"/><path d="M20 7C22 1 28-1 33 1C29 3 25 5 20 7Z" fill="#3d8f1f"/></symbol></svg>
                  <div class="pics">{filas}</div>
                  <p class="nota">La cosecha de fin de año <b class="txt-rojo">cayó {es(abs(cae), 0)} %</b> frente a 2022.</p>
                </figure>"""

salida = RAIZ / "web" / "tarjeta03_vistas.html"
salida.parent.mkdir(exist_ok=True)
salida.write_text("\n                ".join([vista_mapa, vista_cal, vista_pic]), encoding="utf-8")
print(f"mapa {len(svg) // 1024} KB · Piura {pct['PIURA']:.4f} · oct-dic {octdic} · caída {cae:.1f} %")
