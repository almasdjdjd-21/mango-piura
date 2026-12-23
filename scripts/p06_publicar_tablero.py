"""Paso 6 - Pone el tablero publicado de Power BI en la tarjeta 03 del portafolio.

Uso (después de "Publicar en la web" en app.powerbi.com):
  python scripts/p06_publicar_tablero.py "<enlace https://app.powerbi.com/view?r=...>" <captura.png>

Hace:
  1. Convierte la captura del tablero en img/tablero-03.webp (720 px de ancho, como 01 y 02).
  2. Agrega el botón "Ver tablero" (con vista previa) en la tarjeta 03.
  3. Agrega la ventana (dialog) con las 6 páginas y el iframe que carga solo al abrirla.
  4. Actualiza el texto de Power BI en Herramientas y la fecha del sitemap.
Luego basta con revisar y hacer git push.
"""
import datetime
import os
import re
import sys
from pathlib import Path

from PIL import Image

PORTAFOLIO = Path(os.environ.get("PORTAFOLIO", Path(__file__).resolve().parents[2] / "Pro. Automatización"))
URL, CAPTURA = sys.argv[1].strip(), Path(sys.argv[2])
if not re.fullmatch(r"https://app\.powerbi\.com/view\?r=[A-Za-z0-9=_\-]+(&[A-Za-z0-9=_\-&]*)?", URL):
    sys.exit("El enlace no parece de 'Publicar en la web' (debe empezar con https://app.powerbi.com/view?r=)")

# 1. Vista previa
im = Image.open(CAPTURA).convert("RGB")
im = im.resize((720, round(im.height * 720 / im.width)), Image.LANCZOS)
im.save(PORTAFOLIO / "img" / "tablero-03.webp", "WEBP", quality=82)
alto = im.height

index = PORTAFOLIO / "index.html"
s = index.read_text(encoding="utf-8")
if "modal-tablero-03" in s:
    sys.exit("La tarjeta 03 ya tiene su tablero. Para cambiar el enlace, reemplázalo a mano en index.html.")

# 2. Botón en la tarjeta 03 (antes del botón de descarga del Excel)
boton = f"""<button class="fx fx-grande tile-btn" type="button" data-open="modal-tablero-03">
                      <span class="fx-icon" aria-hidden="true"><svg viewBox="0 0 20 20"><path d="M4 16V10M10 16V4M16 16V8"/></svg></span>
                      <span class="fx-text"><span>Ver tablero</span><span aria-hidden="true">Explorar</span></span>
                    </button>
                    <figure class="peek" aria-hidden="true">
                      <img src="img/tablero-03.webp" alt="" width="720" height="{alto}" loading="lazy">
                      <figcaption>Vista previa del tablero</figcaption>
                    </figure>
                    """
ancla = '<a class="fx fx-grande tile-btn" href="descargas/Mango_Piura_Produccion_Cosecha.xlsx" download>'
assert s.count(ancla) == 1, "No encuentro el botón del Excel de la tarjeta 03"
s = s.replace(ancla, boton + ancla)

# 3. Ventana del tablero, después de la del proyecto 02
paginas = ["Resumen", "¿Cuándo? Calendario de cosecha", "¿Dónde? Mapa del Perú", "El Niño 2023",
           "Precio y cosecha", "Conclusión"]
lis = "\n".join(f"        <li>{p}</li>" for p in paginas)
modal = f"""
    <!-- TABLERO DEL PROYECTO 03 -->
    <dialog class="modal" id="modal-tablero-03" aria-labelledby="modal-tablero-03-titulo">
      <div class="modal-head">
        <div>
          <p class="eyebrow">Proyecto 03 · Power BI</p>
          <h3 id="modal-tablero-03-titulo">Mango de Piura: cuánto, dónde y cuándo</h3>
        </div>
        <a class="modal-full" href="{URL}" target="_blank" rel="noopener">Pantalla completa ↗</a>
        <button class="modal-close" type="button" data-close aria-label="Cerrar">×</button>
      </div>
      <ol class="paginas" aria-label="Páginas del tablero">
{lis}
      </ol>
      <div class="modal-frame" style="--previa:url(img/tablero-03.webp)">
        <p class="modal-loading" aria-hidden="true"><span class="spinner"></span>Cargando tablero de Power BI…</p>
        <iframe title="Tablero Power BI: Mango de Piura" allowfullscreen
          data-src="{URL}"></iframe>
      </div>
      <p class="modal-foot">
        Anuarios de producción agrícola del MIDAGRI, 2019–2023. Usa las pestañas de abajo para recorrer las 6 páginas.
        <span class="modal-ayuda">¿No carga? <button type="button" data-recargar>Recargar tablero</button> o ábrelo en <a href="{URL}" target="_blank" rel="noopener">pantalla completa ↗</a></span>
        <span class="modal-aviso">En celular se ve pequeño: ábrelo en pantalla completa o en una computadora.</span>
      </p>
    </dialog>
"""
fin02 = s.index("</dialog>", s.index('id="modal-tablero-02"')) + len("</dialog>")
s = s[:fin02] + "\n" + modal + s[fin02:]

# 4. Texto de Power BI en Herramientas
s = re.sub(r"Dos tableros publicados en la web: 7 páginas en el 01 y 5 en el 02\.",
           "Tres tableros publicados en la web: 7 páginas en el 01, 5 en el 02 y 6 en el 03.", s)
index.write_text(s, encoding="utf-8", newline="")

hoy = datetime.date.today().isoformat()
mapa = PORTAFOLIO / "sitemap.xml"
mapa.write_text(re.sub(r"<lastmod>[^<]+</lastmod>", f"<lastmod>{hoy}</lastmod>", mapa.read_text(encoding="utf-8")),
                encoding="utf-8", newline="")
print(f"Listo: botón y ventana del tablero 03, vista previa 720x{alto}, sitemap {hoy}. Revisa y haz git push.")
