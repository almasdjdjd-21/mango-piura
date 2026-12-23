# Tablero Power BI: Mango de Piura

Archivo: `powerbi/MangoPiura.pbip`.
- **La primera vez:** pulsa **Inicio → Actualizar** (o "Actualizar ahora") y luego **Archivo → Guardar**.
- **Los datos** vienen de `data/processed/` (CSV generados por `scripts/p02_procesar.py`).

## Modelo

El modelo es en estrella, con 2 tablas de hechos y 3 catálogos:

| Tabla | Qué es |
|---|---|
| mensual | 1 fila = 1 región en 1 mes (producción en t, precio en chacra y valor en chacra) |
| anual | 1 fila = 1 región en 1 año (producción, hectáreas cosechadas, rendimiento y precio) |
| regiones, anios, meses | Catálogos para los filtros. `anios` marca 2023 como "Año con El Niño costero" |

Las medidas principales son:
- Producción (t)
- % del Perú
- Rendimiento (t/ha)
- Precio en chacra (S/ kg), ponderado por toneladas
- % en dic-ene
- Producción oct-dic (t)
- Var. oct-dic 2023 vs 2022
- Mes pico

## Páginas y qué explicar en cada una

1. **Resumen:** Piura produce cerca de 7 de cada 10 kilos de mango del Perú. La línea mensual muestra picos cada diciembre y enero.
2. **¿Cuándo?:** diciembre y enero concentran el 74 % de la cosecha de Piura, y el patrón se repite todos los años. El **calendario de calor** (años × meses, más verde = más cosecha) lo muestra de un vistazo. Para una empresa, eso significa planificar personal, compras y caja para 2 meses pico.
3. **¿Dónde?:** Piura frente a Lambayeque, Áncash y las demás regiones. Compara volumen, hectáreas, rendimiento y precio, con un filtro por región. El **mapa del Perú** es una imagen fija (participación 2019-2023) generada con `scripts/p05_graficos_web.py` y `web/mapa_powerbi.html`; la tabla de al lado sí responde a los filtros. Se usa imagen porque el mapa nativo de Power BI necesita internet y un permiso que suele venir apagado.
4. **El Niño 2023:** entre octubre y diciembre de 2023 la cosecha cayó 78 % frente a 2022, y el rendimiento bajó de 15,8 a 10,7 t/ha. Los **pictogramas** cuentan la cosecha oct-dic en emojis de mango (medida `Mangos oct-dic`, 1 mango = 20 mil t): 8 en 2022 y solo 2 en 2023.
5. **Precio y cosecha:** cuando falta mango sube el precio. En oct-dic 2023 llegó a S/ 4,23 por kg, contra S/ 0,80 en 2022.
6. **Conclusión:** qué haría una empresa agroexportadora con esta información.

## Preguntas que pueden hacerte

- **¿De dónde salen los datos?** De los anuarios de producción agrícola del MIDAGRI (SIEA), 2019-2023. Son públicos y descargables.
- **¿Son exactos?** Son estimaciones oficiales de las agencias agrarias. Por eso el Excel tiene controles: la suma de las regiones cuadra con el total nacional publicado.
- **¿Por qué no por provincia?** MIDAGRI no publica ese detalle en archivos descargables. Trabajé con el nivel más detallado que es público y confiable.
- **¿Por qué hasta 2023?** El anuario de 2023 es el último publicado.
