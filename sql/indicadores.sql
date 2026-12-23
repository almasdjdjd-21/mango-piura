-- Vistas del proyecto "Mango de Piura" (SQLite). Las ejecuta scripts/p02_procesar.py.

-- Catálogo de meses
CREATE VIEW v_meses AS
WITH RECURSIVE m(n) AS (SELECT 1 UNION ALL SELECT n + 1 FROM m WHERE n < 12)
SELECT n AS mes_num,
       CASE n WHEN 1 THEN 'Enero' WHEN 2 THEN 'Febrero' WHEN 3 THEN 'Marzo' WHEN 4 THEN 'Abril'
              WHEN 5 THEN 'Mayo' WHEN 6 THEN 'Junio' WHEN 7 THEN 'Julio' WHEN 8 THEN 'Agosto'
              WHEN 9 THEN 'Setiembre' WHEN 10 THEN 'Octubre' WHEN 11 THEN 'Noviembre' ELSE 'Diciembre' END AS mes,
       substr('EneFebMarAbrMayJunJulAgoSetOctNovDic', (n - 1) * 3 + 1, 3) AS mes_corto
FROM m;

-- Catálogo de años: 2023 fue año de El Niño costero (ENFEN)
CREATE VIEW v_anios AS
SELECT DISTINCT anio,
       CASE WHEN anio = 2023 THEN 'Año con El Niño costero' ELSE 'Año sin El Niño' END AS condicion
FROM mensual ORDER BY anio;

-- Catálogo de regiones, ordenadas por producción total 2019-2023
CREATE VIEW v_regiones AS
SELECT region,
       ROW_NUMBER() OVER (ORDER BY SUM(toneladas) DESC) AS orden,
       CASE WHEN region = 'Piura' THEN 'Piura' ELSE 'Otras regiones' END AS grupo
FROM mensual GROUP BY region;

-- Hechos mensuales: 1 fila = 1 región en 1 mes
CREATE VIEW v_mensual AS
SELECT m.anio, m.mes_num, mm.mes, mm.mes_corto,
       printf('%d-%02d-01', m.anio, m.mes_num) AS fecha,
       CASE WHEN m.mes_num >= 10 THEN printf('%d/%02d', m.anio, (m.anio + 1) % 100)
            ELSE printf('%d/%02d', m.anio - 1, m.anio % 100) END AS campana,
       m.region, ROUND(m.toneladas, 3) AS toneladas, ROUND(m.precio_kg, 4) AS precio_kg,
       ROUND(m.toneladas * COALESCE(m.precio_kg, 0) * 1000, 2) AS valor_chacra_soles
FROM mensual m JOIN v_meses mm ON mm.mes_num = m.mes_num;

-- Hechos anuales: producción, hectáreas, rendimiento y participación en el Perú
CREATE VIEW v_anual AS
SELECT a.anio, a.region, ROUND(a.produccion_t, 3) AS produccion_t, ROUND(a.superficie_ha, 2) AS superficie_ha,
       ROUND(a.rendimiento_kg_ha / 1000.0, 3) AS rendimiento_t_ha, ROUND(a.precio_kg, 4) AS precio_kg,
       ROUND(a.produccion_t / (SELECT SUM(b.produccion_t) FROM anual b WHERE b.anio = a.anio), 5) AS participacion
FROM anual a;

-- Estacionalidad de Piura: qué parte de la cosecha cae en cada mes (promedio 2019-2023)
CREATE VIEW v_piura_estacionalidad AS
SELECT mm.mes_num, mm.mes,
       ROUND(SUM(m.toneladas), 1) AS toneladas_5_anios,
       ROUND(SUM(m.toneladas) / (SELECT SUM(toneladas) FROM mensual WHERE region = 'Piura'), 5) AS participacion,
       ROUND(12.0 * SUM(m.toneladas) / (SELECT SUM(toneladas) FROM mensual WHERE region = 'Piura'), 3) AS indice_estacional
FROM mensual m JOIN v_meses mm ON mm.mes_num = m.mes_num
WHERE m.region = 'Piura' GROUP BY mm.mes_num ORDER BY mm.mes_num;

-- Inicio de campaña (octubre-diciembre) en Piura: aquí se ve el golpe de El Niño 2023
CREATE VIEW v_piura_oct_dic AS
SELECT anio, ROUND(SUM(toneladas), 1) AS toneladas_oct_dic,
       ROUND(SUM(toneladas * COALESCE(precio_kg, 0)) / NULLIF(SUM(CASE WHEN precio_kg > 0 THEN toneladas END), 0), 3)
           AS precio_ponderado_kg
FROM mensual WHERE region = 'Piura' AND mes_num >= 10 GROUP BY anio ORDER BY anio;

-- Controles de cuadre
CREATE VIEW v_controles AS
SELECT 'Suma de regiones = total nacional publicado (por año)' AS control, m.anio,
       ROUND(SUM(m.toneladas), 1) AS calculado,
       ROUND((SELECT SUM(n.toneladas) FROM nacional_publicado n WHERE n.anio = m.anio), 1) AS publicado
FROM mensual m GROUP BY m.anio
UNION ALL
SELECT 'Piura: suma de 12 meses = producción anual del cuadro resumen', m.anio,
       ROUND(SUM(m.toneladas), 1),
       ROUND((SELECT a.produccion_t FROM anual a WHERE a.anio = m.anio AND a.region = 'Piura'), 1)
FROM mensual m WHERE m.region = 'Piura' GROUP BY m.anio;
