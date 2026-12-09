# Pasajeros del Aeropuerto del Bajío y de Querétaro, 2006 a 2026 (AFAC)

**Pregunta:** Pasajeros en los aeropuertos del Bajío y de Querétaro: ¿cómo se comparan de 2006 a octubre de 2026 y en qué meses Querétaro tuvo más pasajeros internacionales?

**Nota publicada:** [Por primera vez desde 2006, Querétaro tuvo meses con más pasajeros internacionales que el Aeropuerto del Bajío](https://dataclara.substack.com/p/por-primera-vez-desde-2006-queretaro?utm_source=github) (DataClara, 7 de diciembre de 2026).

Este repositorio tiene los programas, los resultados y la verificación para que cualquiera pueda repetir cada cifra de la nota.

## Fuente

- **Institución:** Agencia Federal de Aviación Civil (AFAC).
- **Documento:** Estadística Operativa de Aeropuertos / Statistics by Airport 2006-2026 (archivo Excel, datos a octubre de 2026).
- **Liga oficial:** https://www.gob.mx/cms/uploads/attachment/file/1118398/producto-aeropuertos-2006-2026-oct-27112026.xlsx
- **Página de la AFAC:** https://www.gob.mx/afac/acciones-y-programas/estadisticas-280404
- **Fecha de consulta:** 30 de noviembre de 2026. El 7 de diciembre de 2026 se revisó que el archivo publicado no había cambiado.
- **Huella SHA-256 del archivo usado:** `c7b6296c65060192728c56a0f78e6fe59f61aa0184ec178dc1a6b1e9c9d3af19`

El archivo original de la AFAC no se incluye en este repositorio: se descarga directamente de la liga oficial. Con la huella SHA-256 se puede comprobar que es el mismo archivo que usamos.

## Método

1. El Excel de la AFAC se usa tal como se descarga, sin modificarlo.
2. Los pasajeros por aeropuerto, año, mes y tipo (nacional o internacional) se leen de la caché de la tabla dinámica del archivo, porque la hoja de datos de origen no viene incluida.
3. Como 2026 llega hasta octubre, los años se comparan de **enero a octubre**.
4. "País" es la suma de los aeropuertos que trae el archivo: 68 nombres, de los cuales 67 tienen registros.

## Verificación con tres herramientas

| Herramienta | Archivo | Resultado |
|---|---|---|
| Python, programa 1 (cálculo) | `calculos/m1_pasajeros_afac.py` | `resultados/M1_pasajeros_AFAC_2006-2026_calculo.xlsx` y `resultados/salida_programa_1_python.txt` |
| Python, programa 2 (otro método de lectura) | `calculos/m1_verificacion_independiente.py` | 0 diferencias en 63 comparaciones (`resultados/salida_programa_2_python.txt`) |
| R | `calculos/m1_verif_R.R` | `resultados/salida_R.txt` |
| Excel con fórmulas visibles | `verificacion/Verificacion_Excel_formulas_M1.xlsx` | Hoja `cifras`: cada cifra de la nota con su fórmula SUMIFS |

Las tres herramientas coinciden en todas las cifras de la nota. Además, un revisor independiente (otro agente de IA que no hizo el trabajo) recalculó desde cero todas las cifras a partir del Excel de la AFAC, sin ver nuestros programas, y todas coincidieron. El total de enero a septiembre se cotejó contra el reporte oficial en PDF de la AFAC (septiembre de 2026, p. 2) y coincide. También se cotejó contra el reporte de octubre de 2026 (PDF, pp. 3-5, en miles; https://www.gob.mx/cms/uploads/attachment/file/1118399/producto-aeropuertos-es-oct-26-27112026.pdf): coinciden el total y los internacionales del Bajío, los internacionales de Querétaro, y el total, los nacionales y los internacionales del país. El total y los nacionales de Querétaro no vienen en ese reporte (van en "Otros"); esos quedaron verificados con los programas.

## Cómo repetir los cálculos

```bash
# 1. Descargar el Excel de la AFAC de la liga oficial y comprobar su huella
sha256sum producto-aeropuertos-2006-2026-oct-27112026.xlsx

# 2. Python (requiere openpyxl)
python calculos/m1_pasajeros_afac.py producto-aeropuertos-2006-2026-oct-27112026.xlsx resultados/M1_pasajeros_AFAC_2006-2026_calculo.xlsx
python calculos/m1_verificacion_independiente.py producto-aeropuertos-2006-2026-oct-27112026.xlsx resultados/M1_pasajeros_AFAC_2006-2026_calculo.xlsx

# 3. R (requiere el paquete xml2)
Rscript calculos/m1_verif_R.R producto-aeropuertos-2006-2026-oct-27112026.xlsx
```

Las gráficas se hacen con `calculos/graficas_m1.py` (matplotlib y la tipografía Inter) a partir de la hoja `graficas` del Excel de verificación, recalculado en Excel o LibreOffice.

## Hallazgos principales

- En junio, agosto, septiembre y octubre de 2026, Querétaro tuvo más pasajeros internacionales que el Bajío. En octubre fueron 87,618 contra 80,304. En la serie de la AFAC, que empieza en 2006, no había pasado en ningún otro mes.
- De enero a octubre de 2026, contra el mismo periodo de 2025, el Bajío bajó 4.3 % en pasajeros, Querétaro subió 11.8 % y el país bajó 0.4 %.
- En internacionales, el Bajío bajó 4.3 % y Querétaro subió 25.7 %.
- En el total de enero a octubre, el Bajío sigue arriba, también en internacionales (821,806 contra 731,113).

![Pasajeros internacionales por mes, 2026](graficas/grafica_2_internacionales_por_mes_2026.png)

## Lo que estos datos no dicen

- Por qué cambian los pasajeros: no muestran rutas, aerolíneas ni tarifas.
- Que uno suba y el otro baje no prueba que uno le quite pasajeros al otro.
- Las cifras de 2026 llegan hasta octubre y pueden cambiar si la AFAC las actualiza.
- Las cifras de Querétaro de 2006 y de 2009 a 2011 son mucho más bajas que las de otros años; se reportan tal como vienen en el archivo.

## Licencia

- **Código** (`calculos/`): licencia MIT. Ver `LICENSE`.
- **Datos:** son de la AFAC. Los resultados y las gráficas pueden usarse citando: "Fuente: AFAC, Estadística Operativa de Aeropuertos 2006-2026. Cálculo: DataClara".

## Sobre cómo trabajamos

Usamos IA como herramienta para buscar documentos, procesar datos oficiales, ordenar ideas y sugerir cambios de redacción. Cada cifra se verificó contra el documento original. El texto es de DataClara.

**DataClara** · Cada cifra, con su fuente · [dataclara.substack.com](https://dataclara.substack.com/?utm_source=github) · dataclaracliente@gmail.com
