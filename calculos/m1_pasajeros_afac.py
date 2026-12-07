# M1 Aeropuerto del Bajio - programa 1 de calculos
# Lee el Excel de la AFAC tal cual se bajo (no lo modifica) y saca los PASAJEROS
# por mes de la cache de la tabla dinamica (la hoja "DB" de origen no viene en el archivo).
# Salida: "M1 - pasajeros AFAC 2006-2026 (calculo).xlsx" con
#   - mensual: aeropuerto, anio, mes, nacional, internacional, total
#   - anual_ene_oct: Bajio, Queretaro y pais, enero-octubre de cada anio (comparable con 2026)
#   - anual_completo: anios completos 2006-2025
# Uso: python m1_pasajeros_afac.py "<ruta del Excel AFAC>" "<ruta de salida .xlsx>"
import sys, zipfile, xml.etree.ElementTree as ET
from collections import defaultdict
import openpyxl

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]

def leer_cache(ruta):
    z = zipfile.ZipFile(ruta)
    defi = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
    campos, compartidos = [], []
    for cf in defi.find("m:cacheFields", NS):
        campos.append(cf.get("name"))
        si = cf.find("m:sharedItems", NS)
        compartidos.append([e.get("v") for e in si] if si is not None else [])
    recs = ET.fromstring(z.read("xl/pivotCache/pivotCacheRecords1.xml"))
    filas = []
    for r in recs:
        fila = []
        for i, e in enumerate(r):
            tag = e.tag.split("}")[1]
            if tag == "x":
                fila.append(compartidos[i][int(e.get("v"))])
            elif tag == "n":
                fila.append(float(e.get("v")))
            elif tag == "m":
                fila.append(None)
            else:
                fila.append(e.get("v"))
        filas.append(dict(zip(campos, fila)))
    return filas

def main(entrada, salida):
    filas = leer_cache(entrada)
    col_mes = [c for c in filas[0] if c.split("/")[0] in MESES]
    # mensual[(aeropuerto, anio, mes)] = {"NAC": x, "INT": y}
    mensual = defaultdict(lambda: {"NAC": 0.0, "INT": 0.0})
    for f in filas:
        if not str(f["OPCIONES/ OPTIONS"]).startswith("PASAJEROS"):
            continue
        tipo = "NAC" if f["TIPO/ TYPE"].startswith("NACIONAL") else "INT"
        anio = int(float(f["AÑO / YEAR"]))
        for k, c in enumerate(col_mes, start=1):
            v = f[c]
            if isinstance(v, float):
                mensual[(f["AEROPUERTO / AIRPORT"], anio, k)][tipo] += v
                mensual[("PAIS (suma de aeropuertos)", anio, k)][tipo] += v

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "mensual"
    ws.append(["aeropuerto", "anio", "mes", "nacional", "internacional", "total"])
    for (a, y, m), v in sorted(mensual.items()):
        if a in ("BAJIO", "QUERÉTARO", "PAIS (suma de aeropuertos)"):
            ws.append([a, y, m, v["NAC"], v["INT"], v["NAC"] + v["INT"]])

    def suma(a, y, hasta):
        return sum(mensual[(a, y, m)]["NAC"] + mensual[(a, y, m)]["INT"] for m in range(1, hasta + 1) if (a, y, m) in mensual)

    aer = ["BAJIO", "QUERÉTARO", "PAIS (suma de aeropuertos)"]
    w2 = wb.create_sheet("anual_ene_oct")
    w2.append(["anio"] + aer + ["Bajio % del pais", "Queretaro % del pais"])
    for y in range(2006, 2027):
        t = [suma(a, y, 10) for a in aer]
        w2.append([y] + t + [t[0] / t[2] * 100 if t[2] else None, t[1] / t[2] * 100 if t[2] else None])
    w3 = wb.create_sheet("anual_completo")
    w3.append(["anio"] + aer)
    for y in range(2006, 2026):
        w3.append([y] + [suma(a, y, 12) for a in aer])
    wn = wb.create_sheet("nota")
    for linea in [
        "Fuente: AFAC, Estadistica Operativa de Aeropuertos 2006-2026 (archivo producto-aeropuertos-2006-2026-oct-27112026.xlsx), consultado el 30-nov-2026.",
        "Los datos salen de la cache de la tabla dinamica 'TD Prod Aptos' (OPCIONES = PASAJEROS/PASSENGERS), nacional + internacional.",
        "PAIS = suma de los 68 aeropuertos que trae el archivo.",
        "Calculo: DataClara. 2026 llega hasta octubre; por eso la hoja anual_ene_oct compara enero-octubre de cada anio.",
    ]:
        wn.append([linea])
    wb.save(salida)
    for y in (2019, 2024, 2025, 2026):
        print(y, "ene-oct", [round(suma(a, y, 10)) for a in aer])
    print(2025, "ene-sep", [round(suma(a, 2025, 9)) for a in aer])
    print(2026, "ene-sep", [round(suma(a, 2026, 9)) for a in aer])

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
