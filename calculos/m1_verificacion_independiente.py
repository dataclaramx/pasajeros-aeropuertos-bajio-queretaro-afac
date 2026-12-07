# M1 Aeropuerto del Bajio - programa 2 (verificacion independiente)
# Lee la misma cache de la AFAC con otro metodo (expresiones regulares sobre el XML, sin ElementTree)
# y compara enero-octubre 2006-2026 de Bajio, Queretaro y pais contra la salida del programa 1.
# Uso: python m1_verificacion_independiente.py "<Excel AFAC>" "<Excel del programa 1>"
import sys, re, zipfile
import openpyxl

def totales(ruta):
    z = zipfile.ZipFile(ruta)
    d = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf8")
    compartidos = []
    for b in re.findall(r"<cacheField .*?</cacheField>", d, re.S):
        compartidos.append(re.findall(r'<[snb] v="([^"]*)"', b))
    r = z.read("xl/pivotCache/pivotCacheRecords1.xml").decode("utf8")
    t = {}
    for rec in re.findall(r"<r>(.*?)</r>", r, re.S):
        vals = re.findall(r'<(x|n|s|m)(?: v="([^"]*)")?/>', rec)
        fila = [compartidos[i][int(v)] if k == "x" else (float(v) if k == "n" else None) for i, (k, v) in enumerate(vals)]
        if not str(fila[0]).startswith("PASAJEROS"):
            continue
        y = int(float(fila[2]))
        ene_oct = sum(x for x in fila[5:15] if isinstance(x, float))
        for a in (fila[4], "PAIS (suma de aeropuertos)"):
            t[(a, y)] = t.get((a, y), 0) + ene_oct
    return t

t = totales(sys.argv[1])
ws = openpyxl.load_workbook(sys.argv[2])["anual_ene_oct"]
enc = [c.value for c in ws[1]]
dif = 0
for fila in ws.iter_rows(min_row=2, values_only=True):
    y = fila[0]
    for a, v in zip(enc[1:4], fila[1:4]):
        w = t.get((a, y), 0)
        if abs(w - v) > 0.5:
            dif += 1
            print("DIFERENCIA", a, y, v, w)
print("Comparaciones: 63 (21 anios x 3 series). Diferencias:", dif)
# Cotejo contra el PDF oficial de la AFAC de septiembre 2026 (p. 2, pasajeros totales, miles)
print("Cotejo PDF sep-2026 se hace aparte con las sumas ene-sep del programa 1.")
