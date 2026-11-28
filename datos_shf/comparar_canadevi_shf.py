"""Compara los avalúos de CANADEVI (cubo.csv publicado por el servidor de Avalúos) con los
valores por m² de inmuebles valuados de SHF, por estado y trimestre.

Uso:
    python3 comparar_canadevi_shf.py RUTA/cubo.csv [salida.xlsx]

cubo.csv (columnas): mes, estado, otorgante, tipo, clase, n, vc, sv, vfc, sc, vft, st
  vc = valor concluido (suma), sv = superficie vendible m² (suma).

Equivalencias de tipo de vivienda:
  SHF Económica-social   ↔ CANADEVI clases 1 Mínima, 2 Económica, 3 Interés social
  SHF Media-residencial  ↔ CANADEVI clases 4 Media, 5 Semilujo, 6 Residencial, 7 Residencial plus
  SHF Casa-habitación + Condominio + Departamento ↔ CANADEVI total (sirve de "todas").

Diferencia de método: SHF publica el promedio de los valores por m² de cada avalúo; con el cubo
solo se puede calcular el valor total ÷ superficie total (promedio ponderado por superficie).
Ambos son comparables en nivel y tendencia, pero no idénticos.
"""
import csv
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

AQUI = Path(__file__).parent
SHF = AQUI / "valores_m2_estado_2018T1_2026T2.csv"
GRUPO = {"1 Mínima": "Económica-social", "2 Económica": "Económica-social", "3 Interés social": "Económica-social",
         "4 Media": "Media-residencial", "5 Semilujo": "Media-residencial", "6 Residencial": "Media-residencial",
         "7 Residencial plus": "Media-residencial"}
MIN_AVALUOS = 30  # celdas con menos avalúos de CANADEVI no se comparan


def clave(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().upper().strip()
    s = s.replace("ESTADO DE ", "").replace("CDMX", "CIUDAD DE MEXICO").replace("DISTRITO FEDERAL", "CIUDAD DE MEXICO")
    return {"COAHUILA DE ZARAGOZA": "COAHUILA", "MICHOACAN DE OCAMPO": "MICHOACAN",
            "VERACRUZ DE IGNACIO DE LA LLAVE": "VERACRUZ", "MEXICO": "MEXICO"}.get(s, s)


def main(cubo, salida):
    shf, nombre = {}, {}
    for r in csv.DictReader(open(SHF, encoding="utf-8-sig")):
        k = (r["tipo_vivienda"], clave(r["entidad"]), int(r["anio"]), int(r["trimestre"]))
        shf[k] = (float(r["valor_promedio_m2"]), float(r["valor_mediano_m2"]), r["preliminar"])
        nombre[clave(r["entidad"])] = r["entidad"]

    acum = defaultdict(lambda: [0, 0.0, 0.0])  # n, vc, sv
    for r in csv.DictReader(open(cubo, encoding="utf-8-sig")):
        a, m = int(r["mes"][:4]), int(r["mes"][5:7])
        q, e = (m - 1) // 3 + 1, clave(r["estado"])
        n, vc, sv = int(float(r["n"] or 0)), float(r["vc"] or 0), float(r["sv"] or 0)
        if sv <= 0:
            continue
        for t in {"Todas", GRUPO.get(r["clase"])} - {None}:
            for ent in (e, "NACIONAL"):
                x = acum[(t, ent, a, q)]
                x[0] += n; x[1] += vc; x[2] += sv

    filas = []
    for (t, e, a, q), (n, vc, sv) in sorted(acum.items()):
        if n < MIN_AVALUOS:
            continue
        cm2 = vc / sv
        tipos_shf = [t] if t != "Todas" else ["Casa-habitación", "Condominio", "Departamento"]
        ref = [shf[(ts, e, a, q)] for ts in tipos_shf if (ts, e, a, q) in shf]
        if not ref:
            continue
        p = sum(x[0] for x in ref) / len(ref)  # para "Todas": promedio simple de los tres tipos (aprox.)
        filas.append([t, nombre.get(e, e.title()), a, q, n, round(cm2), round(p),
                      round((cm2 / p - 1) * 100, 1), ref[0][2]])

    # variación anual de cada fuente (mismo trimestre del año anterior)
    idx = {(f[0], f[1], f[2], f[3]): f for f in filas}
    for f in filas:
        b = idx.get((f[0], f[1], f[2] - 1, f[3]))
        f += [round((f[5] / b[5] - 1) * 100, 1), round((f[6] / b[6] - 1) * 100, 1)] if b else [None, None]

    hdr = ["Tipo", "Entidad", "Año", "Trim.", "Avalúos CANADEVI", "CANADEVI $/m²", "SHF promedio $/m²",
           "Diferencia %", "SHF preliminar", "Var. anual CANADEVI %", "Var. anual SHF %"]
    wb = openpyxl.Workbook()
    s = wb.active; s.title = "Comparación"; s.append(hdr)
    for f in filas:
        s.append(f)
    ult = max((f[2], f[3]) for f in filas)
    r2 = wb.create_sheet(f"Último {ult[0]}T{ult[1]}"); r2.append(hdr)
    for f in sorted((f for f in filas if (f[2], f[3]) == ult), key=lambda f: (f[0], -f[4])):
        r2.append(f)
    for sh in (s, r2):
        for c in sh[1]:
            c.font = Font(bold=True)
        sh.freeze_panes = "C2"; sh.column_dimensions["A"].width = 18; sh.column_dimensions["B"].width = 22
    n = wb.create_sheet("Notas")
    for l in (__doc__ or "").strip().splitlines():
        n.append([l])
    wb.save(salida)
    print(f"{len(filas)} comparaciones → {salida}; último trimestre {ult[0]}T{ult[1]}")
    for f in filas:
        if f[1] == "Nacional" and (f[2], f[3]) == ult:
            print(f"  {f[0]}: CANADEVI ${f[5]:,}/m² vs SHF ${f[6]:,}/m² ({f[7]:+.1f}%), var. anual {f[9]} vs {f[10]}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else str(AQUI / "comparacion_canadevi_shf.xlsx"))
