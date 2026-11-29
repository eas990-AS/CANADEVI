"""Compara los avalúos de CANADEVI (cubo.csv publicado por el servidor de Avalúos) con los
valores por m² de inmuebles valuados de SHF, por estado y trimestre.

Uso:
    python3 comparar_canadevi_shf.py RUTA/cubo.csv [salida.xlsx]

cubo.csv (columnas): mes, estado, otorgante, tipo, clase, n, vc, sv, vfc, sc, vft, st
  vc = valor concluido (suma), sv = superficie vendible m² (suma).

Equivalencias de tipo de vivienda:
  SHF Económica-social   ↔ CANADEVI clases 1 Mínima, 2 Económica, 3 Interés social
  SHF Media-residencial  ↔ CANADEVI clases 4 Media, 5 Semilujo, 6 Residencial, 7 Residencial plus
  "Todas" ↔ SHF económica-social y media-residencial ponderadas con la mezcla de avalúos de CANADEVI.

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


CLASES = {1: "1 Mínima", 2: "2 Económica", 3: "3 Interés social", 4: "4 Media", 5: "5 Semilujo",
          6: "6 Residencial", 7: "7 Residencial plus"}


def num(x):
    try:
        return float(str(x).replace(",", "").replace("$", "").strip())
    except ValueError:
        return None


def leer(ruta):
    """Devuelve (estado, año, mes, clase, n, suma, superficie) desde cubo.csv o desde el CSV fuente de CANADEVI.
    Del archivo fuente solo se leen estado, fecha, clase, valor y superficie vendible (ningún dato personal)."""
    crudo = open(ruta, "rb").read(4096)
    enc = "utf-8-sig"
    try:
        crudo.decode("utf-8")
    except UnicodeDecodeError:
        enc = "latin-1"
    f = open(ruta, encoding=enc, newline="")
    lector = csv.DictReader(f)
    cols = {c.strip().upper(): c for c in lector.fieldnames}
    if "MES" in cols:  # cubo.csv publicado
        for r in lector:
            sv = float(r["sv"] or 0)
            if sv > 0:
                yield r["estado"], int(r["mes"][:4]), int(r["mes"][5:7]), r["clase"], int(float(r["n"] or 0)), float(r["vc"] or 0), sv
        return
    c = lambda k: cols[k]
    malas, repetidas, vistos = 0, 0, set()
    kid = cols.get("ID AVALUO")
    for r in lector:
        if kid:  # un avalúo cuenta una sola vez (el archivo trae filas duplicadas)
            i = (r.get(kid) or "").strip()
            if i in vistos:
                repetidas += 1; continue
            vistos.add(i)
        fe =(r.get(c("FECHA AVALUO")) or "").strip().split(" ")[0]
        try:
            d, m, a = (int(x) for x in fe.split("/"))
        except ValueError:
            malas += 1; continue
        m2 = num(r.get(c("$M2 SV")))
        if not m2:
            vc, sv = num(r.get(c("VALOR CONCLUIDO"))), num(r.get(c("SUP VENDIBLE")))
            m2 = vc / sv if vc and sv and sv > 20 else None
        if not m2 or not 1000 <= m2 <= 300000:  # descarta capturas imposibles
            malas += 1; continue
        cl = num(r.get(c("CLASE")))
        yield r[c("NOM_ENT")], a, m, CLASES.get(int(cl) if cl else 0), 1, m2, 0.0
    print(f"  avalúos únicos: {len(vistos):,}; repetidos omitidos: {repetidas:,}; "
          f"descartados (sin fecha o $/m² inválido): {malas:,}")


def main(cubo, salida):
    shf, nombre = {}, {}
    for r in csv.DictReader(open(SHF, encoding="utf-8-sig")):
        k = (r["tipo_vivienda"], clave(r["entidad"]), int(r["anio"]), int(r["trimestre"]))
        shf[k] = (float(r["valor_promedio_m2"]), float(r["valor_mediano_m2"]), r["preliminar"])
        nombre[clave(r["entidad"])] = r["entidad"]

    acum = defaultdict(lambda: [0, 0.0, 0.0])  # n, suma de valor (o de $/m²), superficie (0 en archivo fuente)
    for e, a, m, cl, n, vc, sv in leer(cubo):
        q, e = (m - 1) // 3 + 1, clave(e)
        for t in {"Todas", GRUPO.get(cl)} - {None}:
            for ent in (e, "NACIONAL"):
                x = acum[(t, ent, a, q)]
                x[0] += n; x[1] += vc; x[2] += sv

    filas = []
    for (t, e, a, q), (n, vc, sv) in sorted(acum.items()):
        if n < MIN_AVALUOS:
            continue
        cm2 = vc / sv if sv else vc / n  # cubo: total ÷ superficie; fuente: promedio de $/m² por avalúo (como SHF)
        if t != "Todas":
            ref = [(shf[(t, e, a, q)], 1)] if (t, e, a, q) in shf else []
        else:
            # SHF no publica un total: se ponderan sus valores económica-social y media-residencial con la
            # mezcla de avalúos de CANADEVI (promediar casa/condominio/departamento sesga el total hacia
            # departamentos, que son pocos y caros).
            ref = [(shf[(g, e, a, q)], acum[(g, e, a, q)][0]) for g in ("Económica-social", "Media-residencial")
                   if (g, e, a, q) in shf and acum.get((g, e, a, q), [0])[0] > 0]
        if not ref:
            continue
        p = sum(v[0] * w for v, w in ref) / sum(w for _, w in ref)
        ref = [v for v, _ in ref]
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
