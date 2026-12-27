"""Convierte el Excel de improntas en impronta-datos.json, el archivo privado de Google Drive que lee el sitio.

Uso: python generar_datos.py "PRO-SAN LAB-OIDIUM.xlsx" --salida impronta-datos.json [--anterior COPIA.json] [--modificado MILISEGUNDOS] [--forzar]

Termina con: ACTUALIZADO (se creó la salida), SIN CAMBIOS, o ERROR (no se crea nada).
Nunca subas la salida a este repositorio: es público.
Requiere: pip install openpyxl
"""
import argparse, base64, datetime as dt, json, os, re, sys, unicodedata
from pathlib import Path
import openpyxl

LIMA = dt.timezone(dt.timedelta(hours=-5))
ES_NUM = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)


def norm(s):
    s = unicodedata.normalize("NFD", str(s if s is not None else "").lower())
    return "".join(c for c in s if not unicodedata.combining(c)).strip()


def leer(ruta):
    libro = openpyxl.load_workbook(ruta, data_only=True)
    for hoja in libro:
        filas = list(hoja.iter_rows(values_only=True))
        for h, fila in enumerate(filas):
            t = [norm(c) for c in fila]
            if "fecha" in t and any(c.startswith("sector") for c in t):
                return convertir(t, filas[h + 1:], h + 2)
    sys.exit("ERROR: no encontré una hoja con las columnas FECHA y SECTOR.")


def convertir(t, filas, primera):
    def col(f):
        return next((i for i, c in enumerate(t) if f(c)), None)
    C = dict(f=col(lambda c: c == "fecha"), s=col(lambda c: c.startswith("sector")),
             p=col(lambda c: c == "parcela"), m=col(lambda c: c == "modulo"),
             n=col(lambda c: re.match(r"n.*hojas", c)), a=col(lambda c: re.search(r"\bactivas", c)),
             i=col(lambda c: "inactivas" in c), v=col(lambda c: c == "variedad"))
    faltan = [k for k in "fspmnai" if C[k] is None]
    if faltan:
        sys.exit("ERROR: cambiaron los encabezados del Excel; no reconozco todas las columnas.")
    ok, omitidas = [], []
    for x, r in enumerate(filas, primera):
        if not any(c is not None and str(c).strip() for c in r):
            continue
        g = lambda k: None if C[k] is None else r[C[k]]
        if not (isinstance(g("f"), dt.datetime) and g("s") and g("p") is not None and ES_NUM(g("a")) and ES_NUM(g("i"))):
            omitidas.append(x)
            continue
        p = f"{round(g('p'), 2):g}" if ES_NUM(g("p")) else str(g("p")).strip()
        ent = lambda v: int(v) if ES_NUM(v) else 0
        ok.append([g("f").strftime("%Y-%m-%d"), str(g("s")).strip(), p, ent(g("m")), ent(g("n")),
                   round(g("a") * 100, 1), round(g("i") * 100, 1), " ".join(str(g("v") or "").split()).upper(), x])
    return ok, omitidas


def anterior(ruta):
    """Acepta el JSON tal cual o la respuesta de Google Drive, que lo trae en base64."""
    d = json.loads(Path(ruta).read_text(encoding="utf-8"))
    while isinstance(d, dict) and "filas" not in d:
        b = next((d[k] for k in ("content", "base64Content", "blob") if isinstance(d.get(k), str)), None)
        if b is None:
            break
        d = json.loads(base64.b64decode(b))
    if not isinstance(d, dict) or not d.get("filas"):
        sys.exit("ERROR: no pude leer la copia anterior de los datos.")
    return d


def main():
    a = argparse.ArgumentParser()
    a.add_argument("excel")
    a.add_argument("--salida", required=True)
    a.add_argument("--anterior", help="copia de los datos que hoy usa el sitio")
    a.add_argument("--modificado", type=int, help="fecha de modificación del Excel, en milisegundos")
    a.add_argument("--forzar", action="store_true", help="acepta el archivo aunque tenga muchos menos registros")
    o = a.parse_args()
    filas, omitidas = leer(o.excel)
    if not filas:
        sys.exit("ERROR: el Excel no tiene registros completos.")
    previo = anterior(o.anterior) if o.anterior else None
    if omitidas:
        print("Filas incompletas que no se incluyeron:", ", ".join(map(str, omitidas)))
    if previo:
        if previo["filas"] == filas:
            return print("SIN CAMBIOS")
        if len(filas) < len(previo["filas"]) * 0.95 and not o.forzar:
            sys.exit(f"ERROR: el Excel tiene {len(filas)} registros y antes había {len(previo['filas'])}. "
                     "Revísalo; si es correcto, repite con --forzar.")
    ms = o.modificado or int(os.path.getmtime(o.excel) * 1000)
    fecha = dt.datetime.fromtimestamp(ms / 1000, LIMA).strftime("%Y-%m-%dT%H:%M:%S-05:00")
    Path(o.salida).write_text(json.dumps({"actualizado": fecha, "filas": filas}, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"ACTUALIZADO: {len(filas)} registros (antes {len(previo['filas']) if previo else 0}), último del {max(f[0] for f in filas)}")


if __name__ == "__main__":
    main()
