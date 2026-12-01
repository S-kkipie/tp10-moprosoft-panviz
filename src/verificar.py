"""Verifica las fórmulas v1/v2 con un motor de hojas de cálculo independiente (paquete `formulas`).

Escribe la hoja Filtro (13 casos + datos demo) con la fórmula real de cada versión en un .xlsx,
la recalcula con `formulas` y compara la columna D con la clasificación de src/filtro.py.
Uso: .venv/bin/python src/verificar.py  -> imprime el reporte y lo guarda en entregables/Verificacion_formulas.txt
"""
import re
import sys
import tempfile
from pathlib import Path

import formulas
import openpyxl

sys.path.insert(0, str(Path(__file__).parent))
import filtro as F  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def a_excel(of):
    """OpenFormula de la hoja .ods -> sintaxis Excel (misma lógica, mismas funciones)."""
    return "=" + re.sub(r"\[\.([A-Z]+\d+)\]", r"\1", of).replace(";", ",")


def verificar(version):
    fn = F.clasificar_v1 if version == "v1" else F.clasificar_v2
    of = F.FORMULA_V1 if version == "v1" else F.FORMULA_V2
    filas = [(c[0], c[3], c[4]) for c in F.CASOS] + [(a, b, e) for a, b, e in F.DATOS_DEMO]
    tmp = Path(tempfile.mkdtemp())
    xl = tmp / f"panviz_{version}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FILTRO"
    ws.append(["Codigo", "Provincia", "Edad", "Clasificacion"])
    for i, (_, prov, edad) in enumerate(filas, start=2):
        ws.cell(i, 2, prov)
        if edad is not None:
            ws.cell(i, 3, edad)
        ws.cell(i, 4, a_excel(of.format(r=i)))
    wb.save(xl)
    sol = formulas.ExcelModel().loads(str(xl)).finish().calculate()
    sheet = f"'[{xl.name}]FILTRO'!"
    lineas, ok = [], 0
    for i, (cid, prov, edad) in enumerate(filas, start=2):
        motor = str(sol[f"{sheet}D{i}"].value[0, 0])
        py = fn(prov, edad)
        igual = motor == py
        ok += igual
        lineas.append(f"  fila {i:>2} {cid:<9} {prov:<9} {F.edad_txt(edad):<8} motor={motor:<8} reportado={py:<8} {'OK' if igual else 'DIFERENTE'}")
    return ok, len(filas), lineas, a_excel(of.format(r=2))


def main():
    out = ["Verificación de fórmulas con motor de hoja de cálculo independiente (Python `formulas`)", ""]
    total_ok = total = 0
    for v in ("v1", "v2"):
        ok, n, lineas, f2 = verificar(v)
        total_ok += ok
        total += n
        out += [f"{v}: fórmula D2 = {f2}", *lineas, f"{v}: {ok}/{n} filas coinciden", ""]
    out.append(f"TOTAL: {total_ok}/{total} filas coinciden entre el motor y los resultados reportados")
    txt = "\n".join(out)
    print(txt)
    (ROOT / "entregables" / "Verificacion_formulas.txt").write_text(txt + "\n", encoding="utf-8")
    sys.exit(0 if total_ok == total else 1)


if __name__ == "__main__":
    main()
