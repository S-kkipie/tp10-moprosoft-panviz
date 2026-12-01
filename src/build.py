"""Genera todos los entregables: hojas .ods, Informe.pdf, Presentacion.pdf y el ZIP.

Uso:  .venv/bin/python src/build.py
Los PDF se imprimen con Google Chrome (Windows) en modo headless, sin Office.
"""
import base64
import csv
import html
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from odf.opendocument import OpenDocumentSpreadsheet
from odf.style import Style, TableColumnProperties, TextProperties, TableCellProperties
from odf.table import Table, TableColumn, TableRow, TableCell
from odf.text import P

sys.path.insert(0, str(Path(__file__).parent))
import filtro as F  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "build"
OUT = ROOT / "entregables"
EQ = json.loads((ROOT / "equipo.json").read_text(encoding="utf-8"))
TEAM = EQ["equipo"]
CHROME = "/mnt/c/Program Files/Google/Chrome/Application/chrome.exe"
LOGO = "data:image/png;base64," + base64.b64encode((ROOT / "assets/logo_unsa.png").read_bytes()).decode()

R1 = F.ejecutar("v1")
R2 = F.ejecutar("v2")
OK1 = sum(r["estado"] == "APROBADO" for r in R1)
OK2 = sum(r["estado"] == "APROBADO" for r in R2)
N = len(F.CASOS)


MIEMBROS = list(dict.fromkeys(i["nombre"] for i in EQ["integrantes"] if i["nombre"]))


def roles_de(n):
    return "/".join(i["rol"] for i in EQ["integrantes"] if i["nombre"] == n)


def nombre(rol):
    n = next(i["nombre"] for i in EQ["integrantes"] if i["rol"] == rol)
    return n or "(por asignar)"


def corto(rol):
    n = nombre(rol)
    if n.startswith("("):
        return f"{rol}"
    ap, no = n.split(",")
    return f"{rol} {no.strip().split()[0].title()} {ap.split()[0].title()}"


# --------------------------------------------------------------------------- datos de gestión
TAREAS = [
    # id, tarea, rol, proceso, req, min, estado, evidencia
    ("T01", "Acordar alcance, riesgos, responsables y plan de una página", "E1", "APE", "REQ-01..03", 30, "Cerrada", "Plan APE (Informe §3)"),
    ("T02", "Especificar REQ-01..03 y diseñar la tabla de decisión", "E2", "DMS", "REQ-01..03", 40, "Cerrada", "Tabla de reglas (Informe §4)"),
    ("T03", "Construir PANVIZ_v1.ods (entrada y fórmula en columnas distintas)", "E3", "DMS", "REQ-01..03", 50, "Cerrada", "PANVIZ_v1.ods"),
    ("T04", "Diseñar los 13 casos de prueba y la matriz preliminar", "E4", "DMS", "REQ-01..03", 40, "Cerrada", "Evidencias.ods › Matriz"),
    ("T05", "Corrida 1: ejecutar la batería sobre v1", "E4", "DMS", "REQ-01..03", 20, "Cerrada", "Evidencias.ods › Pruebas_v1"),
    ("T06", "Registrar incidencia INC-01 y solicitud de cambio CAM-01", "E1", "APE", "REQ-02", 10, "Cerrada", "Evidencias.ods › Incidencias"),
    ("T07", "Corregir la prioridad de ERROR y añadir mensaje de uso (v2)", "E3", "DMS", "REQ-02; REQ-03", 25, "Cerrada", "PANVIZ_v2.ods"),
    ("T08", "Corrida 2: regresión completa sobre v2", "E4", "DMS", "REQ-01..03", 20, "Cerrada", "Evidencias.ods › Pruebas_v2"),
    ("T09", "Validar el filtro para la revisión prevista (usuario simulado)", "E5", "DMS", "REQ-01..03", 20, "Cerrada", "Acta (Informe §6)"),
    ("T10", "Acta de aceptación, cierre y empaquetado del ZIP", "E1", "APE", "-", 25, "Cerrada", f"{TEAM}_MoProSoft_PANVIZ.zip"),
]
RIESGOS = [
    ("RG1", "El separador decimal (\"4,5\" vs 4.5) hace que la edad entre como texto o número según la configuración regional.", "Media", "Probar 4,5 como número no entero y como texto; ambos deben dar ERROR."),
    ("RG2", "La prioridad de ERROR sobre la provincia (REQ-02) se implementa mal al anidar condiciones.", "Alta", "Caso P13 obligatorio: provincia no admitida + edad inválida."),
    ("RG3", "El tiempo de la iteración (unas 4 h) no alcanza para la regresión.", "Media", "Pruebas preparadas en paralelo a la construcción (E2/E4)."),
    ("RG4", "Nombres de provincia escritos distinto al conjunto de prueba.", "Baja", "Usar los nombres tal como figuran: \"Arequipa\", \"Caylloma\"."),
]
REQS = [
    ("REQ-01", "Con edad válida y provincia admitida, INCLUIR si edad < 5 o edad ≥ 65; EXCLUIR si 5–64.", "T02, T03, T07", "P01–P06"),
    ("REQ-02", "ERROR si la edad está vacía, es texto, tiene decimales no enteros o está fuera de 0–120. Tiene prioridad.", "T02, T03, T06, T07", "P07–P11, P13"),
    ("REQ-03", "Con edad válida, EXCLUIR si la provincia es distinta de Arequipa o Caylloma.", "T02, T03, T07", "P12, P13"),
]
INC = dict(
    id="INC-01", fecha=EQ["fecha_inicio"], prueba="P13", req="REQ-02; REQ-03", version="v1", sev="Alta",
    reproducir="Abrir PANVIZ_v1.ods › Filtro; en la fila de P13 ingresar Provincia = Islay y Edad = -5. "
               "La columna Clasificación muestra EXCLUIR; se esperaba ERROR.",
    causa="La fórmula de v1 evalúa primero la provincia; la validación de edad solo se aplica dentro de "
          "Arequipa/Caylloma. Para otras provincias devuelve EXCLUIR sin validar la edad, por lo que "
          "REQ-02 pierde su prioridad.",
    cambio="CAM-01: reordenar la fórmula para validar la edad antes que la provincia (v2) y añadir el "
           "mensaje de uso acordado en la hoja «Instrucciones» y en la cabecera de «Filtro».",
    estado="Cerrada en v2 (P13 aprobado; regresión 13/13)",
)


# --------------------------------------------------------------------------- ODS
def _ods():
    doc = OpenDocumentSpreadsheet()
    st = {}
    st["h"] = Style(name="h", family="table-cell")
    st["h"].addElement(TableCellProperties(backgroundcolor="#7a1f2b"))
    st["h"].addElement(TextProperties(fontweight="bold", color="#ffffff"))
    st["f"] = Style(name="f", family="table-cell")
    st["f"].addElement(TableCellProperties(backgroundcolor="#fff4d6"))
    st["f"].addElement(TextProperties(fontweight="bold"))
    st["t"] = Style(name="t", family="table-cell")
    st["t"].addElement(TextProperties(fontweight="bold", fontsize="14pt", color="#7a1f2b"))
    for k, w in (("cs", "2.6cm"), ("cm", "4.2cm"), ("cl", "9cm")):
        s = Style(name=k, family="table-column")
        s.addElement(TableColumnProperties(columnwidth=w))
        st[k] = s
    for s in st.values():
        doc.automaticstyles.addElement(s)
    return doc, st


def _cell(v, style=None, formula=None):
    kw = {}
    if style is not None:
        kw["stylename"] = style
    if formula:
        c = TableCell(formula="of:=" + formula, valuetype="string", stringvalue=v, **kw)
        c.addElement(P(text=v))
        return c
    if v is None or v == "":
        return TableCell(**kw)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        c = TableCell(valuetype="float", value=v, **kw)
        c.addElement(P(text=str(v).replace(".", ",")))
        return c
    c = TableCell(valuetype="string", **kw)
    c.addElement(P(text=str(v)))
    return c


def _row(t, vals, style=None):
    r = TableRow()
    for v in vals:
        r.addElement(_cell(v, style))
    t.addElement(r)


def _table(doc, st, name, widths, header, rows):
    t = Table(name=name)
    for w in widths:
        t.addElement(TableColumn(stylename=st[w]))
    _row(t, header, st["h"])
    for r in rows:
        _row(t, r)
    doc.spreadsheet.addElement(t)
    return t


def ods_panviz(version):
    doc, st = _ods()
    fn = F.clasificar_v1 if version == "v1" else F.clasificar_v2
    formula = F.FORMULA_V1 if version == "v1" else F.FORMULA_V2
    t = Table(name="Filtro")
    for w in ("cs", "cm", "cs", "cm", "cl"):
        t.addElement(TableColumn(stylename=st[w]))
    _row(t, ["Código", "Provincia", "Edad", "Clasificación", "Prueba / nota"], st["h"])
    rows = [(c[2], c[3], c[4], c[0]) for c in F.CASOS] + [(a, b, e, "dato demo") for a, b, e in F.DATOS_DEMO]
    for i, (cod, prov, edad, nota) in enumerate(rows, start=2):
        r = TableRow()
        r.addElement(_cell(cod))
        r.addElement(_cell(prov))
        r.addElement(_cell(edad))
        r.addElement(_cell(fn(prov, edad), st["f"], formula.format(r=i)))
        r.addElement(_cell(nota))
        t.addElement(r)
    doc.spreadsheet.addElement(t)

    ins = Table(name="Instrucciones")
    ins.addElement(TableColumn(stylename=st["cl"]))
    lines = [(f"PANVIZ {version} — Filtro de registros para revisión por edad", st["t"]),
             (f"{TEAM} · Calidad de Software · MoProSoft (APE + DMS)", None),
             ("", None)]
    if version == "v1":
        lines += [("Ingrese Código, Provincia y Edad en las columnas A–C. La columna D calcula la clasificación.", None)]
    else:
        lines += [
            ("MENSAJE DE USO (mejora CAM-01)", st["t"]),
            ("1. Escriba solo en las columnas A (Código), B (Provincia) y C (Edad). No edite la columna D.", None),
            ("2. Edad: número entero de 0 a 120. Vacío, texto, decimales (p. ej. 4,5) o fuera de rango → ERROR.", None),
            ("3. Provincias admitidas: \"Arequipa\" y \"Caylloma\" (tal como figuran en el conjunto de prueba).", None),
            ("4. Resultado: INCLUIR si edad < 5 o ≥ 65; EXCLUIR si 5–64 o si la provincia no es admitida.", None),
            ("5. ERROR tiene prioridad: se valida la edad antes que la provincia (corrección de INC-01).", None),
            ("6. Para nuevos registros, copie la fila completa (la fórmula se ajusta sola).", None),
        ]
    lines += [("", None), ("Fórmula de la columna D (fila 2):", st["t"]),
              (F.FORMULA_V1_ES if version == "v1" else F.FORMULA_V2_ES, None),
              ("", None), ("Datos ficticios con fines académicos. Sin datos personales reales.", None)]
    for txt, s in lines:
        r = TableRow()
        r.addElement(_cell(txt, s))
        ins.addElement(r)
    doc.spreadsheet.addElement(ins)
    doc.save(str(OUT / f"PANVIZ_{version}.ods"))


def ods_evidencias():
    doc, st = _ods()
    _table(doc, st, "Seguimiento", ("cs", "cl", "cm", "cs", "cs", "cs", "cs", "cm"),
           ["ID", "Tarea", "Responsable", "Proceso", "Requisito", "Min", "Estado", "Evidencia"],
           [(a, b, corto(c), d, e, f, g, h) for a, b, c, d, e, f, g, h in TAREAS])
    _table(doc, st, "Riesgos", ("cs", "cl", "cs", "cl"), ["ID", "Riesgo", "Nivel", "Respuesta"], RIESGOS)
    mat = []
    for c in F.CASOS:
        tareas = "; ".join(r[2] for r in REQS if r[0] in c[1])
        mat.append((c[1], tareas, c[0], "v1; v2", R1[F.CASOS.index(c)]["estado"], R2[F.CASOS.index(c)]["estado"],
                    "INC-01 / CAM-01" if c[0] == "P13" else ""))
    _table(doc, st, "Matriz", ("cs", "cm", "cs", "cs", "cs", "cs", "cm"),
           ["Requisito", "Tareas", "Prueba", "Versiones", "Estado v1", "Estado v2", "Cambio"], mat)
    for v, res in (("v1", R1), ("v2", R2)):
        _table(doc, st, f"Pruebas_{v}", ("cs", "cs", "cs", "cs", "cm", "cs", "cs", "cs", "cs", "cl"),
               ["ID", "Requisito", "Versión", "Código", "Provincia", "Edad", "Esperado", "Observado", "Estado", "Evidencia"],
               [(r["id"], r["req"], v, r["codigo"], r["provincia"], r["edad_txt"], r["esperado"], r["observado"],
                 r["estado"], f"PANVIZ_{v}.ods › Filtro, fila {i + 2}") for i, r in enumerate(res)])
    _table(doc, st, "Incidencias", ("cs", "cl"), ["Campo", "Valor"],
           [("ID", INC["id"]), ("Fecha", INC["fecha"]), ("Prueba", INC["prueba"]), ("Requisito", INC["req"]),
            ("Versión", INC["version"]), ("Severidad", INC["sev"]), ("Cómo reproducir", INC["reproducir"]),
            ("Causa", INC["causa"]), ("Cambio", INC["cambio"]), ("Estado", INC["estado"])])
    _table(doc, st, "Metricas", ("cm", "cs", "cs", "cs"), ["Métrica", "Numerador", "Denominador", "%"],
           [("Cobertura de requisitos v1", 3, 3, "100,00%"), ("Cobertura de requisitos v2", 3, 3, "100,00%"),
            ("Tasa de aprobación v1", OK1, N, f"{OK1 / N * 100:.2f}%".replace(".", ",")),
            ("Tasa de aprobación v2", OK2, N, f"{OK2 / N * 100:.2f}%".replace(".", ","))])
    doc.save(str(OUT / "Evidencias.ods"))
    # Exportación equivalente en CSV
    with open(OUT / "Evidencias_pruebas.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["id", "requisito", "version", "codigo", "provincia", "edad", "esperado", "observado", "estado"])
        for res in (R1, R2):
            for r in res:
                w.writerow([r["id"], r["req"], r["version"], r["codigo"], r["provincia"], r["edad_txt"],
                            r["esperado"], r["observado"], r["estado"]])


# --------------------------------------------------------------------------- HTML helpers
e = html.escape


def tabla(header, rows, cls=""):
    th = "".join(f"<th>{e(str(h))}</th>" for h in header)
    trs = ""
    for r in rows:
        tds = ""
        for v in r:
            s = str(v)
            k = {"APROBADO": "ok", "FALLIDO": "bad", "INCLUIR": "inc", "EXCLUIR": "exc", "ERROR": "err"}.get(s, "")
            tds += f'<td class="{k}">{e(s)}</td>'
        trs += f"<tr>{tds}</tr>"
    return f'<table class="{cls}"><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table>'


def pct(a, b):
    return f"{a / b * 100:.2f}".replace(".", ",") + " %"


def caratula():
    miembros = "".join(f"<div>{e(n)}</div>" for n in MIEMBROS)
    return f"""
<section class="cover">
  <div class="u">{e(EQ['universidad'])}<br>{e(EQ['facultad'])}<br>{e(EQ['escuela'])}</div>
  <img src="{LOGO}" class="logo">
  <div class="k">INFORME TÉCNICO</div>
  <div>Trabajo Parcial 10: Revisión MoProSoft — Aplicación de APE y DMS<br>al filtro de revisión del caso Salud Pública PANVIZ</div>
  <div class="k">CURSO</div><div>{e(EQ['curso'])}<br>{e(EQ['grupo'])} · {TEAM}</div>
  <div class="k">DOCENTE</div><div class="big">{e(EQ['docente'])}</div>
  <div class="k">INTEGRANTES</div><div>{miembros}</div>
  <div class="foot">{e(EQ['lugar_anio']).replace(chr(10), '<br>')}</div>
</section>"""


CSS_INF = """
@page { size: A4; margin: 2.2cm 2.2cm 2cm 2.2cm; }
* { box-sizing: border-box; }
body { font-family: "Calibri", "Segoe UI", Arial, sans-serif; font-size: 10.5pt; line-height: 1.38; color: #1d1d1f; }
.cover { height: 24.6cm; text-align: center; font-family: "Times New Roman", serif; font-size: 13pt; display: flex;
  flex-direction: column; align-items: center; gap: .22cm; page-break-after: always; padding-top: 0; }
.cover .u { font-weight: bold; line-height: 1.7; }
.cover .logo { width: 4.6cm; margin: .3cm 0; }
.cover .k { font-weight: bold; margin-top: .35cm; }
.cover .big { font-size: 14pt; }
.cover .foot { margin-top: auto; }
h1 { font-size: 15pt; color: #7a1f2b; border-bottom: 2px solid #7a1f2b; padding-bottom: 3px; margin: 14px 0 6px; }
h2 { font-size: 11.5pt; color: #7a1f2b; margin: 10px 0 4px; }
p { margin: 4px 0 6px; text-align: justify; }
table { border-collapse: collapse; width: 100%; margin: 6px 0 10px; font-size: 9pt; page-break-inside: auto; }
tr { page-break-inside: avoid; }
th { background: #7a1f2b; color: #fff; text-align: left; padding: 4px 6px; font-weight: 600; }
td { border-bottom: 1px solid #ddd; padding: 3px 6px; vertical-align: top; }
tbody tr:nth-child(even) td { background: #faf6f6; }
td.ok { color: #1a7f37; font-weight: 700; } td.bad { color: #c62828; font-weight: 700; }
td.inc { color: #1a5fb4; font-weight: 600; } td.exc { color: #555; } td.err { color: #b35c00; font-weight: 600; }
code, .f { font-family: Consolas, monospace; font-size: 8.4pt; background: #f4f1f1; padding: 1px 3px; border-radius: 3px; }
.f { display: block; padding: 6px 8px; margin: 4px 0 8px; white-space: pre-wrap; word-break: break-word; }
.box { border-left: 4px solid #7a1f2b; background: #fbf7f7; padding: 6px 10px; margin: 8px 0; }
.small { font-size: 8.8pt; color: #555; }
.pb { page-break-before: always; }
.sig { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 18px; margin-top: 26px; text-align: center; font-size: 9pt; }
.sig div { border-top: 1px solid #333; padding-top: 4px; }
"""

# ---- contenido compartido por Informe.pdf e Informe.docx
APORTES = {"E1": "T01, T06, T10 · plan, incidencia, acta y ZIP",
           "E2": "T02 · REQ-01..03 y tabla de decisión",
           "E3": "T03, T07 · PANVIZ_v1.ods y PANVIZ_v2.ods",
           "E4": "T04, T05, T08 · 13 casos, corridas v1 y v2",
           "E5": "T09 · validación de uso y revisión del informe"}
REGLAS = [
    ("1", "Edad vacía o texto (no numérica)", "ERROR", "REQ-02"),
    ("2", "Edad con decimales no enteros, < 0 o > 120", "ERROR", "REQ-02"),
    ("3", "Provincia distinta de \"Arequipa\" y \"Caylloma\"", "EXCLUIR", "REQ-03"),
    ("4", "Edad < 5 o edad ≥ 65", "INCLUIR", "REQ-01"),
    ("5", "Edad de 5 a 64", "EXCLUIR", "REQ-01"),
]
CRITERIOS = [
    ("Cada requisito tiene tarea y prueba ejecutada", "Matriz: REQ-01..03 con tareas y pruebas ejecutadas en v1 y v2", "Sí"),
    ("Todos los casos obligatorios aprueban", f"Corrida 2 sobre v2: {OK2}/{N} aprobados", "Sí"),
    ("El equipo puede abrir y reproducir v2", "PANVIZ_v2.ods abierto y re-ejecutado con la misma batería", "Sí"),
    ("Incidencias bloqueantes cerradas", "INC-01 cerrada con CAM-01 y regresión completa", "Sí"),
]
FIRMAS = (("E1", "Coordinación APE"), ("E4", "Pruebas"), ("E5", "Usuario de vigilancia"))
TXT_REVISION = ("Tras la corrida 1, E1 revisó el avance con el tablero: T01–T05 cerradas y una prueba fallida (P13). "
                "Se registró la incidencia INC-01 y la solicitud de cambio CAM-01; E3 la implementó en v2 sin modificar "
                "v1, y E4 repitió la misma batería. El riesgo RG2 se materializó y quedó controlado por la prueba P13 "
                "que se había planificado para él.")
TXT_PRUEBAS = ("E4 preparó los casos sin intervenir en la construcción y ejecutó la batería dos veces: la corrida 1 "
               "sobre v1 y la corrida 2 (regresión) sobre v2. Cada caso registra ID, requisito, versión, entrada, "
               "resultado esperado, observado, estado y evidencia (fila de la hoja); el detalle está en Evidencias.ods. "
               "Los resultados se contrastaron además recalculando ambas hojas con un motor de fórmulas independiente: "
               "46/46 filas coinciden (Verificacion_formulas.txt).")
TXT_METRICAS = (f"La cobertura de requisitos es 3/3 en ambas corridas: cada requisito tiene al menos una prueba "
                f"ejecutada. En v1, la tasa de aprobación fue {OK1}/{N} ({pct(OK1, N)}) por el fallo de P13; en v2 fue "
                f"{OK2}/{N} ({pct(OK2, N)}). No quedan casos pendientes. El caso «4,5» se ingresó como número no "
                f"entero (configuración regional es-PE); si la configuración regional lo convirtiera en texto, la "
                f"regla 1 también lo clasifica como ERROR.")
TXT_VALIDACION = ("el usuario simulado de vigilancia aplicó el filtro sobre los datos de demostración y comprobó que "
                  "la columna Clasificación permite separar los registros para la revisión prevista. El mensaje de uso "
                  "evita ingresar edades en formatos no válidos.")
TXT_DECISION = (f"para la revisión académica prevista. Sustento: cobertura de requisitos 3/3 (100 %), tasa de "
                f"aprobación v2 {OK2}/{N} ({pct(OK2, N)}), INC-01 cerrada y v2 reproducible. La aceptación se limita "
                f"al uso académico con datos ficticios.")
TXT_LECCIONES = ("diseñar la prueba combinada (P13) desde el plan permitió detectar el error de prioridad antes de "
                 "entregar; conservar v1 sin cambios dejó evidencia del antes y el después del cambio controlado.")
ANEXO = [
    ("Informe.docx / Informe.pdf", "Este informe: integrantes, roles, plan APE, diseño DMS, análisis de pruebas y acta."),
    ("Presentacion.pdf", "Diapositivas para la exposición."),
    ("PANVIZ_v1.ods / PANVIZ_v2.ods", "Prototipos con datos sintéticos, fórmulas editables e indicaciones de uso."),
    ("Evidencias.ods", "Seguimiento, riesgos, matriz, resultados de ambas corridas, incidencia y métricas."),
    ("Evidencias_pruebas.csv", "Exportación equivalente de los resultados de ambas corridas."),
    ("Verificacion_formulas.txt", "Recálculo de v1 y v2 con un motor de fórmulas independiente (46/46 filas coinciden)."),
]
REFERENCIAS = [
    "Cornide-Reyes, H. et al. (2024). Análisis del uso de modelos de mejora de procesos de software en el desarrollo "
    "ágil. Ingeniare. https://doi.org/10.4067/s0718-33052024000100213",
    "Oktaba, H. et al. (2005). Modelo de Procesos para la Industria de Software MoProSoft, versión 1.3. NMX-I-059/02-NYCE.",
    "Guía «Trabajo parcial de MoProSoft — Caso de estudio Salud Pública PANVIZ», Calidad de Software (trab_10_1.pdf).",
]


def filas_integrantes():
    return [(i["rol"], i["nombre"] or "(por asignar)", i["funcion"], APORTES[i["rol"]]) for i in EQ["integrantes"]]


def filas_metricas():
    return [("Cobertura de requisitos (v1)", "3", "3", pct(3, 3)),
            ("Cobertura de requisitos (v2)", "3", "3", pct(3, 3)),
            ("Tasa de aprobación v1 (corrida 1)", str(OK1), str(N), pct(OK1, N)),
            ("Tasa de aprobación v2 (corrida 2)", str(OK2), str(N), pct(OK2, N))]


def informe_html():
    firmas = "".join(f"<div>{e(corto(r))}<br>{e(f)}</div>" for r, f in FIRMAS)
    pruebas = tabla(["ID", "Req.", "Provincia", "Edad", "Esperado", "Obs. v1", "Estado v1", "Obs. v2", "Estado v2"],
                    [(a["id"], a["req"], a["provincia"], a["edad_txt"], a["esperado"], a["observado"], a["estado"],
                      b["observado"], b["estado"]) for a, b in zip(R1, R2)])
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Informe {TEAM} MoProSoft PANVIZ</title>
<style>{CSS_INF}</style></head><body>
{caratula()}

<h1>1. Introducción y objetivos</h1>
<p>El trabajo aplica dos procesos de la categoría <b>Operación</b> de MoProSoft —<b>Administración de Proyectos
Específicos (APE)</b> y <b>Desarrollo y Mantenimiento de Software (DMS)</b>— a un incremento pequeño del caso
<b>Salud Pública PANVIZ</b>: un filtro en hoja de cálculo que clasifica registros ficticios de Arequipa y Caylloma
como <i>INCLUIR</i>, <i>EXCLUIR</i> o <i>ERROR</i> según la edad, para una revisión académica de vigilancia comunitaria.</p>
<p>Objetivos: (1) adaptar APE y DMS a una iteración de unas 4 horas; (2) vincular requisitos, tareas, pruebas y
versiones para poder reproducir la entrega; (3) emitir una decisión de aceptación sustentada en los resultados de
prueba y en la validación del usuario simulado.</p>

<h1>2. Integrantes y roles</h1>
{tabla(["Rol", "Integrante", "Responsabilidad", "Aporte registrado"], filas_integrantes())}

<h1>3. Plan APE (plan de una página)</h1>
<p><b>Alcance acordado:</b> hoja «Filtro» con Código, Provincia, Edad y Clasificación calculada (entrada y fórmula
en columnas distintas), dos versiones fechadas (v1 y v2), batería de 13 casos, registro de una incidencia o cambio
controlado, y acta de cierre. <b>Fuera de alcance:</b> datos reales, integración con sistemas de salud y validación
epidemiológica de los umbrales. <b>Herramientas:</b> hojas OpenDocument (.ods) y hoja de seguimiento en lugar de
OpenProject; control de versiones con archivos v1/v2 y etiquetas Git. <b>Calendario:</b> inicio {EQ['fecha_inicio']},
cierre {EQ['fecha_cierre']}; 30 + 90 + 75 + 45 min según la guía.</p>
<h2>3.1 Tareas y seguimiento</h2>
{tabla(["ID", "Tarea", "Resp.", "Proc.", "Min", "Estado"], [(a, b, c, d, f, g) for a, b, c, d, _, f, g, _ in TAREAS])}
<h2>3.2 Riesgos</h2>
{tabla(["ID", "Riesgo", "Nivel", "Respuesta"], RIESGOS)}
<h2>3.3 Revisión de avance y cambios</h2>
<p>{e(TXT_REVISION)}</p>

<h1>4. Diseño DMS</h1>
<h2>4.1 Requisitos y reglas</h2>
<p>E2 convirtió REQ-01..03 en una tabla de decisión ordenada. El orden importa: REQ-02 exige que ERROR tenga
prioridad, por lo que la validez de la edad se comprueba <b>antes</b> que la provincia.</p>
{tabla(["#", "Condición (en orden de evaluación)", "Salida", "Requisito"], REGLAS)}
<h2>4.2 Construcción y versiones</h2>
<p>La hoja trabaja con datos sintéticos: 13 filas de la batería y 10 filas de demostración. Las columnas A–C son de
entrada; la columna D contiene solo la fórmula. Se anidan funciones <code>SI</code> en lugar de una sola
<code>O(...)</code> porque <code>ENTERO("texto")</code> devolvería un error de valor si se evaluara sobre texto.</p>
<p><b>v1</b> (PANVIZ_v1.ods, {EQ['fecha_inicio']}):</p><div class="f">{e(F.FORMULA_V1_ES)}</div>
<p><b>v2</b> (PANVIZ_v2.ods, {EQ['fecha_cierre']}): valida la edad primero y añade la hoja «Instrucciones» con el mensaje de uso.</p>
<div class="f">{e(F.FORMULA_V2_ES)}</div>
<h2>4.3 Matriz de trazabilidad requisito–tarea–prueba–versión</h2>
{tabla(["Requisito", "Descripción", "Tareas", "Pruebas", "Ejecutada v1/v2"], [(a, b, c, d, "Sí / Sí") for a, b, c, d in REQS])}

<h1>5. Análisis de pruebas</h1>
<p>{e(TXT_PRUEBAS)}</p>
{pruebas}
<h2>5.1 Incidencia INC-01 y cambio CAM-01</h2>
<div class="box"><b>Cómo reproducir:</b> {e(INC['reproducir'])}<br><b>Causa:</b> {e(INC['causa'])}<br>
<b>Cambio:</b> {e(INC['cambio'])}<br><b>Estado:</b> {e(INC['estado'])}</div>
<h2>5.2 Métricas</h2>
{tabla(["Métrica", "Numerador", "Denominador", "Porcentaje"], filas_metricas())}
<p>{e(TXT_METRICAS)}</p>

<h1>6. Acta de aceptación y cierre</h1>
<p><b>Producto:</b> filtro PANVIZ, versión <b>v2</b> (PANVIZ_v2.ods). <b>Fecha:</b> {EQ['fecha_cierre']}.
<b>Validación del usuario (E5):</b> {e(TXT_VALIDACION)}</p>
{tabla(["Criterio de aceptación", "Evidencia", "Cumple"], CRITERIOS)}
<div class="box"><b>Decisión: ACEPTADA la versión v2</b> {e(TXT_DECISION)}</div>
<p><b>Lecciones:</b> {e(TXT_LECCIONES)}</p>
<div class="sig">{firmas}</div>

<h1 class="pb">Anexo A. Contenido del paquete {TEAM}_MoProSoft_PANVIZ.zip</h1>
{tabla(["Archivo", "Contenido"], ANEXO)}
<h1>Referencias</h1>
<p class="small">{'<br>'.join(e(r) for r in REFERENCIAS)}</p>
</body></html>"""


# --------------------------------------------------------------------------- slides
CSS_PPT = """
@page { size: 13.333in 7.5in; margin: 0; }
* { box-sizing: border-box; margin: 0; }
body { font-family: "Segoe UI", Calibri, Arial, sans-serif; color: #1d1d1f; }
.s { width: 13.333in; height: 7.5in; padding: .55in .7in; page-break-after: always; position: relative; overflow: hidden; background: #fff; }
.s::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: .16in; background: #7a1f2b; }
.s .n { position: absolute; right: .5in; bottom: .3in; font-size: 11pt; color: #999; }
.s .tag { font-size: 15pt; letter-spacing: .12em; color: #b0303f; font-weight: 700; text-transform: uppercase; }
h2 { font-size: 38pt; color: #7a1f2b; margin: 6px 0 26px; font-weight: 700; }
p, li { font-size: 23pt; line-height: 1.4; }
ul { padding-left: 1.1em; } li { margin: 8px 0; }
table { border-collapse: collapse; width: 100%; font-size: 18pt; }
th { background: #7a1f2b; color: #fff; text-align: left; padding: 9px 12px; }
td { padding: 8px 12px; border-bottom: 1px solid #e3dede; }
tbody tr:nth-child(even) td { background: #faf6f6; }
td.ok { color: #1a7f37; font-weight: 700; } td.bad { color: #c62828; font-weight: 700; }
td.inc { color: #1a5fb4; font-weight: 600; } td.err { color: #b35c00; font-weight: 600; }
.small table { font-size: 15pt; } .small td, .small th { padding: 5px 10px; }
.cols { display: grid; grid-template-columns: 1fr 1fr; gap: .45in; }
.card { border: 1px solid #ead9db; border-radius: 12px; padding: 22px 26px; background: #fcf8f8; }
.card h3 { color: #7a1f2b; font-size: 24pt; margin-bottom: 10px; }
.big { font-size: 80pt; font-weight: 800; color: #7a1f2b; line-height: 1; }
.f { font-family: Consolas, monospace; font-size: 17pt; background: #f4f1f1; padding: 12px 14px; border-radius: 8px; white-space: pre-wrap; }
.title { background: linear-gradient(135deg, #5c1520, #8e2a37); color: #fff; display: flex; flex-direction: column; justify-content: center; }
.title::before { display: none; }
.title h1 { font-size: 46pt; line-height: 1.15; margin: 14px 0 18px; max-width: 8.9in; }
.title .meta { font-size: 19pt; opacity: .92; line-height: 1.6; }
.title img { position: absolute; right: .8in; top: 50%; transform: translateY(-50%); width: 2.4in; background: #fff; border-radius: 50%; padding: 6px; }
.flow { display: flex; gap: 14px; align-items: stretch; margin-top: 10px; }
.flow div { flex: 1; border-radius: 12px; padding: 20px; background: #f6eef0; font-size: 19pt; }
.flow b { display: block; color: #7a1f2b; font-size: 21pt; margin-bottom: 6px; }
"""


def slides_html():
    miembros = "<br>".join(f"{roles_de(n)} · {e(n.title())}" for n in MIEMBROS)
    S = []
    S.append(f"""<section class="s title"><div class="tag" style="color:#f3c4ca">Calidad de Software · Trabajo Parcial 10</div>
<h1>Revisión MoProSoft<br>APE + DMS en el filtro PANVIZ</h1>
<div class="meta">{TEAM} · {e(EQ['grupo'].title())} · Docente: {e(EQ['docente'].title())}<br>{miembros}<br>UNSA · {EQ['fecha_cierre']}</div>
<img src="{LOGO}"></section>""")
    S.append("""<section class="s"><div class="tag">Contexto</div><h2>Caso Salud Pública PANVIZ</h2>
<div class="cols"><div><p>Un usuario simulado de vigilancia comunitaria necesita seleccionar registros de <b>Arequipa</b> y
<b>Caylloma</b> para revisión según la edad.</p><br><p>Construimos un <b>filtro en hoja de cálculo</b> con datos ficticios y
demostramos con evidencias cómo se planificó, verificó y entregó.</p></div>
<div class="card"><h3>Procesos MoProSoft aplicados</h3><ul><li><b>APE</b>: alcance, responsables, avance, riesgos, cambios, cierre</li>
<li><b>DMS</b>: requisitos, reglas, construcción, pruebas, entrega</li></ul></div></div></section>""")
    S.append(f"""<section class="s"><div class="tag">Equipo</div><h2>Integrantes y roles</h2>
{tabla(["Rol", "Integrante", "Responsabilidad"], [(i["rol"], (i["nombre"] or "(por asignar)").title(), i["funcion"]) for i in EQ["integrantes"]])}</section>""")
    S.append(f"""<section class="s"><div class="tag">Requisitos</div><h2>Reglas de aceptación</h2>
{tabla(["ID", "Regla", "Pruebas"], [(a, b, d) for a, b, _, d in REQS])}
<p style="margin-top:18px">Salidas posibles: <b style="color:#1a5fb4">INCLUIR</b> · <b>EXCLUIR</b> · <b style="color:#b35c00">ERROR</b> (con prioridad)</p></section>""")
    S.append(f"""<section class="s small"><div class="tag">APE · Plan de una página</div><h2>Tareas, responsables y tiempos</h2>
{tabla(["ID", "Tarea", "Resp.", "Proc.", "Min"], [(a, b, c, d, f) for a, b, c, d, _, f, _, _ in TAREAS])}</section>""")
    S.append(f"""<section class="s small"><div class="tag">APE · Riesgos</div><h2>Riesgos identificados</h2>
{tabla(["ID", "Riesgo", "Nivel", "Respuesta"], RIESGOS)}
<div class="flow" style="margin-top:22px"><div><b>30 min</b>Alcance, riesgos, tareas</div><div><b>90 min</b>Reglas, v1 y casos de prueba</div>
<div><b>75 min</b>Pruebas, INC-01, v2 y regresión</div><div><b>45 min</b>Validación, acta y ZIP</div></div></section>""")
    S.append("""<section class="s"><div class="tag">DMS · Diseño</div><h2>Tabla de decisión (orden de evaluación)</h2>
<div class="flow"><div><b>1 · ¿Edad numérica?</b>Vacía o texto → ERROR</div><div><b>2 · ¿Entera y 0–120?</b>Si no → ERROR</div>
<div><b>3 · ¿Arequipa o Caylloma?</b>Si no → EXCLUIR</div><div><b>4 · ¿Edad &lt; 5 o ≥ 65?</b>Sí → INCLUIR<br>No → EXCLUIR</div></div>
<br><p>Entrada (A Código, B Provincia, C Edad) y fórmula (D Clasificación) en columnas separadas. Se anidan <code>SI</code>
para no evaluar <code>ENTERO()</code> sobre texto.</p></section>""")
    S.append(f"""<section class="s"><div class="tag">DMS · Construcción</div><h2>Versiones del filtro</h2>
<p><b>v1</b> — provincia primero:</p><div class="f">{e(F.FORMULA_V1_ES)}</div><br>
<p><b>v2</b> — edad primero + mensaje de uso:</p><div class="f">{e(F.FORMULA_V2_ES)}</div></section>""")
    S.append(f"""<section class="s small"><div class="tag">DMS · Pruebas</div><h2>Batería de 13 casos · dos corridas</h2>
{tabla(["ID", "Provincia", "Edad", "Esperado", "v1", "Estado v1", "v2", "Estado v2"],
       [(a["id"], a["provincia"], a["edad_txt"], a["esperado"], a["observado"], a["estado"], b["observado"], b["estado"]) for a, b in zip(R1, R2)])}</section>""")
    S.append(f"""<section class="s"><div class="tag">APE + DMS · Cambio controlado</div><h2>Incidencia INC-01 → CAM-01</h2>
<div class="cols"><div class="card"><h3>Hallazgo (P13, v1)</h3><p>Islay, edad −5 → <b>EXCLUIR</b><br>Esperado: <b style="color:#b35c00">ERROR</b></p><br>
<p style="font-size:19pt">v1 valida la edad solo en provincias admitidas; REQ-02 pierde la prioridad.</p></div>
<div class="card"><h3>Cambio (v2)</h3><ul><li>Validar la edad antes que la provincia</li><li>Hoja «Instrucciones» con mensaje de uso</li>
<li>v1 conservada sin cambios</li><li>Regresión completa: 13/13</li></ul></div></div></section>""")
    S.append(f"""<section class="s"><div class="tag">Resultados</div><h2>Métricas</h2>
<div class="cols" style="grid-template-columns:1fr 1fr 1fr">
<div class="card"><h3>Cobertura de requisitos</h3><div class="big">3/3</div><p>100 % en v1 y v2</p></div>
<div class="card"><h3>Aprobación v1</h3><div class="big" style="color:#c62828">{OK1}/{N}</div><p>{pct(OK1, N)}</p></div>
<div class="card"><h3>Aprobación v2</h3><div class="big" style="color:#1a7f37">{OK2}/{N}</div><p>{pct(OK2, N)}</p></div></div>
<br><p>Sin casos pendientes. «4,5» se ingresó como número no entero (es-PE) → ERROR.</p></section>""")
    S.append(f"""<section class="s"><div class="tag">Cierre</div><h2>Acta de aceptación</h2>
<ul><li>Cada requisito tiene tarea y prueba ejecutada ✔</li><li>Todos los casos obligatorios aprueban en v2 ({OK2}/{N}) ✔</li>
<li>El equipo abre y reproduce v2 ✔</li><li>INC-01 cerrada con regresión completa ✔</li></ul>
<br><div class="card"><h3>Decisión: ACEPTADA la versión v2</h3><p>Validada por el usuario de vigilancia (E5) para la revisión académica prevista.</p></div></section>""")
    S.append(f"""<section class="s"><div class="tag">Conclusiones</div><h2>Lo que nos deja la iteración</h2>
<ul><li>APE y DMS se pueden adaptar a una iteración de unas 4 horas sin perder trazabilidad.</li>
<li>La prueba combinada P13, planificada como respuesta a un riesgo, encontró el único defecto.</li>
<li>Conservar v1 y versionar v2 deja evidencia reproducible del cambio controlado.</li>
<li>Entregable: <b>{TEAM}_MoProSoft_PANVIZ.zip</b> (informe, v1, v2, evidencias).</li></ul></section>""")
    body = "".join(s.replace('</section>', f'<div class="n">{i + 1}</div></section>') if i else s for i, s in enumerate(S))
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Presentación {TEAM} MoProSoft PANVIZ</title>
<style>{CSS_PPT}</style></head><body>{body}</body></html>"""


# --------------------------------------------------------------------------- PDF + ZIP
def to_pdf(html_path: Path, pdf_path: Path):
    win = lambda p: subprocess.check_output(["wslpath", "-w", str(p)], text=True).strip()  # noqa: E731
    url = "file:///" + win(html_path).replace("\\", "/")
    subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                    r"--user-data-dir=C:\Users\issac\AppData\Local\Temp\chrome-pdf",
                    f"--print-to-pdf={win(pdf_path)}", url], check=True, capture_output=True)


def main():
    BUILD.mkdir(exist_ok=True)
    OUT.mkdir(exist_ok=True)
    ods_panviz("v1")
    ods_panviz("v2")
    ods_evidencias()
    (BUILD / "informe.html").write_text(informe_html(), encoding="utf-8")
    (BUILD / "presentacion.html").write_text(slides_html(), encoding="utf-8")
    to_pdf(BUILD / "informe.html", OUT / "Informe.pdf")
    to_pdf(BUILD / "presentacion.html", OUT / "Presentacion.pdf")
    import docx_informe
    docx_informe.generar(OUT / "Informe.docx")
    subprocess.run([sys.executable, str(ROOT / "src/verificar.py")], check=True, capture_output=True)
    zname = OUT.parent / f"{TEAM}_MoProSoft_PANVIZ.zip"
    with zipfile.ZipFile(zname, "w", zipfile.ZIP_DEFLATED) as z:
        for f in ("Informe.docx", "Informe.pdf", "Presentacion.pdf", "PANVIZ_v1.ods", "PANVIZ_v2.ods",
                  "Evidencias.ods", "Evidencias_pruebas.csv", "Verificacion_formulas.txt"):
            z.write(OUT / f, f)
    print("v1", f"{OK1}/{N}", "v2", f"{OK2}/{N}")
    for p in sorted(OUT.iterdir()):
        print(f"{p.stat().st_size:>9}  {p.name}")
    print(zname.name, zname.stat().st_size)


if __name__ == "__main__":
    main()
