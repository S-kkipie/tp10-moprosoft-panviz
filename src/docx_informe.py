"""Genera entregables/Informe.docx (python-docx) con el mismo contenido que Informe.pdf."""
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import build as B

GUINDA = RGBColor(0x7A, 0x1F, 0x2B)
COLORES = {"APROBADO": RGBColor(0x1A, 0x7F, 0x37), "FALLIDO": RGBColor(0xC6, 0x28, 0x28),
           "INCLUIR": RGBColor(0x1A, 0x5F, 0xB4), "ERROR": RGBColor(0xB3, 0x5C, 0x00)}


def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def _p(doc, text="", bold=False, size=None, align=None, font=None, color=None, space=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space)
    if align:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    if size:
        r.font.size = Pt(size)
    if font:
        r.font.name = font
    if color:
        r.font.color.rgb = color
    return p


def _rich(doc, parts, space=4):
    """parts: lista de (texto, negrita)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(space)
    for t, b in parts:
        p.add_run(t).bold = b
    return p


def _h(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.color.rgb = GUINDA
        r.font.name = "Calibri"
        r.font.size = Pt(14 if level == 1 else 11.5)
    return h


def _tabla(doc, header, rows, widths=None, size=8.5):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(str(h))
        r.bold = True
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade(c, "7A1F2B")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            s = str(v)
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(s)
            r.font.size = Pt(size)
            if s in COLORES:
                r.bold = True
                r.font.color.rgb = COLORES[s]
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def generar(path):
    EQ, F = B.EQ, B.F
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2.0)
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(10.5)

    # ---------------- carátula
    C = WD_ALIGN_PARAGRAPH.CENTER
    tnr = "Times New Roman"
    for line in (EQ["universidad"], EQ["facultad"], EQ["escuela"]):
        _p(doc, line, bold=True, size=13, align=C, font=tnr, space=2)
    p = doc.add_paragraph()
    p.alignment = C
    p.add_run().add_picture(str(B.ROOT / "assets/logo_unsa.png"), width=Cm(4.4))
    _p(doc, "INFORME TÉCNICO", bold=True, size=13, align=C, font=tnr, space=2)
    _p(doc, "Trabajo Parcial 10: Revisión MoProSoft — Aplicación de APE y DMS al filtro de revisión "
            "del caso Salud Pública PANVIZ", size=12, align=C, font=tnr, space=12)
    _p(doc, "CURSO", bold=True, size=13, align=C, font=tnr, space=2)
    _p(doc, EQ["curso"], size=12, align=C, font=tnr, space=0)
    _p(doc, f"{EQ['grupo']} · {B.TEAM}", size=12, align=C, font=tnr, space=12)
    _p(doc, "DOCENTE", bold=True, size=13, align=C, font=tnr, space=2)
    _p(doc, EQ["docente"], size=13, align=C, font=tnr, space=12)
    _p(doc, "INTEGRANTES", bold=True, size=13, align=C, font=tnr, space=2)
    for n in B.MIEMBROS:
        _p(doc, n, size=12, align=C, font=tnr, space=0)
    _p(doc, "", space=40)
    for line in EQ["lugar_anio"].split("\n"):
        _p(doc, line, size=12, align=C, font=tnr, space=0)
    doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)

    # ---------------- 1
    _h(doc, "1. Introducción y objetivos")
    _rich(doc, [("El trabajo aplica dos procesos de la categoría Operación de MoProSoft —", False),
                ("Administración de Proyectos Específicos (APE)", True), (" y ", False),
                ("Desarrollo y Mantenimiento de Software (DMS)", True),
                ("— a un incremento pequeño del caso Salud Pública PANVIZ: un filtro en hoja de cálculo que "
                 "clasifica registros ficticios de Arequipa y Caylloma como INCLUIR, EXCLUIR o ERROR según la "
                 "edad, para una revisión académica de vigilancia comunitaria.", False)])
    _rich(doc, [("Objetivos: (1) adaptar APE y DMS a una iteración de unas 4 horas; (2) vincular requisitos, "
                 "tareas, pruebas y versiones para poder reproducir la entrega; (3) emitir una decisión de "
                 "aceptación sustentada en los resultados de prueba y en la validación del usuario simulado.", False)])

    # ---------------- 2
    _h(doc, "2. Integrantes y roles")
    _tabla(doc, ["Rol", "Integrante", "Responsabilidad", "Aporte registrado"],
           [(r, n, f, a) for r, n, f, a in B.filas_integrantes()], widths=(1.0, 4.4, 5.6, 5.6))

    # ---------------- 3
    _h(doc, "3. Plan APE (plan de una página)")
    _rich(doc, [("Alcance acordado: ", True),
                ("hoja «Filtro» con Código, Provincia, Edad y Clasificación calculada (entrada y fórmula en "
                 "columnas distintas), dos versiones fechadas (v1 y v2), batería de 13 casos, registro de una "
                 "incidencia o cambio controlado, y acta de cierre. ", False),
                ("Fuera de alcance: ", True),
                ("datos reales, integración con sistemas de salud y validación epidemiológica de los umbrales. ", False),
                ("Herramientas: ", True),
                ("hojas OpenDocument (.ods) y hoja de seguimiento en lugar de OpenProject; control de versiones "
                 "con archivos v1/v2 y etiquetas Git. ", False),
                ("Calendario: ", True),
                (f"inicio {EQ['fecha_inicio']}, cierre {EQ['fecha_cierre']}; 30 + 90 + 75 + 45 min según la guía.", False)])
    _h(doc, "3.1 Tareas y seguimiento", 2)
    _tabla(doc, ["ID", "Tarea", "Resp.", "Proc.", "Min", "Estado"],
           [(a, b, c, d, f, g) for a, b, c, d, _, f, g, _ in B.TAREAS], widths=(1.0, 9.6, 1.2, 1.3, 1.1, 1.6))
    _h(doc, "3.2 Riesgos", 2)
    _tabla(doc, ["ID", "Riesgo", "Nivel", "Respuesta"], B.RIESGOS, widths=(1.0, 7.4, 1.4, 6.8))
    _h(doc, "3.3 Revisión de avance y cambios", 2)
    _rich(doc, [(B.TXT_REVISION, False)])

    # ---------------- 4
    _h(doc, "4. Diseño DMS")
    _h(doc, "4.1 Requisitos y reglas", 2)
    _rich(doc, [("E2 convirtió REQ-01..03 en una tabla de decisión ordenada. El orden importa: REQ-02 exige que "
                 "ERROR tenga prioridad, por lo que la validez de la edad se comprueba antes que la provincia.", False)])
    _tabla(doc, ["#", "Condición (en orden de evaluación)", "Salida", "Requisito"], B.REGLAS, widths=(0.8, 10, 2.4, 2.4))
    _h(doc, "4.2 Construcción y versiones", 2)
    _rich(doc, [("La hoja trabaja con datos sintéticos: 13 filas de la batería y 10 filas de demostración. Las "
                 "columnas A–C son de entrada; la columna D contiene solo la fórmula. Se anidan funciones SI en lugar "
                 "de una sola O(...) porque ENTERO(\"texto\") devolvería un error de valor si se evaluara sobre texto.", False)])
    for v, f, fecha, extra in (("v1", F.FORMULA_V1_ES, EQ["fecha_inicio"], ""),
                               ("v2", F.FORMULA_V2_ES, EQ["fecha_cierre"],
                                ": valida la edad primero y añade la hoja «Instrucciones» con el mensaje de uso")):
        _rich(doc, [(v, True), (f" (PANVIZ_{v}.ods, {fecha}){extra}:", False)], space=2)
        p = _p(doc, f, size=8, font="Consolas", space=6)
        p.paragraph_format.left_indent = Cm(0.4)
    _h(doc, "4.3 Matriz de trazabilidad requisito–tarea–prueba–versión", 2)
    _tabla(doc, ["Requisito", "Descripción", "Tareas", "Pruebas", "Ejecutada v1/v2"],
           [(a, b, c, d, "Sí / Sí") for a, b, c, d in B.REQS], widths=(1.7, 7.6, 2.6, 2.4, 2.3))

    # ---------------- 5
    _h(doc, "5. Análisis de pruebas")
    _rich(doc, [(B.TXT_PRUEBAS, False)])
    _tabla(doc, ["ID", "Req.", "Provincia", "Edad", "Esperado", "Obs. v1", "Estado v1", "Obs. v2", "Estado v2"],
           [(a["id"], a["req"], a["provincia"], a["edad_txt"], a["esperado"], a["observado"], a["estado"],
             b["observado"], b["estado"]) for a, b in zip(B.R1, B.R2)], size=8)
    _h(doc, "5.1 Incidencia INC-01 y cambio CAM-01", 2)
    I = B.INC
    for k, v in (("Cómo reproducir: ", I["reproducir"]), ("Causa: ", I["causa"]),
                 ("Cambio: ", I["cambio"]), ("Estado: ", I["estado"])):
        _rich(doc, [(k, True), (v, False)], space=2)
    _h(doc, "5.2 Métricas", 2)
    _tabla(doc, ["Métrica", "Numerador", "Denominador", "Porcentaje"], B.filas_metricas(), widths=(7, 3, 3, 3.6))
    _rich(doc, [(B.TXT_METRICAS, False)])

    # ---------------- 6
    _h(doc, "6. Acta de aceptación y cierre")
    _rich(doc, [("Producto: ", True), ("filtro PANVIZ, versión v2 (PANVIZ_v2.ods). ", False),
                ("Fecha: ", True), (f"{EQ['fecha_cierre']}. ", False),
                ("Validación del usuario (E5): ", True), (B.TXT_VALIDACION, False)])
    _tabla(doc, ["Criterio de aceptación", "Evidencia", "Cumple"], B.CRITERIOS, widths=(5.6, 9.4, 1.6))
    _rich(doc, [("Decisión: ACEPTADA la versión v2 ", True), (B.TXT_DECISION, False)])
    _rich(doc, [("Lecciones: ", True), (B.TXT_LECCIONES, False)])
    t = doc.add_table(rows=2, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (r, f) in enumerate(B.FIRMAS):
        t.rows[0].cells[i].text = "\n\n______________________"
        t.rows[1].cells[i].text = f"{B.corto(r)}\n{f}"
        for row in (0, 1):
            for par in t.rows[row].cells[i].paragraphs:
                par.alignment = C
    doc.add_page_break()

    # ---------------- anexo
    _h(doc, f"Anexo A. Contenido del paquete {B.TEAM}_MoProSoft_PANVIZ.zip")
    _tabla(doc, ["Archivo", "Contenido"], B.ANEXO, widths=(5, 11.6))
    _h(doc, "Referencias")
    for ref in B.REFERENCIAS:
        _p(doc, ref, size=9, space=3)
    doc.save(str(path))
