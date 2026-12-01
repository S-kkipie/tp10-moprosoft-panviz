"""Filtro PANVIZ: reglas REQ-01..03, fórmulas de hoja de cálculo v1/v2 y batería de pruebas.

Las fórmulas son las que van escritas en las hojas .ods (sintaxis LibreOffice/OpenFormula).
`clasificar_v1` y `clasificar_v2` reproducen exactamente esas fórmulas, rama por rama,
para ejecutar la batería y calcular los resultados observados de cada versión.
"""

ADMITIDAS = ("Arequipa", "Caylloma")

# Columna D de la hoja "Filtro" (fila 2). A=Código, B=Provincia, C=Edad, D=Clasificación.
# v1: evalúa primero la provincia y valida la edad solo dentro de provincias admitidas.
FORMULA_V1 = (
    'IF(OR([.B{r}]="Arequipa";[.B{r}]="Caylloma");'
    'IF(NOT(ISNUMBER([.C{r}]));"ERROR";'
    'IF(OR([.C{r}]<>INT([.C{r}]);[.C{r}]<0;[.C{r}]>120);"ERROR";'
    'IF(OR([.C{r}]<5;[.C{r}]>=65);"INCLUIR";"EXCLUIR")));'
    '"EXCLUIR")'
)
# v2: el control de ERROR (REQ-02) va primero y tiene prioridad sobre la provincia (REQ-03).
FORMULA_V2 = (
    'IF(NOT(ISNUMBER([.C{r}]));"ERROR";'
    'IF(OR([.C{r}]<>INT([.C{r}]);[.C{r}]<0;[.C{r}]>120);"ERROR";'
    'IF(AND([.B{r}]<>"Arequipa";[.B{r}]<>"Caylloma");"EXCLUIR";'
    'IF(OR([.C{r}]<5;[.C{r}]>=65);"INCLUIR";"EXCLUIR"))))'
)
# Fórmulas en notación de usuario (español, como se ven en la barra de fórmulas).
FORMULA_V1_ES = ('=SI(O(B2="Arequipa";B2="Caylloma"); SI(NO(ESNUMERO(C2));"ERROR"; '
                 'SI(O(C2<>ENTERO(C2);C2<0;C2>120);"ERROR"; SI(O(C2<5;C2>=65);"INCLUIR";"EXCLUIR"))); "EXCLUIR")')
FORMULA_V2_ES = ('=SI(NO(ESNUMERO(C2));"ERROR"; SI(O(C2<>ENTERO(C2);C2<0;C2>120);"ERROR"; '
                 'SI(Y(B2<>"Arequipa";B2<>"Caylloma");"EXCLUIR"; SI(O(C2<5;C2>=65);"INCLUIR";"EXCLUIR"))))')


def _es_numero(edad):
    return isinstance(edad, (int, float)) and not isinstance(edad, bool)


def _edad_invalida(edad):
    return (not _es_numero(edad)) or edad != int(edad) or edad < 0 or edad > 120


def _admitida(prov):
    return prov in ADMITIDAS


def clasificar_v1(prov, edad):
    if _admitida(prov):
        if _edad_invalida(edad):
            return "ERROR"
        return "INCLUIR" if (edad < 5 or edad >= 65) else "EXCLUIR"
    return "EXCLUIR"


def clasificar_v2(prov, edad):
    if _edad_invalida(edad):
        return "ERROR"
    if not _admitida(prov):
        return "EXCLUIR"
    return "INCLUIR" if (edad < 5 or edad >= 65) else "EXCLUIR"


# Batería obligatoria (13 casos). edad=None -> celda vacía; str -> texto.
CASOS = [
    # id,   requisito, código,     provincia,  edad,  esperado,  descripción
    ("P01", "REQ-01", "AQP-0001", "Arequipa", 0,     "INCLUIR", "Límite inferior válido (0)"),
    ("P02", "REQ-01", "CAY-0002", "Caylloma", 4,     "INCLUIR", "Último valor < 5"),
    ("P03", "REQ-01", "AQP-0003", "Arequipa", 5,     "EXCLUIR", "Primer valor del rango 5-64"),
    ("P04", "REQ-01", "CAY-0004", "Caylloma", 64,    "EXCLUIR", "Último valor del rango 5-64"),
    ("P05", "REQ-01", "AQP-0005", "Arequipa", 65,    "INCLUIR", "Primer valor >= 65"),
    ("P06", "REQ-01", "CAY-0006", "Caylloma", 120,   "INCLUIR", "Límite superior válido (120)"),
    ("P07", "REQ-02", "AQP-0007", "Arequipa", -1,    "ERROR",   "Edad negativa"),
    ("P08", "REQ-02", "CAY-0008", "Caylloma", 121,   "ERROR",   "Edad mayor a 120"),
    ("P09", "REQ-02", "AQP-0009", "Arequipa", 4.5,   "ERROR",   "Decimal no entero (4,5)"),
    ("P10", "REQ-02", "CAY-0010", "Caylloma", None,  "ERROR",   "Edad vacía"),
    ("P11", "REQ-02", "AQP-0011", "Arequipa", "doce", "ERROR",  "Edad como texto"),
    ("P12", "REQ-03", "CUS-0012", "Cusco",    65,    "EXCLUIR", "Provincia no admitida, edad válida"),
    ("P13", "REQ-02; REQ-03", "ISL-0013", "Islay", -5, "ERROR", "Provincia no admitida + edad inválida (prioridad ERROR)"),
]

# Datos sintéticos adicionales para uso del prototipo (no forman parte de la batería).
DATOS_DEMO = [
    ("AQP-0101", "Arequipa", 2), ("AQP-0102", "Arequipa", 37), ("CAY-0103", "Caylloma", 71),
    ("CAY-0104", "Caylloma", 15), ("CAM-0105", "Camaná", 3), ("AQP-0106", "Arequipa", 88),
    ("CAY-0107", "Caylloma", 130), ("AQP-0108", "Arequipa", None), ("CAS-0109", "Castilla", 66),
    ("AQP-0110", "Arequipa", 64),
]


def edad_txt(edad):
    if edad is None:
        return "(vacío)"
    if isinstance(edad, float):
        return str(edad).replace(".", ",")
    if isinstance(edad, str):
        return f'"{edad}"'
    return str(edad)


def ejecutar(version):
    fn = clasificar_v1 if version == "v1" else clasificar_v2
    out = []
    for cid, req, cod, prov, edad, esp, desc in CASOS:
        obs = fn(prov, edad)
        out.append(dict(id=cid, req=req, codigo=cod, provincia=prov, edad=edad, edad_txt=edad_txt(edad),
                        esperado=esp, observado=obs, estado="APROBADO" if obs == esp else "FALLIDO",
                        desc=desc, version=version))
    return out


if __name__ == "__main__":
    for v in ("v1", "v2"):
        r = ejecutar(v)
        ok = sum(x["estado"] == "APROBADO" for x in r)
        print(v, f"{ok}/{len(r)}")
        for x in r:
            if x["estado"] != "APROBADO":
                print("  FALLA", x["id"], x["provincia"], x["edad_txt"], "esperado", x["esperado"], "observado", x["observado"])
