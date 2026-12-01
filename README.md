# Trabajo Parcial 10 — Revisión MoProSoft (caso Salud Pública PANVIZ)

Calidad de Software · UNSA · Grupo A · **Equipo06** · Entrega 01/12/2026

Aplicación de los procesos **APE** (Administración de Proyectos Específicos) y **DMS** (Desarrollo y
Mantenimiento de Software) de MoProSoft a un incremento de PANVIZ: un filtro en hoja de cálculo que clasifica
registros ficticios de Arequipa y Caylloma como `INCLUIR`, `EXCLUIR` o `ERROR` según la edad.

## Entregables (`entregables/`)

| Archivo | Contenido |
|---|---|
| `Informe.docx` / `Informe.pdf` | Carátula, integrantes y roles, plan APE, diseño DMS, análisis de pruebas, métricas y acta de cierre |
| `Presentacion.pdf` | Diapositivas de la exposición (13) |
| `PANVIZ_v1.ods` / `PANVIZ_v2.ods` | Prototipos con datos sintéticos, fórmulas editables y hoja «Instrucciones» |
| `Evidencias.ods` | Seguimiento, riesgos, matriz requisito–tarea–prueba–versión, corridas v1 y v2, incidencia, métricas |
| `Evidencias_pruebas.csv` | Exportación equivalente de ambas corridas |
| `Verificacion_formulas.txt` | Recálculo de v1 y v2 con un motor de fórmulas independiente (46/46 filas coinciden) |

El paquete para subir es `Equipo06_MoProSoft_PANVIZ.zip`.

## Resultados

| Métrica | v1 | v2 |
|---|---|---|
| Cobertura de requisitos | 3/3 (100 %) | 3/3 (100 %) |
| Tasa de aprobación | 12/13 (92,31 %) | 13/13 (100 %) |

**INC-01:** en v1, `Islay` con edad `-5` devolvía `EXCLUIR` (se esperaba `ERROR`, que tiene prioridad según REQ-02).
v2 valida la edad antes que la provincia y añade el mensaje de uso (cambio CAM-01).

## Regenerar

Requiere Python 3 y Google Chrome (Windows, desde WSL) para imprimir los PDF. No usa Office.

```bash
python3 -m venv .venv && .venv/bin/pip install odfpy pymupdf pillow python-docx formulas openpyxl
.venv/bin/python src/filtro.py      # ejecuta la batería de 13 casos sobre v1 y v2
.venv/bin/python src/verificar.py   # recalcula las fórmulas reales con el motor `formulas`
.venv/bin/python src/build.py       # genera .ods, .docx, PDF, verificación y el ZIP
```

Los nombres del equipo, el docente y la carátula se editan en `equipo.json`. El equipo tiene 4 integrantes,
así que E2 (Chambilla) asume también el rol E5 (usuario de vigilancia).

- `src/filtro.py`: reglas REQ-01..03, fórmulas v1/v2 (las mismas que van en las hojas) y batería de pruebas.
- `src/verificar.py`: escribe las fórmulas en una hoja, la recalcula con un motor independiente y compara.
- `src/build.py` / `src/docx_informe.py`: generan las hojas `.ods`, el informe (PDF y DOCX), la presentación y el ZIP.
