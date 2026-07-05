# -*- coding: utf-8 -*-
"""Genera plantilla Excel dinámica - Centro Educativo La Chorrosa"""

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from pathlib import Path
import argparse
import shutil

PROJECT_DIR = Path(__file__).resolve().parent
MAX_ESTUDIANTES = 100
MAX_AREAS = 25
FILA_HDR_EST = 2
FILA_HDR_NOTAS = 2

# Etiquetas observaciones boletín (transición)
OBS_TRANSICION = [
    "Concepto Corporal:",
    "Concepto Cognitivo:",
    "Concepto Comunicativo:",
    "Concepto Socioafectivo:",
    "Concepto Estético:",
    "Concepto Ético:",
    "Concepto Espiritual:",
]

AREAS_PRIMARIA = [
    "CIENCIAS NATURALES",
    "CIENCIAS SOCIALES",
    "LENGUA CASTELLANA",
    "MATEMATICAS",
    "EDU. RELIGIOSA",
    "ETICA Y VALORES",
    "INGLES",
    "TECNOLOGIA E INF.",
    "EDUCACION FISICA",
    "EDU. ARTISTICA",
]
AREAS_TRANSICION = [
    "Dimensión Corporal",
    "Dimensión Cognitiva",
    "Dimensión Comunicativa",
    "Dimensión Socioafectiva",
    "Dimensión Estética",
    "Dimensión Ética",
    "Dimensión Espiritual",
]

FILA_INICIO_AREAS_PRIM = 30
FILA_FIN_AREAS_PRIM = FILA_INICIO_AREAS_PRIM + len(AREAS_PRIMARIA) - 1
FILA_INICIO_AREAS_TRANS = 43
FILA_FIN_AREAS_TRANS = FILA_INICIO_AREAS_TRANS + len(AREAS_TRANSICION) - 1
CANT_ASIG_PRIM = len(AREAS_PRIMARIA)
CANT_ASIG_TRANS = len(AREAS_TRANSICION)
DEFAULT_EST_PRIMARIA = 25
DEFAULT_EST_TRANSICION = 0

NUM_SLOTS_AREAS = 10  # filas fijas en boletín (estética)
BOLETIN_COLS = 12  # A:L tabla valoración
TIPOS_DOCUMENTO = ("T.I", "RC", "NIUP")
COL_LISTA_TIPOS_DOC = 26  # columna Z (oculta)

INST = "'Datos Institución'"

# --- Referencias compartidas hoja Institución ---
REF_INST = {
    "nombre": f"{INST}!$B$3",
    "municipio": f"{INST}!$B$4",
    "dane": f"{INST}!$B$5",
    "nit": f"{INST}!$B$6",
    "email": f"{INST}!$B$7",
    "contacto": f"{INST}!$B$8",
    "consecutivo_dane": f"{INST}!$B$9",
    "cant_est_prim": f"{INST}!$B$12",
    "cant_est_trans": f"{INST}!$B$13",
    "anio": f"{INST}!$B$15",
    "periodo": f"{INST}!$B$16",
    "sede": f"{INST}!$B$17",
    "jornada": f"{INST}!$B$18",
    "departamento": f"{INST}!$B$19",
    "periodo1": f"{INST}!$B$21",
    "periodo2": f"{INST}!$B$22",
    "periodo3": f"{INST}!$B$23",
    "periodo4": f"{INST}!$B$24",
    "rector": f"{INST}!$B$25",
    "docente_titular": f"{INST}!$B$26",
}


def make_cfg(nivel):
    """Configuración por nivel: hojas, cantidades y rangos de áreas/dimensiones."""
    es_trans = nivel == "transicion"
    suf = "Transición" if es_trans else "Primaria"
    fila_ini = FILA_INICIO_AREAS_TRANS if es_trans else FILA_INICIO_AREAS_PRIM
    fila_fin = FILA_FIN_AREAS_TRANS if es_trans else FILA_FIN_AREAS_PRIM
    cant_asig = CANT_ASIG_TRANS if es_trans else CANT_ASIG_PRIM
    est = f"'Datos Estudiante {suf}'"
    # Registro Notas: UNA hoja por periodo ("... P1", "... P2", ...). Cada hoja lista a
    # todos los estudiantes de ese periodo, dinámico con B12/B13 (sin regenerar ni reabrir).
    notas_base = f"Registro Notas {suf}"
    notas_hojas = [f"'{notas_base} P{p}'" for p in (1, 2, 3, 4)]
    filas_por_est = cant_asig if es_trans else cant_asig + 1
    return {
        **REF_INST,
        "nivel": nivel,
        "est": est,
        "notas_base": notas_base,
        "notas_hojas": notas_hojas,
        "boletin": f"Boletín {suf}",
        "cant_est": REF_INST["cant_est_trans"] if es_trans else REF_INST["cant_est_prim"],
        "cant_asig": cant_asig,
        "fila_inicio_areas": fila_ini,
        "fila_fin_areas": fila_fin,
        "es_transicion": es_trans,
        "areas_area": f"{INST}!$A${fila_ini}:$A${fila_fin}",
        "areas_doc": f"{INST}!$B${fila_ini}:$B${fila_fin}",
        "areas_ihs": f"{INST}!$C${fila_ini}:$C${fila_fin}",
        "notas_filas_por_est": filas_por_est,
    }


def _notas_hoja_periodo(cfg, p):
    """Referencia a la hoja del periodo p (1-4)."""
    return cfg["notas_hojas"][p - 1]


def _notas_registro_row(cfg, n_est, a_idx):
    """Fila exacta dentro de la hoja de un periodo para (estudiante n_est 1-N, área a_idx 0-based)."""
    fpe = cfg["notas_filas_por_est"]
    return FILA_HDR_NOTAS + 1 + (n_est - 1) * fpe + a_idx

# Registro Notas: columnas fijas (B=N° Doc, C=Periodo, D=Área, I=Promedio)
NOTAS_COL_DOC = "B"
NOTAS_COL_PERIODO = "C"
NOTAS_COL_AREA = "D"
NOTAS_COL_PROMEDIO = "I"
NOTAS_COL_OBS = "L"
NOTAS_COL_INASIST = "K"
NOTAS_COL_ACTIVO = "M"
NOTAS_APRECIATIVA_LABEL = "N.A."  # iniciales nota apreciativa (boletín transición)
NOTAS_PESO_HETERO = 0.8
NOTAS_PESO_AUTO = 0.1
NOTAS_PESO_COE = 0.1
NOTAS_LINEA_CHAR = "─"
NOTAS_LINEA_DOCENTE = NOTAS_LINEA_CHAR * 14
NOTAS_LINEA_NOTA = NOTAS_LINEA_CHAR * 6


OUTPUT_DIR = Path(r"C:\Users\luis2_wp6pl7r\OneDrive\Escritorio\Ecxel")
OUTPUT = OUTPUT_DIR / "Centro_Educativo_La_Chorrosa.xlsx"
BOLETIN_HOJA = "Boletín"
BOLETIN_COD_ROW = 7
BOLETIN_COD_CELDA = "M7"
BOLETIN_COD_COL = 13  # columna M, fuera del área impresa
# M1:M4 = iconos transición (valor de celda, no dentro de fórmulas → se ven en cualquier PC).
BOLETIN_SYM_LOOKUP_ROW = 1
BOLETIN_ALTURA_PRIMARIA = 50
BOLETIN_ALTURA_TRANSICION = 44
BOLETIN_ESCALA_IMPRESION = 90  # primaria
BOLETIN_ESCALA_TRANSICION = 88  # transición: un poco más compacto para que quepan las firmas
# Boletín N° 5 (informe final consolidado): solo promedio final + resultado + equivalencia.
BOLETIN_FINAL_ALTURA_PRIMARIA = 50
BOLETIN_FINAL_ALTURA_TRANSICION = 50
# Presupuesto de altura por bloque. El boletín normal llena la hoja con ~770 pts a
# escala 90; apuntamos a 740 para dejar un margen inferior y garantizar 1 sola página.
BOLETIN_FINAL_PTS_PAGINA = 740.0

LOGO_COLEGIO_ORIG = Path(r"C:\Users\luis2_wp6pl7r\Downloads\Logo (3).png")
LOGO_ALBANIA_ORIG = Path(r"C:\Users\luis2_wp6pl7r\Downloads\albania.png")
ASSETS_DIR = PROJECT_DIR / "assets"

# --- Estilos ---
BLUE_DARK = "1F4E79"
BLUE_MID = "2E75B6"
BLUE_LIGHT = "D6E4F0"
GREEN_DARK = "375623"
GREEN_LIGHT = "E2EFDA"
GOLD = "FFF2CC"
WHITE = "FFFFFF"

HEADER_FILL = PatternFill("solid", fgColor=BLUE_DARK)
HEADER_FONT = Font(bold=True, color=WHITE, size=11)
TITLE_FONT = Font(bold=True, size=14, color=BLUE_DARK)
LABEL_FONT = Font(bold=True, size=10)
THIN = Side(style="thin", color="000000")
MEDIUM = Side(style="medium", color="000000")
THICK = Side(style="thick", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOX = Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=MEDIUM)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
CENTER_NO_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=False)
CONC_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)


PROT_LOCK_HIDE = Protection(locked=True, hidden=True)   # bloqueada y sin mostrar la fórmula
PROT_UNLOCK = Protection(locked=False, hidden=False)     # editable por el usuario


def _proteger_hoja(ws, unlocked_ranges=(), unlocked_cells=()):
    """Bloquea todo y oculta las fórmulas; deja editables solo las celdas indicadas."""
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                c.protection = PROT_LOCK_HIDE
    for rng in unlocked_ranges:
        for row in ws[rng]:
            for c in row:
                c.protection = PROT_UNLOCK
    for ref in unlocked_cells:
        ws[ref].protection = PROT_UNLOCK
    ws.protection.enable()


def style_header_row(ws, row, cols, height=24, fill=HEADER_FILL):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = height


def style_data_cell(ws, row, col, center=False, fill=None):
    cell = ws.cell(row=row, column=col)
    cell.border = BORDER
    cell.alignment = CENTER if center else LEFT
    if fill:
        cell.fill = fill
    return cell


def add_named(wb, name, ref):
    wb.defined_names.add(DefinedName(name, attr_text=ref))


def _obs_periodo_idx(cfg):
    """Índice 1-4 del periodo elegido en 'Periodo Actual' (por defecto 1)."""
    pn = _boletin_periodo_numero(cfg["periodo"])
    return f'IF(({pn})="",1,({pn}))'


def _boletin_seccion_obs_primaria(ws, obs_top, fila_linea, cfg, n_est):
    """Primaria: una fila por materia; muestra la observación del PERIODO ACTUAL (Datos Institución)."""
    hojas = cfg["notas_hojas"]
    filas_por_est = cfg["notas_filas_por_est"]
    idx = _obs_periodo_idx(cfg)

    ws.row_dimensions[obs_top].height = 14
    _boletin_celda_grid(ws, obs_top, 1, obs_top, 12, "OBSERVACIONES:", bold=True, size=10)

    for i in range(filas_por_est):
        row = obs_top + 1 + i
        ws.row_dimensions[row].height = 13
        rr = _notas_registro_row(cfg, n_est, i)  # misma fila en cada hoja de periodo
        area = f"{hojas[0]}!$D${rr}"
        choose_l = f'CHOOSE({idx},' + ",".join(f"{h}!$L${rr}" for h in hojas) + ')'
        formula = f'=IF({area}="","",IFERROR(IF({choose_l}="","",{area}&": "&{choose_l}),""))'
        _boletin_celda_grid(ws, row, 1, row, 12, formula, size=9, wrap=True)

    ultima_obs = obs_top + filas_por_est
    for spacer in range(ultima_obs + 1, fila_linea):
        ws.row_dimensions[spacer].height = 12
        for cc in range(1, 13):
            ws.cell(row=spacer, column=cc).border = Border()


def _boletin_seccion_obs_transicion(ws, obs_top, fila_linea, cfg, n_est):
    """Transición: 7 conceptos; muestra el concepto del PERIODO ACTUAL (Datos Institución)."""
    hojas = cfg["notas_hojas"]
    idx = _obs_periodo_idx(cfg)
    f_hdr, f_data = 11, 10
    fila_concepto_hdr = obs_top - 1
    ws.row_dimensions[fila_concepto_hdr].height = 18
    _boletin_celda_grid(
        ws, fila_concepto_hdr, 1, fila_concepto_hdr, 12,
        "CONCEPTO", bold=True, size=11, center=True,
    )
    trans_bottom = obs_top + len(OBS_TRANSICION) - 1
    for i, dim in enumerate(OBS_TRANSICION):
        row = obs_top + i
        n = i + 1
        ws.row_dimensions[row].height = 50
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        lbl = ws.cell(row=row, column=1, value=dim)
        lbl.font = Font(bold=True, size=f_hdr if n == 1 else f_data)
        lbl.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=12)
        rr = _notas_registro_row(cfg, n_est, i)  # misma fila en cada hoja de periodo
        choose_m = f'CHOOSE({idx},' + ",".join(f"{h}!$M${rr}" for h in hojas) + ')'
        choose_l = f'CHOOSE({idx},' + ",".join(f"{h}!$L${rr}" for h in hojas) + ')'
        formula = f'=IFERROR(IF({choose_m}<>"SI","",{choose_l}),"")'
        txt = ws.cell(row=row, column=4, value=formula)
        txt.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for cc in range(1, 13):
            ws.cell(row=row, column=cc).border = BORDER
    for spacer in range(trans_bottom + 1, fila_linea):
        ws.row_dimensions[spacer].height = 8
        for cc in range(1, 13):
            ws.cell(row=spacer, column=cc).border = Border()


ESCALA_PRIMARIA = [
    "VALORACIÓN BAJO",
    "VALORACIÓN BÁSICO",
    "VALORACIÓN ALTO",
    "VALORACIÓN SUPERIOR",
]
ESCALA_TRANSICION = [
    "Hay que reforzar",
    "Puedes mejorar",
    "Todo va bien",
    "Avanzado",
]


def _formula_concepto_transicion(val_ref):
    """Conc. transición según nota 1-5 (mismos rangos, nuevos nombres)."""
    c1, c2, c3, c4 = ESCALA_TRANSICION
    return (
        f'IF({val_ref}<3,"{c1}",IF({val_ref}<4,"{c2}",'
        f'IF({val_ref}<4.6,"{c3}","{c4}")))'
    )


# Transición: calificación cualitativa por desempeño (sin notas numéricas).
# (palabra seleccionable en Registro Notas, símbolo, código, significado, etiqueta larga, nivel)
DESEMPENOS_TRANSICION = [
    ("Superior", "🏅", "DS", "Evidencia el criterio de manera autónoma y constante.",
     "Desempeño Superior (DS)", 4),
    ("Alto", "⭐", "DA", "Evidencia el criterio con seguridad y poca orientación.",
     "Desempeño Alto (DA)", 3),
    ("Básico", "🙂", "DB", "Evidencia el criterio con acompañamiento.",
     "Desempeño Básico (DB)", 2),
    ("Proceso", "🌳", "DP", "Se encuentra en proceso de alcanzar los criterios y requiere mayor apoyo.",
     "Desempeño en Proceso (DP) o Bajo (DBJ)", 1),
]
DESEMPENOS_TRANSICION_OPCIONES = ",".join(d[0] for d in DESEMPENOS_TRANSICION)
SIMBOLOS_TRANSICION = ",".join(d[1] for d in DESEMPENOS_TRANSICION)


def _setup_transicion_simbolos_lookup(ws):
    """Tabla oculta M1:O4 (palabra | icono | código). BUSCARV funciona en Excel español/inglés antiguo y nuevo."""
    cols = (BOLETIN_COD_COL, BOLETIN_COD_COL + 1, BOLETIN_COD_COL + 2)  # M, N, O
    r0 = BOLETIN_SYM_LOOKUP_ROW
    for i, d in enumerate(DESEMPENOS_TRANSICION):
        r = r0 + i
        ws.cell(row=r, column=cols[0], value=d[0])   # Superior, Alto…
        ws.cell(row=r, column=cols[1], value=d[1])   # 🏅 ⭐ 🙂 🌳
        ws.cell(row=r, column=cols[2], value=d[2])   # DS, DA, DB, DP
    for c in cols:
        ws.column_dimensions[get_column_letter(c)].hidden = True
    r_end = r0 + len(DESEMPENOS_TRANSICION) - 1
    m, n, o = (get_column_letter(c) for c in cols)
    return {
        "sym": f"${m}${r0}:${n}${r_end}",
        "cod": f"${m}${r0}:${o}${r_end}",
    }


def _vlookup_desempeno(word_expr, rango, col):
    """BUSCARV/VLOOKUP: palabra → icono (col 2) o código (col 3)."""
    return f'IFERROR(VLOOKUP({word_expr},{rango},{col},FALSE),"")'


def _sql(valor):
    """Formatea un valor para incrustar en fórmula: texto entre comillas, número tal cual."""
    return f'"{valor}"' if isinstance(valor, str) else str(valor)


def _map_desempeno_transicion(word_expr, campo):
    """IF anidado: word_expr (palabra) -> campo (5=nivel). Para icono/código usar _vlookup_desempeno."""
    expr = '""'
    for d in reversed(DESEMPENOS_TRANSICION):
        expr = f'IF({word_expr}="{d[0]}",{_sql(d[campo])},{expr})'
    return expr


def _map_por_simbolo(sym_ref, campo):
    """IF anidado: símbolo (celda) -> campo (2=código, 5=nivel)."""
    expr = '""'
    for d in reversed(DESEMPENOS_TRANSICION):
        expr = f'IF({sym_ref}="{d[1]}",{_sql(d[campo])},{expr})'
    return expr


def _map_por_nivel(num_expr, campo):
    """IF anidado: nivel numérico -> campo (1=símbolo, 2=código)."""
    expr = '""'
    for d in reversed(DESEMPENOS_TRANSICION):
        expr = f'IF({num_expr}={d[5]},{_sql(d[campo])},{expr})'
    return expr


def build_institucion(ws, est_prim=DEFAULT_EST_PRIMARIA, est_trans=DEFAULT_EST_TRANSICION):
    ws.title = "Datos Institución"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:D1")
    ws["A1"] = "CENTRO EDUCATIVO LA CHORROSA - CONFIGURACIÓN"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = CENTER

    datos = [
        ("NOMBRE INSTITUCIÓN", "CENTRO EDUCATIVO LA CHORROSA"),
        ("MUNICIPIO", "ALBANIA"),
        ("CÓDIGO DANE", "283029000389"),
        ("NIT", "900035656-7"),
        ("Correo Electrónico", "ierchorrosaalbania@gmail.com"),
        ("Contacto", "3104534944"),
        ("CONSECUTIVO DANE", ""),
    ]

    r = 3
    for label, value in datos:
        ws.cell(row=r, column=1, value=label).font = LABEL_FONT
        ws.cell(row=r, column=1).border = BORDER
        c = ws.cell(row=r, column=2, value=value)
        c.border = BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="CONFIGURACIÓN ACADÉMICA").font = Font(bold=True, size=12, color=BLUE_DARK)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    r += 1

    config = [
        ("Estudiantes Básica primaria", est_prim),
        ("Estudiantes Educación inicial - transición", est_trans),
        ("Total estudiantes", "=B12+B13"),
        ("Año Lectivo", 2026),
        ("Periodo Actual", 1),
        ("Sede Educativa", ""),
        ("Jornada", ""),
    ]
    for label, default in config:
        ws.cell(row=r, column=1, value=label).font = LABEL_FONT
        ws.cell(row=r, column=1).border = BORDER
        c = ws.cell(row=r, column=2, value=default)
        c.border = BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        r += 1

    extra_config = [
        ("Departamento", "CAQUETÁ"),
        ("Texto legal (decreto)", (
            "Conformado según Decreto N° 001019 del 04/12/2003 / "
            "Reformado según Decreto N° 000372 DEL 29/04/2005"
        )),
        ("Periodo 1° en Registro Notas", 1),
        ("Periodo 2° en Registro Notas", 2),
        ("Periodo 3° en Registro Notas", 3),
        ("Periodo 4° en Registro Notas", 4),
        ("Nombre Directora / Rector(a)", "MARTHA INES SILVA QUINTANA"),
        ("Nombre Docente titular", "SHIRLEY AMIRA ALBORNOZ MOSQUERA"),
    ]
    for label, default in extra_config:
        ws.cell(row=r, column=1, value=label).font = LABEL_FONT
        ws.cell(row=r, column=1).border = BORDER
        c = ws.cell(row=r, column=2, value=default)
        c.border = BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="ÁREAS BÁSICA PRIMARIA").font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    r += 1

    for i, h in enumerate(["Área", "Docente", "I.H.S"], 1):
        ws.cell(row=r, column=i, value=h)
    style_header_row(ws, r, 3)
    fila_prim = r + 1

    for i, area in enumerate(AREAS_PRIMARIA):
        row = fila_prim + i
        ws.cell(row=row, column=1, value=area).border = BORDER
        ws.cell(row=row, column=2, value="").border = BORDER
        c = ws.cell(row=row, column=3, value="")
        c.border = BORDER
        c.alignment = CENTER

    r = fila_prim + len(AREAS_PRIMARIA) + 1
    ws.cell(row=r, column=1, value="DIMENSIONES EDUCACIÓN INICIAL - TRANSICIÓN").font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    r += 1

    for i, h in enumerate(["Dimensión", "Docente", "I.H.S"], 1):
        ws.cell(row=r, column=i, value=h)
    style_header_row(ws, r, 3)
    fila_trans = r + 1

    for i, area in enumerate(AREAS_TRANSICION):
        row = fila_trans + i
        ws.cell(row=row, column=1, value=area).border = BORDER
        ws.cell(row=row, column=2, value="").border = BORDER
        c = ws.cell(row=row, column=3, value="")
        c.border = BORDER
        c.alignment = CENTER

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 8

    dv_jornada = DataValidation(type="list", formula1='"Mañana,Tarde,Única,Mixta"', allow_blank=True)
    ws.add_data_validation(dv_jornada)
    dv_jornada.add("B18")

    dv_cant_prim = DataValidation(type="whole", operator="between", formula1=0, formula2=MAX_ESTUDIANTES)
    dv_cant_trans = DataValidation(type="whole", operator="between", formula1=0, formula2=MAX_ESTUDIANTES)
    ws.add_data_validation(dv_cant_prim)
    ws.add_data_validation(dv_cant_trans)
    dv_cant_prim.add("B12")
    dv_cant_trans.add("B13")

    # Protección: editable la configuración; bloqueado el total (B14) y demás.
    fp = FILA_INICIO_AREAS_PRIM
    ft = FILA_INICIO_AREAS_TRANS
    _proteger_hoja(ws, unlocked_ranges=(
        "B3:B9", "B12:B13", "B15:B26",
        f"A{fp}:C{fp + len(AREAS_PRIMARIA) - 1}",
        f"A{ft}:C{ft + len(AREAS_TRANSICION) - 1}",
    ))


def build_estudiantes(wb, ws, cfg):
    ws.title = cfg["boletin"].replace("Boletín ", "Datos Estudiante ")
    ws.sheet_view.showGridLines = False
    cant_est = cfg["cant_est"]
    titulo = "REGISTRO DE ESTUDIANTES - TRANSICIÓN" if cfg["es_transicion"] else "REGISTRO DE ESTUDIANTES - PRIMARIA"

    headers = [
        "N°", "Año Lectivo", "Sede", "Jornada", "Grado", "Grupo",
        "Código Estudiante", "Tipo Documento", "Número Documento",
        "Nombres", "Apellidos", "Fecha Nacimiento", "Edad", "Género",
        "Dirección", "Teléfono", "Acudiente", "Parentesco", "Activo",
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = titulo
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = CENTER

    for i, h in enumerate(headers, 1):
        ws.cell(row=FILA_HDR_EST, column=i, value=h)
    style_header_row(ws, FILA_HDR_EST, len(headers))

    for row in range(FILA_HDR_EST + 1, FILA_HDR_EST + 1 + MAX_ESTUDIANTES):
        n = row - FILA_HDR_EST
        activo = f"=IF({n}<={cant_est},\"SI\",\"NO\")"

        row_vals = {
            1: f"=IF(S{row}=\"SI\",\"Estudiante \"&{n},\"\")",
            2: f"=IF(S{row}=\"SI\",{cfg['anio']},\"\")",
            3: f"=IF(S{row}=\"SI\",{cfg['sede']},\"\")",
            4: f"=IF(S{row}=\"SI\",{cfg['jornada']},\"\")",
            5: "",
            6: "",
            7: "",
            8: "",
            9: "",
            10: "",
            11: "",
            12: "",
            13: (
                f"=IFERROR(IF(AND(S{row}=\"SI\",L{row}<>\"\"),"
                f"YEAR(TODAY())-YEAR(L{row})-"
                f"IF(DATE(YEAR(TODAY()),MONTH(L{row}),DAY(L{row}))>TODAY(),1,0),\"\"),\"\")"
            ),
            14: "",
            15: "",
            16: "",
            17: "",
            18: "",
            19: activo,
        }

        for col, val in row_vals.items():
            cell = style_data_cell(
                ws, row, col,
                center=col in (1, 2, 3, 4, 5, 6, 8, 13, 14, 19),
            )
            if val.startswith("="):
                cell.value = val

        ws.cell(row=row, column=12).number_format = "DD/MM/YYYY"

    widths = [15, 10, 20, 10, 16, 8, 16, 12, 16, 16, 18, 14, 6, 10, 22, 12, 20, 12, 8]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Primaria Colombia: solo T.I, RC y NIUP (lista en columna oculta para que Excel no parta "T.I").
    col_tipo = get_column_letter(COL_LISTA_TIPOS_DOC)
    for i, tipo in enumerate(TIPOS_DOCUMENTO, 1):
        ws.cell(row=i, column=COL_LISTA_TIPOS_DOC, value=tipo)
    ws.column_dimensions[col_tipo].hidden = True

    rango_tipos = f"${col_tipo}$1:${col_tipo}${len(TIPOS_DOCUMENTO)}"
    dv_tipo = DataValidation(type="list", formula1=rango_tipos, allow_blank=True)
    dv_genero = DataValidation(type="list", formula1='"Masculino,Femenino,Otro"', allow_blank=True)
    dv_parentesco = DataValidation(type="list", formula1='"Padre,Madre,Tío,Tía,Abuelo,Abuela,Hermano,Hermana,Otro"', allow_blank=True)
    for dv in (dv_tipo, dv_genero, dv_parentesco):
        ws.add_data_validation(dv)

    dv_fecha = DataValidation(type="date", operator="between", formula1="DATE(1990,1,1)", formula2="TODAY()")
    ws.add_data_validation(dv_fecha)

    for row in range(FILA_HDR_EST + 1, FILA_HDR_EST + 1 + MAX_ESTUDIANTES):
        dv_tipo.add(f"H{row}")
        dv_fecha.add(f"L{row}")
        dv_genero.add(f"N{row}")
        dv_parentesco.add(f"R{row}")

    suf = "Transicion" if cfg["es_transicion"] else "Primaria"
    add_named(wb, f"CantidadEstudiantes{suf}", cfg["cant_est"])
    add_named(wb, f"PeriodoActual{suf}", cfg["periodo"])

    # Protección: editable solo la captura manual (Grado..Fecha, Género..Parentesco).
    fila1 = FILA_HDR_EST + 1
    filaN = FILA_HDR_EST + MAX_ESTUDIANTES
    _proteger_hoja(ws, unlocked_ranges=(f"E{fila1}:L{filaN}", f"N{fila1}:R{filaN}"))


def _notas_filas_por_est(cfg):
    """Filas por estudiante: primaria incluye COMPORTAMIENTO; transición solo dimensiones."""
    if cfg["es_transicion"]:
        return str(cfg["cant_asig"])
    return f"({cfg['cant_asig']}+1)"


def _notas_n_est(row, cfg):
    """Número de estudiante (1..N) según fila y bloque."""
    return f"INT(({row}-{FILA_HDR_NOTAS}-1)/{_notas_filas_por_est(cfg)})+1"


def _notas_n_area(row, cfg):
    """Índice dentro del bloque: 1..cant_asig son áreas/dimensiones."""
    block = cfg["cant_asig"] if cfg["es_transicion"] else cfg["cant_asig"] + 1
    return f"MOD({row}-{FILA_HDR_NOTAS}-1,{block})+1"


def _notas_es_comportamiento(row, cfg):
    if cfg["es_transicion"]:
        return "FALSE"
    return f"({_notas_n_area(row, cfg)}={cfg['cant_asig']}+1)"


def _notas_fila_est(row, cfg):
    return f"{FILA_HDR_EST}+{_notas_n_est(row, cfg)}"


def _notas_index_inst(col, n_area, cfg, fila_ini, fila_fin):
    """INDEX seguro: evita #REF! cuando n_area supera cant_asig (fila COMPORTAMIENTO)."""
    cant = cfg["cant_asig"]
    return (
        f"IF({n_area}<={cant},"
        f"INDEX({INST}!${col}${fila_ini}:${col}${fila_fin},{n_area}),\"\")"
    )


def _notas_activo(row, cfg):
    """Fila visible: dimensiones/áreas configuradas (primaria incluye COMPORTAMIENTO)."""
    n_est = _notas_n_est(row, cfg)
    n_area = _notas_n_area(row, cfg)
    fila_ini = cfg["fila_inicio_areas"]
    fila_fin = cfg["fila_fin_areas"]
    cant_est = cfg["cant_est"]
    cant_asig = cfg["cant_asig"]
    area_ok = f"{_notas_index_inst('A', n_area, cfg, fila_ini, fila_fin)}<>\"\""
    if cfg["es_transicion"]:
        fila_valida = area_ok
    else:
        fila_valida = f"OR({area_ok},{_notas_es_comportamiento(row, cfg)})"
    return (
        f"=IF({cant_asig}=0,\"NO\",IF(AND("
        f"{row}<={FILA_HDR_NOTAS}+{cant_est}*({_notas_filas_por_est(cfg)}),"
        f"{n_est}<={cant_est},"
        f"{fila_valida}"
        f"),\"SI\",\"NO\"))"
    )


def _notas_desempeño_formula(prom_col, row, act_col, cfg):
    if cfg["es_transicion"]:
        inner = _formula_concepto_transicion(f"{prom_col}{row}")
        return f"=IF({act_col}{row}=\"SI\",IF({prom_col}{row}=\"\",\"\",{inner}),\"\")"
    return (
        f"=IF({act_col}{row}=\"SI\",IF({prom_col}{row}=\"\",\"\","
        f"IF({prom_col}{row}<3,\"Bajo\",IF({prom_col}{row}<4,\"Básico\","
        f"IF({prom_col}{row}<4.6,\"Alto\",\"Superior\")))),\"\")"
    )


def build_notas(wb, ws, cfg, periodo):
    """Una hoja por periodo: todos los estudiantes de ese periodo (dinámico con B12/B13)."""
    es_trans = cfg["es_transicion"]
    suf = "TRANSICIÓN" if es_trans else "PRIMARIA"
    ws.title = f"{cfg['notas_base']} P{periodo}"
    ws.sheet_view.showGridLines = False
    EST = cfg["est"]
    fila_ini = cfg["fila_inicio_areas"]
    fila_fin = cfg["fila_fin_areas"]
    titulo = f"REGISTRO DE NOTAS - {suf} - PERIODO {periodo}"

    cant_asig = cfg["cant_asig"]
    cant_est = cfg["cant_est"]
    filas_por_est = cfg["notas_filas_por_est"]
    if es_trans:
        headers = {
            1: "Estudiante", 2: "N° Documento", 3: "Periodo", 4: "Dimensión", 5: "Docente",
            9: "Desempeño", 11: "Inasistencias", 12: "Concepto", 13: "Activo",
        }
        num_cols = 13
    else:
        headers = {
            i: h for i, h in enumerate([
                "Estudiante", "N° Documento", "Periodo", "Área", "Docente",
                "Hetero", "Auto", "Coe", "Promedio", "Desempeño",
                "Inasistencias", "Observaciones", "Activo",
            ], 1)
        }
        num_cols = 13
    act = NOTAS_COL_ACTIVO
    prom = NOTAS_COL_PROMEDIO

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    ws["A1"] = titulo
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = CENTER

    for col, h in headers.items():
        ws.cell(row=FILA_HDR_NOTAS, column=col, value=h)
    style_header_row(ws, FILA_HDR_NOTAS, num_cols)
    if es_trans:
        ws.row_dimensions[FILA_HDR_NOTAS].height = 30

    sep_est = Border(left=THIN, right=THIN, top=THIN, bottom=THICK)
    data_rows_dv = []       # filas de datos para validaciones
    area_rows_dv = []       # solo filas de área (sin COMPORTAMIENTO)
    first_data = FILA_HDR_NOTAS + 1

    row = first_data
    for n_est in range(1, MAX_ESTUDIANTES + 1):
        fila_est = FILA_HDR_EST + n_est
        for a in range(filas_por_est):
            is_comp = (not es_trans) and (a == cant_asig)
            a1 = a + 1
            actref = f"{act}{row}"
            area_idx = f"INDEX({INST}!$A${fila_ini}:$A${fila_fin},{a1})"
            doc_idx = f"INDEX({INST}!$B${fila_ini}:$B${fila_fin},{a1})"

            if is_comp:
                activo = f'=IF(AND({cant_asig}>0,{n_est}<={cant_est}),"SI","NO")'
            else:
                activo = (
                    f'=IF(AND({cant_asig}>0,{n_est}<={cant_est},{area_idx}<>""),'
                    f'"SI","NO")'
                )

            estudiante = (
                f'=IF({actref}="SI",'
                f'IF(OR(INDEX({EST}!$J:$J,{fila_est})<>"",INDEX({EST}!$K:$K,{fila_est})<>""),'
                f'INDEX({EST}!$J:$J,{fila_est})&" "&INDEX({EST}!$K:$K,{fila_est}),'
                f'INDEX({EST}!$A:$A,{fila_est})),"")'
            )
            doc = f'=IF({actref}="SI",INDEX({EST}!$I:$I,{fila_est}),"")'
            periodo_f = f'=IF({actref}="SI",{periodo},"")'

            if is_comp:
                area_f = f'=IF({actref}="SI","COMPORTAMIENTO","")'
                docente_f = f'=IF({actref}="SI","{NOTAS_LINEA_DOCENTE}","")'
            else:
                area_f = f'=IF({actref}="SI",{area_idx},"")'
                docente_f = f'=IF({actref}="SI",{doc_idx},"")'

            if es_trans:
                formulas = {1: estudiante, 2: doc, 3: periodo_f, 4: area_f, 5: docente_f, 13: activo}
                center_cols = {1, 2, 3, 4, 5, 9, 11, 13}
            else:
                prom_pond = (
                    f"ROUND(F{row}*{NOTAS_PESO_HETERO}+G{row}*{NOTAS_PESO_AUTO}"
                    f"+H{row}*{NOTAS_PESO_COE},1)"
                )
                formulas = {1: estudiante, 2: doc, 3: periodo_f, 4: area_f, 5: docente_f, 13: activo}
                if is_comp:
                    # COMPORTAMIENTO: la nota se escribe a mano en Promedio (I); no usa Hetero/Auto/Coe.
                    for ncol in (6, 7, 8):
                        formulas[ncol] = f'=IF({actref}="SI","{NOTAS_LINEA_NOTA}","")'
                    formulas[10] = _notas_desempeño_formula(prom, row, act, cfg)
                else:
                    formulas[9] = (
                        f'=IF({actref}="SI",'
                        f'IF(COUNT(F{row},G{row},H{row})<3,"",{prom_pond}),"")'
                    )
                    formulas[10] = _notas_desempeño_formula(prom, row, act, cfg)
                center_cols = {1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13}

            for col in range(1, num_cols + 1):
                cell = style_data_cell(ws, row, col, center=col in center_cols)
                if col in formulas:
                    cell.value = formulas[col]
                if es_trans and col == 12:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            if es_trans:
                ws.cell(row=row, column=9).number_format = "General"
            else:
                for col in (6, 7, 8, 9):
                    ws.cell(row=row, column=col).number_format = "0.0"

            data_rows_dv.append(row)
            if not is_comp:
                area_rows_dv.append(row)

            if a == filas_por_est - 1:  # cierre de cada estudiante
                for col in range(1, num_cols + 1):
                    ws.cell(row=row, column=col).border = sep_est

            row += 1

    last_row = row - 1
    lastcol = get_column_letter(num_cols)
    # Colorea suavemente las filas de estudiantes activos (dinámico con B12/B13).
    ws.conditional_formatting.add(
        f"A{first_data}:{lastcol}{last_row}",
        FormulaRule(formula=[f'$M{first_data}="SI"'],
                    fill=PatternFill("solid", fgColor=GREEN_LIGHT)),
    )

    if es_trans:
        widths_trans = {
            "A": 36, "B": 14, "C": 18, "D": 24, "E": 32,
            "I": 26, "K": 12, "L": 52,
        }
        for col, w in widths_trans.items():
            ws.column_dimensions[col].width = w
    else:
        widths = [36, 14, 20, 22, 32, 8, 8, 8, 10, 12, 12, 24, 8]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    if es_trans:
        dv_aprec = DataValidation(
            type="list", formula1=f'"{DESEMPENOS_TRANSICION_OPCIONES}"', allow_blank=True
        )
        ws.add_data_validation(dv_aprec)
        for r in area_rows_dv:
            dv_aprec.add(f"{NOTAS_COL_PROMEDIO}{r}")
        for col in ("F", "G", "H", "J"):
            ws.column_dimensions[col].hidden = True
    else:
        comp_rows = [r for r in data_rows_dv if r not in area_rows_dv]
        dv_nota = DataValidation(type="decimal", operator="between", formula1=1, formula2=5, allow_blank=True)
        ws.add_data_validation(dv_nota)
        for r in area_rows_dv:
            for col in ("F", "G", "H"):
                dv_nota.add(f"{col}{r}")
        # COMPORTAMIENTO: la nota va directa en Promedio (I).
        dv_prom = DataValidation(type="decimal", operator="between", formula1=1, formula2=5, allow_blank=True)
        ws.add_data_validation(dv_prom)
        for r in comp_rows:
            dv_prom.add(f"{NOTAS_COL_PROMEDIO}{r}")

    # Protección: solo se pueden editar las celdas de captura de notas.
    if es_trans:
        # Transición: Desempeño (I), Inasistencias (K) y Concepto (L).
        editables = [f"{col}{r}" for r in area_rows_dv for col in ("I", "K", "L")]
    else:
        # Primaria: Hetero/Auto/Coe (F,G,H), Inasistencias (K) y Observaciones (L) en áreas;
        # en COMPORTAMIENTO la nota se escribe en Promedio (I), más Inasistencias/Observaciones.
        editables = [f"{col}{r}" for r in area_rows_dv for col in ("F", "G", "H", "K", "L")]
        editables += [f"{col}{r}" for r in comp_rows for col in ("I", "K", "L")]
    _proteger_hoja(ws, unlocked_cells=editables)


BOLETIN_LOGO_PX = 92  # mismo tamaño en ambos lados; caben en A3/K3 sin desbordar al imprimir
BOLETIN_LOGO_IZQ = "A3"
BOLETIN_LOGO_DER = "K3"


def _optimizar_logo_para_boletin(origen: Path, destino: Path, px: int = BOLETIN_LOGO_PX):
    """Reduce el PNG embebido (el original del colegio pesa ~1,4 MB)."""
    try:
        from PIL import Image as PILImage
        img = PILImage.open(origen).convert("RGBA")
        img.thumbnail((px, px), PILImage.Resampling.LANCZOS)
        img.save(destino, format="PNG", optimize=True)
        return
    except Exception:
        pass
    if origen.resolve() != destino.resolve():
        shutil.copy2(origen, destino)


def preparar_logos():
    """Copia y optimiza logos a assets/ para embeberlos sin inflar el Excel."""
    ASSETS_DIR.mkdir(exist_ok=True)
    rutas = {}
    for orig, nombre in (
        (LOGO_COLEGIO_ORIG, "logo_colegio.png"),
        (LOGO_ALBANIA_ORIG, "logo_albania.png"),
    ):
        destino = ASSETS_DIR / nombre
        fuente = orig if orig.exists() else (destino if destino.exists() else orig)
        if fuente.exists():
            _optimizar_logo_para_boletin(fuente, destino)
            rutas[nombre] = destino
        else:
            rutas[nombre] = fuente
    return rutas["logo_colegio.png"], rutas["logo_albania.png"]


def agregar_logos_boletin(ws, logo_colegio: Path, logo_albania: Path, row_off=0):
    """Logos iguales, más grandes, anclados como el boletín corregido (A3 / K3)."""
    for ruta, celda in ((logo_colegio, BOLETIN_LOGO_IZQ), (logo_albania, BOLETIN_LOGO_DER)):
        if not ruta.exists():
            continue
        col = celda[0]
        row = int(celda[1:]) + row_off
        img = Image(str(ruta))
        img.width = BOLETIN_LOGO_PX
        img.height = BOLETIN_LOGO_PX
        ws.add_image(img, f"{col}{row}")


def _boletin_sin_borde(ws, r1, c1, r2, c2):
    vacio = Border()
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = vacio


def _boletin_sumifs(nota_col, cod_cell, area_cell, periodo_ref, cfg):
    notas = cfg["notas"]
    return (
        f"=IF(OR({area_cell}=\"\",{cod_cell}=\"\"),\"\","
        f"IFERROR(SUMIFS({notas}!${nota_col}:${nota_col},"
        f"{notas}!${NOTAS_COL_DOC}:${NOTAS_COL_DOC},{cod_cell},"
        f"{notas}!${NOTAS_COL_AREA}:${NOTAS_COL_AREA},{area_cell},"
        f"{notas}!${NOTAS_COL_PERIODO}:${NOTAS_COL_PERIODO},{periodo_ref}),\"\"))"
    )


def _boletin_periodo_numero(ref):
    """Normaliza Periodo Actual (número o texto) a 1-4 para elegir columna del boletín."""
    return (
        f"IF(ISNUMBER({ref}),{ref},"
        f"IF(ISNUMBER(SEARCH(\"PRIM\",UPPER(TEXT({ref},\"@\")))),1,"
        f"IF(ISNUMBER(SEARCH(\"SEGUN\",UPPER(TEXT({ref},\"@\")))),2,"
        f"IF(ISNUMBER(SEARCH(\"TERC\",UPPER(TEXT({ref},\"@\")))),3,"
        f"IF(ISNUMBER(SEARCH(\"CUART\",UPPER(TEXT({ref},\"@\")))),4,\"\")))))"
    )


def _boletin_es_columna_periodo(n, cfg):
    """Verdadero si la columna n (1-4) corresponde al Periodo Actual seleccionado."""
    p = cfg["periodo"]
    pn = cfg[f"periodo{n}"]
    np = _boletin_periodo_numero(p)
    return (
        f"OR("
        f"AND({np}<>\"\",{np}={n}),"
        f"UPPER(TRIM(TEXT({p},\"@\")))=UPPER(TRIM(TEXT({pn},\"@\"))),"
        f"AND(ISNUMBER({p}),ISNUMBER({pn}),{p}={pn})"
        f")"
    )


def _boletin_val_periodo(n, nota_col, cod_cell, area_cell, cfg):
    """Periodo actual desde Registro Notas; los demás quedan vacíos (se pueden digitar a mano)."""
    cond = _boletin_es_columna_periodo(n, cfg)
    inner = _boletin_sumifs(nota_col, cod_cell, area_cell, cfg["periodo"], cfg).lstrip("=")
    return f"=IF({cond},{inner},\"\")"


def _boletin_desempeño(val_ref, cfg):
    """Concepto cualitativo según Val."""
    if cfg["es_transicion"]:
        return f'=IF({val_ref}="","",{_formula_concepto_transicion(val_ref)})'
    return (
        f'=IF({val_ref}="","",'
        f'IF({val_ref}<3,"BAJO",IF({val_ref}<4,"BASICO",'
        f'IF({val_ref}<4.6,"ALTO","SUPERIOR"))))'
    )


def _boletin_final_val_celdas(*val_refs):
    """Promedio final solo cuando las 4 celdas Val. tienen nota (auto o manual)."""
    p1, p2, p3, p4 = val_refs
    return (
        f"=IF(COUNT({p1},{p2},{p3},{p4})<4,\"\","
        f"IFERROR(ROUND(AVERAGE({p1},{p2},{p3},{p4}),1),\"\"))"
    )


def _boletin_promedio_fila(col_l, first_row, cfg, comp_row=None):
    """Promedio de áreas/dimensiones activas (+ comportamiento solo en primaria)."""
    cant = cfg["cant_asig"]
    last_area = f"INDEX({col_l}:{col_l},{first_row - 1}+({cant}))"
    if cfg["es_transicion"]:
        return (
            f"=IF(COUNT({col_l}{first_row}:{last_area})=0,\"\","
            f"IFERROR(ROUND(AVERAGE({col_l}{first_row}:{last_area}),1),\"\"))"
        )
    return (
        f"=IF(COUNT({col_l}{first_row}:{last_area},{col_l}{comp_row})=0,\"\","
        f"IFERROR(ROUND((SUM({col_l}{first_row}:{last_area})+{col_l}{comp_row})/({cant}+1),1),\"\"))"
    )


def _boletin_titulo_periodo(cfg):
    p = cfg["periodo"]
    return (
        f"=UPPER(IF(ISNUMBER({p}),"
        f"CHOOSE({p},\"PRIMER PERIODO\",\"SEGUNDO PERIODO\",\"TERCER PERIODO\",\"CUARTO PERIODO\"),"
        f"IF({p}=\"\",\"PRIMER PERIODO\",{p})))"
    )


def _boletin_tabla_equivalencia_transicion(ws, r, size_data):
    """Transición: tabla Desempeño | Símbolo | Significado. Devuelve la última fila usada."""
    ws.row_dimensions[r].height = 18
    _boletin_celda_grid(
        ws, r, 1, r, 12,
        "ESCALA DE DESEMPEÑO Y SU EQUIVALENCIA CON LA ESCALA NACIONAL",
        bold=True, size=9, center=True, wrap=True,
    )
    r += 1
    ws.row_dimensions[r].height = 16
    _boletin_celda_grid(ws, r, 1, r, 4, "Desempeño", bold=True, size=9, center=True)
    _boletin_celda_grid(ws, r, 5, r, 6, "Símbolo", bold=True, size=9, center=True)
    _boletin_celda_grid(ws, r, 7, r, 12, "Significado", bold=True, size=9, center=True)
    for palabra, simbolo, codigo, signif, etiqueta, nivel in DESEMPENOS_TRANSICION:
        r += 1
        ws.row_dimensions[r].height = 22
        _boletin_celda_grid(ws, r, 1, r, 4, etiqueta, bold=True, size=8, center=True, wrap=True)
        sc = _boletin_celda_grid(ws, r, 5, r, 6, simbolo, bold=True, size=13, center=True)
        sc.number_format = "@"
        _boletin_celda_grid(ws, r, 7, r, 12, signif, size=8, wrap=True)
    return r


# Filas de materias en el boletín (slots fijos; cant_asig define cuántas se usan).
FILAS_ASIGNATURAS_BOLETIN = NUM_SLOTS_AREAS


def _boletin_nombre_est(doc, cfg):
    est = cfg["est"]
    return (
        f"=IF({doc}=\"\",\"\",IFERROR("
        f"INDEX({est}!$J:$J,MATCH({doc},{est}!$I:$I,0))&\" \"&"
        f"INDEX({est}!$K:$K,MATCH({doc},{est}!$I:$I,0)),"
        f"\"Documento no encontrado\"))"
    )


def _boletin_set(ws, row, col, value=None, *, bold=False, size=9, merge_to=None, center=False, right=False, border=True, fill=None, wrap=False):
    if merge_to:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_to)
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=bold, size=size)
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    elif right:
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=wrap)
    else:
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wrap)
    if border:
        cell.border = BORDER
    if fill:
        cell.fill = fill
    return cell


def _boletin_celda_grid(ws, r1, c1, r2, c2, value=None, *, bold=False, size=10, center=False, right=False, wrap=False):
    """Celda o bloque combinado con borde fino en toda la cuadrícula."""
    if r1 != r2 or c1 != c2:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(row=r1, column=c1, value=value)
    cell.font = Font(bold=bold, size=size)
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    elif right:
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=wrap)
    else:
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wrap)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = BORDER
    return cell


LINEA_FIRMA_CHAR = "─"
# Mismo merge que el nombre (fila 42); guiones centrados (no bordes de columna).
LONGITUD_LINEA_FIRMA = 36


def _boletin_linea_firma(ws, row, c1, c2, *, izquierda=False):
    """Raya de firma con guiones (misma longitud; centrada o alineada a la izquierda)."""
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).border = Border()
    ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    cell = ws.cell(row=row, column=c1, value=LINEA_FIRMA_CHAR * LONGITUD_LINEA_FIRMA)
    cell.font = Font(size=10, color="000000")
    cell.alignment = Alignment(
        horizontal="left" if izquierda else "center",
        vertical="bottom",
    )


def _est_col(doc, col, cfg):
    """Busca un valor en Datos Estudiante por número de documento (col I)."""
    est = cfg["est"]
    return (
        f"IFERROR(IF({doc}=\"\",\"\","
        f"INDEX({est}!${col}:${col},MATCH({doc},{est}!$I:$I,0))),\"\")"
    )


def _est_fila_boletin(n, cfg):
    return FILA_HDR_EST + n


def _doc_ref(n, cfg):
    f = _est_fila_boletin(n, cfg)
    return f"{cfg['est']}!$I${f}"


def _bloque_activo(n, cfg):
    f = _est_fila_boletin(n, cfg)
    return f"AND({n}<={cfg['cant_est']},{cfg['est']}!$S${f}=\"SI\")"


def _boletin_nombre_fila(n, cfg):
    est = cfg["est"]
    f = _est_fila_boletin(n, cfg)
    act = _bloque_activo(n, cfg)
    inner = (
        f"IF(OR({est}!$J${f}<>\"\",{est}!$K${f}<>\"\"),"
        f"{est}!$J${f}&\" \"&{est}!$K${f},{est}!$A${f})"
    )
    return f'=IF(NOT({act}),"",{inner})'


def _est_col_fila(n, col, cfg):
    act = _bloque_activo(n, cfg)
    est = cfg["est"]
    f = _est_fila_boletin(n, cfg)
    return f'IF(NOT({act}),"",{est}!${col}${f})'


def _boletin_total_grupo_fila(n, cfg):
    """Cuenta activos con el mismo Grado (E) y Grupo (F) del estudiante del boletín."""
    act = _bloque_activo(n, cfg)
    est = cfg["est"]
    f = _est_fila_boletin(n, cfg)
    grado = f"{est}!$E${f}"
    grupo = f"{est}!$F${f}"
    cuenta = (
        f"COUNTIFS({est}!$E:$E,{grado},{est}!$F:$F,{grupo},"
        f"{est}!$S:$S,\"SI\")"
    )
    return f'=IF(NOT({act}),"","TOTAL ESTUDIANTES EN EL GRUPO: "&{cuenta})'


def _boletin_config_columnas(ws, cfg):
    if cfg["es_transicion"]:
        # Columnas de símbolo (C,E,G,I,K) anchas: evita ##### al mostrar emojis.
        col_widths = {
            "A": 28.0, "B": 6.5,
            "C": 14.0, "D": 11.0, "E": 14.0, "F": 11.0,
            "G": 14.0, "H": 11.0, "I": 14.0, "J": 11.0,
            "K": 14.0, "L": 14.5, "M": 11.0,
        }
    else:
        col_widths = {
            "A": 28.0, "B": 6.5,
            "C": 6.0, "D": 10.0, "E": 6.0, "F": 10.0,
            "G": 6.0, "H": 10.0, "I": 6.0, "J": 10.0,
            "K": 6.0, "L": 10.5, "M": 11.0,
        }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w


def _configurar_impresion_boletin_multi(ws, block_h, cfg, scale=None):
    """Un boletín por página; cantidad impresa = B12 o B13 en Datos Institución."""
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.pagebreak import Break

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToPage = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    # fitToHeight=1 comprimiría TODOS los boletines en una sola página; cada bloque va en su página.
    ws.page_setup.fitToHeight = 0
    ws.page_setup.scale = scale if scale is not None else (
        BOLETIN_ESCALA_TRANSICION if cfg["es_transicion"] else BOLETIN_ESCALA_IMPRESION
    )
    ws.page_margins = PageMargins(
        left=0.2, right=0.2, top=0.25, bottom=0.25, header=0.08, footer=0.08,
    )
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws._boletin_print_spec = {
        "sheet": ws.title,
        "local_id": ws.parent.sheetnames.index(ws.title),
        "cant": cfg["cant_est"],
        "block_h": block_h,
    }

    ws.row_breaks.brk = []
    for n in range(1, MAX_ESTUDIANTES):
        ws.row_breaks.append(Break(id=n * block_h + 1))


def _parchear_print_areas_boletin(xlsx_path, specs):
    """Excel admite varias Print_Area (una por hoja); openpyxl solo guarda una — se corrige en XML."""
    import io
    import re
    import zipfile

    entries = []
    for sp in specs:
        sq = sp["sheet"].replace("'", "''")
        entries.append(
            f'<definedName name="_xlnm.Print_Area" localSheetId="{sp["local_id"]}">'
            f"'{sq}'!$A$1:INDEX('{sq}'!$L:$L,({sp['cant']})*{sp['block_h']})"
            f"</definedName>"
        )
    bloque_dn = "".join(entries)

    buf = io.BytesIO()
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/workbook.xml":
                    xml = data.decode("utf-8")
                    xml = re.sub(
                        r'<definedName name="_xlnm\.Print_Area"[^>]*>[^<]*</definedName>',
                        "",
                        xml,
                    )
                    xml = re.sub(
                        r'<definedName name="_xlnm\.Print_Area"[^/]*/>',
                        "",
                        xml,
                    )
                    if "</definedNames>" not in xml:
                        raise ValueError("workbook.xml sin </definedNames>")
                    xml = xml.replace("</definedNames>", bloque_dn + "</definedNames>")
                    data = xml.encode("utf-8")
                zout.writestr(item, data)
    xlsx_path.write_bytes(buf.getvalue())


def _style_master(ws, addr, *, fill=None, border=None, font=None, alignment=None, number_format=None):
    cell = ws[addr]
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if font:
        cell.font = font
    if alignment:
        cell.alignment = alignment
    if number_format:
        cell.number_format = number_format
    return cell


def _configurar_impresion_boletin(ws, print_last_row: int):
    """PDF/impresión: ancho completo de la hoja (1 pág. ancho) y alto en 1 pág. si cabe."""
    from openpyxl.worksheet.page import PageMargins

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToPage = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = 100
    ws.page_margins = PageMargins(
        left=0.2, right=0.2, top=0.35, bottom=0.35, header=0.1, footer=0.1,
    )
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws.print_area = f"A1:L{print_last_row}"


def build_boletin(ws, logo_colegio: Path, logo_albania: Path, cfg):
    """Boletín apilado: cuántos imprimir lo define B12/B13 en Datos Institución."""
    ws.title = cfg["boletin"]
    ws.sheet_view.showGridLines = False
    ws._editables = []
    _boletin_config_columnas(ws, cfg)
    if cfg["es_transicion"]:
        ws._sym_lookup = _setup_transicion_simbolos_lookup(ws)
    block_h = BOLETIN_ALTURA_TRANSICION if cfg["es_transicion"] else BOLETIN_ALTURA_PRIMARIA
    for n_est in range(1, MAX_ESTUDIANTES + 1):
        row_off = (n_est - 1) * block_h + 1
        _build_boletin_bloque(ws, cfg, logo_colegio, logo_albania, n_est, row_off)
    _configurar_impresion_boletin_multi(ws, block_h, cfg)
    # Boletín: todo protegido/oculto; solo COMPORTAMIENTO y PUESTO son editables.
    _proteger_hoja(ws, unlocked_cells=ws._editables)


def _build_boletin_bloque(ws, cfg, logo_colegio, logo_albania, n_est, row_off):
    """Un boletín por estudiante (plantilla institucional apilada)."""

    def R(r):
        return row_off + r - 1

    doc = _doc_ref(n_est, cfg)
    fila_ini = cfg["fila_inicio_areas"]
    fila_fin = cfg["fila_fin_areas"]
    cant_asig = cfg["cant_asig"]
    est = cfg["est"]
    titulo_area = "DIMENSIÓN" if cfg["es_transicion"] else "AREA"
    titulos_escala = ESCALA_TRANSICION if cfg["es_transicion"] else ESCALA_PRIMARIA

    LC = BOLETIN_COLS
    val_cols = [3, 5, 7, 9]
    des_cols = [4, 6, 8, 10]
    fin_val, fin_des = 11, 12

    F_DATA = 10
    F_HDR = 11
    F_TIT = 12

    # --- Encabezado (como archivo corregido en Ecxel) ---
    ws.row_dimensions[R(1)].height = 8
    for row in range(R(2), R(8)):
        ws.row_dimensions[row].height = 15
    ws.row_dimensions[R(4)].height = 18

    ws.merge_cells(start_row=R(2), start_column=1, end_row=R(7), end_column=1)
    ws.merge_cells(start_row=R(2), start_column=11, end_row=R(7), end_column=12)
    for row in range(R(2), R(8)):
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)

    agregar_logos_boletin(ws, logo_colegio, logo_albania, row_off=row_off - 1)
    _boletin_sin_borde(ws, R(1), 1, R(7), 1)
    _boletin_sin_borde(ws, R(1), 11, R(7), 12)

    hdr_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row, text, font in (
        (R(2), f"=\"DEPARTAMENTO DEL \"&UPPER({cfg['departamento']})", Font(bold=True, size=11)),
        (R(3), f"=\"MUNICIPIO DE \"&UPPER({cfg['municipio']})", Font(bold=True, size=11)),
        (R(4), f"={cfg['nombre']}", Font(bold=True, size=14)),
        (R(5), "Conformado según Decreto N° 001019 del 04/12/2003", Font(size=9)),
        (R(6), "Reformado según Decreto N° 000372 DEL 29/04/2005", Font(size=9)),
        (R(7), f"=\"DANE \"&{cfg['dane']}&\"     NIT \"&{cfg['nit']}", Font(bold=True, size=10)),
    ):
        c = ws.cell(row=row, column=2, value=text)
        c.font = font
        c.alignment = hdr_center

    ws.row_dimensions[R(8)].height = 26
    _boletin_celda_grid(ws, R(8), 1, R(8), 12, _boletin_titulo_periodo(cfg), bold=True, size=14, center=True)

    # --- Cuadro estudiante ---
    for row in (R(9), R(11), R(12)):
        ws.row_dimensions[row].height = 20 if cfg["es_transicion"] else 18
    ws.row_dimensions[R(10)].height = 30 if cfg["es_transicion"] else 22

    _boletin_celda_grid(ws, R(9), 1, R(9), 2, "ESTUDIANTE", bold=True, size=F_HDR, center=True)
    _boletin_celda_grid(
        ws, R(9), 3, R(9), 7,
        value=_boletin_nombre_fila(n_est, cfg),
        size=F_DATA,
    )
    _boletin_celda_grid(ws, R(9), 8, R(9), 12, '="FECHA: "&TEXT(TODAY(),"DD/MM/YYYY")', bold=True, size=F_DATA)

    _boletin_celda_grid(ws, R(10), 1, R(10), 4, f"=\"GRADO: \"&UPPER({_est_col_fila(n_est, 'E', cfg)})", bold=True, size=F_DATA)
    _boletin_celda_grid(
        ws, R(10), 5, R(10), 8,
        value=(
            f"=\"PERIODO: \"&UPPER(IF(ISNUMBER({cfg['periodo']}),"
            f"CHOOSE({cfg['periodo']},\"PRIMER\",\"SEGUNDO\",\"TERCER\",\"CUARTO\"),{cfg['periodo']}))"
        ),
        bold=True, size=F_DATA,
    )
    _boletin_celda_grid(
        ws, R(10), 9, R(10), 12,
        value=_boletin_total_grupo_fila(n_est, cfg),
        bold=True, size=9, wrap=True,
    )

    _boletin_celda_grid(
        ws, R(11), 1, R(11), 6,
        value=f"=\"SEDE: \"&UPPER(IF({_est_col_fila(n_est, 'C', cfg)}=\"\",{cfg['sede']},{_est_col_fila(n_est, 'C', cfg)}))",
        bold=True, size=F_DATA,
    )
    _boletin_celda_grid(
        ws, R(11), 7, R(11), 12,
        value=f"=\"CONSECUTIVO DANE: \"&UPPER({cfg['consecutivo_dane']})",
        bold=True, size=F_DATA,
    )

    row_val = R(12)
    row_h1 = R(13)
    row_h2 = R(14)
    first_data = R(15)

    _boletin_celda_grid(ws, row_val, 1, row_val, 12, "VALORACION", bold=True, size=F_TIT, center=True)

    _boletin_celda_grid(ws, row_h1, 1, row_h2, 1, titulo_area, bold=True, size=F_HDR, center=True)
    _boletin_celda_grid(ws, row_h1, 2, row_h2, 2, "I.H.S", bold=True, size=F_HDR, center=True)

    for c1, c2, label in (
        (3, 4, "1° PERIODO"), (5, 6, "2° PERIODO"), (7, 8, "3° PERIODO"),
        (9, 10, "4° PERIODO"), (11, 12, "FINAL"),
    ):
        _boletin_celda_grid(ws, row_h1, c1, row_h1, c2, label, bold=True, size=F_HDR, center=True)

    ws.row_dimensions[row_h1].height = 24 if cfg["es_transicion"] else 20
    ws.row_dimensions[row_h2].height = 24 if cfg["es_transicion"] else 20
    lbl_val = "Símb." if cfg["es_transicion"] else "Val."
    lbl_conc = "Desem." if cfg["es_transicion"] else "Conc."
    for c in (3, 5, 7, 9, 11):
        _boletin_celda_grid(ws, row_h2, c, row_h2, c, lbl_val, bold=True, size=F_DATA, center=True)
        _boletin_celda_grid(ws, row_h2, c + 1, row_h2, c + 1, lbl_conc, bold=True, size=F_DATA, center=True)

    filas_notas = cant_asig if cfg["es_transicion"] else FILAS_ASIGNATURAS_BOLETIN
    altura_fila_nota = 25 if cfg["es_transicion"] else 16

    es_trans_bol = cfg["es_transicion"]
    notas_hojas = cfg["notas_hojas"]

    def _fill_nota_row(row, area_formula, area_ref, ihs_formula=None, label=None, dim_idx=None):
        ws.row_dimensions[row].height = altura_fila_nota
        if label:
            c = ws.cell(row=row, column=1, value=label)
        else:
            c = ws.cell(row=row, column=1, value=area_formula)
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c.font = Font(size=F_DATA, bold=bool(label))

        c2 = ws.cell(row=row, column=2, value=ihs_formula if ihs_formula is not None else "")
        c2.border = BORDER
        c2.alignment = CENTER
        c2.font = Font(size=F_DATA)

        # Cada periodo se llena desde SU sección en Registro Notas (ya no importa el "Periodo Actual").
        val_refs = []
        for idx, (v_col, d_col) in enumerate(zip(val_cols, des_cols), start=1):
            v_ref = f"{get_column_letter(v_col)}{row}"
            val_refs.append(v_ref)
            notas_ref = notas_hojas[idx - 1]  # hoja del periodo idx
            rr = _notas_registro_row(cfg, n_est, dim_idx) if dim_idx is not None else None
            if es_trans_bol:
                if rr is not None:
                    word = f'IF({notas_ref}!$M${rr}="SI",{notas_ref}!$I${rr},"")'
                    simbolo = _vlookup_desempeno(word, ws._sym_lookup["sym"], 2)
                    codigo = _vlookup_desempeno(word, ws._sym_lookup["cod"], 3)
                else:
                    simbolo = codigo = '""'
                vc = ws.cell(row=row, column=v_col, value=f'=IF({area_ref}="","",{simbolo})')
                vc.number_format = "@"
                vc.alignment = CENTER
                vc.border = BORDER
                vc.font = Font(size=13)
                dc = ws.cell(row=row, column=d_col, value=f'=IF({area_ref}="","",{codigo})')
                dc.alignment = CENTER
                dc.border = BORDER
                dc.font = Font(size=9, bold=True)
                continue
            if rr is not None:
                valor = f'=IF({area_ref}="","",IF({notas_ref}!$I${rr}="","",{notas_ref}!$I${rr}))'
            else:
                valor = ""  # COMPORTAMIENTO: se digita a mano en el boletín
            vc = ws.cell(row=row, column=v_col, value=valor)
            vc.number_format = "0.0"
            vc.alignment = CENTER
            vc.border = BORDER
            vc.font = Font(size=F_DATA)
            dc = ws.cell(row=row, column=d_col, value=_boletin_desempeño(v_ref, cfg))
            dc.alignment = CONC_WRAP
            dc.border = BORDER
            dc.font = Font(size=9, bold=True)

        fv = f"{get_column_letter(fin_val)}{row}"
        if es_trans_bol:
            # Transición: sin nota final numérica; el resultado es APROBADO siempre.
            ws.merge_cells(start_row=row, start_column=fin_val, end_row=row, end_column=fin_des)
            fv_cell = ws.cell(
                row=row, column=fin_val,
                value=f'=IF({area_ref}="","","APROBADO")',
            )
            fv_cell.alignment = CENTER
            fv_cell.border = BORDER
            fv_cell.font = Font(size=9, bold=True)
            ws.cell(row=row, column=fin_des).border = BORDER
            return

        fv_formula = _boletin_final_val_celdas(*val_refs)
        fd_formula = _boletin_desempeño(fv, cfg)
        fv_cell = ws.cell(row=row, column=fin_val, value=fv_formula)
        fv_cell.number_format = "0.0"
        fv_cell.alignment = CENTER
        fv_cell.border = BORDER
        fv_cell.font = Font(size=F_DATA)
        fd_cell = ws.cell(row=row, column=fin_des, value=fd_formula)
        fd_cell.alignment = CONC_WRAP
        fd_cell.border = BORDER
        fd_cell.font = Font(size=9, bold=True)

    for i in range(filas_notas):
        row = first_data + i
        n = i + 1
        area_formula = (
            f"=IF({n}<={cant_asig},"
            f"INDEX({INST}!$A${fila_ini}:$A${fila_fin},{n}),\"\")"
        )
        ihs_formula = (
            f"=IF({n}<={cant_asig},"
            f"INDEX({INST}!$C${fila_ini}:$C${fila_fin},{n}),\"\")"
        )
        _fill_nota_row(row, area_formula, f"$A${row}", ihs_formula, dim_idx=i)

    last_nota_row = first_data + filas_notas - 1
    comp_row = None
    if cfg["es_transicion"]:
        # Transición: sin PROMEDIO ni PUESTO numérico; cada periodo se llena desde su
        # sección en Registro Notas y el resultado final es APROBADO.
        r = last_nota_row + 2
        r = _boletin_tabla_equivalencia_transicion(ws, r, F_DATA)
    else:
        comp_row = first_data + FILAS_ASIGNATURAS_BOLETIN
        # COMPORTAMIENTO se califica en Registro Notas (fila de comportamiento) y se trae aquí.
        _fill_nota_row(comp_row, None, '"COMPORTAMIENTO"', label="COMPORTAMIENTO", dim_idx=cant_asig)
        last_nota_row = comp_row
        prom_row = comp_row + 1

        ws.row_dimensions[prom_row].height = 16
        _boletin_celda_grid(ws, prom_row, 1, prom_row, 1, "PROMEDIO", bold=True, size=F_DATA)
        ws.cell(row=prom_row, column=2, value="").border = BORDER
        for c in val_cols:
            col_l = get_column_letter(c)
            cell = ws.cell(
                row=prom_row, column=c,
                value=_boletin_promedio_fila(col_l, first_data, cfg, comp_row=comp_row),
            )
            cell.number_format = "0.0"
            cell.alignment = CENTER
            cell.border = BORDER
            cell.font = Font(bold=True, size=F_DATA)
        for c in des_cols:
            prev_v = get_column_letter(c - 1)
            cell = ws.cell(
                row=prom_row, column=c,
                value=_boletin_desempeño(f"{prev_v}{prom_row}", cfg),
            )
            cell.alignment = CONC_WRAP
            cell.border = BORDER
            cell.font = Font(bold=True, size=9)
        fin_col = get_column_letter(fin_val)
        ws.cell(
            row=prom_row, column=fin_val,
            value=_boletin_promedio_fila(fin_col, first_data, cfg, comp_row=comp_row),
        ).number_format = "0.0"
        ws.cell(row=prom_row, column=fin_val).border = BORDER
        ws.cell(row=prom_row, column=fin_val).alignment = CENTER
        fv = f"{get_column_letter(fin_val)}{prom_row}"
        fin_des_cell = ws.cell(
            row=prom_row, column=fin_des,
            value=_boletin_desempeño(fv, cfg),
        )
        fin_des_cell.border = BORDER
        fin_des_cell.alignment = CONC_WRAP
        fin_des_cell.font = Font(bold=True, size=9)

        puesto_row = prom_row + 1
        ws.row_dimensions[puesto_row].height = 15
        _boletin_celda_grid(ws, puesto_row, 1, puesto_row, 1, "PUESTO", bold=True, size=F_DATA)
        for cc in range(2, 13):
            cell = ws.cell(row=puesto_row, column=cc, value="")
            cell.border = BORDER
            cell.alignment = CENTER
            ws._editables.append(f"{get_column_letter(cc)}{puesto_row}")

        r = puesto_row + 2
        ws.row_dimensions[r].height = 18
        _boletin_celda_grid(
            ws, r, 1, r, 12,
            "ESCALA DE VALORACION INSTITUCIONAL Y SU EQUIVALENCIA CON LA ESCALA NACIONAL",
            bold=True, size=9, center=True, wrap=True,
        )
        spans = [(1, 3), (4, 6), (7, 9), (10, 12)]
        titulos = titulos_escala
        rangos = ["De 1.0 A 2.9", "De 3.0 a 3.9", "De 4.0 a 4.5", "De 4.6 a 5.0"]
        r += 1
        ws.row_dimensions[r].height = 20
        for (c1, c2), tit in zip(spans, titulos):
            _boletin_celda_grid(ws, r, c1, r, c2, tit, bold=True, size=F_DATA, center=True, wrap=True)
        r += 1
        ws.row_dimensions[r].height = 15
        for (c1, c2), rng in zip(spans, rangos):
            _boletin_celda_grid(ws, r, c1, r, c2, rng, bold=False, size=F_DATA, center=True)

    r += 2
    if cfg["es_transicion"]:
        obs_top = r + 1
        fila_linea = obs_top + len(OBS_TRANSICION) + 3
        _boletin_seccion_obs_transicion(ws, obs_top, fila_linea, cfg, n_est)
    else:
        filas_obs = cfg["cant_asig"] + 1
        obs_top = R(33)
        fila_linea = obs_top + filas_obs + 4  # título + materias + 3 filas de aire antes de firma
        _boletin_seccion_obs_primaria(ws, obs_top, fila_linea, cfg, n_est)
    fila_nombre = fila_linea + 1
    fila_cargo = fila_nombre + 1

    dir_firma_c2 = 5  # bloque izquierdo A:E (raya y texto centrados entre sí)

    ws.row_dimensions[fila_linea].height = 16
    _boletin_linea_firma(ws, fila_linea, 1, dir_firma_c2)
    _boletin_linea_firma(ws, fila_linea, 8, 12)

    ws.row_dimensions[fila_nombre].height = 14
    ws.row_dimensions[fila_cargo].height = 14

    ws.merge_cells(start_row=fila_nombre, start_column=1, end_row=fila_nombre, end_column=dir_firma_c2)
    ws.merge_cells(start_row=fila_nombre, start_column=8, end_row=fila_nombre, end_column=12)
    _boletin_set(ws, fila_nombre, 1, f"={cfg['rector']}", size=9, center=True, border=False, wrap=True)
    _boletin_set(ws, fila_nombre, 8, f"={cfg['docente_titular']}", size=9, center=True, border=False, wrap=True)

    ws.merge_cells(start_row=fila_cargo, start_column=1, end_row=fila_cargo, end_column=dir_firma_c2)
    ws.merge_cells(start_row=fila_cargo, start_column=8, end_row=fila_cargo, end_column=12)
    _boletin_set(ws, fila_cargo, 1, "DIRECTORA RURAL", bold=True, size=10, center=True, border=False)
    _boletin_set(ws, fila_cargo, 8, "DOCENTE TITULAR", bold=True, size=10, center=True, border=False)

    return fila_cargo - row_off + 1


def _final_prom_materia(cfg, rr):
    """Promedio final de una materia = promedio de los 4 periodos (ignora los vacíos)."""
    refs = ",".join(f"{h}!$I${rr}" for h in cfg["notas_hojas"])
    return f'IFERROR(ROUND(AVERAGE({refs}),1),"")'


def _boletin_final_config_columnas(ws):
    """Columnas del Boletín N° 5 (iguales para primaria y transición para que impriman igual)."""
    widths = {
        "A": 26, "B": 7, "C": 7, "D": 9, "E": 7, "F": 11, "G": 11,
        "H": 9, "I": 7, "J": 9, "K": 7, "L": 11,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def build_boletin_final(ws, logo_colegio, logo_albania, cfg):
    """Boletín N° 5 (informe final consolidado): 1 por estudiante, solo promedio + resultado."""
    ws.title = "Boletín N° 5 Transición" if cfg["es_transicion"] else "Boletín N° 5 Primaria"
    ws.sheet_view.showGridLines = False
    ws._editables = []
    _boletin_final_config_columnas(ws)
    if cfg["es_transicion"]:
        ws._sym_lookup = _setup_transicion_simbolos_lookup(ws)
    # El primer bloque define la altura real (layout determinista); el resto se replica.
    block_h = _build_boletin_final_bloque(ws, cfg, logo_colegio, logo_albania, 1, 1)
    for n_est in range(2, MAX_ESTUDIANTES + 1):
        row_off = (n_est - 1) * block_h + 1
        _build_boletin_final_bloque(ws, cfg, logo_colegio, logo_albania, n_est, row_off)
    _configurar_impresion_boletin_multi(ws, block_h, cfg, scale=BOLETIN_ESCALA_IMPRESION)
    # Solo la caja de OBSERVACIONES es editable (el docente escribe libremente).
    _proteger_hoja(ws, unlocked_cells=ws._editables)


def _build_boletin_final_bloque(ws, cfg, logo_colegio, logo_albania, n_est, row_off):
    """Un informe final por estudiante (encabezado + promedios + resultado + equivalencia + firma).

    Se construye de forma secuencial y devuelve el número de filas usadas (block_h)."""

    def R(r):
        return row_off + r - 1

    es_trans = cfg["es_transicion"]
    fila_ini = cfg["fila_inicio_areas"]
    fila_fin = cfg["fila_fin_areas"]
    cant_asig = cfg["cant_asig"]
    hojas = cfg["notas_hojas"]
    titulos_escala = ESCALA_TRANSICION if es_trans else ESCALA_PRIMARIA
    titulo_area = "DIMENSIÓN" if es_trans else "AREA"
    F_DATA, F_HDR = 10, 11

    # --- Encabezado institucional (más grande para llenar mejor la hoja) ---
    ws.row_dimensions[R(1)].height = 8
    for row in range(R(2), R(8)):
        ws.row_dimensions[row].height = 20
    ws.row_dimensions[R(4)].height = 26
    ws.merge_cells(start_row=R(2), start_column=1, end_row=R(7), end_column=1)
    ws.merge_cells(start_row=R(2), start_column=11, end_row=R(7), end_column=12)
    for row in range(R(2), R(8)):
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
    agregar_logos_boletin(ws, logo_colegio, logo_albania, row_off=row_off - 1)
    _boletin_sin_borde(ws, R(1), 1, R(7), 1)
    _boletin_sin_borde(ws, R(1), 11, R(7), 12)

    hdr_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row, text, font in (
        (R(2), f"=\"DEPARTAMENTO DEL \"&UPPER({cfg['departamento']})", Font(bold=True, size=14)),
        (R(3), f"=\"MUNICIPIO DE \"&UPPER({cfg['municipio']})", Font(bold=True, size=14)),
        (R(4), f"={cfg['nombre']}", Font(bold=True, size=17)),
        (R(5), "Conformado según Decreto N° 001019 del 04/12/2003", Font(size=11)),
        (R(6), "Reformado según Decreto N° 000372 DEL 29/04/2005", Font(size=11)),
        (R(7), f"=\"DANE \"&{cfg['dane']}&\"     NIT \"&{cfg['nit']}", Font(bold=True, size=13)),
    ):
        c = ws.cell(row=row, column=2, value=text)
        c.font = font
        c.alignment = hdr_center

    ws.row_dimensions[R(8)].height = 30
    _boletin_celda_grid(ws, R(8), 1, R(8), 12, "INFORME FINAL - BOLETÍN N° 5", bold=True, size=16, center=True)

    # --- Cuadro estudiante ---
    for row in (R(9), R(10), R(11)):
        ws.row_dimensions[row].height = 22
    _boletin_celda_grid(ws, R(9), 1, R(9), 2, "ESTUDIANTE", bold=True, size=F_HDR, center=True)
    _boletin_celda_grid(ws, R(9), 3, R(9), 7, value=_boletin_nombre_fila(n_est, cfg), size=F_DATA)
    _boletin_celda_grid(ws, R(9), 8, R(9), 12, '="FECHA: "&TEXT(TODAY(),"DD/MM/YYYY")', bold=True, size=F_DATA)
    _boletin_celda_grid(ws, R(10), 1, R(10), 4, f"=\"GRADO: \"&UPPER({_est_col_fila(n_est, 'E', cfg)})", bold=True, size=F_DATA)
    _boletin_celda_grid(ws, R(10), 5, R(10), 8, f"=\"AÑO LECTIVO: \"&{cfg['anio']}", bold=True, size=F_DATA)
    _boletin_celda_grid(ws, R(10), 9, R(10), 12, value=_boletin_total_grupo_fila(n_est, cfg), bold=True, size=9, wrap=True)
    _boletin_celda_grid(
        ws, R(11), 1, R(11), 6,
        f"=\"SEDE: \"&UPPER(IF({_est_col_fila(n_est, 'C', cfg)}=\"\",{cfg['sede']},{_est_col_fila(n_est, 'C', cfg)}))",
        bold=True, size=F_DATA,
    )
    _boletin_celda_grid(
        ws, R(11), 7, R(11), 12,
        f"=\"CONSECUTIVO DANE: \"&UPPER({cfg['consecutivo_dane']})",
        bold=True, size=F_DATA,
    )

    # --- Tabla de valoración final ---
    _boletin_celda_grid(ws, R(12), 1, R(12), 12, "VALORACIÓN FINAL", bold=True, size=12, center=True)
    hdr = R(13)
    ws.row_dimensions[hdr].height = 18
    _boletin_celda_grid(ws, hdr, 1, hdr, 5, titulo_area, bold=True, size=F_HDR, center=True)
    if es_trans:
        _boletin_celda_grid(ws, hdr, 6, hdr, 7, "SÍMBOLO", bold=True, size=F_HDR, center=True)
        _boletin_celda_grid(ws, hdr, 8, hdr, 12, "DESEMPEÑO", bold=True, size=F_HDR, center=True)
    else:
        _boletin_celda_grid(ws, hdr, 6, hdr, 6, "I.H.S", bold=True, size=F_HDR, center=True)
        _boletin_celda_grid(ws, hdr, 7, hdr, 8, "PROMEDIO", bold=True, size=F_HDR, center=True)
        _boletin_celda_grid(ws, hdr, 9, hdr, 12, "DESEMPEÑO", bold=True, size=F_HDR, center=True)

    n_slots = cant_asig if es_trans else FILAS_ASIGNATURAS_BOLETIN
    first = hdr + 1
    for i in range(n_slots):
        r = first + i
        ws.row_dimensions[r].height = 16
        area_ref = f"$A${r}"
        area_expr = f"IF({i + 1}<={cant_asig},INDEX({INST}!$A${fila_ini}:$A${fila_fin},{i + 1}),\"\")"
        _boletin_celda_grid(ws, r, 1, r, 5, value=f"={area_expr}", size=F_DATA)
        rr = _notas_registro_row(cfg, n_est, i)
        if es_trans:
            word_pick = '""'
            for h in hojas:
                word_pick = f'IF(AND({h}!$M${rr}="SI",{h}!$I${rr}<>""),{h}!$I${rr},{word_pick})'
            sym = _vlookup_desempeno(word_pick, ws._sym_lookup["sym"], 2)
            sc = _boletin_celda_grid(ws, r, 6, r, 7, value=f'=IF({area_ref}="","",{sym})', bold=True, size=13, center=True)
            sc.number_format = "@"
            _boletin_celda_grid(ws, r, 8, r, 12, value=f'=IF({area_ref}="","",{word_pick})', size=F_DATA, center=True)
        else:
            ihs_expr = f"IF({i + 1}<={cant_asig},INDEX({INST}!$C${fila_ini}:$C${fila_fin},{i + 1}),\"\")"
            _boletin_celda_grid(ws, r, 6, r, 6, value=f"={ihs_expr}", size=F_DATA, center=True)
            prom_expr = _final_prom_materia(cfg, rr)
            pc = _boletin_celda_grid(ws, r, 7, r, 8, value=f'=IF({area_ref}="","",{prom_expr})', size=F_DATA, center=True)
            pc.number_format = "0.0"
            _boletin_celda_grid(ws, r, 9, r, 12, value=_boletin_desempeño(f"$G${r}", cfg), size=9, center=True)

    r = first + n_slots - 1
    if not es_trans:
        # COMPORTAMIENTO
        r += 1
        comp_row = r
        ws.row_dimensions[r].height = 16
        _boletin_celda_grid(ws, r, 1, r, 5, "COMPORTAMIENTO", bold=True, size=F_DATA)
        _boletin_celda_grid(ws, r, 6, r, 6, "", size=F_DATA, center=True)
        rr = _notas_registro_row(cfg, n_est, cant_asig)
        pc = _boletin_celda_grid(ws, r, 7, r, 8, value=f"={_final_prom_materia(cfg, rr)}", size=F_DATA, center=True)
        pc.number_format = "0.0"
        _boletin_celda_grid(ws, r, 9, r, 12, value=_boletin_desempeño(f"$G${r}", cfg), size=9, center=True)
        # PROMEDIO GENERAL
        r += 1
        prom_gen_row = r
        ws.row_dimensions[r].height = 16
        _boletin_celda_grid(ws, r, 1, r, 6, "PROMEDIO GENERAL", bold=True, size=F_HDR, center=True)
        gen = f"IFERROR(ROUND(AVERAGE($G${first}:$G${comp_row}),1),\"\")"
        gc = _boletin_celda_grid(ws, r, 7, r, 8, value=f"={gen}", bold=True, size=F_HDR, center=True)
        gc.number_format = "0.0"
        _boletin_celda_grid(ws, r, 9, r, 12, value=_boletin_desempeño(f"$G${r}", cfg), bold=True, size=9, center=True)
        # RESULTADO: reprueba si CUALQUIER área quedó por debajo de 3.0 (aunque las demás pasen).
        r += 1
        ws.row_dimensions[r].height = 18
        _boletin_celda_grid(ws, r, 1, r, 6, "RESULTADO FINAL", bold=True, size=F_HDR, center=True)
        last_area_row = first + n_slots - 1
        res = (
            f'=IF($G${prom_gen_row}="","",'
            f'IF(COUNTIF($G${first}:$G${last_area_row},"<3")>0,"REPROBADO","APROBADO"))'
        )
        _boletin_celda_grid(ws, r, 7, r, 12, value=res, bold=True, size=12, center=True)
    else:
        # RESULTADO transición: siempre APROBADO
        r += 1
        ws.row_dimensions[r].height = 18
        _boletin_celda_grid(ws, r, 1, r, 6, "RESULTADO FINAL", bold=True, size=F_HDR, center=True)
        _boletin_celda_grid(
            ws, r, 7, r, 12,
            value=f'=IF({_bloque_activo(n_est, cfg)},"APROBADO","")',
            bold=True, size=12, center=True,
        )

    # --- Tabla de equivalencia ---
    r += 2
    if es_trans:
        r = _boletin_tabla_equivalencia_transicion(ws, r, F_DATA)
    else:
        ws.row_dimensions[r].height = 18
        _boletin_celda_grid(
            ws, r, 1, r, 12,
            "ESCALA DE VALORACION INSTITUCIONAL Y SU EQUIVALENCIA CON LA ESCALA NACIONAL",
            bold=True, size=9, center=True, wrap=True,
        )
        spans = [(1, 3), (4, 6), (7, 9), (10, 12)]
        r += 1
        ws.row_dimensions[r].height = 20
        for (c1, c2), tit in zip(spans, titulos_escala):
            _boletin_celda_grid(ws, r, c1, r, c2, tit, bold=True, size=F_DATA, center=True, wrap=True)
        r += 1
        ws.row_dimensions[r].height = 15
        for (c1, c2), rng in zip(spans, ["De 1.0 A 2.9", "De 3.0 a 3.9", "De 4.0 a 4.5", "De 4.6 a 5.0"]):
            _boletin_celda_grid(ws, r, c1, r, c2, rng, size=F_DATA, center=True)

    # --- Caja de OBSERVACIONES (editable): altura cómoda y dimensionada para llenar
    #     la hoja sin pasar de 1 página. El nº de filas se calcula según el espacio libre. ---
    r += 1
    ws.row_dimensions[r].height = 16
    _boletin_celda_grid(ws, r, 1, r, 12, "OBSERVACIONES:", bold=True, size=F_HDR)
    obs_r1 = r + 1

    OBS_ROW_H = 18.0
    SIG_PTS = 15 + 16 + 14 + 14  # fila en blanco + raya + nombre + cargo
    usados = 0.0
    for k in range(row_off, obs_r1):
        usados += ws.row_dimensions[k].height or 15
    avail = BOLETIN_FINAL_PTS_PAGINA - usados - SIG_PTS
    n_obs = max(4, int(round(avail / OBS_ROW_H)))
    obs_r2 = obs_r1 + n_obs - 1
    ws.merge_cells(start_row=obs_r1, start_column=1, end_row=obs_r2, end_column=12)
    for rr_ in range(obs_r1, obs_r2 + 1):
        ws.row_dimensions[rr_].height = OBS_ROW_H
        for cc in range(1, 13):
            cell = ws.cell(row=rr_, column=cc)
            cell.border = BORDER
            ws._editables.append(f"{get_column_letter(cc)}{rr_}")
    ws.cell(row=obs_r1, column=1).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # --- Firma única: directora / rector (con fila en blanco para firmar) ---
    fila_blanco = obs_r2 + 1
    fila_linea = fila_blanco + 1
    fila_nombre = fila_linea + 1
    fila_cargo = fila_linea + 2
    ws.row_dimensions[fila_blanco].height = 15
    ws.row_dimensions[fila_linea].height = 16
    _boletin_linea_firma(ws, fila_linea, 4, 9)
    ws.row_dimensions[fila_nombre].height = 14
    ws.row_dimensions[fila_cargo].height = 14
    ws.merge_cells(start_row=fila_nombre, start_column=4, end_row=fila_nombre, end_column=9)
    _boletin_set(ws, fila_nombre, 4, f"={cfg['rector']}", size=9, center=True, border=False, wrap=True)
    ws.merge_cells(start_row=fila_cargo, start_column=4, end_row=fila_cargo, end_column=9)
    _boletin_set(ws, fila_cargo, 4, "DIRECTORA RURAL", bold=True, size=10, center=True, border=False)

    return fila_cargo - row_off + 1


def _leer_cantidades_guardadas():
    """Si el Excel ya existe, conserva B12/B13 que el usuario haya configurado."""
    if not OUTPUT.exists():
        return None, None
    try:
        from openpyxl import load_workbook
        wb = load_workbook(OUTPUT, read_only=True, data_only=True)
        inst = wb["Datos Institución"]
        prim = inst["B12"].value
        trans = inst["B13"].value
        wb.close()
        prim = int(prim) if prim is not None and str(prim).strip() != "" else None
        trans = int(trans) if trans is not None and str(trans).strip() != "" else None
        return prim, trans
    except Exception:
        return None, None


def main():
    parser = argparse.ArgumentParser(description="Genera Excel Centro Educativo La Chorrosa")
    parser.add_argument(
        "--est-primaria",
        type=int,
        default=None,
        help=f"Estudiantes Básica primaria (default: B12 guardado o {DEFAULT_EST_PRIMARIA})",
    )
    parser.add_argument(
        "--est-transicion",
        type=int,
        default=None,
        help=f"Estudiantes transición (default: B13 guardado o {DEFAULT_EST_TRANSICION})",
    )
    args = parser.parse_args()

    guard_prim, guard_trans = _leer_cantidades_guardadas()
    est_prim = args.est_primaria if args.est_primaria is not None else (
        guard_prim if guard_prim is not None else DEFAULT_EST_PRIMARIA
    )
    est_trans = args.est_transicion if args.est_transicion is not None else (
        guard_trans if guard_trans is not None else DEFAULT_EST_TRANSICION
    )

    wb = Workbook()
    build_institucion(wb.active, est_prim=est_prim, est_trans=est_trans)

    cfg_prim = make_cfg("primaria")
    cfg_trans = make_cfg("transicion")

    ws_est_prim = wb.create_sheet("Datos Estudiante Primaria")
    build_estudiantes(wb, ws_est_prim, cfg_prim)

    ws_est_trans = wb.create_sheet("Datos Estudiante Transición")
    build_estudiantes(wb, ws_est_trans, cfg_trans)

    hojas_notas = []  # (nombre) de cada hoja de periodo para ocultar columna Activo luego
    for p in (1, 2, 3, 4):
        ws_np = wb.create_sheet(f"Registro Notas Primaria P{p}")
        build_notas(wb, ws_np, cfg_prim, p)
        hojas_notas.append(ws_np.title)
    for p in (1, 2, 3, 4):
        ws_nt = wb.create_sheet(f"Registro Notas Transición P{p}")
        build_notas(wb, ws_nt, cfg_trans, p)
        hojas_notas.append(ws_nt.title)

    logo_colegio, logo_albania = preparar_logos()

    ws_bol_prim = wb.create_sheet("Boletín Primaria")
    build_boletin(ws_bol_prim, logo_colegio, logo_albania, cfg_prim)

    ws_bol_trans = wb.create_sheet("Boletín Transición")
    build_boletin(ws_bol_trans, logo_colegio, logo_albania, cfg_trans)

    ws_final_prim = wb.create_sheet("Boletín N° 5 Primaria")
    build_boletin_final(ws_final_prim, logo_colegio, logo_albania, cfg_prim)

    ws_final_trans = wb.create_sheet("Boletín N° 5 Transición")
    build_boletin_final(ws_final_trans, logo_colegio, logo_albania, cfg_trans)

    for sheet_name in (
        "Datos Estudiante Primaria",
        "Datos Estudiante Transición",
    ):
        wb[sheet_name].column_dimensions["S"].hidden = True
    for sheet_name in hojas_notas:
        wb[sheet_name].column_dimensions[NOTAS_COL_ACTIVO].hidden = True

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT)
    print_specs = [
        ws_bol_prim._boletin_print_spec,
        ws_bol_trans._boletin_print_spec,
        ws_final_prim._boletin_print_spec,
        ws_final_trans._boletin_print_spec,
    ]
    _parchear_print_areas_boletin(OUTPUT, print_specs)
    print(f"Archivo creado: {OUTPUT}")
    print(f"Estudiantes primaria (B12): {est_prim}")
    print(f"Estudiantes transición (B13): {est_trans}")
    print("Boletines: cambie B12/B13 en Datos Institución e imprima (1 boletín por estudiante).")


if __name__ == "__main__":
    main()
