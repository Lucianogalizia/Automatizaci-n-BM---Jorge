# validator.py
import re
from collections import defaultdict
from openpyxl import load_workbook

# ===== Reglas (podés seguir ajustándolas/completándolas) =====
reglas = {
    "E13": [
        "BM-Cambio de bomba insertable",
        "BM-Cambio de bomba TH",
        "BM-Pesca y enganche",
        "BM-Instalar/Bajar bomba",
        "BES-Cambio SEA BES x BM",
        "BM-Pesca y cambio de bomba",
        "BM-Cambio de bomba sin mov de TBG",
        "BM-Bajar Bayler + Cambio de bomba y TBG",
        "BM-Pesca + cambio de bomba y TBG",
        "Cambio SEA PCP x BM",
        "BM-Parcial de varrillas en pozo + saca desenroscando varillas + saca TBG",
        "BM-Recupero de material",
        "BM-Ajuste de medida",
        "BM-Cambio de bomba insertable + TBG",
        "BM-Cambio de bomba y TBG sin ancla",

    ],

    "E11": [
        "BM-EE-PH Negativa",
        "BM-EE-Bomba o Sarta Aprisionada",
        "BM-EE-Posible Pesca Profunda",
        "BM-EE-Cambio de Vastago",
        "BM-EE-Pesca Alta",
        "BM-EE-Posible Pesca Profunda con PH(-)",
        "BM-EE-Ajuste de Medida",
        "BM-EE-Pesca de Vastago",
        "BM-EE-Sin trabajo de bomba PH positiva",
        "BM-EE-Pesca Alta con PH(+)",

    ],
        
    "E16": [
        "Alta (<24 Hrs)",
        "Media (entre 24-48 Hrs)",
        "Baja (>48 Hrs)",
    ],
    
    # Rangos -> listas de opciones o "número"

    "E18-E21": [
        "Petróleo viscoso", "Arena", "Corrosión", "Aprisionamiento bomba", "Aprisionamiento ancla",
        "Ancla libre", "Parafina", "Rozamiento", "Incrustaciones", "Tapón",
        "Instalación con packer", "Sulfhídrico", "Desplazamiento", "Válvula de retención",
        "Válvula de purga", "Gas", "Casing 7\"", "Rotura de casing", "Casing 6 5/8\"",
        "Sin antecedentes"
    ],
    "E24-E27": [
        "CIA de determinación de punto libre", "CIA de corte químico/explosivo",
        "Circular con HO", "Circular con motobomba",
        "PQ: inhibidor de incrustaciones y secuestrante de sulfhídrico",
        "PQ: secuestrante de sulfhídrico", "PQ:dispersante de parafina",
        "PQ: bactericida", "CIA de tapón", "CIA de packer", "Bayler", "Bowen",
        "Cabeza rotativa", "Prueba de admisión/circulación", "CIA BES BH", "CIA PCP SBL",
        "CIA BES SBL", "Rotar/calibrar casing con fresa", "CIA de pesca",
        "CIA de perfilaje neutrón fino con CCL", "CIA de perfilaje corrosión",
        "Calibrar casing con CIA BES.", "Prueba hidráulica inicial", "Ensayar pozo",
        "Cementar", "Sacar/Bajar tubing desagotando", "BPV",
        "Prueba de hermeticidad inicial, intermedia y final", "Ninguno", "Profundizar"
    ],
    "H33-H52": ["SACA EN DOBLE", "SACA EN SIMPLE", "SACA EN DOBLE CONEXIÓN PAR", "SACA EN DOBLE CONEXIÓN IMPAR", "INTERCALADAS"],
    "H57-H97": ["SACA EN SIMPLE", "SACA EN DOBLE", "SACA EN DOBLE CONEXIÓN PAR", "SACA EN DOBLE CONEXIÓN IMPAR", "INTERCALADAS"],

    # --- Bloque 33-52 (K con lista; L/O/P dependen de K) ---
    "K33-K52": [
        "ANCLA TUBING - DE TENSIÓN", "ANCLA TUBING - DE TORQUE", "BBA PCP- SENSOR", "BBA. ELECT.- AGH", "TUBING - ACERO",
        "BBA. ELECT.- ANODO SACRIF.", "BBA. ELECT.- BASE UNIV.", "BBA. ELECT.- BOLT-ON INTAKE",
        "BBA. ELECT.- BOMBA", "BBA. ELECT.- BOMBA DE COMP.DE GAS", "BBA. ELECT.- CAB.DESCARGA",
        "BBA. ELECT.- CENTRALIZADOR", "BBA. ELECT.- ENTRADA", "BBA. ELECT.- ESPACIADOR",
        "BBA. ELECT.- FILTRO", "BBA. ELECT.- MOTOR", "BBA. ELECT.- NIPLE DE PURGA",
        "BBA. ELECT.- PROTECTOR", "BBA. ELECT.- SELLO", "BBA. ELECT.- SENSOR P.S.I.",
        "BBA. ELECT.- SEP. DE GAS", "BBA. ELECT.- SEP.DE GAS", "BBA. ELECT.- VALV.RETENSION",
        "BBA. PCP - ESTATOR", "BBA. PCP - NIPLE DE PARO", "BBA. PCP - NIPLE PROLONGADOR",
        "BBA. PCP - VALVULA DE PIE", "BBA. TUB.PUMP - CAMISA TH", "DESARENADOR",
        "DISPOSITIVO - VALV.RETENSION", "CUPLA - TAPON", "NIPLE", "PACKER HIDRAULICO",
        "PACKER MECANICO", "RED.- 2,375\" X 2,375\"", "RED.- 2,375\" X 2.875\"",
        "RED.- 2,375\" X 3,500\"", "RED.- 2,875\" X 2,875\"", "RED.- 2,875\" X 3.500\"",
        "RED.- 2.875\" X 2,375\"", "RED.- 3,500\" X 2,375\"", "RED.- 3,500\" X 2,875\"",
        "RED.- 3,500\" X 3,500\"", "RED.- 4,000\" X 3,500\"", "RED.- 5,500\" X 3,500\"",
        "SEPARADOR DE GAS", "SHEAR - OUT", "TAPON", "TUBING - ACERO AL CARBONO",
        "TUBING - ACERO C/COSTURA", "TUBING - ACERO C/REV.EXT.", "TUBING - ACERO C/REV.INT.",
        "TUBING - ACERO C/REV.INT./EXT.", "TUBING - ACERO INOXIDABLE", "VALVULA DE DRENAJE",
        "VALVULA DE SEGURIDAD", "ZAPATO A COPAS - RAC", "ZAPATO A COPAS - RBC",
        "ZAPATO MECANICO - RAM", "ZAPATO MECANICO - RBM"
    ],
    "L33-L52": ["DEL POZO", "INSP.GRAD2", "INSP.GRAD3", "INSP.GRAD4", "NUEVO", "REPARADO"],
    "O33-O52": "número",
    "P33-P52": ["BAJA EN DOBLE", "BAJA EN SIMPLE"],

    # --- Bloque 57-97 (K con lista; L/O/P/Q/R/S dependen de K) ---
    "K57-K97": [
        "BBA. MECANICA - RHAB", "BBA. MECANICA - RHAC", "BBA. MECANICA - RHACBM", "BBA. MECANICA - RHAM",
        "BBA. MECANICA - RHBC", "BBA. MECANICA - RHBM", "BBA. MECANICA - RHDC", "BBA. MECANICA - RHDCyM",
        "BBA. MECANICA - RHT", "BBA. MECANICA - RWAC", "BBA. MECANICA - RWAM", "BBA. MECANICA - RWBC",
        "BBA. MECANICA - RWBM", "BBA. MECANICA - RXAC", "BBA. MECANICA - RXBC", "BBA. MECANICA - RXBM",
        "BBA. PCP - INSERTABLE", "BBA. PCP - ROTOR", "BBA. TUB.PUMP - PISTON \"P21\"",
        "CENTRALIZADOR VARILLAS", "DISPOSITIVO - VALV.RETENSION", "DISPOSITIVO ON-OFF",
        "TROZO V.BBEO - HUECA DS852 PCP1000 6 PIES -RAN.", "TROZO VARILLA BOMBEO - ACERO - 10 PIES",
        "TROZO VARILLA BOMBEO - ACERO - 12 PIES", "TROZO VARILLA BOMBEO - ACERO - 2 PIES",
        "TROZO VARILLA BOMBEO - ACERO - 3 PIES", "TROZO VARILLA BOMBEO - ACERO - 4 PIES",
        "TROZO VARILLA BOMBEO - ACERO - 5 PIES", "TROZO VARILLA BOMBEO - ACERO - 6 PIES",
        "TROZO VARILLA BOMBEO - ACERO - 8 PIES", "TROZO VARILLA BOMBEO - ACERO P/PCP- 2 PIES",
        "TROZO VARILLA BOMBEO - ACERO P/PCP- 4 PIES", "TROZO VARILLA BOMBEO - ACERO P/PCP- 6 PIES",
        "VARILLA BOMBEO - ACERO - 25 PIES", "VARILLA BOMBEO - ACERO P/PCP", "VARILLA BOMBEO - ACERO REV.EPOXI",
        "VARILLA BOMBEO - FRP", "VARILLA BOMBEO - HUECA DS852 PCP1500", "VARILLA BOMBEO C/CENT.- ACERO",
        "VARILLA BOMBEO C/CENT.- ACERO REV.EPOXI", "VARILLA DE PESO", "VASTAGO - CROMADO",
        "VASTAGO - HUECO PCP1000 IF 15 PIES", "VASTAGO - HUECO PCP1000 IF 30 PIES", "VASTAGO - INOXIDABLE",
        "VASTAGO - METALIZADO", "VASTAGO - PCP", "VASTAGO - PULIDO", "VASTAGO - PULIDO TBG PUMP",
        "VASTAGO - SPRAY METAL",
    ],
    "L57-L97": ["DEL POZO", "INSP.GRAD2", "INSP.GRAD3", "INSP.GRAD4", "NUEVO", "REPARADO"],
    "O57-O97": ["78 A°", "96 A°", "D4142", "DS852", "HS", "MMSNR", "UHSNR", "97 A°"],
    "P57-P97": ["SH", "FS"],
    "Q57-Q97": ["EPPS/Centralizadas (T)", "HS", "HSMS", "LSHS", "SM", "T", "UHS"],
    "R57-R97": "número",
    "S57-S97": ["BAJA EN SIMPLE", "BAJA EN DOBLE", "BAJA EN DOBLE CONEXIÓN PAR", "BAJA EN DOBLE CONEXIÓN IMPAR", "BAJA INTERCALADAS"],
}

# ===== Utilitarios =====
def _norm(x):
    return "" if x is None else str(x).strip()

def _norm_ci(x):
    return _norm(x).upper()

def _is_number(x) -> bool:
    try:
        float(str(x).replace(",", "."))
        return True
    except Exception:
        return False

def _expand_range(rango: str):
    """
    'E18-E21' -> ['E18','E19','E20','E21'] (misma columna).
    Si viniera algo con columnas distintas, se devuelve el literal.
    """
    m = re.match(r"^([A-Z]+)(\d+)\-([A-Z]+)(\d+)$", rango.strip())
    if not m:
        return [rango]
    c1, r1, c2, r2 = m.groups()
    if c1 != c2:
        # No expandimos rangos con columnas diferentes
        return [rango]
    r1, r2 = int(r1), int(r2)
    if r2 < r1:
        r1, r2 = r2, r1
    return [f"{c1}{i}" for i in range(r1, r2 + 1)]

# ===== Dependencias condicionales por K =====
_ROWS_K_BLOCK1 = range(33, 53)  # 33..52
_ROWS_K_BLOCK2 = range(57, 98)  # 57..97

_DEPENDS_ON_K_BLOCK1 = {"L", "O", "P"}                 # si K(row) vacío -> no exigir estas
_DEPENDS_ON_K_BLOCK2 = {"L", "O", "P", "Q", "R", "S"}  # idem (incluye O como pediste)

def _parse_celda_addr(celda: str):
    m = re.fullmatch(r"([A-Z]+)(\d+)", celda.strip())
    if not m:
        return (None, None)
    return m.group(1), int(m.group(2))

def _k_vacio(ws, row: int) -> bool:
    return _norm(ws[f"K{row}"].value) == ""

def _es_condicional_por_k(celda: str) -> bool:
    col, row = _parse_celda_addr(celda)
    if col is None:
        return False
    if row in _ROWS_K_BLOCK1 and col in _DEPENDS_ON_K_BLOCK1:
        return True
    if row in _ROWS_K_BLOCK2 and col in _DEPENDS_ON_K_BLOCK2:
        return True
    return False

def _allow_empty_for_k(celda: str) -> bool:
    col, row = _parse_celda_addr(celda)
    if col == "K" and (row in _ROWS_K_BLOCK1 or row in _ROWS_K_BLOCK2):
        return True  # K puede estar vacío (no obligatorio)
    return False

# ===== Dependencias condicionales por D -> H =====
_ROWS_D_BLOCK1 = range(33, 53)  # 33..52
_ROWS_D_BLOCK2 = range(57, 98)  # 57..97

def _d_vacio(ws, row: int) -> bool:
    return _norm(ws[f"D{row}"].value) == ""

def _h_depende_de_d(celda: str) -> bool:
    col, row = _parse_celda_addr(celda)
    if col is None:
        return False
    return (col == "H") and (row in _ROWS_D_BLOCK1 or row in _ROWS_D_BLOCK2)

# ===== Formateo de errores: Caso 2 (Mixtos y disjuntos) =====
def _parse_line_error(linea: str):
    """
    'H33: mensaje...' -> ('H', 33, 'mensaje...')
    Si no matchea el patrón <COL><ROW>: <motivo>, devuelve (None, None, linea_limpia)
    """
    if not isinstance(linea, str):
        return (None, None, str(linea))
    linea = linea.strip()
    m = re.match(r"^([A-Z]+)(\d+)\s*:\s*(.+)$", linea)
    if not m:
        # Mensaje global o no estándar (p.ej. 'ARCHIVO: ...')
        return (None, None, linea)
    col, row, motivo = m.groups()
    return (col, int(row), motivo.strip())

def _rangos_consecutivos(numeros):
    """
    Dada una lista de enteros, retorna lista de (start, end) para tramos consecutivos.
    """
    if not numeros:
        return []
    nums = sorted(set(int(n) for n in numeros))
    start = prev = nums[0]
    rangos = []
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            rangos.append((start, prev))
            start = prev = n
    rangos.append((start, prev))
    return rangos

def agrupar_errores_por_rango(errores, min_largo_rango: int = 2):
    """
    Agrupa errores consecutivos por (columna, motivo) en rangos 'H32 a H36'.
    - Sólo agrupa si el tramo tiene al menos 'min_largo_rango' elementos (default=2).
    - Los mensajes que no son de celda (p.ej., 'ARCHIVO: ...') se dejan tal cual al final.
    """
    buckets = defaultdict(list)  # (col, motivo) -> [rows]
    otros = []  # mensajes no estándar

    for line in errores:
        col, row, motivo = _parse_line_error(line)
        if col is None or row is None:
            # Mensaje global o no-celda
            otros.append(motivo) if (col is None and row is None) else otros.append(line)
            continue
        buckets[(col, motivo)].append(row)

    final_msgs = []
    for (col, motivo), filas in buckets.items():
        for a, b in _rangos_consecutivos(filas):
            if (b - a + 1) >= min_largo_rango:
                final_msgs.append(f"{col}{a} a {col}{b}: {motivo}")
            else:
                for r in range(a, b + 1):
                    final_msgs.append(f"{col}{r}: {motivo}")

    # Ordenar por columna y fila inicial; 'otros' al final en orden de aparición
    def _orden_key(msg: str):
        m = re.match(r"^([A-Z]+)(\d+)\b", msg)
        if not m:
            return ("ZZZ", 10**9)
        c, r = m.groups()
        return (c, int(r))

    final_msgs.sort(key=_orden_key)
    final_msgs.extend(otros)
    return final_msgs

# ===== Núcleo de validación =====
def _validar_celda(ws, celda: str, regla, errores: list, allow_empty: bool = False, skip_por_k: bool = False):
    """
    - allow_empty: si True, NO exige valor (p.ej., columna K puede quedar vacía).
    - skip_por_k: si True, se omite toda validación (usado para dependencias condicionales).
    """
    if skip_por_k:
        return

    val = ws[celda].value
    val_str = _norm(val)

    # Permitir vacío explícitamente (ej.: Kxx)
    if allow_empty and val_str == "":
        return

    # Reglas numéricas
    if isinstance(regla, str) and _norm_ci(regla) == "NÚMERO":
        if val_str == "":
            errores.append(f"{celda}: debe estar completo (número)")
        elif not _is_number(val_str):
            errores.append(f"{celda}: '{val_str}' no es numérico")
        return

    # Reglas por lista de opciones
    if isinstance(regla, (list, tuple, set)):
        if val_str == "":
            errores.append(f"{celda}: debe estar completo")
        else:
            opciones_norm = [_norm_ci(x) for x in regla]
            if _norm_ci(val_str) not in opciones_norm:
                errores.append(f"{celda}: valor inválido '{val_str}'. Debe ser uno de: {list(regla)}")
        return

    # Sin regla conocida -> no marcamos error (opcional: advertencia)
    # errores.append(f"{celda}: sin regla de validación definida")

def validar_excel_contra_reglas(path_excel, sender, subject, nombre_archivo):
    """
    Lee el Excel y devuelve:
        {"valido": True/False, "errores": [listado]}
    NO envía correos aquí (eso lo hace el worker con core.enviar_correo).
    """
    errores = []

    try:
        wb = load_workbook(path_excel, data_only=True)
        ws = wb.active

        # 1) Requeridos simples
        requeridos = ["E3", "E5", "E7", "E9"]
        for c in requeridos:
            if _norm(ws[c].value) == "":
                errores.append(f"{c}: debe estar completo")

        # 2) Reglas unitarias / rangos (con H <- D y dependencias por K)
 
        for clave, regla in reglas.items():
            celdas = _expand_range(clave) if "-" in clave else [clave]
            for celda in celdas:
                col, row = _parse_celda_addr(celda)
        
                # Permitir vacío para E18-E21 y E24-E27
                allow_empty = False
                if celda.startswith(("E18", "E19", "E20", "E21", "E24", "E25", "E26", "E27")):
                    allow_empty = True
        
                if col is None:
                    _validar_celda(ws, celda, regla, errores, allow_empty=allow_empty)
                    continue
        
                # --- Dependencia H <- D ---
                if _h_depende_de_d(celda):
                    if _d_vacio(ws, row):
                        _validar_celda(ws, celda, regla, errores, skip_por_k=True)
                    else:
                        _validar_celda(ws, celda, regla, errores)
                    continue
        
                # --- Dependencias por K ---
                if _es_condicional_por_k(celda):
                    if _k_vacio(ws, row):
                        _validar_celda(ws, celda, regla, errores, skip_por_k=True)
                    else:
                        _validar_celda(ws, celda, regla, errores)
                    continue
        
                # --- Columna K puede quedar vacía ---
                if not allow_empty:
                    allow_empty = _allow_empty_for_k(celda)
        
                _validar_celda(ws, celda, regla, errores, allow_empty=allow_empty)

    except Exception as e:
        errores.append(f"ARCHIVO: Error al leer el archivo Excel: {e}")

    # 3) Consolidación Caso 2 (Mixtos y disjuntos): agrupa consecutivos
    errores_agrupados = agrupar_errores_por_rango(errores, min_largo_rango=2)
    return {"valido": len(errores_agrupados) == 0, "errores": errores_agrupados}