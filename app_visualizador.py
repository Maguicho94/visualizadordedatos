# =====================================================================
# VISUALIZADOR DE DATOS – DIAGNÓSTICO DE DIRECTORES (versión web, Streamlit)
# Lee un libro de Excel (archivo subido o ejemplo local)
# y muestra cada hoja en una página web.
#
# Para abrirla:   streamlit run app_visualizador.py
# La página se adapta a computadora, tableta y celular (estilos en B.1).
# =====================================================================

# =====================================================================
# PARTE 0 · CONFIGURACIÓN
# =====================================================================
import os, re, io, json, html, base64, hmac, hashlib, threading, time, unicodedata, datetime as dt
import openpyxl
import pandas as pd
import requests
import streamlit as st
from openpyxl.utils import get_column_letter, range_boundaries
from PIL import Image, ImageDraw, ImageFont     # Pillow (viene con Streamlit): informe PNG / PDF
from cryptography.fernet import Fernet, InvalidToken   # descifrar el consolidado (ver A.6b)

CARPETA = os.path.dirname(os.path.abspath(__file__))
ARCHIVO_EJEMPLO = os.path.join(CARPETA, "12345-CENTRO ESCOLAR CIPOTES- INDICADORES.xlsx")

HOJA_DESCRIPCION = "Descripción Completa"       # hoja de indicadores (si no existe, se busca sola; p. ej. «Descripción Rúbrica»)
ETIQUETAS_IGNORAR = {"mes2", "subject", "valores"}  # restos de tablas dinámicas que no aportan
FILAS_BUSQUEDA_ENCABEZADO = 10                  # filas iniciales donde se busca el encabezado
ALTO_TEXTO_METRICA = 150                        # alto (px) de "Métrica disponible" y "Cálculo"

# Seguridad: los Excel leídos (indicadores, autoevaluación, horarios) quedan en la memoria del servidor
# como máximo TTL_CACHE segundos y nunca más de MAX_CACHE archivos de cada tipo; luego se descartan.
TTL_CACHE = 1800                                # 30 minutos
MAX_CACHE = 5

# Datos de interés para autoevaluación, por hoja (nombre exacto de la hoja en Excel).
#   "titulos": rango con los títulos de cada dato ("C2:H2") o celdas sueltas separadas por coma ("F4,I4").
#              Si es una lista de rangos, los títulos se unen con " › " (p. ej. ["C2,E2", "D3,F3"]).
#   "valores": rango o celdas con los valores (misma cantidad que los títulos)
#   "sufijo":  texto que se añade al valor (por ejemplo "%")
#   "formato": "fraccion" si el Excel guarda el porcentaje como fracción (0.708 -> 70.8%)
#   "descripciones": textos complementarios que se muestran bajo el título de cada tarjeta (en orden)
#   Modo TARJETAS: "tarjetas": [{"titulo": "texto", "celda": "D4" o None, "descripcion": "...", "formato": "fraccion"}]
#              títulos escritos a mano; con "celda": None la tarjeta queda «por completar».
#   Modo POR FILAS (en lugar de "titulos"/"valores"): "fila_titulos" y "fila_valores" toman todas las
#   columnas con título, salvo las de "excluir" (títulos exactos) o "excluir_empieza" (títulos que empiezan así).
DATOS_INTERES = {
    "C1.1 % de asistencia por mes":   {"titulos": "C2:H2", "valores": "C3:H3", "sufijo": "%"},
    "C 1.2 Porcentaje de Aciertos":   {"titulos": "S3:T3", "valores": "S4:T4",
                                       "descripciones": ["Resultados (sección x asignatura x mes) con ≥ 80 % de aciertos",
                                                         "Total de resultados (sección x asignatura x mes) con dato"]},
    "C 2.1 % de Efectividad ":        {"titulos": "U3:V3", "valores": "U4:V4",   # el nombre termina en espacio
                                       "descripciones": ["Resultados (sección x asignatura x mes) con ≥ 80% de efectividad",
                                                         "Total de resultados (sección x asignatura x mes) con dato"]},
    "C 2.2 Refuerzo Académico ":      {"titulos": "U5:V5", "valores": "U6:V6",   # el nombre termina en espacio
                                       "descripciones": ["Resultados (sección x asignatura x mes) con ≥80 % de consumo de Refuerzo",
                                                         "Total de resultados (sección x asignatura x mes) con dato."]},
    # Los institutos no llevan remediación: si Indicadores y Consolidado no tienen dato del CE (vacío, guion o el CE no
    # aparece en la hoja), no es inconsistencia (ver SIN_DATO_VALIDO).
    "C 2.3 Remediación":              {"titulos": "U3:V3", "valores": "U4:V4", "sin_dato_valido": True,
                                       "descripciones": ["Resultados (sección x asignatura x mes) con ≥ 80 % de consumo de Remediación",
                                                         "Total de resultados (sección x asignatura x mes) con dato."]},
    "C 2.4 Participación Tutoría Vir": {"titulos": "V5:AA5", "valores": "V6:AA6", "formato": "fraccion"},
    "C 2.5 Teach Final":              {"titulos": "K4,F4", "valores": "K5,F5"},
    "3.1 P7 mayor 45puntos":          {"titulos": "F2:G2", "valores": "F3:G3", "formato": "fraccion"},
    "3.3 Asistencia Progreso":        {"titulos": "S2:T2", "valores": "S3:T3", "formato": "fraccion"},
    "3.5 Mejora Prueba Progreso":     {"titulos": "E1:F1", "valores": "E2:F2", "formato": "fraccion"},
    "C 4.1 Matrícula LXP":            {"titulos": "C1", "valores": "C2"},
    "C 4.3 Asignación académica LXP": {"titulos": ["C2,E2", "D3,F3"], "valores": "D4,F4", "sufijo": "%",
                                       "descripciones": ["% de secciones de Lenguaje con docente asignado",
                                                         "% de secciones de Matemáticas con docente asignado"]},
    "5.2 Observación de aula":        {"fila_titulos": 4, "fila_valores": 5,
                                       "excluir": ["Código CE", "Centro escolar",
                                                   "Mes de la primera observación del Director",
                                                   "Meses evaluados", "Observación"],
                                       "excluir_empieza": ["%"]},
    "5.3 Coaching":                   {"titulos": "C4:D4", "valores": "C5:D5"},
    "C 5.4 Horas pedagogicas agendam": {"titulos": "J1:L1", "valores": "J2:L2"},
    "5.5 Ejecución plan mejoramiento": {"titulos": "E4:F4", "valores": "E5:F5"},
    "C 5.6 Seguimiento a la inasiste": {"tarjetas": [
        {"titulo": "Estudiantes con inasistencia > 50 % con seguimiento documentado", "celda": None},   # dato del Director
        {"titulo": "Total de estudiantes con inasistencia > 50 %", "celda": "D4"}]},
    "6.1 Conectividad":               {"titulos": "F1:G1", "valores": "F2:G2"},
    # C6.2: los cuatro datos los proporciona el Director del CE -> no se comparan con el consolidado (ver DATO_DIRECTOR)
    "C6.2 Equipos operativos":        {"titulos": "C6:F6", "valores": "C7:F7", "dato_director": True},
    "C 6.3 Acceso a la plataforma":   {"titulos": "G1:H1", "valores": "G2:H2", "formato": "fraccion"},
}

# Archivo de AUTOEVALUACIÓN (tercer archivo, p. ej. «iaac2v.xlsx»): hoja «Datos de métricas».
# Para cada indicador, la celda del archivo del CE que corresponde a cada dato de entrada, EN EL MISMO
# ORDEN en que aparecen en la autoevaluación. None = sin equivalente en el archivo del CE.
#   "escala": 100 si el archivo del CE guarda el porcentaje como 82.69 y la autoevaluación como 0.8269.
#   "pct": True si los datos de la autoevaluación son porcentajes guardados como fracción (se muestran con %).
#   "horarios": True -> se compara con el resultado de la comparación de horarios (hoja C4.2).
#   "sin_dato_valido": True -> si Indicadores, Consolidado y autoevaluación no tienen dato (en blanco, guion o el CE no
#             aparece en esa hoja), se toma como concordante. P. ej. C2.3 en los institutos, que no llevan remediación.
#   "dato_director": True -> TODOS los datos los proporciona el Director: no se comparan (cualquier dato es válido).
#   "director": [índices] -> datos sueltos que proporciona el Director (sin equivalente en Indicadores ni Consolidado).
#   "entero": True si la celda de la autoevaluación tiene formato sin decimales y guarda el dato redondeado
#             (p. ej. 8.5 horas quedan como 9): se acepta como concordante el entero más cercano a la referencia.
MAPA_AUTOEVALUACION = {
    "C1.1": {"celdas": ["C3", "D3", "E3", "F3", "G3", "H3"], "escala": 100, "pct": True},
    "C1.2": {"celdas": ["S4", "T4"]},
    "C2.1": {"celdas": ["U4", "V4"]},
    "C2.2": {"celdas": ["U6", "V6"]},
    "C2.3": {"celdas": ["U4", "V4"], "sin_dato_valido": True},   # institutos: sin remediación (ver SIN_DATO_VALIDO)
    "C2.4": {"celdas": ["V6", "W6", "X6", "Y6", "Z6", "AA6"], "pct": True},
    # Medio+Alto final USADO EN EL CÁLCULO (K, no F: F no cuenta a los docentes con el TEACH final hecho en otro CE ni
    # aplica el tope; el % oficial G es K ÷ J) · docentes con TEACH inicial y final usados en el cálculo (J)
    "C2.5": {"celdas": ["K5", "J5"]},
    "C3.1": {"celdas": ["F3", "G3"], "pct": True},     # Matemáticas · Lenguaje
    "C3.3": {"celdas": ["S3", "T3"], "pct": True},
    "C3.5": {"celdas": ["E2", "F2"], "pct": True},
    "C4.1": {"celdas": [None, "C2", None], "director": [0]},   # SIGES (dato del Director) · LXP · ajuste
    "C4.2": {"horarios": True},                        # secciones que coinciden · total de secciones
    "C4.3": {"celdas": ["F4", "D4"], "escala": 100, "pct": True},   # Matemáticas · Lenguaje (orden invertido)
    "C5.2": {"celdas": ["C5", None, "F5", "H5", "J5", "L5", "N5"]},  # TEACH inicial · may (no hay) · jun … oct
    "C5.3": {"celdas": ["D5", "C5"]},                  # con retroalimentación · total (orden invertido)
    "C5.4": {"celdas": ["J2", "K2", "L2"], "entero": True},   # la autoevaluación redondea las horas (8.5 -> 9)
    "C5.5": {"celdas": ["F5", "E5"]},                  # ejecutadas · totales (orden invertido)
    "C5.6": {"celdas": [None, "D4"], "director": [0]}, # con seguimiento (dato del Director) · total
    "C6.1": {"celdas": ["G2", "F2"]},                  # días con internet · días monitoreados
    # Datos que proporciona el Director: cualquier dato escrito es válido (no se compara con Indicadores ni Consolidado)
    "C6.2": {"celdas": ["C7", "E7", "D7", "F7"], "dato_director": True},
    "C6.3": {"celdas": ["G2", "H2"], "pct": True},
}

COLORES = {
    "primario": "#1F4E79", "primario_claro": "#DCE6F2", "texto": "#1E2A38", "texto_suave": "#5B6B7C",
    "nivel1": "#F8CBAD", "nivel2": "#FFE699", "nivel3": "#C6E0B4", "nivel4": "#A9D08E",
}


# =====================================================================
# PARTE A · LECTURA E INTERPRETACIÓN DEL EXCEL
# =====================================================================

# A.1 Utilidades de texto y formato --------------------------------------
def quitar_acentos(texto):
    texto = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in texto if unicodedata.category(c) != "Mn").lower()

def vacio(v):
    return v is None or (isinstance(v, str) and v.strip() == "")

def formatear(v):
    """Convierte un valor de celda en texto legible."""
    if vacio(v):
        return ""
    if isinstance(v, bool):
        return "Sí" if v else "No"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float):
        if v.is_integer():
            return f"{int(v):,}".replace(",", " ")
        txt = f"{v:,.2f}" if abs(v) >= 1 else f"{v:.3f}"
        return txt.rstrip("0").rstrip(".").replace(",", " ")
    if isinstance(v, int):
        return str(v)
    return str(v).strip()

def es_numero(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)

# A.2 Lectura de la cuadrícula de cada hoja ------------------------------
def leer_cuadricula(ws_val, ws_form):
    """Devuelve la matriz original, la matriz con celdas combinadas rellenadas y las fórmulas."""
    n_filas, n_cols = ws_val.max_row, ws_val.max_column
    original = [[ws_val.cell(r, c).value for c in range(1, n_cols + 1)] for r in range(1, n_filas + 1)]
    grid = [fila[:] for fila in original]
    formulas = {}
    for r in range(1, n_filas + 1):
        for c in range(1, n_cols + 1):
            f = ws_form.cell(r, c).value
            if isinstance(f, str) and f.startswith("="):
                formulas[(r, c)] = f
    for rango in ws_val.merged_cells.ranges:          # rellena celdas combinadas
        v = grid[rango.min_row - 1][rango.min_col - 1]
        for r in range(rango.min_row, rango.max_row + 1):
            for c in range(rango.min_col, rango.max_col + 1):
                grid[r - 1][c - 1] = v
    return original, grid, formulas

# A.3 Detección del encabezado, títulos y niveles superiores -------------
def detectar_encabezado(original):
    """Fila (índice 0) con más celdas llenas, mayoritariamente de texto, entre las primeras filas.
    Se usa la matriz SIN rellenar las celdas combinadas; en empate gana la fila más alta."""
    mejor, llenas_mejor = 0, 0
    for i, fila in enumerate(original[:FILAS_BUSQUEDA_ENCABEZADO]):
        llenas = [v for v in fila if not vacio(v)]
        textos = sum(1 for v in llenas if isinstance(v, str) and not v.startswith("="))
        if textos >= 2 and textos >= 0.6 * len(llenas) and len(llenas) > llenas_mejor:
            mejor, llenas_mejor = i, len(llenas)
    return mejor

def es_etiqueta(v):
    """Texto corto que puede ser parte de un encabezado de varios niveles."""
    return (isinstance(v, str) and 0 < len(v.strip()) <= 45
            and quitar_acentos(v.strip()) not in ETIQUETAS_IGNORAR)

def fila_esperada(nombre):
    """Fila (1 = primera) donde DATOS_INTERES espera los datos del CE en esa hoja, o None."""
    conf = DATOS_INTERES.get(nombre) or {}
    if "fila_valores" in conf:
        return conf["fila_valores"]
    if "valores" in conf:
        return min(f for f, _ in celdas_de_rango(conf["valores"]))
    return None

def alinear_fila_ce(nombre, original, grid, formulas):
    """Algunos archivos de Indicadores traen filas vacías antes de la fila del CE (p. ej. CE 11495, hoja C 2.5: el CE
    está en la fila 8 y no en la 5). Las celdas de DATOS_INTERES son fijas, así que se leía la fila vacía y, en el
    consolidado, la fila de OTRO CE. Si la fila esperada está vacía y lo siguiente con datos es una fila con código de
    CE (número de 4 o más cifras), se quitan esas filas vacías para que el CE quede en la fila esperada."""
    r0 = fila_esperada(nombre)
    if not r0 or r0 > len(grid) or any(not vacio(v) for v in grid[r0 - 1]):
        return original, grid, formulas
    r1 = next((r for r in range(r0 + 1, len(grid) + 1) if any(not vacio(v) for v in grid[r - 1])), None)
    if r1 is None or not any(es_numero(v) and float(v).is_integer() and v >= 1000 for v in grid[r1 - 1]):
        return original, grid, formulas
    n = r1 - r0
    original = original[:r0 - 1] + original[r1 - 1:]
    grid = grid[:r0 - 1] + grid[r1 - 1:]
    formulas = {((r - n if r >= r1 else r), c): f for (r, c), f in formulas.items() if not r0 <= r < r1}
    return original, grid, formulas

def construir_hoja(nombre, ws_val, ws_form):
    original, grid, formulas = leer_cuadricula(ws_val, ws_form)
    if not grid:
        return None
    original, grid, formulas = alinear_fila_ce(nombre, original, grid, formulas)
    h = detectar_encabezado(original)
    n_cols = len(grid[0])

    # Niveles superiores del encabezado (filas contiguas arriba con ≥2 etiquetas)
    niveles, notas = [], []
    i = h - 1
    while i >= 0:
        fila = grid[i]
        posiciones = [c for c, v in enumerate(fila) if es_etiqueta(v)]
        nums = sum(1 for v in fila if es_numero(v))
        largos = sum(1 for v in fila if isinstance(v, str) and len(v.strip()) > 45)
        if len(posiciones) >= 2 and nums <= len(posiciones) and largos == 0:
            # cada etiqueta cubre hasta la siguiente, como máximo el paso mínimo entre etiquetas
            paso = min(b - a for a, b in zip(posiciones, posiciones[1:]))
            relleno = [""] * n_cols
            for k, p in enumerate(posiciones):
                fin = min(p + paso, posiciones[k + 1] if k + 1 < len(posiciones) else n_cols)
                for c in range(p, fin):
                    relleno[c] = fila[p].strip()
            niveles.insert(0, relleno)
            i -= 1
        else:
            break
    for fila in grid[:i + 1]:                          # lo de arriba son títulos / notas
        partes = [formatear(v) for v in fila if not vacio(v)
                  and quitar_acentos(str(v).strip()) not in ETIQUETAS_IGNORAR]
        if partes:
            notas.append("   ".join(partes))

    # Nombres de columna combinando niveles + encabezado
    encabezados = []
    for c in range(n_cols):
        trozos = [nv[c] for nv in niveles if nv[c]]
        base = formatear(grid[h][c]) if not vacio(grid[h][c]) else ""
        if base:
            trozos.append(base)
        unicos = []
        for t in trozos:
            if t not in unicos:
                unicos.append(t)
        encabezados.append(" › ".join(unicos))

    # Filas de datos (con su número real en Excel), sin filas vacías finales
    datos = [(r + 1, grid[r]) for r in range(h + 1, len(grid))]
    while datos and all(vacio(v) and (datos[-1][0], c + 1) not in formulas
                        for c, v in enumerate(datos[-1][1])):
        datos.pop()

    # Columnas útiles: con encabezado o con algún dato
    cols = [c for c in range(n_cols)
            if encabezados[c] or any(not vacio(fila[c]) for _, fila in datos)]
    for c in cols:
        if not encabezados[c]:
            encabezados[c] = f"Columna {get_column_letter(c + 1)}"

    return {
        "nombre": nombre, "notas": notas, "fila_encabezado": h + 1,
        "columnas": [{"idx": c, "letra": get_column_letter(c + 1), "nombre": encabezados[c]} for c in cols],
        "filas": [{"excel": r, "valores": [fila[c] for c in cols]} for r, fila in datos],
        "formulas": formulas,
        "dimension": ws_val.dimensions,
        "grid": grid,
    }

# A.4 Indicadores de la hoja de descripción -------------------------------
def codigo_de_hoja(nombre):
    m = re.search(r"(\d)\s*\.\s*(\d)", nombre)
    return f"C{m.group(1)}.{m.group(2)}" if m else None

def leer_indicadores(hoja):
    """Diccionario código -> datos del indicador (si existe la hoja de descripción)."""
    if not hoja:
        return {}
    nombres = [c["nombre"] for c in hoja["columnas"]]
    try:
        i_cod = next(i for i, n in enumerate(nombres) if quitar_acentos(n) == "codigo")
    except StopIteration:
        return {}
    indicadores = {}
    for f in hoja["filas"]:
        cod = f["valores"][i_cod]
        if not vacio(cod):
            indicadores[str(cod).strip()] = dict(zip(nombres, f["valores"]))
    return indicadores

def buscar_hoja_descripcion(hojas):
    """Hoja con la descripción de los indicadores: primero por nombre (HOJA_DESCRIPCION) y si no existe,
    la primera hoja que tenga columnas «Código» y «Métrica» o «Subcategoría» (p. ej. «Descripción Rúbrica»)."""
    if HOJA_DESCRIPCION in hojas:
        return hojas[HOJA_DESCRIPCION]
    candidatas = sorted(hojas.values(), key=lambda h: not quitar_acentos(h["nombre"]).startswith("descripcion"))
    for h in candidatas:
        nombres = [quitar_acentos(c["nombre"]).strip() for c in h["columnas"]]
        if "codigo" in nombres and any("metrica" in n or "subcategoria" in n for n in nombres):
            return h
    return None

COLUMNAS_CODIGO_CE = {"codigo ce", "code", "codigo del centro", "centro_escolar_codigo", "codigo_mined"}
COLUMNAS_NOMBRE_CE = {"nombre ce", "school_name", "centro escolar", "nombre_ce", "nombre", "centro"}

def nombre_centro(hojas, desc):
    """Texto «Centro escolar: código — nombre». Se toma de la hoja de descripción si lo trae;
    si no, del par código/nombre que más se repite en las hojas de datos."""
    if desc:
        for nota in desc["notas"]:
            if quitar_acentos(nota).startswith("centro escolar"):
                return nota
    conteo = {}
    for h in hojas.values():
        nombres = [quitar_acentos(c["nombre"]).strip() for c in h["columnas"]]
        i_cod = next((i for i, n in enumerate(nombres) if n in COLUMNAS_CODIGO_CE), None)
        i_nom = next((i for i, n in enumerate(nombres) if n in COLUMNAS_NOMBRE_CE), None)
        if i_cod is None or i_nom is None:
            continue
        for f in h["filas"][:1]:
            cod, nom = formatear(f["valores"][i_cod]), " ".join(formatear(f["valores"][i_nom]).split())
            if cod and nom:
                conteo[(cod, nom)] = conteo.get((cod, nom), 0) + 1
    if not conteo:
        return ""
    cod, nom = max(conteo, key=conteo.get)
    return f"Centro escolar: {cod} — {nom}"

# A.5 Datos de interés para autoevaluación ---------------------------------
def celdas_de_rango(rango):
    """'C2:H2' o 'F4,I4' -> [(fila, columna), ...] recorriendo por filas."""
    celdas = []
    for parte in rango.replace(" ", "").split(","):
        c1, f1, c2, f2 = range_boundaries(parte)
        celdas += [(f, c) for f in range(f1, f2 + 1) for c in range(c1, c2 + 1)]
    return celdas

def texto_valor(v, formato, sufijo):
    """Valor de una tarjeta en texto (porcentaje si formato == "fraccion", sufijo para números)."""
    if es_numero(v) and formato == "fraccion":
        return formatear(round(v * 100, 2)) + "%"
    t = formatear(v)
    return t + sufijo if t and es_numero(v) else t

def formato_dato(conf, celda):
    """(formato, sufijo) que corresponde a una celda de DATOS_INTERES."""
    for tj in conf.get("tarjetas", []):
        if (tj.get("celda") or "").upper() == celda:
            return tj.get("formato"), tj.get("sufijo", "")
    return conf.get("formato"), conf.get("sufijo", "")

def leer_datos_interes(hoja):
    """Lista de (título, valor en texto, dirección de la celda, descripción) según DATOS_INTERES."""
    conf = DATOS_INTERES.get(hoja["nombre"])
    if not conf:
        return []
    grid, datos = hoja["grid"], []
    def valor(f, c):
        return grid[f - 1][c - 1] if f <= len(grid) and c <= len(grid[0]) else None
    if "tarjetas" in conf:                              # modo tarjetas: títulos escritos a mano
        for tj in conf["tarjetas"]:
            if tj.get("celda"):
                (f, c), = celdas_de_rango(tj["celda"])
                texto = texto_valor(valor(f, c), tj.get("formato"), tj.get("sufijo", ""))
                celda = tj["celda"].upper()
            else:
                texto, celda = "", ""
            datos.append((tj["titulo"], texto or "—", celda, tj.get("descripcion", "")))
        return datos
    if "fila_titulos" in conf:                          # modo por filas, con exclusiones
        ft, fv = conf["fila_titulos"], conf["fila_valores"]
        excluir = {quitar_acentos(x).strip() for x in conf.get("excluir", [])}
        empieza = [quitar_acentos(x) for x in conf.get("excluir_empieza", [])]
        celdas_t, celdas_v = [], []
        for c in range(1, len(grid[0]) + 1):
            t = quitar_acentos(formatear(valor(ft, c))).strip()
            if t and t not in excluir and not any(t.startswith(e) for e in empieza):
                celdas_t.append((ft, c))
                celdas_v.append((fv, c))
        titulos = [celdas_t]
    else:
        rangos_t = conf["titulos"] if isinstance(conf["titulos"], list) else [conf["titulos"]]
        titulos = [celdas_de_rango(r) for r in rangos_t]
        celdas_v = celdas_de_rango(conf["valores"])
    for k, (fv, cv) in enumerate(celdas_v):
        partes = [formatear(valor(*t[k])) for t in titulos if k < len(t)]
        titulo = " › ".join(x for x in partes if x) or "—"
        texto = texto_valor(valor(fv, cv), conf.get("formato"), conf.get("sufijo", ""))
        descripciones = conf.get("descripciones", [])
        descripcion = descripciones[k] if k < len(descripciones) else ""
        datos.append((titulo, texto or "—", f"{get_column_letter(cv)}{fv}", descripcion))
    return datos

# A.6 Carga completa del libro (desde bytes) ------------------------------
@st.cache_data(show_spinner="Leyendo el Excel…", ttl=TTL_CACHE, max_entries=MAX_CACHE)
def cargar_libro(contenido, nombre_archivo):
    wb_val = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True)
    wb_form = openpyxl.load_workbook(io.BytesIO(contenido), data_only=False)
    hojas = {}
    for ws in wb_val.worksheets:
        hoja = construir_hoja(ws.title, ws, wb_form[ws.title])
        if hoja:
            hojas[ws.title] = hoja
    desc = buscar_hoja_descripcion(hojas)
    return {"ruta": nombre_archivo, "hojas": hojas, "centro": nombre_centro(hojas, desc),
            "indicadores": leer_indicadores(desc), "huella": hashlib.sha256(contenido).hexdigest()[:16]}

# A.6b Verificación con el consolidado (todas las escuelas en un solo Excel) ---------
# El archivo de cada CE es el consolidado filtrado: mismas hojas y columnas. En cada hoja se ubica
# la fila del CE (por su código) en ambos archivos y cada celda de interés se busca en el consolidado
# con el mismo desplazamiento respecto de esa fila. El consolidado NO se guarda en el código:
# se toma de Secrets (consolidado_drive o consolidado_ruta) o se sube en la barra lateral.
# Puede estar CIFRADO (archivo «.cifrado» hecho con cifrar_consolidado.py): se descifra en memoria con la
# clave consolidado_clave de Secrets. Así, si el link de Drive se filtra, el archivo no se puede leer.
def es_cifrado(contenido):
    """Los archivos cifrados (Fernet) empiezan con «gAAAAA»; un .xlsx empieza con «PK»."""
    return contenido[:6] == b"gAAAAA"

def clave_consolidado():
    """consolidado_clave de Secrets (también si quedó por error dentro de [auth]), o ""."""
    try:
        valor = st.secrets.get("consolidado_clave", "")
        if not valor and "auth" in st.secrets:
            valor = st.secrets["auth"].get("consolidado_clave", "")
        return re.sub(r"[\s\"']", "", str(valor))
    except Exception:
        return ""

def descifrar(contenido):
    """Bytes del .xlsx: si el archivo está cifrado lo descifra con consolidado_clave; si no, lo deja igual."""
    if not es_cifrado(contenido):
        return contenido
    clave = clave_consolidado()
    if not clave:
        raise ValueError("el archivo está cifrado, pero falta la línea consolidado_clave en los Secrets.")
    try:
        return Fernet(clave.encode("ascii")).decrypt(contenido)
    except InvalidToken:
        raise ValueError("la clave consolidado_clave no corresponde a este archivo cifrado (o el archivo "
                         "está dañado). Revise que la clave de Secrets sea la misma que se usó al cifrarlo.")
    except (ValueError, UnicodeEncodeError):
        raise ValueError("consolidado_clave no tiene el formato correcto: debe ser la clave de 44 caracteres "
                         "que muestra cifrar_consolidado.py.")

@st.cache_data(show_spinner="Leyendo el consolidado…", ttl=3600, max_entries=2)
def leer_consolidado(contenido):
    """{hoja: [filas]} solo de las hojas con datos de interés (los anexos grandes no se leen).
    Acepta el .xlsx o el archivo cifrado; el contenido descifrado solo existe en memoria."""
    wb = openpyxl.load_workbook(io.BytesIO(descifrar(contenido)), data_only=True, read_only=True)
    hojas = {n: [list(f) for f in wb[n].iter_rows(values_only=True)] for n in DATOS_INTERES if n in wb.sheetnames}
    wb.close()
    return hojas

def codigo_ce(libro):
    """Código del CE. Algunos archivos lo escriben con espacio de miles («11 340», también espacio duro o
    fino): se aceptan esos espacios entre dígitos y se quitan, para no leer «340» en lugar de «11340»."""
    m = re.search(r"\d(?:[    ]?\d){2,}", libro.get("centro", ""))
    return re.sub(r"\D", "", m.group(0)) if m else ""

def sin_valor(v):
    """Celda sin dato: vacía o con un guion / «Dato no disponible» (ver TEXTOS_SIN_DATO)."""
    return vacio(v) or es_sin_dato(v)

def es_codigo(v, codigo):
    return not vacio(v) and formatear(v).replace(" ", "").split(".")[0] == codigo

def valores_iguales(a, b):
    if vacio(a) and vacio(b):
        return True
    if es_numero(a) and es_numero(b):
        return abs(a - b) <= 1e-6 * max(1, abs(a), abs(b))
    return quitar_acentos(formatear(a)).strip() == quitar_acentos(formatear(b)).strip()

def ubicar_ce(grid, tabla, codigo):
    """(fila, col) del código del CE en la hoja del archivo y fila del CE en el consolidado (o None)."""
    pos = next(((r, c) for r, f in enumerate(grid) for c, v in enumerate(f) if es_codigo(v, codigo)), None)
    fila_con = None
    if pos and tabla:
        fila_con = next((i for i, f in enumerate(tabla) if pos[1] < len(f) and es_codigo(f[pos[1]], codigo)), None)
    return pos, fila_con

def valor_grid(grid, f, c):
    return grid[f - 1][c - 1] if 1 <= f <= len(grid) and 1 <= c <= len(grid[0]) else None

def valor_tabla(tabla, pos, fila_con, f, c):
    """Valor del consolidado que corresponde a la celda (f, c) del archivo del CE."""
    fr = fila_con + (f - 1 - pos[0])
    return tabla[fr][c - 1] if 0 <= fr < len(tabla) and c - 1 < len(tabla[fr]) else None

def verificar_con_consolidado(libro, consolidado):
    """Compara cada dato de interés del archivo cargado con el consolidado.
    Devuelve {"codigo", "filas": [(hoja, título, celda, valor archivo, valor consolidado, estado)],
    "por_celda": {(hoja, celda): (estado, valor consolidado)}}. estado: ok | dif | no_encontrado | director
    (director = dato que proporciona el Director del CE, p. ej. C6.2: no se compara, cualquier dato es válido)."""
    codigo = codigo_ce(libro)
    filas, por_celda = [], {}
    for nombre, conf in DATOS_INTERES.items():
        hoja = libro["hojas"].get(nombre)
        if not hoja:
            continue
        grid = hoja["grid"]
        tabla = consolidado.get(nombre)
        pos, fila_con = ubicar_ce(grid, tabla, codigo)
        for titulo, texto, celda, _ in leer_datos_interes(hoja):
            if not celda:
                continue                                 # tarjeta «por completar»: no hay celda que comparar
            (f, c), = celdas_de_rango(celda)
            if conf.get("dato_director"):               # dato del Director: se muestra, pero no se compara
                vc = valor_tabla(tabla, pos, fila_con, f, c) if fila_con is not None else None
                estado, texto_con = "director", texto_valor(vc, *formato_dato(conf, celda)) or "—"
            elif conf.get("sin_dato_valido") and sin_valor(valor_grid(grid, f, c) if pos else None) and (
                    fila_con is None or sin_valor(valor_tabla(tabla, pos, fila_con, f, c))):
                estado, texto_con = "ok", "Sin dato"   # p. ej. C2.3 en institutos: no llevan remediación
            elif fila_con is None:
                estado, texto_con = "no_encontrado", ("hoja no encontrada" if not tabla else "CE no encontrado")
            else:
                vi = valor_grid(grid, f, c)
                vc = valor_tabla(tabla, pos, fila_con, f, c)
                # vacio_con: Indicadores tiene el dato y el consolidado no (celda vacía o guion); ver ajustar_falta_consolidado
                estado = ("ok" if valores_iguales(vi, vc) else
                          "vacio_con" if sin_valor(vc) and not sin_valor(vi) else "dif")
                texto_con = texto_valor(vc, *formato_dato(conf, celda)) or "—"
            filas.append((nombre, titulo, celda, texto, texto_con, estado))
            por_celda[(nombre, celda)] = (estado, texto_con)
    return {"codigo": codigo, "filas": filas, "por_celda": por_celda}

def ajustar_falta_consolidado(verif, comparacion):
    """Dato que FALTA en el consolidado (el CE o la hoja no aparece: «no_encontrado»; o la celda está vacía:
    «vacio_con») pero existe en Indicadores y concuerda con lo escrito en la autoevaluación: no es inconsistencia.
    Su estado pasa a «falta_con» (se muestra como correcto, con la nota de que falta en el consolidado).
    Si la autoevaluación no trae ese dato o no concuerda con Indicadores, sigue contando como inconsistencia."""
    if not verif or not comparacion:
        return verif
    auto_ok = {(d["hoja"], celda): ea == "ok" for d in comparacion.values() if d["hoja"]
               for _, _, celda, _, ea, _, _ in d["filas"] if celda}
    filas, por_celda = [], {}
    for h, t, c, va, vc, e in verif["filas"]:
        if e in ("no_encontrado", "vacio_con") and auto_ok.get((h, c)):
            e = "falta_con"
        filas.append((h, t, c, va, vc, e))
        por_celda[(h, c)] = (e, vc)
    return {**verif, "filas": filas, "por_celda": por_celda}

# A.6c Archivo de autoevaluación (formato distinto: «A-B Datos» + «Datos de métricas») ------------
def a_numero(v):
    """'0.8269' -> 0.8269 (este archivo guarda los números como texto). Otros textos se dejan igual."""
    if isinstance(v, str):
        t = v.strip().replace(",", ".")
        if not t:
            return None
        try:
            return float(t)
        except ValueError:
            return v.strip()
    return v

def buscar_hoja_por_nombre(wb, *claves):
    """Primera hoja cuyo nombre (sin acentos ni mayúsculas) contiene todas las claves."""
    for ws in wb.worksheets:
        n = quitar_acentos(ws.title)
        if all(k in n for k in claves):
            return ws
    return None

def celda_junto_a(ws, etiqueta, por_defecto):
    """(fila, columna) de la celda a la derecha de la etiqueta (p. ej. «Nombre del CE» → B5)."""
    for fila in ws.iter_rows():
        for celda in fila:
            if isinstance(celda.value, str) and quitar_acentos(celda.value).strip() == etiqueta:
                return celda.row, celda.column + 1
    c = ws[por_defecto]
    return c.row, c.column

def muestra_ab(ws):
    """Recorte de «A-B Datos» con el nombre y el código del CE (para mostrar cuál está vacío o no coincide).
    Solo filas de esas etiquetas y la de arriba: nombre, código, departamento y distrito; no datos de personas."""
    pos = {"nombre": celda_junto_a(ws, "nombre del ce", "B5"),
           "codigo": celda_junto_a(ws, "codigo de infraestructura", "D5")}
    filas = sorted({f for f, _ in pos.values()})
    rango = range(max(1, filas[0] - 1), filas[-1] + 2)
    ncol = max(4, max(c for _, c in pos.values()))
    return {"hoja": ws.title, "pos": pos, "cols": [get_column_letter(c) for c in range(1, ncol + 1)],
            "filas": [(r, [formatear(ws.cell(r, c).value) for c in range(1, ncol + 1)]) for r in rango]}

def valor_junto_a(ws, etiqueta, por_defecto):
    """Valor a la derecha de la celda cuyo texto es «etiqueta» (p. ej. «Nombre del CE» → B5)."""
    for fila in ws.iter_rows():
        for celda in fila:
            if isinstance(celda.value, str) and quitar_acentos(celda.value).strip() == etiqueta:
                return ws.cell(celda.row, celda.column + 1).value
    return ws[por_defecto].value

@st.cache_data(show_spinner="Leyendo la autoevaluación…", ttl=TTL_CACHE, max_entries=MAX_CACHE)
def leer_autoevaluacion(contenido):
    """{"nombre", "codigo", "indicadores": {"C1.1": {"titulo", "estado", "resultado", "datos": [(etiqueta, valor)]}}}"""
    wb = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True)
    ws_ab = buscar_hoja_por_nombre(wb, "a-b", "datos")
    ws_m = buscar_hoja_por_nombre(wb, "datos de metricas")
    if not ws_ab or not ws_m:
        raise ValueError("No se encontraron las hojas «A-B Datos» y «Datos de métricas». "
                         "¿Es un archivo de autoevaluación?")
    nombre = formatear(valor_junto_a(ws_ab, "nombre del ce", "B5"))
    codigo = formatear(valor_junto_a(ws_ab, "codigo de infraestructura", "D5")).replace(" ", "").split(".")[0]
    indicadores, actual, metricas = {}, None, {}
    for n_fila, (a, b, c, d, *_) in enumerate(ws_m.iter_rows(min_col=1, max_col=5, values_only=True), start=1):
        metricas[n_fila] = [a, b, c, d]                          # columnas A–D (para la muestra visual)
        cod = formatear(a)
        if re.fullmatch(r"C\d\.\d", cod):                      # inicio de bloque: C1.1, C1.2, …
            actual = {"titulo": formatear(b), "estado": formatear(d), "resultado": None, "datos": [],
                      "filas_datos": [], "fila_inicio": n_fila, "fila_fin": n_fila}
            indicadores[cod] = actual
        elif actual is not None and not vacio(b):
            actual["fila_fin"] = n_fila
            if quitar_acentos(formatear(b)).startswith("resultado de la metrica"):
                actual["resultado"] = a_numero(c)
                actual = None                                    # fin del bloque
            else:
                actual["datos"].append((formatear(b), a_numero(c)))
                actual["filas_datos"].append(n_fila)             # el valor está en la columna C de esta fila
    try:                                                         # para el análisis de Supervisión (A.6d)
        perfil = perfil_de_libro(wb)
    except Exception:
        perfil = None
    try:
        ab = muestra_ab(ws_ab)
    except Exception:
        ab = None
    try:                                                         # textos y prioridades pendientes (A.6e)
        textos = textos_autoevaluacion(wb)
    except Exception:
        textos = None
    return {"nombre": nombre, "codigo": codigo, "indicadores": indicadores, "muestra_ab": ab,
            "hoja_metricas": ws_m.title, "metricas": metricas, "perfil": perfil, "textos": textos,
            "huella": hashlib.sha256(contenido).hexdigest()[:16]}

def concordancia_autoevaluacion(libro, auto):
    """(código coincide, nombre coincide). Sin coincidencia de código no se compara nada."""
    codigo_ok = bool(auto["codigo"]) and auto["codigo"] == codigo_ce(libro)
    def limpio(t):
        return " ".join(re.sub(r"[^a-z0-9 ]", " ", quitar_acentos(t)).split())
    nombre_libro = limpio(libro.get("centro", "").split("—")[-1])
    nombre_auto = limpio(auto["nombre"])
    nombre_ok = bool(nombre_auto) and (nombre_auto == nombre_libro or nombre_auto in nombre_libro
                                       or nombre_libro in nombre_auto)
    return codigo_ok, nombre_ok

# El Excel de autoevaluación redondea los porcentajes (p. ej. 56.25 % -> 56.3 %): en los datos de
# porcentaje se acepta como concordante una diferencia de hasta 0.05 puntos porcentuales.
TOLERANCIA_PCT = 0.0005 + 1e-9                         # 0.05 % expresado como fracción (+ margen de coma flotante)

# Textos con los que Indicadores/Consolidado indican que no hay dato: si la autoevaluación dejó la celda en
# blanco, se toma como respuesta concordante (p. ej. hoja 5.5 Ejecución del plan de mejoramiento).
# También un guion solo («—», «–» o «-»), que es como algunas hojas marcan la celda sin dato (p. ej. CE 13663, hoja 5.5).
TEXTOS_SIN_DATO = {"dato no disponible", "—", "–", "-"}

def es_sin_dato(v):
    return isinstance(v, str) and " ".join(quitar_acentos(v).split()) in TEXTOS_SIN_DATO

def estado_autoevaluacion(va, ref, escala, pct=False, entero=False):
    """Compara un dato de la autoevaluación con su referencia (tipo, valor).
    Con pct=True (porcentajes) tolera hasta ±0.05 puntos porcentuales por el redondeo de la autoevaluación.
    Con entero=True acepta un número entero que difiera hasta 0.5 de la referencia (el formato de la celda lo redondeó).
    Estados: ok | dif | sin_dato | falta_auto | ref_vacia | sin_ref | no_cargado | no_encontrado."""
    tipo, vr = ref
    if tipo != "valor":
        return tipo
    vr = a_numero(vr)
    if vacio(va) and vacio(vr):
        return "sin_dato"
    if vacio(va):                                       # celda en blanco = respuesta válida si no hay dato
        return "ok" if es_sin_dato(vr) else "falta_auto"
    if vacio(vr):
        return "ref_vacia"
    if es_numero(va) and es_numero(vr):
        vr = vr / escala
        tolerancia = TOLERANCIA_PCT if pct else 5.1e-5 * max(1, abs(vr))   # conteos: redondeo a 4 decimales
        if entero and float(va).is_integer():
            tolerancia = max(tolerancia, 0.5 + 1e-9)    # 8.5 escrito y guardado como 9 (o como 8)
        return "ok" if abs(va - vr) <= tolerancia else "dif"
    return "ok" if valores_iguales(va, vr) else "dif"

def hoja_de_indicador(libro, cod):
    """Hoja principal de un indicador (p. ej. C1.2 -> «C 1.2 Porcentaje de Aciertos»), sin los anexos."""
    candidatas = [n for n in libro["hojas"] if codigo_de_hoja(n) == cod and "anexo" not in quitar_acentos(n)]
    return next((n for n in candidatas if n in DATOS_INTERES), candidatas[0] if candidatas else None)

def comparar_autoevaluacion(libro, auto, consolidado, horarios):
    """{código: {"hoja", "titulo", "estado_dato", "resultado", "conf", "filas": [(etiqueta, valor auto, celda,
    ref archivo, estado archivo, ref consolidado, estado consolidado)]}}. ref = (tipo, valor)."""
    codigo = codigo_ce(libro)
    resultado = {}
    for cod, conf in MAPA_AUTOEVALUACION.items():
        ind = auto["indicadores"].get(cod)
        if not ind:
            continue
        nombre_hoja = hoja_de_indicador(libro, cod)
        hoja = libro["hojas"].get(nombre_hoja) if nombre_hoja else None
        tabla = consolidado.get(nombre_hoja) if consolidado and nombre_hoja else None
        pos, fila_con = ubicar_ce(hoja["grid"], tabla, codigo) if hoja else (None, None)
        escala, filas = conf.get("escala", 1), []
        for k, (etiqueta, va) in enumerate(ind["datos"]):
            if conf.get("horarios"):
                celda = "horarios"
                ref_a = ("valor", horarios[k]) if horarios and k < len(horarios) else ("sin_ref", None)
                ref_c = ("sin_ref", None)
            else:
                celda = conf["celdas"][k] if k < len(conf["celdas"]) else None
                if not celda or not hoja:
                    ref_a = ref_c = ("sin_ref", None)
                else:
                    (f, c), = celdas_de_rango(celda)
                    ref_a = ("valor", valor_grid(hoja["grid"], f, c))
                    if not consolidado:
                        ref_c = ("no_cargado", None)
                    elif fila_con is None:
                        ref_c = ("no_encontrado", None)
                    else:
                        ref_c = ("valor", valor_tabla(tabla, pos, fila_con, f, c))
            pct, entero = bool(conf.get("pct")), bool(conf.get("entero"))
            if conf.get("dato_director"):               # cualquier dato escrito es válido; solo se pide que no esté vacío
                ea = ec = "falta_auto" if vacio(va) else "director"
            elif (conf.get("sin_dato_valido") and ref_a[0] == "valor" and sin_valor(ref_a[1])
                  and (ref_c[0] in ("no_encontrado", "no_cargado") or (ref_c[0] == "valor" and sin_valor(ref_c[1])))):
                # Indicadores y Consolidado sin dato (institutos: sin remediación). La autoevaluación concuerda si también
                # quedó sin dato (en blanco, guion o 0); si escribió otro número, debe dejarse en blanco.
                ea = "ok" if sin_valor(va) or va == 0 else "dif"
                ec = ea if ref_c[0] != "no_cargado" else "no_cargado"
                if ref_c[0] == "no_encontrado":
                    ref_c = ("valor", None)
            else:
                ea = estado_autoevaluacion(va, ref_a, escala, pct, entero)
                ec = estado_autoevaluacion(va, ref_c, escala, pct, entero)
            filas.append((etiqueta, va, celda, ref_a, ea, ref_c, ec))
        resultado[cod] = {"hoja": nombre_hoja, "titulo": ind["titulo"], "estado_dato": ind["estado"],
                          "resultado": ind["resultado"], "conf": conf, "filas": filas}
    return resultado

# A.6d Perfil de llenado de la autoevaluación (para el «Análisis exhaustivo» de Supervisión) ----------
# El instrumento pide completar SOLO las celdas amarillas (las azules son fórmulas). El perfil anota, hoja por
# hoja, qué campos a completar quedaron llenos y cuántas palabras tiene cada texto. Es pequeño (texto
# JSON) para guardarlo en la pestaña «completitud» de la hoja de registro sin guardar el archivo completo.
CAMPOS_A = ["Nombre del CE", "Código de infraestructura", "Departamento", "Distrito", "Director(a)",
            "Subdirector(a)", "Líder de calidad", "Técnico de Gestión Escolar", "Año lectivo",
            "Periodo de datos (desde – hasta)", "Nº de estudiantes del PME", "Nº de docentes del PME",
            "Nº de secciones del PME", "¿Es la primera autoevaluación del CE?", "Fecha de aplicación",
            "Índice global del año anterior"]
CAMPO_PRIMERA, CAMPO_INDICE_ANTERIOR, CAMPO_SUBDIRECTOR = CAMPOS_A[13], CAMPOS_A[15], CAMPOS_A[5]
CODIGO_SUBCATEGORIA = re.compile(r"C\d\.\d")

def contar_palabras(v):
    """Palabras (letras o números seguidos) de una celda; 0 si está vacía."""
    return 0 if vacio(v) else len(re.findall(r"\w+", str(v)))

def numero_o_texto(v, decimales=4):
    v = a_numero(v)
    return round(v, decimales) if es_numero(v) else ("" if vacio(v) else str(v).strip())

def columnas_por_encabezado(ws, claves, max_fila=12):
    """(fila del encabezado, {clave: columna}) de la primera fila que contiene todas las claves (inicio del texto)."""
    for fila in ws.iter_rows(min_row=1, max_row=max_fila):
        textos = {c.column: quitar_acentos(c.value).strip() for c in fila if isinstance(c.value, str)}
        cols = {k: next((col for col, t in textos.items() if t.startswith(k)), None) for k in claves}
        if all(cols.values()):
            return fila[0].row, cols
    return None, {}

def perfil_a(ws):
    """{campo: 1 lleno / 0 vacío} de «A. Datos generales» y la respuesta a «¿Es la primera autoevaluación?»."""
    etiquetas = {}
    for fila in ws.iter_rows(min_row=1, max_row=15):
        for c in fila:
            if isinstance(c.value, str):
                etiquetas[quitar_acentos(c.value).strip()] = ws.cell(c.row, c.column + 1).value
    perfil = {campo: int(not vacio(etiquetas.get(quitar_acentos(campo)))) for campo in CAMPOS_A}
    perfil["_primera"] = formatear(etiquetas.get(quitar_acentos(CAMPO_PRIMERA)))
    return perfil

def perfil_b(ws):
    """Una lista [nombre, cargo, categorías (1/0), cargo escrito] por cada integrante anotado en «B. Equipo»."""
    inicio = None
    for fila in ws.iter_rows(min_row=1, max_row=ws.max_row):
        a = quitar_acentos(fila[0].value).strip() if isinstance(fila[0].value, str) else ""
        if a.startswith("b. equipo"):
            inicio = fila[0].row
        elif inicio and a == "nombre":
            inicio = fila[0].row + 1                 # primera fila de integrantes
            break
    if not inicio:
        return []
    filas = []
    for r in range(inicio, ws.max_row + 1):
        valores = [ws.cell(r, c).value for c in (1, 2, 3)]
        if any(not vacio(v) for v in valores):
            filas.append([int(not vacio(v)) for v in valores] + [formatear(valores[1])[:40]])
    return filas

def perfil_metricas(ws):
    """{subcategoría: [estado del dato, valores de entrada, llenos]} de «Datos de métricas». Los valores de entrada
    son las filas con texto en la columna B entre el código (C1.1…) y «Resultado de la métrica», que se calcula
    solo. Se ubican por esa estructura y no por el color, porque al pegar datos algunos CE borraron el amarillo."""
    bloques, actual = {}, None
    for a, b, c, d in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=4, values_only=True):
        if CODIGO_SUBCATEGORIA.fullmatch(formatear(a)):
            actual = bloques[formatear(a)] = [formatear(d), 0, 0]
        elif actual is not None and not vacio(b):
            if quitar_acentos(formatear(b)).startswith("resultado de la metrica"):
                actual = None                        # fin del bloque
            else:
                actual[1] += 1
                actual[2] += int(not vacio(c))
    return bloques

def perfil_matriz(ws):
    """{subcategoría: [nivel, resultado, palabras de la evidencia, prioridad]} de «C Matriz»."""
    fila_enc, cols = columnas_por_encabezado(ws, ["codigo", "resultado", "nivel", "evidencia", "prioridad"])
    if not fila_enc:
        return {}
    filas = {}
    for r in range(fila_enc + 1, ws.max_row + 1):
        cod = formatear(ws.cell(r, cols["codigo"]).value)
        if CODIGO_SUBCATEGORIA.fullmatch(cod):
            filas[cod] = [numero_o_texto(ws.cell(r, cols["nivel"]).value),
                          numero_o_texto(ws.cell(r, cols["resultado"]).value),
                          contar_palabras(ws.cell(r, cols["evidencia"]).value),
                          formatear(ws.cell(r, cols["prioridad"]).value)]
    return filas

def perfil_analisis(ws):
    """{subcategoría: [nivel, resultado, prioridad, palabras de la causa, palabras de las acciones]} de la
    tabla F.1 (brechas priorizadas) de «F Análisis». Las filas se llenan solas con los niveles 1 y 2."""
    fila_enc, cols = columnas_por_encabezado(ws, ["codigo", "nivel", "prioridad", "resultado", "causa", "posibles"])
    if not fila_enc:
        return {}
    filas = {}
    for r in range(fila_enc + 1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and re.match(r"\s*F\.\d", a):   # empieza la tabla F.2
            break
        cod = formatear(ws.cell(r, cols["codigo"]).value)
        if CODIGO_SUBCATEGORIA.fullmatch(cod) and cod not in filas:
            filas[cod] = [numero_o_texto(ws.cell(r, cols["nivel"]).value),
                          numero_o_texto(ws.cell(r, cols["resultado"]).value),
                          formatear(ws.cell(r, cols["prioridad"]).value),
                          contar_palabras(ws.cell(r, cols["causa"]).value),
                          contar_palabras(ws.cell(r, cols["posibles"]).value)]
    return filas

def perfil_buenas_practicas(ws):
    """{subcategoría: [nivel, palabras de la práctica, palabras de «cómo se sostiene»]} de la tabla F.2 (buenas
    prácticas para documentar y transferir; se llena sola con el nivel 4). Cada texto ocupa dos columnas
    combinadas (E:F y G:H); se leen ambas por si el CE escribió en la segunda."""
    inicio = next((c.row for c in ws["A"] if isinstance(c.value, str) and re.match(r"\s*F\.2", c.value)), None)
    if not inicio:
        return {}
    fila_enc = cols = None
    for r in range(inicio, min(inicio + 6, ws.max_row) + 1):
        textos = {c.column: quitar_acentos(c.value).strip() for c in ws[r] if isinstance(c.value, str)}
        encontrados = {k: next((col for col, t in textos.items() if t.startswith(k)), None)
                       for k in ("codigo", "nivel", "practica", "como se sostiene")}
        if all(encontrados.values()):
            fila_enc, cols = r, encontrados
            break
    if not fila_enc:
        return {}
    texto = lambda r, col: " ".join(formatear(ws.cell(r, c).value) for c in (col, col + 1))
    filas = {}
    for r in range(fila_enc + 1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and re.match(r"\s*F\.\d", a):   # otra tabla
            break
        cod = formatear(ws.cell(r, cols["codigo"]).value)
        if CODIGO_SUBCATEGORIA.fullmatch(cod) and cod not in filas:
            filas[cod] = [numero_o_texto(ws.cell(r, cols["nivel"]).value),
                          contar_palabras(texto(r, cols["practica"])),
                          contar_palabras(texto(r, cols["como se sostiene"]))]
    return filas

def perfil_de_libro(wb):
    """Perfil de llenado de las hojas A-B Datos, Datos de métricas, C Matriz y F Análisis (tablas F.1 y F.2);
    las que falten quedan vacías."""
    hojas = {"A": buscar_hoja_por_nombre(wb, "a-b", "datos"), "M": buscar_hoja_por_nombre(wb, "datos de metricas"),
             "C": buscar_hoja_por_nombre(wb, "c matriz"), "F": buscar_hoja_por_nombre(wb, "f analisis")}
    ab = hojas["A"]
    return {"A": perfil_a(ab) if ab else {}, "B": perfil_b(ab) if ab else [],
            "M": perfil_metricas(hojas["M"]) if hojas["M"] else {},
            "C": perfil_matriz(hojas["C"]) if hojas["C"] else {},
            "F": perfil_analisis(hojas["F"]) if hojas["F"] else {},
            "F2": perfil_buenas_practicas(hojas["F"]) if hojas["F"] else {}}

# A.6e Textos y prioridades que el equipo directivo debe completar (pestaña «Revisión del CE») ------------
# C Matriz: en las subcategorías con Nivel del CE (automático) 1 o 2 son OBLIGATORIAS la «Evidencia y razón del nivel»
#   (texto) y la «Prioridad en el plan» (Sí o No); en el nivel 3 y 4 son opcionales; N/A o sin nivel: no aplica.
# F.1 Brechas priorizadas (nivel 1 y luego 2): en cada brecha, «Causa principal identificada» y «Posibles acciones».
# F.2 Buenas prácticas (nivel 4): en cada fila, «Práctica que explica el resultado» y «Cómo se sostiene sin
#   acompañamiento» (cada texto ocupa dos columnas combinadas: E:F y G:H; se leen ambas).
# Cada tabla: {"hoja", "fila_enc", "letras": {clave: letra}, "encabezados": {clave: texto},
#   "filas": [{"fila", "valores": {clave: texto}, "nivel", "obligatorio", "faltas": [claves vacías obligatorias], "exenta"}]}
# EXCEPCIÓN (indicación de supervisión, dic. 2026): en SUBCATEGORIAS_SIN_ACCIONES (C2.3 Remediación) NO se exigen la
#   evidencia ni la prioridad de la C Matriz ni la causa y las acciones de F.1, aunque esté en nivel 1 o 2: estos CE no
#   impartirán Remediación para toda el aula en 2027. Si están vacías se marcan «no aplica» (no son inconsistencia).
SUBCATEGORIAS_SIN_ACCIONES = {"C2.3"}
NOTA_SIN_ACCIONES = ("No aplica incluir acciones de mejora para la categoría C2.3 Remediación así haya puntuado 1 o 2, ya "
                     "que estos CE no impartirán Remediación para toda el aula en 2027.")
def encabezado_desde(ws, claves, desde=1, hasta=12):
    """(fila, {clave: columna}) de la primera fila entre «desde» y «hasta» que tiene todas las claves (inicio del texto)."""
    for r in range(desde, min(hasta, ws.max_row) + 1):
        textos = {c.column: quitar_acentos(c.value).strip() for c in ws[r] if isinstance(c.value, str)}
        cols = {k: next((col for col, t in textos.items() if t.startswith(k)), None) for k in claves}
        if all(cols.values()):
            return r, cols
    return None, {}

def tabla_textos(ws, fila_enc, cols, requeridas, regla_nivel=None, combinadas=(), fin=None, exentas=()):
    """Filas con código de subcategoría desde fila_enc+1 hasta «fin» (o hasta otra tabla «F.n»). regla_nivel(n) dice si
    los campos requeridos son obligatorios en esa fila (None = siempre). Las claves de «combinadas» leen dos columnas.
    En las subcategorías de «exentas» (p. ej. C2.3) los campos nunca son obligatorios (ver SUBCATEGORIAS_SIN_ACCIONES)."""
    def texto(r, k):
        c = cols[k]
        partes = [ws.cell(r, c).value] + ([ws.cell(r, c + 1).value] if k in combinadas else [])
        return " ".join(formatear(v) for v in partes if not vacio(v))
    filas = []
    for r in range(fila_enc + 1, (fin or ws.max_row) + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and re.match(r"\s*F\.\d", a):          # empieza otra tabla
            break
        valores = {k: texto(r, k) for k in cols}
        if not CODIGO_SUBCATEGORIA.fullmatch(valores.get("codigo", "")):
            continue
        nivel = numero_o_texto(ws.cell(r, cols["nivel"]).value)
        n = int(nivel) if es_numero(nivel) else None
        exenta = valores["codigo"] in exentas
        obligatorio = (regla_nivel(n) if regla_nivel else True) and not exenta
        faltas = []
        if obligatorio:
            for k in requeridas:
                if k == "prioridad":
                    if quitar_acentos(valores[k]).strip() not in ("si", "no"):
                        faltas.append(k)
                elif contar_palabras(valores[k]) == 0:
                    faltas.append(k)
        filas.append({"fila": r, "valores": valores, "nivel": n if n is not None else (valores["nivel"] or None),
                      "obligatorio": obligatorio, "faltas": faltas, "exenta": exenta})
    letras = {k: get_column_letter(c) + (f":{get_column_letter(c + 1)}" if k in combinadas else "")
              for k, c in cols.items()}
    return {"hoja": ws.title, "fila_enc": fila_enc, "letras": letras,
            "encabezados": {k: formatear(ws.cell(fila_enc, c).value) for k, c in cols.items()}, "filas": filas}

def textos_autoevaluacion(wb):
    """{"C": tabla de la C Matriz, "F1": tabla F.1, "F2": tabla F.2} (None si la hoja o la tabla no está)."""
    res = {"C": None, "F1": None, "F2": None}
    ws_c = buscar_hoja_por_nombre(wb, "c matriz")
    if ws_c:
        fe, cols = encabezado_desde(ws_c, ["codigo", "subcategoria", "resultado", "nivel", "evidencia", "prioridad"])
        if fe:
            res["C"] = tabla_textos(ws_c, fe, cols, ["evidencia", "prioridad"], regla_nivel=lambda n: n in (1, 2),
                                   exentas=SUBCATEGORIAS_SIN_ACCIONES)
    ws_f = buscar_hoja_por_nombre(wb, "f analisis")
    if ws_f:
        fe, cols = encabezado_desde(ws_f, ["codigo", "subcategoria", "nivel", "resultado", "causa", "posibles"])
        if fe:
            res["F1"] = tabla_textos(ws_f, fe, cols, ["causa", "posibles"], exentas=SUBCATEGORIAS_SIN_ACCIONES)
        inicio = next((c.row for c in ws_f["A"] if isinstance(c.value, str) and re.match(r"\s*F\.2", c.value)), None)
        if inicio:
            fe, cols = encabezado_desde(ws_f, ["codigo", "subcategoria", "nivel", "practica", "como se sostiene"],
                                        inicio, inicio + 6)
            if fe:
                res["F2"] = tabla_textos(ws_f, fe, cols, ["practica", "como se sostiene"],
                                         combinadas=("practica", "como se sostiene"))
    return res

@st.cache_data(show_spinner=False, ttl=TTL_CACHE, max_entries=300)
def perfil_de_archivo(contenido):
    """(código, nombre, perfil) de un archivo de autoevaluación; error si no tiene la hoja «A-B Datos»."""
    wb = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True)
    ws_ab = buscar_hoja_por_nombre(wb, "a-b", "datos")
    if not ws_ab:
        raise ValueError("no tiene la hoja «A-B Datos»")
    nombre = formatear(valor_junto_a(ws_ab, "nombre del ce", "B5"))
    codigo = formatear(valor_junto_a(ws_ab, "codigo de infraestructura", "D5")).replace(" ", "").split(".")[0]
    return codigo, nombre, perfil_de_libro(wb)

# A.7 Descarga desde Google Drive (solo para el consolidado configurado en Secrets: consolidado_drive) ------
def id_de_drive(link):
    """Extrae el ID del archivo de un link de Google Drive / Google Sheets."""
    for patron in (r"/d/([A-Za-z0-9_-]{20,})", r"[?&]id=([A-Za-z0-9_-]{20,})"):
        m = re.search(patron, link)
        if m:
            return m.group(1)
    if re.fullmatch(r"[A-Za-z0-9_-]{20,}", link.strip()):
        return link.strip()
    return None

@st.cache_data(show_spinner="Descargando desde Google Drive…", ttl=600)
def descargar_de_drive(link):
    """Devuelve los bytes del .xlsx. Funciona con archivos compartidos como
    'Cualquier persona con el enlace' (Excel subido a Drive o Google Sheets)."""
    archivo_id = id_de_drive(link)
    if not archivo_id:
        raise ValueError("No se reconoce el link. Copie el enlace de 'Compartir' del archivo en Google Drive.")
    if "docs.google.com/spreadsheets" in link:
        urls = [f"https://docs.google.com/spreadsheets/d/{archivo_id}/export?format=xlsx"]
    else:
        urls = [f"https://drive.usercontent.google.com/download?id={archivo_id}&export=download&confirm=t",
                f"https://docs.google.com/spreadsheets/d/{archivo_id}/export?format=xlsx"]
    for intento in range(3):                    # Drive a veces falla si varias personas descargan a la vez: se reintenta
        for url in urls:
            try:
                r = requests.get(url, timeout=60)
            except requests.RequestException:
                continue
            if r.ok and (r.content[:2] == b"PK" or es_cifrado(r.content)):   # .xlsx (ZIP, «PK») o consolidado cifrado
                return r.content
        time.sleep(1.5 * (intento + 1))
    raise ValueError("No se pudo descargar el archivo. Verifique que esté compartido como "
                     "'Cualquier persona con el enlace' y que sea un Excel (.xlsx) o una Hoja de cálculo de Google.")


# =====================================================================
# PARTE B · PÁGINA WEB
# =====================================================================

# B.1 Estilos ---------------------------------------------------------------
def aplicar_estilos():
    c = COLORES
    st.markdown(f"""
    <style>
      .block-container {{ padding-top: 3.2rem; max-width: 100%; }}
      .cabecera {{ background:{c['primario']}; color:white; padding:12px 18px; border-radius:8px;
                   font-size:1.35rem; font-weight:700; margin-bottom:6px; }}
      .cabecera span {{ display:block; font-size:0.85rem; font-weight:400; color:{c['primario_claro']};
                        margin-top:2px; }}
      .paso {{ background:{c['primario_claro']}; color:{c['texto']}; border-left:5px solid {c['primario']};
               border-radius:6px; padding:10px 14px; margin:10px 0 12px; font-size:0.95rem; }}
      .paso b {{ display:block; color:{c['primario']}; font-size:1.05rem; margin-bottom:2px; }}
      .usuario {{ color:{c['primario']}; font-weight:700; font-size:0.9rem; margin-bottom:6px; }}
      .usuario span {{ color:{c['texto_suave']}; font-weight:400; font-size:0.8rem; }}
      .centro {{ color:{c['primario']}; font-weight:700; font-size:1.05rem; margin:4px 0 10px; }}
      .ind-titulo {{ color:{c['primario']}; font-size:1.25rem !important; font-weight:700; margin:0; }}
      .ind-info {{ color:{c['texto_suave']}; font-size:0.88rem !important; margin:2px 0 8px; }}
      .caja-titulo {{ background:{c['primario_claro']}; color:{c['primario']}; font-weight:700;
                      font-size:0.85rem; padding:4px 8px; border-radius:6px 6px 0 0; }}
      .caja-texto {{ border:1px solid {c['primario_claro']}; border-top:none; border-radius:0 0 6px 6px;
                     padding:6px 8px; font-size:0.85rem; color:{c['texto']}; background:white;
                     overflow-y:auto; white-space:pre-wrap; }}
      .rubrica {{ display:flex; flex-wrap:wrap; gap:6px; margin:10px 0; }}
      .nivel {{ flex:1 1 180px; padding:6px 8px; border-radius:6px; font-size:0.78rem; color:{c['texto']};
                white-space:pre-wrap; }}
      .nivel b {{ display:block; margin-bottom:2px; }}
      .interes-titulo {{ color:{c['primario']}; font-size:1.1rem; font-weight:700; margin:8px 0 4px; }}
      .tarjetas {{ display:flex; flex-wrap:wrap; gap:6px; margin-bottom:12px; }}
      .tarjeta {{ flex:1 1 150px; background:{c['primario_claro']}; border-radius:6px; padding:8px;
                  text-align:center; }}
      .tarjeta .t {{ color:{c['texto_suave']}; font-weight:700; font-size:0.8rem; }}
      .tarjeta .v {{ color:{c['primario']}; font-weight:700; font-size:1.5rem; line-height:1.3; }}
      .tarjeta .v.largo {{ font-size:0.95rem; }}
      .tarjeta .c {{ color:{c['texto_suave']}; font-size:0.65rem; }}
      .tarjeta .d {{ color:{c['texto_suave']}; font-size:0.75rem; font-style:italic; margin-top:2px; }}
      .pendiente {{ color:{c['texto_suave']}; font-style:italic; font-size:0.88rem; margin-bottom:12px; }}
      .caja-texto {{ margin-bottom:8px; }}

      /* Tabla de datos (generada con pandas Styler) */
      .tabla-contenedor {{ max-height:620px; overflow:auto; border:1px solid {c['primario_claro']};
                           border-radius:8px; margin:4px 0 6px; background:white; }}
      .tabla-excel {{ border-collapse:separate; border-spacing:0; width:max-content; min-width:100%; font-size:0.84rem;
                      color:{c['texto']}; }}
      .tabla-excel thead th {{ position:sticky; top:0; z-index:2; background:{c['primario']}; color:white;
                               font-weight:600; text-align:left; padding:8px 10px; vertical-align:bottom;
                               border-right:1px solid rgba(255,255,255,0.18); min-width:70px; max-width:220px;
                               white-space:normal; overflow-wrap:break-word; }}
      .tabla-excel tbody td {{ padding:6px 10px; border-bottom:1px solid #E6ECF3; vertical-align:top;
                               white-space:normal; overflow-wrap:break-word; word-break:normal;
                               min-width:50px; max-width:340px; }}
      .tabla-excel tbody tr:nth-child(even) td {{ background:#F4F7FB; }}
      .tabla-excel tbody tr:hover td {{ background:#FFF4CC; }}
      .tabla-excel thead th:first-child, .tabla-excel tbody td:first-child {{ position:sticky; left:0; z-index:1;
                               min-width:44px; }}
      .tabla-excel tbody td:first-child {{ background:#EEF3F9 !important; }}
      .tabla-excel thead th:first-child {{ z-index:3; }}

      /* Verificación con el consolidado */
      .tarjeta .verif {{ font-size:0.68rem; font-weight:700; margin-top:3px; }}
      .tarjeta .verif.ok {{ color:#375623; }}
      .tarjeta .verif.dif {{ color:#B42318; }}
      .tarjeta .verif.nd {{ color:{c['texto_suave']}; font-weight:400; }}
      .tabla-verif tbody td.v-ok {{ background:#E2EFDA !important; color:#375623; font-weight:600; }}
      .tabla-verif tbody td.v-dif {{ background:#FDECEC !important; color:#B42318; font-weight:700; }}
      .tabla-verif tbody td.v-nd {{ color:{c['texto_suave']}; font-style:italic; }}
      .tabla-verif tbody td.v-correcto {{ background:#C6E0B4 !important; color:#1F4E1F; font-weight:800;
                                          outline:2px solid #375623; outline-offset:-2px; }}
      .verif-resumen {{ font-weight:700; color:{c['primario']}; margin:10px 0 4px; }}
      .verif-resumen.mal {{ color:#B42318; }}
      /* Ubicación por fuente y muestra visual (resumen de concordancia) */
      .ubic-titulo {{ color:{c['primario']}; font-weight:700; font-size:0.92rem; margin:10px 0 4px; }}
      .muestra-titulo {{ color:{c['primario']}; font-weight:700; font-size:0.8rem; margin:2px 0 3px; }}
      .muestra-titulo span {{ color:{c['texto_suave']}; font-weight:400; }}
      .muestra-cont {{ overflow-x:auto; margin-bottom:8px; }}
      .muestra {{ border-collapse:collapse; font-size:0.72rem; color:{c['texto']}; background:white; }}
      .muestra th {{ background:#EEF3F9; color:{c['texto_suave']}; font-weight:600; padding:2px 6px;
                     border:1px solid #C9D3DF; text-align:center; }}
      .muestra td {{ border:1px solid #D5DEE8; padding:2px 6px; max-width:160px; white-space:nowrap;
                     overflow:hidden; text-overflow:ellipsis; }}
      .ab-caja {{ border:1px solid #D5DEE8; border-radius:8px; padding:10px 12px; margin:6px 0 8px; background:#FAFBFD; }}
      .ab-titulo {{ color:{c['primario']}; font-weight:700; font-size:0.88rem; margin-bottom:6px; }}
      .ab-muestra {{ font-size:0.8rem; }}
      .ab-muestra td {{ min-width:110px; max-width:240px; height:26px; }}
      .ab-muestra td.ab-vacia, .ab-muestra td.ab-diferente {{ background:#FDECEC; outline:2px solid #B42318;
                                                             outline-offset:-2px; font-weight:700; color:#B42318; }}
      .ab-muestra td.ab-correcta {{ background:#E2EFDA; outline:2px solid #375623; outline-offset:-2px; color:#375623; }}
      .ab-nota {{ display:block; font-size:0.7rem; font-weight:700; }}
      .ab-leyenda {{ font-size:0.75rem; color:{c['texto_suave']}; margin-top:4px; }}
      .ab-muestra td.ab-enc {{ background:#EEF3F9; color:{c['primario']}; font-weight:700; white-space:normal; }}
      .ab-muestra td.ab-opcional {{ background:#F2F4F7; color:{c['texto_suave']}; font-style:italic; }}
      .ab-cuadro.ab-opcional {{ background:#F2F4F7; border:2px solid #C9D3DF; }}
      .ab-cuadro {{ display:inline-block; width:11px; height:11px; border-radius:2px; margin:0 3px -1px 8px; }}
      .ab-cuadro.ab-vacia, .ab-cuadro.ab-diferente {{ background:#FDECEC; border:2px solid #B42318; }}
      .ab-cuadro.ab-correcta {{ background:#E2EFDA; border:2px solid #375623; }}
      .muestra td.foco {{ background:#FFF2CC; outline:2px solid #B42318; outline-offset:-2px; font-weight:700; }}
      /* Datos redactados en la autoevaluación: verde = concuerda, rojo = discrepa, gris = sin referencia */
      .tarjeta.auto.concuerda {{ background:#E2EFDA; border:1px solid #A9D08E; }}
      .tarjeta.auto.discrepa {{ background:#FDECEC; border:1px solid #F1A9A0; }}
      .tarjeta.auto.discrepa .v {{ color:#B42318; }}
      .tarjeta.auto.sinref {{ background:#F2F4F7; border:1px solid #D5DEE8; }}
      .tarjeta.auto.sinref .v {{ color:{c['texto_suave']}; }}
      .tarjeta .ref {{ font-size:0.7rem; margin-top:2px; }}
      .tarjeta .ref.ok {{ color:#375623; font-weight:700; }}
      .tarjeta .ref.dif {{ color:#B42318; font-weight:700; }}
      .tarjeta .ref.nd {{ color:{c['texto_suave']}; font-style:italic; }}
      .leyenda-auto {{ font-size:0.78rem; color:{c['texto_suave']}; margin:-6px 0 14px; }}
      .leyenda-auto .cuadro {{ display:inline-block; width:11px; height:11px; border-radius:2px;
                               margin:0 3px -1px 8px; }}
      .leyenda-auto .cuadro.concuerda {{ background:#E2EFDA; border:1px solid #A9D08E; }}
      .leyenda-auto .cuadro.discrepa {{ background:#FDECEC; border:1px solid #F1A9A0; }}
      .leyenda-auto .cuadro.sinref {{ background:#F2F4F7; border:1px solid #D5DEE8; }}

      /* Comparación de horarios (C4.2) */
      .horario-titulo {{ color:{c['primario']}; font-weight:700; font-size:0.95rem; margin:4px 0; }}
      .horario-cont {{ overflow-x:auto; margin-bottom:6px; }}
      .horario {{ border-collapse:collapse; width:100%; font-size:0.78rem; color:{c['texto']}; }}
      .horario th {{ background:{c['primario']}; color:white; padding:5px 6px; text-align:center; }}
      .horario td {{ border:1px solid #D5DEE8; padding:4px 6px; text-align:center; vertical-align:middle; }}
      .horario td.hora {{ background:#EEF3F9; color:{c['texto_suave']}; font-weight:600; white-space:nowrap; }}
      .horario td.clave {{ font-weight:700; white-space:nowrap; }}
      .horario td.otra {{ color:#9AA6B2; font-size:0.72rem; }}
      .horario td.dif {{ background:#FDECEC; color:#B42318; font-weight:700; outline:2px solid #B42318;
                         outline-offset:-2px; }}
      .periodos {{ font-size:0.82rem; color:{c['texto_suave']}; margin:2px 0 6px; }}
      .veredicto {{ border-radius:6px; padding:8px 12px; font-size:0.9rem; margin:4px 0; }}
      .veredicto.bien {{ background:#E2EFDA; color:#375623; }}
      .veredicto.mal {{ background:#FDECEC; color:#B42318; }}
      .veredicto ul {{ margin:4px 0 0 0; }}
      .veredicto.validado {{ background:#F3E8FA; color:#6C3483; border-left:4px solid #8E44AD; }}
      .horario-total {{ background:{c['primario']}; color:white; border-radius:8px; padding:12px 16px;
                        font-size:1.05rem; margin:12px 0 18px; }}
      .horario-total span {{ font-size:0.85rem; color:{c['primario_claro']}; }}
      .horario-interes {{ font-weight:700; font-size:0.95rem; margin:12px 0 6px; }}
      .horario-total .tarjetas {{ margin-bottom:0; }}

      /* Cifras (st.metric) de Supervisión con textos largos («Con inconsistencias después de la corrección»): Streamlit
         las corta con «…»; dentro de los contenedores «cifras_ajuste_…» el texto pasa a la línea siguiente. */
      [class*="st-key-cifras_ajuste_"] [data-testid="stMetric"] * {{ white-space:normal !important;
        overflow:visible !important; text-overflow:clip !important; overflow-wrap:break-word; }}
      [class*="st-key-cifras_ajuste_"] [data-testid="stMetricLabel"] {{ height:auto !important; min-height:0; }}
      [class*="st-key-cifras_ajuste_"] [data-testid="stMetricLabel"] p {{ line-height:1.3; }}

      /* Selector de hoja para celular: oculto en pantallas grandes (allí está la lista lateral) */
      .st-key-nav_movil {{ display:none; }}
      /* Tablas con descarga en Excel (tabla_xlsx): se oculta la descarga CSV de la barra de la tabla */
      [class*="st-key-xlsx_"] [data-testid="stElementToolbarButton"]:has(button[aria-label="Download as CSV"]) {{
        display:none; }}

      /* Avatar de recordatorio del paso 3 (avatar_recordatorio): personaje + globo de diálogo */
      .avatar-guia {{ display:flex; align-items:flex-start; gap:14px; margin:6px 0 14px; }}
      .avatar-guia img {{ width:96px; height:96px; flex:0 0 96px; animation:avatar-saludo 2.4s ease-in-out 3; }}
      .avatar-globo {{ position:relative; flex:1; background:#FFF8E5; color:{c['texto']}; border:2px solid #F2B84B;
                       border-radius:12px; padding:10px 14px; font-size:0.93rem; line-height:1.45; }}
      .avatar-globo::before {{ content:""; position:absolute; left:-12px; top:26px; border:10px solid transparent;
                               border-right-color:#F2B84B; border-left:0; }}
      .avatar-globo .quien {{ font-weight:700; color:{c['primario']}; margin-bottom:3px; }}
      .avatar-globo ul {{ margin:6px 0 4px 0; padding-left:20px; }}
      .avatar-globo li {{ margin-bottom:3px; }}
      .avatar-guia.listo .avatar-globo {{ background:#E2EFDA; border-color:#548235; }}
      .avatar-guia.listo .avatar-globo::before {{ border-right-color:#548235; }}
      /* Avatar flotante (abajo a la derecha) que recuerda registrar la revisión: avatar_registro_flotante */
      .avatar-flotante {{ position:fixed; right:18px; bottom:18px; z-index:999990; display:flex; align-items:flex-end;
                          gap:8px; max-width:340px; pointer-events:none; animation:avatar-entrada .6s ease-out; }}
      .avatar-flotante img {{ width:76px; height:76px; flex:0 0 76px; order:2;
                              filter:drop-shadow(0 3px 6px rgba(0,0,0,.25));
                              animation:avatar-saludo 2.4s ease-in-out infinite; }}
      .avatar-flotante .globo {{ position:relative; order:1; background:#FFF8E5; color:{c['texto']};
                                 border:2px solid #F2B84B; border-radius:12px; padding:8px 11px; font-size:0.84rem;
                                 line-height:1.4; box-shadow:0 4px 14px rgba(0,0,0,.18); margin-bottom:22px; }}
      .avatar-flotante .globo::after {{ content:""; position:absolute; right:-11px; bottom:14px;
                                        border:9px solid transparent; border-left-color:#F2B84B; border-right:0; }}
      .avatar-flotante .globo b {{ color:{c['primario']}; }}
      /* Avatar de aviso por categoría (arriba a la derecha del cuadro de la hoja en el Resumen): avatar_aviso_hoja */
      .avatar-aviso {{ display:flex; justify-content:flex-end; margin:0 0 10px; }}
      .avatar-aviso .cont {{ display:flex; align-items:flex-start; gap:10px; max-width:600px; }}
      .avatar-aviso img {{ width:72px; height:72px; flex:0 0 72px; order:2; animation:avatar-saludo 2.4s ease-in-out 3; }}
      .avatar-aviso .globo {{ position:relative; order:1; background:#E8F6F3; color:{c['texto']}; border:2px solid #138D75;
                              border-radius:12px; padding:8px 12px; font-size:0.84rem; line-height:1.45; margin-top:6px; }}
      .avatar-aviso .globo::after {{ content:""; position:absolute; right:-11px; top:20px; border:9px solid transparent;
                                     border-left-color:#138D75; border-right:0; }}
      .avatar-aviso .globo b {{ color:#0E6655; }}
      .avatar-aviso .globo .caso {{ display:block; margin-top:6px; padding-top:6px; border-top:1px dashed #138D75;
                                    color:#B42318; }}
      /* Avatar del Resumen de concordancia (avatar_resumen): pequeño, arriba a la derecha junto al título */
      .avatar-resumen {{ margin:-6px 0 8px; }}
      .avatar-resumen .cont {{ max-width:520px; }}
      .avatar-resumen img {{ width:54px; height:54px; flex-basis:54px; }}
      .avatar-resumen .globo {{ font-size:0.8rem; padding:7px 10px; }}
      @keyframes avatar-entrada {{ from {{ opacity:0; transform:translateY(30px); }} to {{ opacity:1; transform:none; }} }}
      @keyframes avatar-saludo {{ 0%,100% {{ transform:translateY(0); }} 50% {{ transform:translateY(-6px); }} }}

      /* ---------- Tabletas y celulares ---------- */
      @media (max-width: 768px) {{
        .avatar-guia img {{ width:64px; height:64px; flex-basis:64px; }}
        .avatar-globo {{ font-size:0.86rem; }}
        .avatar-flotante {{ right:8px; bottom:8px; max-width:250px; }}
        .avatar-aviso img {{ width:52px; height:52px; flex-basis:52px; }}
        .avatar-aviso .globo {{ font-size:0.78rem; }}
        .avatar-flotante img {{ width:52px; height:52px; flex-basis:52px; }}
        .avatar-flotante .globo {{ font-size:0.76rem; padding:6px 9px; margin-bottom:12px; }}
        .st-key-nav_movil {{ display:block; }}
        .block-container {{ padding:3.4rem 0.8rem 1.5rem; }}
        .cabecera {{ font-size:1.05rem; padding:10px 12px; }}
        .centro {{ font-size:0.92rem; }}
        .ind-titulo {{ font-size:1.05rem !important; }}
        .ind-info {{ font-size:0.8rem !important; }}
        .caja-texto {{ height:auto !important; max-height:200px; }}
        .nivel {{ flex:1 1 calc(50% - 6px); font-size:0.75rem; }}
        .tarjeta {{ flex:1 1 calc(50% - 6px); padding:6px; }}
        .tarjeta .v {{ font-size:1.2rem; }}
        .interes-titulo {{ font-size:1rem; }}
        .tabla-excel {{ font-size:0.76rem; }}
        .tabla-excel thead th, .tabla-excel tbody td {{ padding:5px 7px; }}
        .tabla-contenedor {{ max-height:480px; }}
      }}
      /* ---------- Celulares angostos ---------- */
      @media (max-width: 420px) {{
        .nivel {{ flex-basis:100%; }}
        .tarjeta .t {{ font-size:0.72rem; }}
      }}
    </style>""", unsafe_allow_html=True)

def esc(texto):
    return html.escape(str(texto))

# B.2 Inicio de sesión con Google, origen del archivo y lista de hojas ------
def login_configurado():
    """True si .streamlit/secrets.toml (o los Secrets de Streamlit Cloud) traen la sección [auth]."""
    try:
        return "auth" in st.secrets
    except Exception:
        return False

def cerrar_sesion():
    """Cierra la sesión de Google y olvida la contraseña, los archivos y los horarios de esta sesión."""
    st.session_state.pop("acceso_ok", None)
    olvidar_archivos()
    st.logout()

# Recordatorio al salir sin registrar: «_registro_pendiente» (lo fija panel_registro) guarda el tipo de revisión
# («Inicial» / «Corregida») que aún no se registra para este CE; es None si ya se registró o si no hay nada que registrar.
def pedir_salida(accion):
    """«Cerrar sesión» (accion="cerrar") y «Cambiar archivos» (accion="cambiar"): si la revisión está pendiente
    de registrar, se pide abrir la ventana de recordatorio; si no, se hace de inmediato."""
    if st.session_state.get("_registro_pendiente"):
        st.session_state["_confirmar_salida"] = accion
    elif accion == "cerrar":
        cerrar_sesion()
    else:
        olvidar_archivos()

@st.dialog("Recordatorio: registrar la revisión")
def ventana_salida(accion, tipo):
    t = tipo.lower()
    st.markdown(f"Aún no ha registrado la **revisión {t}** de este Centro Escolar. Antes de "
                f"{'cerrar sesión' if accion == 'cerrar' else 'cambiar los archivos'}, pulse "
                f"**«💾 Registrar revisión {t}»** en la barra lateral para que supervisión vea el resultado.")
    st.info("Si solo quiere visualizar datos, ignore este mensaje y continúe.")
    c1, c2 = st.columns(2)
    if c1.button("Volver para registrar", type="primary", use_container_width=True):
        st.rerun()
    if c2.button("Cerrar sesión sin registrar" if accion == "cerrar" else "Cambiar archivos sin registrar",
                 use_container_width=True, on_click=cerrar_sesion if accion == "cerrar" else olvidar_archivos):
        st.rerun()                          # la acción ya se hizo en on_click; esto cierra la ventana

def vigilar_cierre_pagina(pendiente):
    """Al refrescar o cerrar la pestaña con la revisión pendiente, el navegador pide confirmar la salida.
    (El navegador muestra su propio mensaje; no permite poner un texto personalizado.) Los clics en botones
    «Cerrar sesión…» no se bloquean: ese caso ya lo atiende ventana_salida."""
    import streamlit.components.v1 as components
    with st.sidebar:
        components.html("""<script>(function(){try{
 const w=window.parent; w.__registroPendiente=%s;
 if(!w.__avisoCierre){ w.__avisoCierre=true;
  w.document.addEventListener('click',e=>{const b=e.target.closest&&e.target.closest('button');
   if(b&&/Cerrar sesión/.test(b.innerText||'')) w.__salidaPermitida=Date.now();},true);
  w.addEventListener('beforeunload',e=>{
   if(w.__registroPendiente && Date.now()-(w.__salidaPermitida||0)>15000){e.preventDefault();e.returnValue='';}});
 }}catch(err){}})();</script>""" % ("true" if pendiente else "false"), height=0)

def atender_salida(hay_dialogo=False):
    """Mantiene el aviso del navegador al día y, si se pulsó «Cerrar sesión» o «Cambiar archivos» con la
    revisión pendiente, abre la ventana de recordatorio (Streamlit permite una sola ventana por ejecución)."""
    pendiente = st.session_state.get("_registro_pendiente")
    vigilar_cierre_pagina(pendiente)
    if hay_dialogo:
        return
    accion = st.session_state.pop("_confirmar_salida", None)
    if accion and pendiente:
        ventana_salida(accion, pendiente)

def pedir_inicio_sesion():
    """Paso 1: exige entrar con una cuenta de Google. Devuelve True si el usuario ya inició sesión."""
    if not login_configurado():
        st.error("El inicio de sesión con Google aún no está configurado. Agregue la sección [auth] "
                 "en los *Secrets* de la app (vea el archivo `secrets_ejemplo.toml`).")
        return False
    if st.user.get("is_logged_in", False):
        st.sidebar.markdown(f"<div class='usuario'>👤 {esc(st.user.get('name', ''))}<br>"
                            f"<span>{esc(st.user.get('email', ''))}</span></div>", unsafe_allow_html=True)
        st.sidebar.button("Cerrar sesión", on_click=pedir_salida, args=("cerrar",), use_container_width=True)
        return True
    st.markdown("<div class='paso'><b>Paso 1 · Iniciar sesión</b>"
                "Ingrese con su cuenta de Gmail (Google) para continuar.</div>", unsafe_allow_html=True)
    st.button("Iniciar sesión con Google", on_click=st.login, type="primary", icon=":material/login:")
    return False

# Cuentas autorizadas: solo los correos de Google listados en Secrets pueden usar la página. La lista NO
# está en el código; va en Secrets ANTES de [auth]:  correos_autorizados = ["persona@gmail.com", "otra@gmail.com"]
def correos_autorizados():
    """Correos que pueden entrar: correos_autorizados + correos_supervision (supervisión también entra)."""
    return lista_correos("correos_autorizados") | lista_correos("correos_supervision")

def lista_correos(clave):
    """Conjunto de correos de una línea de Secrets (en minúsculas, sin espacios). Acepta una lista o un texto
    separado por comas, punto y coma o saltos de línea. Vacío si no está configurado."""
    try:
        valor = st.secrets.get(clave, None)
        if valor is None and "auth" in st.secrets:      # error común: la línea quedó debajo de [auth]
            valor = st.secrets["auth"].get(clave, None)
    except Exception:
        valor = None
    if valor is None:
        return set()
    partes = re.split(r"[,;\s]+", valor) if isinstance(valor, str) else [str(v) for v in valor]
    return {p.strip().strip("\"'").lower() for p in partes if p.strip().strip("\"'")}

def verificar_correo():
    """Paso 1b: la cuenta de Google con la que se inició sesión debe estar en correos_autorizados y tener el
    correo verificado por Google. Se revisa en cada interacción: quitar un correo de la lista le corta el
    acceso en su siguiente clic."""
    autorizados = correos_autorizados()
    if not autorizados:                                 # sin lista configurada nadie entra
        st.error("La lista de cuentas autorizadas aún no está configurada. Agregue la línea correos_autorizados "
                 "en los *Secrets* de la app (vea el archivo `secrets_ejemplo.toml`).")
        return False
    correo = str(st.user.get("email", "") or "").strip().lower()
    verificado = st.user.get("email_verified", True) is not False
    if correo and verificado and correo in autorizados:
        return True
    st.session_state.pop("acceso_ok", None)
    olvidar_archivos()
    st.markdown("<div class='veredicto mal'>⛔ <b style='display:inline'>Acceso no autorizado.</b> La cuenta "
                f"«{esc(correo or 'sin correo')}» no tiene permiso para usar esta página. Cierre sesión e ingrese "
                "con una cuenta autorizada, o solicite acceso al administrador.</div>", unsafe_allow_html=True)
    st.button("Cerrar sesión e ingresar con otra cuenta", on_click=cerrar_sesion, type="primary",
              icon=":material/logout:")
    return False

# Contraseña de acceso: el código NO contiene la contraseña ni su huella. La huella SHA-256 se guarda
# solo en los Secrets de la app (línea  contrasena_sha256 = "..."  ANTES de la sección [auth]).
INTENTOS_MAXIMOS = 5                            # intentos fallidos por cuenta de Google…
MINUTOS_BLOQUEO = 15                            # …antes de bloquearla durante estos minutos

@st.cache_resource(show_spinner=False)
def registro_intentos():
    """Intentos fallidos por cuenta, compartidos por TODAS las sesiones del servidor: abrir otra pestaña
    o volver a iniciar sesión no los reinicia. Se guarda la huella del correo, no el correo.
    {huella: {"fallos": n, "hasta": hora de fin del bloqueo (time.time()) o 0}}"""
    return {"candado": threading.Lock(), "cuentas": {}}

def clave_cuenta():
    """Huella del correo de Google; sin correo, un identificador propio de esta sesión."""
    correo = str(st.user.get("email", "") or "").strip().lower()
    if not correo:
        correo = st.session_state.setdefault("_id_sesion", os.urandom(16).hex())
    return hashlib.sha256(correo.encode("utf-8")).hexdigest()

def minutos_bloqueo(cuenta):
    """Minutos que faltan para desbloquear la cuenta (0 = no está bloqueada)."""
    reg = registro_intentos()
    with reg["candado"]:
        dato = reg["cuentas"].get(cuenta)
        if not dato or dato["hasta"] <= time.time():
            if dato and dato["hasta"]:                   # bloqueo vencido: se empieza de nuevo
                reg["cuentas"].pop(cuenta, None)
            return 0
        return max(1, round((dato["hasta"] - time.time()) / 60))

def registrar_fallo(cuenta):
    """Suma un fallo; al llegar a INTENTOS_MAXIMOS bloquea la cuenta. Devuelve los intentos restantes."""
    reg = registro_intentos()
    with reg["candado"]:
        dato = reg["cuentas"].setdefault(cuenta, {"fallos": 0, "hasta": 0})
        dato["fallos"] += 1
        if dato["fallos"] >= INTENTOS_MAXIMOS:
            dato["hasta"] = time.time() + MINUTOS_BLOQUEO * 60
            return 0
        return INTENTOS_MAXIMOS - dato["fallos"]

def limpiar_fallos(cuenta):
    reg = registro_intentos()
    with reg["candado"]:
        reg["cuentas"].pop(cuenta, None)

def huella_contrasena():
    """Huella SHA-256 guardada en Secrets (sin espacios ni comillas sobrantes), o "" si no está."""
    try:
        valor = st.secrets.get("contrasena_sha256", "")
        if not valor and "auth" in st.secrets:          # error común: la línea quedó debajo de [auth]
            valor = st.secrets["auth"].get("contrasena_sha256", "")
        return re.sub(r"[\s\"']", "", str(valor)).lower()
    except Exception:
        return ""

def pedir_contrasena():
    """Paso 2: contraseña de acceso. Devuelve True si ya se ingresó correctamente en esta sesión."""
    if st.session_state.get("acceso_ok"):
        return True
    huella_guardada = huella_contrasena()
    if not huella_guardada:                             # sin contraseña configurada nadie entra
        st.error("La contraseña de acceso aún no está configurada. Agregue la línea contrasena_sha256 "
                 "en los *Secrets* de la app (vea el archivo `secrets_ejemplo.toml`).")
        return False
    if not re.fullmatch(r"[0-9a-f]{64}", huella_guardada):
        st.error("El valor de contrasena_sha256 en los *Secrets* no es una huella válida: debe tener "
                 f"64 caracteres (números y letras a–f) y tiene {len(huella_guardada)}. "
                 "Revise que no haya quedado el texto de ejemplo de la plantilla.")
        return False
    st.markdown("<div class='paso'><b>Paso 2 · Contraseña de acceso</b>"
                "Ingrese la contraseña para acceder al visualizador.</div>", unsafe_allow_html=True)
    cuenta = clave_cuenta()
    espera = minutos_bloqueo(cuenta)
    if espera:
        st.error(f"Se superó el número de intentos para esta cuenta. Vuelva a intentarlo en {espera} "
                 f"minuto{'s' if espera != 1 else ''}.")
        return False
    with st.form("form_contrasena", clear_on_submit=True):
        clave = st.text_input("Contraseña", type="password")
        enviar = st.form_submit_button("Ingresar", type="primary")
    if enviar:
        huella = hashlib.sha256(clave.strip().encode("utf-8")).hexdigest()   # sin espacios al inicio/final
        if hmac.compare_digest(huella, huella_guardada):
            st.session_state["acceso_ok"] = True
            limpiar_fallos(cuenta)
            st.rerun()
        restantes = registrar_fallo(cuenta)
        if restantes:
            st.error(f"Contraseña incorrecta. Le quedan {restantes} intento(s).")
        else:
            st.error(f"Contraseña incorrecta. Se superó el número de intentos: la cuenta queda bloqueada "
                     f"{MINUTOS_BLOQUEO} minutos.")
    return False

# «w_tipo_revision» (opción del punto 3) también se borra: al volver al paso 3 con «Cambiar archivos», el punto 3 queda
# sin marcar y el avatar vuelve a recordar «3. ¿Qué autoevaluación está revisando?».
CLAVES_ARCHIVOS = ("libro", "auto", "auto_nombre", "_resultado_horarios", "_resumen_visto", "tipo_revision",
                   "_registro_hecho", "_registro_pendiente", "_confirmar_salida", "_perfil_guardado", "w_tipo_revision",
                   "_validadas", "_validacion_pendiente")
CLAVES_HORARIOS = ("_horario_director", "_horario_tge")   # ver fuente_horario (hoja C4.2)

def claves_horario(clave):
    """Todo lo que fuente_horario guarda en la sesión para un archivo de horarios (archivo subido y el control)."""
    return (f"{clave}_archivo", f"{clave}_en_uploader", f"w{clave}_subir")

def origen_archivo(clave, con_ejemplo=False):
    """Campo para subir el Excel desde la computadora (con con_ejemplo, también la opción «Archivo de ejemplo»
    si ese archivo existe junto a la app). Devuelve una función que, al llamarla, entrega (bytes, nombre) del
    archivo elegido, o (None, "") si no se eligió nada."""
    if con_ejemplo and os.path.exists(ARCHIVO_EJEMPLO):
        origen = st.radio("Origen", ["Subir archivo", "Archivo de ejemplo"], horizontal=True,
                          label_visibility="collapsed", key=f"origen_{clave}")
        if origen == "Archivo de ejemplo":
            st.caption(f"Se usará {os.path.basename(ARCHIVO_EJEMPLO)}.")
            return lambda: (open(ARCHIVO_EJEMPLO, "rb").read(), os.path.basename(ARCHIVO_EJEMPLO))
    subido = st.file_uploader("Excel (.xlsx)", type=["xlsx", "xlsm"], key=f"subir_{clave}")
    return lambda: (subido.getvalue(), subido.name) if subido else (None, "")

def elegir_archivo():
    """Paso 3: (1) archivo de indicadores del CE y (2) autoevaluación del CE, ambos obligatorios; se cargan con
    «Continuar». Devuelve (libro, autoevaluación, nombre del archivo de autoevaluación). Quedan guardados en la
    sesión y en la barra lateral aparece «Cambiar archivos» para volver a este paso."""
    if st.session_state.get("libro"):
        libro, auto = st.session_state["libro"], st.session_state.get("auto")
        st.sidebar.header("Archivos cargados")
        h_ind, h_auto = (libro.get("huella") or "")[:6], ((auto or {}).get("huella") or "")[:6]
        st.sidebar.caption(f"1. Indicadores: {libro['ruta']}" + (f" · huella {h_ind}" if h_ind else ""))
        st.sidebar.caption(f"2. Autoevaluación: {st.session_state.get('auto_nombre') or 'no cargada'}"
                           + (f" · huella {h_auto}" if h_auto else ""),
                           help="La huella identifica el CONTENIDO del archivo: si dos usuarios ven resultados distintos "
                                "del mismo CE, compare las huellas. Huellas distintas = archivos distintos (otra versión), "
                                "aunque el nombre del archivo sea el mismo.")
        st.sidebar.caption(f"3. Revisión: {st.session_state.get('tipo_revision') or '—'}")
        st.sidebar.button("Cambiar archivos", use_container_width=True, on_click=pedir_salida, args=("cambiar",))
        return libro, auto, st.session_state.get("auto_nombre", "")
    marco = st.empty()                      # el paso 3 se dibuja aquí y se borra al cargar bien los archivos
    with marco.container():
        cargados = pedir_archivos()
    if not cargados:
        return None, None, ""
    marco.empty()
    libro, auto, nombre_auto, tipo = cargados
    st.session_state.update({"libro": libro, "auto": auto, "auto_nombre": nombre_auto, "tipo_revision": tipo})
    return elegir_archivo()                 # muestra los archivos cargados en la barra lateral

def olvidar_archivos():
    """«Cambiar archivos» y «Cerrar sesión»: borra de la sesión los archivos del CE y los horarios."""
    claves = list(CLAVES_ARCHIVOS)
    for clave in CLAVES_HORARIOS:
        claves += claves_horario(clave)
    for clave in claves:
        st.session_state.pop(clave, None)

# Avatar de recordatorio del paso 3: personaje dibujado en SVG (sin archivos externos) con un globo de diálogo que
# recuerda elegir el tipo de revisión (punto 3), dice dónde está y explica cada opción. Al elegir, cambia a verde.
AVATAR_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">
<circle cx="60" cy="60" r="58" fill="#DCE6F2"/>
<path d="M22 112c4-22 20-32 38-32s34 10 38 32z" fill="#1F4E79"/>
<path d="M50 80l10 14 10-14z" fill="#FFFFFF"/>
<rect x="53" y="66" width="14" height="16" rx="5" fill="#E8B48A"/>
<circle cx="60" cy="48" r="24" fill="#F3C9A1"/>
<path d="M35 46c0-16 11-26 25-26s25 10 25 26c-5-9-14-13-25-13s-20 4-25 13z" fill="#4A3426"/>
<circle cx="51" cy="49" r="7.5" fill="none" stroke="#1E2A38" stroke-width="2"/>
<circle cx="69" cy="49" r="7.5" fill="none" stroke="#1E2A38" stroke-width="2"/>
<path d="M58.5 49h3" stroke="#1E2A38" stroke-width="2"/>
<circle cx="51" cy="49" r="2.4" fill="#1E2A38"/><circle cx="69" cy="49" r="2.4" fill="#1E2A38"/>
<path d="M51 60q9 7 18 0" fill="none" stroke="#9C4A2F" stroke-width="2.4" stroke-linecap="round"/>
<circle cx="44" cy="58" r="3.5" fill="#F2A08A" opacity=".55"/><circle cx="76" cy="58" r="3.5" fill="#F2A08A" opacity=".55"/>
<rect x="76" y="86" width="22" height="26" rx="3" fill="#FFFFFF" stroke="#F2B84B" stroke-width="2.5"/>
<path d="M80 94h14M80 100h14M80 106h9" stroke="#5B6B7C" stroke-width="2"/>
</svg>"""

def avatar_recordatorio(tipo):
    """Globo del avatar en el paso 3. tipo = opción ya elegida en el punto 3 (o None si aún no se elige)."""
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_SVG.encode("utf-8")).decode("ascii")
    if tipo:
        texto = (f"<div class='quien'>¡Muy bien! ✅</div>Marcó la autoevaluación <b>{esc(tipo)}</b> en el punto 3. "
                 "Si no es la que tiene en sus manos, cámbiela antes de pulsar «Continuar».")
    else:
        texto = ("<div class='quien'>¡Hola! Antes de continuar, un recordatorio 👋</div>"
                 "No olvide seleccionar el punto <b>3. ¿Qué autoevaluación está revisando?</b> Está <b>más abajo "
                 "en esta misma pantalla</b>, debajo de los campos para subir los dos archivos, justo antes del botón "
                 "«Continuar». Tiene dos opciones:"
                 "<ul><li><b>Inicial:</b> es la autoevaluación <b>tal como quedó después de la formación</b>, la primera "
                 "entrega del equipo directivo (puede tener inconsistencias).</li>"
                 "<li><b>Corregida:</b> es la autoevaluación <b>finalizada en la visita en campo</b>, después de pedir "
                 "al equipo directivo que solvente las inconsistencias. <b>También sirve para volver a cargar</b> la "
                 "autoevaluación cuando el equipo directivo ya solventó las inconsistencias o los vacíos de información "
                 "que quedaban: elija «Corregida», cárguela de nuevo y pulse «💾 Registrar revisión corregida» para "
                 "<b>actualizar el registro</b> (supervisión usa siempre el registro más reciente).</li></ul>"
                 "Elegir bien la opción permite que supervisión compare el antes y el después de cada Centro Escolar.")
    st.markdown(f"<div class='avatar-guia{' listo' if tipo else ''}'><img src='{img}' alt='Asistente'>"
                f"<div class='avatar-globo'>{texto}</div></div>", unsafe_allow_html=True)

def avatar_registro_flotante(tipo):
    """Avatar fijo abajo a la derecha en «Revisión del CE» mientras la revisión (Inicial o Corregida) no se registre.
    Desaparece cuando el usuario pulsa «💾 Registrar revisión …» (panel_registro deja _registro_pendiente en None).
    No bloquea los clics de la página (pointer-events: none)."""
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_SVG.encode("utf-8")).decode("ascii")
    t = tipo.lower()
    st.markdown(f"<div class='avatar-flotante'><img src='{img}' alt='Asistente'><div class='globo'>"
                f"<b>¡No olvide registrar! 💾</b><br>Cuando termine de revisar este Centro Escolar, pulse "
                f"<b>«💾 Registrar revisión {esc(t)}»</b> en la barra lateral izquierda (en celular, ábrala con la "
                f"flecha de arriba a la izquierda). Así supervisión verá el resultado de la revisión {esc(t)}.</div></div>",
                unsafe_allow_html=True)

# Segundo avatar (femenino), arriba a la derecha: recuerda a los líderes de calidad completar el registro de seguimiento
# después de la visita de campo. El globo se ve SEGUNDOS_SEGUIMIENTO segundos y se oculta; al pulsar la imagen del avatar
# vuelve a aparecer (otros SEGUNDOS_SEGUIMIENTO segundos). Se dibuja con JavaScript en la página (components.html), porque
# st.markdown no ejecuta scripts; se crea una sola vez por carga de la página, así que no reaparece en cada clic de la app.
# El link del registro de seguimiento NO está en el código (el repositorio es público): va en Secrets, ANTES de [auth]:
#   url_seguimiento = "https://docs.google.com/spreadsheets/d/…"
# Si falta, el avatar muestra el recordatorio sin el botón para abrir el registro.
SEGUNDOS_SEGUIMIENTO = 10

def url_de_secrets(clave):
    """Link guardado en Secrets con esa clave (también si quedó por error dentro de [auth]); "" si falta o no es https."""
    valor = leer_secreto(clave)
    if not valor:
        try:
            valor = str(st.secrets["auth"].get(clave, "")).strip() if "auth" in st.secrets else ""
        except Exception:
            valor = ""
    return valor if valor.startswith("https://") else ""

def url_seguimiento():
    """Link del registro de seguimiento (línea url_seguimiento de Secrets), o ""."""
    return url_de_secrets("url_seguimiento")
AVATAR_LIDER_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">
<circle cx="60" cy="60" r="58" fill="#FCE4EC"/>
<path d="M30 54c-2-22 12-36 30-36s32 14 30 36c1 18-2 30-8 38H38c-6-8-9-20-8-38z" fill="#5A3A29"/>
<path d="M22 112c4-22 20-32 38-32s34 10 38 32z" fill="#8E3B6B"/>
<path d="M48 80q12 12 24 0" fill="none" stroke="#FFFFFF" stroke-width="3"/>
<rect x="53" y="66" width="14" height="16" rx="5" fill="#E8B48A"/>
<circle cx="60" cy="50" r="23" fill="#F3C9A1"/>
<path d="M37 48c0-17 10-27 23-27s24 10 24 27c-6-10-14-15-24-15-7 0-14 3-18 8-2 2-4 5-5 7z" fill="#5A3A29"/>
<circle cx="37" cy="56" r="2.6" fill="#F2B84B"/><circle cx="83" cy="56" r="2.6" fill="#F2B84B"/>
<path d="M46 45q5-3 10 0M64 45q5-3 10 0" fill="none" stroke="#3B2618" stroke-width="1.8" stroke-linecap="round"/>
<circle cx="51" cy="51" r="2.6" fill="#1E2A38"/><circle cx="69" cy="51" r="2.6" fill="#1E2A38"/>
<path d="M52 61q8 6 16 0" fill="none" stroke="#C0392B" stroke-width="2.6" stroke-linecap="round"/>
<circle cx="45" cy="58" r="3.5" fill="#F2A08A" opacity=".6"/><circle cx="75" cy="58" r="3.5" fill="#F2A08A" opacity=".6"/>
<rect x="76" y="86" width="22" height="26" rx="3" fill="#FFFFFF" stroke="#F2B84B" stroke-width="2.5"/>
<path d="M80 94h14M80 100h14M80 106h9" stroke="#5B6B7C" stroke-width="2"/>
</svg>"""

CSS_AVATAR_SEGUIMIENTO = """
#aviso-seguimiento{position:fixed;top:64px;right:18px;z-index:999991;display:flex;align-items:flex-start;gap:8px;
 max-width:min(360px, calc(100vw - 16px));font-family:"Source Sans Pro",sans-serif;pointer-events:none;}
#aviso-seguimiento img{width:76px;height:76px;flex:0 0 76px;order:2;cursor:pointer;pointer-events:auto;
 filter:drop-shadow(0 3px 6px rgba(0,0,0,.25));animation:seg-saludo 2.4s ease-in-out infinite;}
#aviso-seguimiento .globo{position:relative;order:1;flex:1 1 auto;min-width:0;background:#FDF0F6;color:#1E2A38;border:2px solid #C2185B;
 border-radius:12px;padding:9px 12px;font-size:14px;line-height:1.4;box-shadow:0 4px 14px rgba(0,0,0,.18);margin-top:8px;
 pointer-events:auto;transition:opacity .5s ease, transform .5s ease, visibility .5s;}
#aviso-seguimiento .globo::after{content:"";position:absolute;right:-11px;top:22px;border:9px solid transparent;
 border-left-color:#C2185B;border-right:0;}
#aviso-seguimiento .globo b{color:#8E3B6B;}
#aviso-seguimiento .globo a{display:inline-block;margin-top:6px;background:#C2185B;color:#fff !important;
 text-decoration:none;font-weight:700;padding:5px 10px;border-radius:6px;}
#aviso-seguimiento .globo a:hover{background:#8E1046;}
#aviso-seguimiento .globo .nota{display:block;margin-top:5px;font-size:11.5px;color:#5B6B7C;font-style:italic;}
#aviso-seguimiento.oculto .globo{opacity:0;visibility:hidden;transform:translateX(24px);}
@keyframes seg-saludo{0%,100%{transform:translateY(0);}50%{transform:translateY(-6px);}}
@media (max-width:768px){#aviso-seguimiento{top:58px;right:8px;max-width:min(270px, calc(100vw - 16px));}
 #aviso-seguimiento img{width:54px;height:54px;flex-basis:54px;}
 #aviso-seguimiento .globo{font-size:12.5px;padding:7px 9px;}}
"""

def avatar_seguimiento():
    """Avatar femenino arriba a la derecha con el recordatorio del registro de seguimiento de la visita de campo."""
    import streamlit.components.v1 as components
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_LIDER_SVG.encode("utf-8")).decode("ascii")
    url = url_seguimiento()
    boton = (f"<a href='{esc(url)}' target='_blank' rel='noopener noreferrer'>Abrir el registro de seguimiento ↗</a>"
             if url else "")
    contenido = (f"<img src='{img}' alt='Asistente' title='Pulse para ver el recordatorio del registro de seguimiento'>"
                 "<div class='globo'><b>¡Hola, líder de calidad! 📋</b><br>Después de cada <b>visita de campo</b>, "
                 f"complete el <b>registro de seguimiento</b>.<br>{boton}"
                 "<span class='nota'>Este mensaje se oculta en unos segundos; pulse mi imagen para "
                 "verlo otra vez.</span></div>")
    with st.sidebar:
        components.html("""<script>(function(){try{
 const d=window.parent.document;
 if(d.getElementById('aviso-seguimiento')) return;
 const est=d.createElement('style'); est.textContent=%s; d.head.appendChild(est);
 const el=d.createElement('div'); el.id='aviso-seguimiento'; el.innerHTML=%s; d.body.appendChild(el);
 let t=null;
 const ocultar=()=>{clearTimeout(t); el.classList.add('oculto');};
 const mostrar=()=>{el.classList.remove('oculto'); clearTimeout(t); t=setTimeout(ocultar,%d);};
 el.querySelector('img').addEventListener('click',()=>{el.classList.contains('oculto')?mostrar():ocultar();});
 mostrar();
}catch(err){}})();</script>""" % (json.dumps(CSS_AVATAR_SEGUIMIENTO), json.dumps(contenido),
                                  SEGUNDOS_SEGUIMIENTO * 1000), height=0)

def pedir_archivos():
    """Pantalla del paso 3. Devuelve (libro, autoevaluación, nombre, tipo) al pulsar «Continuar» con los dos
    archivos válidos, del mismo CE y con el tipo de revisión elegido; si no, None (los errores se muestran en pantalla)."""
    st.markdown("<div class='paso'><b>Paso 3 · Archivos del Centro Escolar</b>"
                "Los dos archivos son obligatorios: suba cada Excel (.xlsx), indique "
                "qué autoevaluación revisa y pulse «Continuar».</div>",
                unsafe_allow_html=True)
    avatar_recordatorio(st.session_state.get("w_tipo_revision"))   # recordatorio del punto 3 (más abajo)
    st.markdown("<div class='interes-titulo'>1. Subir archivo de indicadores del Centro Escolar (obligatorio)</div>",
                unsafe_allow_html=True)
    elegir_indicadores = origen_archivo("indicadores", con_ejemplo=True)
    st.markdown("<div class='interes-titulo'>2. Subir autoevaluación del Centro Escolar (obligatorio)</div>",
                unsafe_allow_html=True)
    st.caption("Archivo con las hojas «A-B Datos» y «Datos de métricas». Debe corresponder al mismo "
               "Centro Escolar (mismo código).")
    elegir_auto = origen_archivo("autoevaluacion")
    st.markdown("<div class='interes-titulo'>3. ¿Qué autoevaluación está revisando?</div>", unsafe_allow_html=True)
    tipo = st.radio("Tipo de revisión", list(TIPOS_REVISION), format_func=TIPOS_REVISION.get, key="w_tipo_revision",
                    label_visibility="collapsed", index=None)        # sin opción marcada: el usuario debe elegir
    if tipo is None:
        st.markdown("<div class='veredicto mal'>🔔 <b style='display:inline'>Recordatorio:</b> seleccione si la "
                    "autoevaluación que va a revisar es la <b style='display:inline'>Inicial</b> o la "
                    "<b style='display:inline'>Corregida</b>. Es obligatorio.</div>",
                    unsafe_allow_html=True)
    st.caption("Cargue primero la autoevaluación inicial (con posibles inconsistencias) y, cuando el equipo directivo "
               "la corrija, vuelva a cargarla como «Corregida». Así supervisión ve el antes y el después.")
    if not st.button("Continuar", type="primary", icon=":material/arrow_forward:"):
        return None
    try:
        contenido, nombre = elegir_indicadores()
        if not contenido:
            st.error("Falta el paso 1: suba el archivo de indicadores del Centro Escolar.")
            return None
        libro = cargar_libro(contenido, nombre)
    except Exception as e:
        st.error(f"Archivo de indicadores: {e}")
        return None
    auto, nombre_auto = None, ""
    try:
        contenido, nombre_auto = elegir_auto()
        if not contenido:
            st.error("Falta el punto 2: suba la autoevaluación del Centro Escolar. Es obligatoria.")
            return None
        auto = leer_autoevaluacion(contenido)
    except Exception as e:
        st.error(f"Autoevaluación: {e}")
        return None
    if tipo is None:
        st.error("Falta el punto 3: indique si la autoevaluación que está revisando es la Inicial o la Corregida.")
        return None
    if auto and not concordancia_autoevaluacion(libro, auto)[0]:
        st.error(f"La autoevaluación corresponde a «{auto['nombre'] or 'sin nombre'}» (código "
                 f"{auto['codigo'] or 'sin código'}), pero el archivo de indicadores es de "
                 f"{libro['centro'] or 'otro CE'}. Revise que ambos archivos sean del mismo Centro Escolar.")
        mostrar_ab_inconsistente(libro, auto, nombre_auto)
        return None
    return libro, auto, nombre_auto, tipo

def mostrar_ab_inconsistente(libro, auto, nombre_archivo):
    """Imagen tipo Excel de la hoja «A-B Datos» de la autoevaluación con las celdas del nombre y del código del CE
    resaltadas (vacías o que no coinciden con el archivo de Indicadores) y la indicación para el líder de calidad."""
    m = auto.get("muestra_ab")
    if not m:
        return
    codigo_ind = codigo_ce(libro)
    nombre_ind = libro.get("centro", "").split("—")[-1].strip()
    def revisar(clave, valor):
        if vacio(valor):
            return "vacia", "vacía"
        if clave == "codigo":
            ok = valor.replace(" ", "").split(".")[0] == codigo_ind
        else:
            ok = concordancia_autoevaluacion(libro, {**auto, "codigo": codigo_ind, "nombre": valor})[1]
        return ("correcta", "coincide") if ok else ("diferente", "no coincide")
    marcas = {}                                          # (fila, letra) -> (clase, texto)
    for clave, (f, c) in m["pos"].items():
        valor = next((t[c - 1] for r, t in m["filas"] if r == f), "")
        marcas[(f, get_column_letter(c))] = revisar(clave, valor)
    cab = "".join(f"<th>{l}</th>" for l in m["cols"])
    cuerpo = ""
    for r, textos in m["filas"]:
        tds = ""
        for l, t in zip(m["cols"], textos):
            clase, nota = marcas.get((r, l), ("", ""))
            contenido = esc(recortar(t, 40)) if t else ""
            if clase:
                contenido = (f"{contenido or '&nbsp;'}<span class='ab-nota'>{'⚠️ ' if clase != 'correcta' else '✔ '}"
                             f"{esc(nota)}</span>")
            tds += f"<td class='ab-{clase}'>{contenido}</td>" if clase else f"<td>{contenido}</td>"
        cuerpo += f"<tr><th>{r}</th>{tds}</tr>"
    (fn, cn), (fc, cc) = m["pos"]["nombre"], m["pos"]["codigo"]
    celda_n, celda_c = f"{get_column_letter(cn)}{fn}", f"{get_column_letter(cc)}{fc}"
    st.markdown(
        f"<div class='ab-caja'><div class='ab-titulo'>📄 {esc(nombre_archivo or 'Autoevaluación')} · hoja "
        f"«{esc(m['hoja'])}»</div><div class='muestra-cont'><table class='muestra ab-muestra'><thead><tr><th></th>"
        f"{cab}</tr></thead><tbody>{cuerpo}</tbody></table></div>"
        f"<div class='ab-leyenda'><span class='ab-cuadro ab-vacia'></span>vacía "
        f"<span class='ab-cuadro ab-diferente'></span>no coincide con Indicadores "
        f"<span class='ab-cuadro ab-correcta'></span>coincide</div></div>", unsafe_allow_html=True)
    st.markdown(
        f"<div class='veredicto mal'>👉 <b style='display:inline'>Indicación para el líder de calidad:</b> en la hoja "
        f"«{esc(m['hoja'])}» del instrumento de autoevaluación, los datos del Centro Escolar están vacíos o no coinciden "
        f"con el archivo de Indicadores. Revise esa información con el equipo directivo y vuelva a cargar la autoevaluación:"
        f"<ul><li><b style='display:inline'>{celda_n} · Nombre del CE:</b> {esc(nombre_ind or '—')}</li>"
        f"<li><b style='display:inline'>{celda_c} · Código de infraestructura:</b> {esc(codigo_ind or '—')}</li>"
        f"<li>Guarde el archivo y súbalo otra vez en el punto <b style='display:inline'>2. Subir autoevaluación del "
        f"Centro Escolar</b> (pulse la «x» del archivo actual y suba el corregido); luego pulse «Continuar».</li></ul>"
        f"</div>", unsafe_allow_html=True)

# Imagen tipo Excel de los textos y prioridades pendientes de la autoevaluación (ver A.6e) ---------------------------
# {clave de tabla: (título, columnas que se muestran, {campo obligatorio: nota si falta}, regla en texto)}
SECCIONES_TEXTOS = {
    "C": ("Hoja «C Matriz» · C. Matriz de valoración por subcategoría",
          ["codigo", "subcategoria", "resultado", "nivel", "evidencia", "prioridad"],
          {"evidencia": "falta texto", "prioridad": "falta Sí o No"},
          "En las subcategorías con Nivel del CE 1 o 2 es obligatorio escribir la «Evidencia y razón del nivel» y elegir "
          "«Sí» o «No» en «Prioridad en el plan». En los niveles 3 y 4 es opcional. Excepción: en C2.3 Remediación no "
          "se exigen, aunque esté en nivel 1 o 2 (estos CE no impartirán Remediación para toda el aula en 2027)."),
    "F1": ("Hoja «F Análisis» · F.1 Brechas priorizadas (nivel 1 y luego nivel 2)",
           ["codigo", "subcategoria", "nivel", "resultado", "causa", "posibles"],
           {"causa": "falta texto", "posibles": "falta texto"},
           "Estas brechas pasan a la matriz del plan de mejora: en cada una se debe escribir la «Causa principal "
           "identificada» y las «Posibles acciones». Excepción: si aparece C2.3 Remediación, no se exigen (no aplica "
           "incluir acciones de mejora para Remediación en 2027)."),
    "F2": ("Hoja «F Análisis» · F.2 Buenas prácticas para documentar y transferir (nivel 4)",
           ["codigo", "subcategoria", "nivel", "practica", "como se sostiene"],
           {"practica": "falta texto", "como se sostiene": "falta texto"},
           "En cada buena práctica se debe escribir la «Práctica que explica el resultado» y «Cómo se sostiene sin "
           "acompañamiento»."),
}

def valor_textos(clave, v):
    """Texto de una celda para la imagen: resultado como %, textos largos recortados."""
    if clave == "resultado":
        n = a_numero(v)
        return formatear(round(n * 100, 1)) + " %" if es_numero(n) else v
    return recortar(v, 42 if clave == "subcategoria" else 60)

def html_tabla_textos(tabla, columnas, requeridas, filas):
    """Tabla tipo Excel: letras de columna, fila de encabezado del archivo y las filas elegidas; las celdas obligatorias
    vacías en rojo («⚠️ falta…»), las obligatorias escritas en verde y las opcionales vacías en gris («opcional»)."""
    letras = tabla["letras"]
    cab = "".join(f"<th>{esc(letras[k])}</th>" for k in columnas)
    enc = "".join(f"<td class='ab-enc' title='{esc(tabla['encabezados'][k])}'>{esc(recortar(tabla['encabezados'][k], 45))}</td>"
                  for k in columnas)
    cuerpo = f"<tr><th>{tabla['fila_enc']}</th>{enc}</tr>"
    for f in filas:
        tds = ""
        for k in columnas:
            texto = esc(valor_textos(k, f["valores"][k]))
            if k in requeridas and k in f["faltas"]:
                tds += (f"<td class='ab-vacia'>{texto or '&nbsp;'}<span class='ab-nota'>⚠️ {requeridas[k]}</span></td>")
            elif k in requeridas and f["obligatorio"]:
                tds += f"<td class='ab-correcta'>{texto}</td>"
            elif k in requeridas and not texto:
                nota = ("no aplica (C2.3)" if f.get("exenta") else
                        "opcional" if f["nivel"] in (3, 4) else "no aplica")
                tds += f"<td class='ab-opcional'><span class='ab-nota'>{nota}</span></td>"
            else:
                tds += f"<td>{texto}</td>"
        cuerpo += f"<tr><th>{f['fila']}</th>{tds}</tr>"
    return (f"<div class='muestra-cont'><table class='muestra ab-muestra'><thead><tr><th></th>{cab}</tr></thead>"
            f"<tbody>{cuerpo}</tbody></table></div>")

SECCION_TEXTOS = "📝 Autoevaluación: textos y prioridades (C Matriz y F Análisis)"   # entrada aparte en «Hojas del archivo»

def resumen_textos(auto):
    """(celdas sin completar, filas con faltantes) de la autoevaluación, o None si no se pudo revisar."""
    textos = (auto or {}).get("textos")
    if not textos:
        return None
    filas = [f for t in textos.values() if t for f in t["filas"] if f["faltas"]]
    return sum(len(f["faltas"]) for f in filas), len(filas)

def titulo_textos(auto):
    n = resumen_textos(auto)
    if n is None:
        return "📝 Textos y prioridades de la autoevaluación (C Matriz y F Análisis): no se pudieron revisar"
    return ("📝 Textos y prioridades de la autoevaluación (C Matriz y F Análisis): "
            + (f"⚠️ {n[0]} celda{'s' if n[0] != 1 else ''} sin completar" if n[0] else "✅ completos"))

def indicaciones_textos(tabla, faltan):
    """Líneas de la indicación para el líder de calidad: qué escribir o elegir en cada fila y en qué celda."""
    lineas = []
    for f in faltan:
        que = " y ".join(f"{'elegir «Sí» o «No» en' if k == 'prioridad' else 'escribir'} «{tabla['encabezados'][k]}» "
                         f"(celda {tabla['letras'][k].split(':')[0]}{f['fila']})" for k in f["faltas"])
        lineas.append((f"Fila {f['fila']} · {f['valores']['codigo']} (nivel {f['nivel']}):", f"{que}."))
    return lineas

def avatar_sin_acciones(textos):
    """Avatar (como el de los avisos por categoría) con la indicación de C2.3 Remediación (NOTA_SIN_ACCIONES) y, si en
    esta autoevaluación C2.3 está en nivel 1 o 2 en la C Matriz o en F.1, dónde se marcó «no aplica»."""
    donde = []
    for clave_t, hoja in (("C", "C Matriz"), ("F1", "F.1 Brechas priorizadas")):
        for f in ((textos or {}).get(clave_t) or {}).get("filas", []):
            if f["valores"].get("codigo") in SUBCATEGORIAS_SIN_ACCIONES and f["nivel"] in (1, 2):
                donde.append(f"{hoja} (fila {f['fila']}, nivel {f['nivel']})")
    caso = (f"<span class='caso' style='color:#0E6655'>👉 En esta autoevaluación C2.3 está en {esc(' y '.join(donde))}: "
            "sus celdas vacías se marcan «no aplica (C2.3)» y no cuentan como faltantes.</span>" if donde else "")
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_AVISO_SVG.encode("utf-8")).decode("ascii")
    st.markdown(f"<div class='avatar-aviso'><div class='cont'><img src='{img}' alt='Asistente'><div class='globo'>"
                f"<b>Indicación para el líder de calidad 📌</b><br>{esc(NOTA_SIN_ACCIONES)}{caso}</div></div></div>",
                unsafe_allow_html=True)

def contenido_textos(auto, nombre_archivo, clave):
    """Imagen tipo Excel de dónde faltan textos o la prioridad (Sí/No) en la C Matriz (niveles 1 y 2), F.1 Brechas
    priorizadas y F.2 Buenas prácticas, con la indicación para el líder de calidad. Por defecto solo las filas con
    faltantes; con el interruptor, la tabla completa. «clave» distingue el interruptor de cada lugar donde se dibuja
    (sección de la lista de hojas y ventana del resumen de concordancia)."""
    textos = (auto or {}).get("textos")
    if not textos:
        st.caption("No se pudieron revisar las hojas «C Matriz» y «F Análisis» de la autoevaluación.")
        return
    st.caption(f"Archivo: {nombre_archivo or 'autoevaluación'}. Se revisa que el equipo directivo haya escrito los "
               "textos y elegido la prioridad donde el instrumento lo exige. No se revisa si el contenido es adecuado.")
    avatar_sin_acciones(textos)                 # C2.3 Remediación: no se exigen acciones de mejora (2027)
    completo = st.toggle("Mostrar las tablas completas (no solo las filas con faltantes)", key=f"w_textos_completo_{clave}")
    for clave_t, (titulo_t, columnas, requeridas, regla) in SECCIONES_TEXTOS.items():
        tabla = textos.get(clave_t)
        st.markdown(f"<div class='ab-titulo'>📄 {esc(titulo_t)}</div>", unsafe_allow_html=True)
        st.caption(regla)
        if not tabla:
            st.caption("No se encontró esta tabla en el archivo de autoevaluación.")
            continue
        if not tabla["filas"]:
            st.caption("La tabla no tiene filas: no hay subcategorías en "
                       + ("nivel 1 o 2." if clave_t == "F1" else "nivel 4." if clave_t == "F2" else "la matriz."))
            continue
        faltan = [f for f in tabla["filas"] if f["faltas"]]
        if not faltan:
            st.markdown("<div class='veredicto bien'>✅ Completo: no faltan textos ni prioridades en esta tabla."
                        "</div>", unsafe_allow_html=True)
            if not completo:
                continue
        st.markdown(html_tabla_textos(tabla, columnas, requeridas, tabla["filas"] if completo else faltan),
                    unsafe_allow_html=True)
        if faltan:
            lista = "".join(f"<li><b style='display:inline'>{esc(a)}</b> {esc(b)}</li>"
                            for a, b in indicaciones_textos(tabla, faltan))
            st.markdown(f"<div class='veredicto mal'>👉 <b style='display:inline'>Indicación para el líder de calidad:"
                        f"</b> pida al equipo directivo completar en la hoja «{esc(tabla['hoja'])}»:<ul>{lista}</ul>"
                        "</div>", unsafe_allow_html=True)
    st.markdown("<div class='ab-leyenda'><span class='ab-cuadro ab-vacia'></span>falta (obligatorio) "
                "<span class='ab-cuadro ab-correcta'></span>completo <span class='ab-cuadro ab-opcional'></span>"
                "opcional o no aplica</div>", unsafe_allow_html=True)

def mostrar_seccion_textos(auto, nombre_archivo):
    """Sección aparte de la lista «Hojas del archivo» (SECCION_TEXTOS)."""
    st.markdown(f"<p class='ind-titulo'>{esc(SECCION_TEXTOS)}</p><p class='ind-info'>Revisión de la autoevaluación del "
                "Centro Escolar: textos y prioridades que el equipo directivo debe completar.</p>", unsafe_allow_html=True)
    n = resumen_textos(auto)
    if n and n[0]:
        st.markdown(f"<div class='veredicto mal'>⚠️ <b style='display:inline'>{n[0]} celda{'s' if n[0] != 1 else ''} sin "
                    f"completar</b> en {n[1]} fila{'s' if n[1] != 1 else ''}.</div>", unsafe_allow_html=True)
    elif n:
        st.markdown("<div class='veredicto bien'>✅ La C Matriz, F.1 y F.2 tienen todos los textos y prioridades que "
                    "el instrumento exige.</div>", unsafe_allow_html=True)
    contenido_textos(auto, nombre_archivo, "seccion")

def aviso_textos(auto):
    """Línea en la parte de arriba de «Revisión del CE» que lleva a la sección aparte de la lista de hojas."""
    n = resumen_textos(auto)
    if n and n[0]:
        st.markdown(f"<div class='veredicto mal'>📝 <b style='display:inline'>Autoevaluación: {n[0]} "
                    f"celda{'s' if n[0] != 1 else ''} sin completar</b> en la C Matriz y F Análisis (textos o prioridad "
                    f"Sí/No). Véalas en <b style='display:inline'>«{esc(SECCION_TEXTOS)}»</b>, al final de la lista "
                    "«Hojas del archivo» de la barra lateral.</div>", unsafe_allow_html=True)

def _sincronizar(origen, destino):
    st.session_state[destino] = st.session_state[origen]

def elegir_hoja(libro, estado=None, auto=None):
    """Lista de hojas en la barra lateral y, en celulares, un selector arriba de la ficha.
    Ambos controles están sincronizados. Con «estado» (concordancia_por_hoja) cada hoja comparada
    lleva ✅ si concuerda o ❌ si tiene datos sin concordancia. Con la autoevaluación, al final se agrega la sección
    aparte SECCION_TEXTOS (❌ si faltan textos o prioridades; entre paréntesis, las celdas sin completar)."""
    nombres = list(libro["hojas"])
    textos = resumen_textos(auto)
    if textos is not None:
        nombres.append(SECCION_TEXTOS)
    if st.session_state.get("hoja_lateral") not in nombres:
        st.session_state["hoja_lateral"] = st.session_state["hoja_movil"] = nombres[0]
    estado = estado or {}
    def marca(n):
        return "" if n not in estado else ("❌ " if estado[n] else "✅ ")
    def etiqueta(n):
        if n == SECCION_TEXTOS:
            return f"{'❌' if textos[0] else '✅'} {n}  ({textos[0]})"
        return f"{marca(n)}{n}  ({len(libro['hojas'][n]['filas'])})"
    st.sidebar.header("Hojas del archivo")
    st.sidebar.radio("Hoja", nombres, key="hoja_lateral", label_visibility="collapsed", format_func=etiqueta,
                     on_change=_sincronizar, args=("hoja_lateral", "hoja_movil"))
    with st.container(key="nav_movil"):
        st.selectbox("Hoja", nombres, key="hoja_movil", format_func=etiqueta,
                     on_change=_sincronizar, args=("hoja_movil", "hoja_lateral"))
    return st.session_state["hoja_lateral"]

# B.3 Ficha del indicador ----------------------------------------------------
def mostrar_ficha(libro, hoja, verif=None):
    cod = codigo_de_hoja(hoja["nombre"])
    ind = libro["indicadores"].get(cod) if cod else None
    if not ind:
        st.markdown(f"<p class='ind-titulo'>{esc(hoja['nombre'])}</p>"
                    f"<p class='ind-info'>{esc(' · '.join(hoja['notas'][:2]) or 'Hoja de datos')}</p>",
                    unsafe_allow_html=True)
        if hoja["nombre"] in DATOS_INTERES:
            mostrar_datos_interes(hoja, verif)
        return
    def campo(prueba):
        return formatear(next((v for k, v in ind.items() if prueba(quitar_acentos(k))), ""))
    sub = campo(lambda k: "subcategoria" in k)
    st.markdown(
        f"<p class='ind-titulo'>{esc(cod)} · {esc(sub)}</p>"
        f"<p class='ind-info'>Componente del PME: {esc(campo(lambda k: 'componente' in k))} &nbsp;|&nbsp; "
        f"Código: {esc(cod)} &nbsp;|&nbsp; Métrica: {esc(campo(lambda k: k == 'metrica'))}</p>",
        unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    for col, titulo, texto in (
            (col1, "Métrica disponible", campo(lambda k: "metrica disponible" in k)),
            (col2, "Cálculo de la métrica para la autoevaluación", campo(lambda k: "calculo de la metrica" in k))):
        col.markdown(f"<div class='caja-titulo'>{titulo}</div>"
                     f"<div class='caja-texto' style='height:{ALTO_TEXTO_METRICA}px'>{esc(texto or '—')}</div>",
                     unsafe_allow_html=True)

    niveles = "".join(
        f"<div class='nivel' style='background:{COLORES['nivel' + n]}'><b>Nivel {n}</b>{esc(formatear(ind[n]))}</div>"
        for n in ("1", "2", "3", "4") if n in ind and not vacio(ind[n]))
    if niveles:
        st.markdown(f"<div class='rubrica'>{niveles}</div>", unsafe_allow_html=True)

    mostrar_datos_interes(hoja, verif)

def marca_verificacion(verif, hoja, celda):
    """Línea bajo la tarjeta con el resultado de la verificación contra el consolidado."""
    if not verif or (hoja, celda) not in verif["por_celda"]:
        return ""
    estado, texto_con = verif["por_celda"][(hoja, celda)]
    if estado == "ok":
        return "<div class='verif ok'>✔ coincide con el consolidado</div>"
    if estado == "dif":
        return f"<div class='verif dif'>✖ consolidado: {esc(texto_con)}</div>"
    if estado == "director":
        return "<div class='verif nd'>dato del Director: no se compara con el consolidado</div>"
    if estado == "falta_con":
        return "<div class='verif ok'>✔ falta en el consolidado, pero coincide con la autoevaluación</div>"
    if estado == "vacio_con":
        return "<div class='verif dif'>✖ consolidado: sin dato</div>"
    return f"<div class='verif nd'>consolidado: {esc(texto_con)}</div>"

def mostrar_datos_interes(hoja, verif=None):
    st.markdown("<div class='interes-titulo'>Datos de interés para autoevaluación</div>", unsafe_allow_html=True)
    datos = leer_datos_interes(hoja)
    if not datos:
        st.markdown("<div class='pendiente'>Pendiente: aún no se han definido los datos de interés "
                    "para esta hoja.</div>", unsafe_allow_html=True)
        return
    tarjetas = "".join(
        f"<div class='tarjeta'><div class='t'>{esc(t)}</div>"
        + (f"<div class='d'>{esc(d)}</div>" if d else "")
        + f"<div class='v{' largo' if len(v) > 14 else ''}'>{esc(v)}</div><div class='c'>{'celda ' + esc(c) if c else 'dato por completar'}</div>"
        + marca_verificacion(verif, hoja["nombre"], c) + "</div>"
        for t, v, c, d in datos)
    st.markdown(f"<div class='tarjetas'>{tarjetas}</div>", unsafe_allow_html=True)

# B.3b Consolidado de corroboración ------------------------------------------
def leer_secreto(clave):
    try:
        return str(st.secrets.get(clave, "")).strip()
    except Exception:
        return ""

@st.cache_resource(show_spinner=False)
def ultimo_consolidado():
    """Última copia del consolidado que se leyó bien (compartida por todas las sesiones). Si Drive falla en un momento,
    se usa esta copia para que ese usuario no vea resultados distintos (sin consolidado) a los de los demás."""
    return {}

def obtener_consolidado():
    """Consolidado desde Secrets (consolidado_drive = link de Drive, o consolidado_ruta = archivo local)
    o, si no está configurado, subido en la barra lateral. Devuelve {hoja: filas} o None."""
    st.sidebar.header("Consolidado de corroboración")
    link, ruta = leer_secreto("consolidado_drive"), leer_secreto("consolidado_ruta")
    if ruta and not os.path.isabs(ruta):
        ruta = os.path.join(CARPETA, ruta)
    try:
        if link:
            try:
                contenido = descargar_de_drive(link)
                consolidado = leer_consolidado(contenido)
                ultimo_consolidado()["drive"] = (contenido, consolidado, time.time())
            except Exception as e:
                copia = ultimo_consolidado().get("drive")
                if not copia:
                    raise
                contenido, consolidado, cuando = copia
                st.sidebar.warning(f"No se pudo descargar el consolidado en este momento ({e}). Se usa la última copia "
                                   f"leída hace {max(1, round((time.time() - cuando) / 60))} min.")
            if es_cifrado(contenido):
                st.sidebar.caption("✔ Cargado desde Google Drive (cifrado; configurado en Secrets).")
            else:
                st.sidebar.warning("El consolidado de Google Drive NO está cifrado: cualquier persona con el "
                                   "link puede abrirlo. Súbalo cifrado con cifrar_consolidado.py.")
            return consolidado
        if ruta and os.path.exists(ruta):
            with open(ruta, "rb") as f:
                contenido = f.read()
            consolidado = leer_consolidado(contenido)
            st.sidebar.caption(f"✔ Cargado desde archivo local{' cifrado' if es_cifrado(contenido) else ''} "
                               "(configurado en Secrets).")
            return consolidado
    except Exception as e:
        st.sidebar.error(f"No se pudo leer el consolidado: {e}")
        st.session_state["_consolidado_fallo"] = True
        return None
    subido = st.sidebar.file_uploader("Subir consolidado (.xlsx o .cifrado)", type=["xlsx", "cifrado"],
                                      key="consolidado_subido",
                                      help="Excel con todos los CE (p. ej. «Consolidado Autoevaluación CE») "
                                           "o su versión cifrada (requiere consolidado_clave en Secrets).")
    if not subido:
        st.sidebar.caption("Suba el consolidado para verificar los datos de interés.")
        return None
    try:
        return leer_consolidado(subido.getvalue())
    except Exception as e:
        st.sidebar.error(f"No se pudo leer el consolidado: {e}")
        return None

def filas_hoja(verif, nombre_hoja, comparacion=None):
    """Filas de la verificación de una hoja: las de los datos de interés (DATOS_INTERES) y, al final, los datos de la
    autoevaluación cuya celda del archivo de Indicadores no es un dato de interés (p. ej. C2.5: «Docentes con TEACH
    inicial y TEACH final» está en J5, y los datos de interés son K5 y F5). Sin ellas, la tabla no mostraba ese dato
    aunque estuviera mal escrito. Formato: (hoja, título, celda, valor Indicadores, valor Consolidado, estado)."""
    filas = [f for f in (verif or {}).get("filas", []) if f[0] == nombre_hoja]
    datos_auto = (comparacion or {}).get(codigo_de_hoja(nombre_hoja))
    if not filas or not datos_auto or datos_auto["hoja"] != nombre_hoja:
        return filas
    vistas, conf_di = {f[2] for f in filas}, DATOS_INTERES.get(nombre_hoja, {})
    for etq, va, celda, ra, ea, rc, ec in datos_auto["filas"]:
        if not celda or not re.fullmatch(r"[A-Z]{1,3}\d+", celda) or celda in vistas or ra[0] != "valor":
            continue
        fmt = formato_dato(conf_di, celda)
        texto_i = texto_valor(ra[1], *fmt) or "—"
        if rc[0] == "valor":
            estado = ("ok" if valores_iguales(ra[1], rc[1]) else
                      "vacio_con" if sin_valor(rc[1]) and not sin_valor(ra[1]) else "dif")
            texto_c = texto_valor(rc[1], *fmt) or "—"
        else:
            estado, texto_c = "no_encontrado", ESTADOS_AUTO.get(rc[0], ("—",))[0].lstrip("— ")
        if estado in ("no_encontrado", "vacio_con") and ea == "ok":
            estado = "falta_con"                         # igual que ajustar_falta_consolidado
        filas.append((nombre_hoja, etq, celda, texto_i, texto_c, estado))
        vistas.add(celda)
    return filas

def preparar_verificacion(verif, nombre_hoja, comparacion=None):
    """Cuadro «Verificación con el consolidado» de una hoja: valor del archivo de Indicadores, lo escrito en
    la Autoevaluación (si se cargó y tiene un dato equivalente) y el Consolidado. Autoevaluación y
    Consolidado se pintan de verde si coinciden con Indicadores y de rojo si no.
    Devuelve (etiqueta, hay diferencias, tabla HTML) o None si la hoja no tiene datos de interés."""
    filas = filas_hoja(verif, nombre_hoja, comparacion)
    if not filas:                                       # hoja sin datos de interés (anexos, descripción…)
        return None
    # celda del archivo de Indicadores -> (valor en la autoevaluación, estado frente a Indicadores, conf)
    cod = codigo_de_hoja(nombre_hoja)
    datos_auto = (comparacion or {}).get(cod)
    por_celda_auto = {}
    if datos_auto and datos_auto["hoja"] == nombre_hoja:
        for etq, va, celda, ra, ea, rc, ec in datos_auto["filas"]:
            if celda:
                por_celda_auto[celda] = (va, ea, datos_auto["conf"])
    ok_c = sum(1 for f in filas if f[5] == "ok")
    dif_c = sum(1 for f in filas if f[5] in ("dif", "vacio_con"))
    dir_c = sum(1 for f in filas if f[5] == "director")
    falta_c = sum(1 for f in filas if f[5] == "falta_con")     # falta en el consolidado, pero concuerda (no es error)
    nd_c = len(filas) - ok_c - dif_c - dir_c - falta_c
    con_auto = [por_celda_auto[f[2]] for f in filas if f[2] in por_celda_auto]
    ok_a = sum(1 for _, e, _ in con_auto if ESTADOS_AUTO[e][1] == "ok")
    dif_a = sum(1 for _, e, _ in con_auto if ESTADOS_AUTO[e][1] == "dif")
    if dir_c == len(filas):
        etiqueta = (f"{'⚠️' if dif_a else '✅'} {TEXTO_DATO_DIRECTOR}")
    elif nd_c == len(filas):
        etiqueta = (f"⚠️ Verificación con el consolidado: el CE {verif['codigo'] or '(sin código)'} "
                    f"no aparece en esta hoja del consolidado")
    else:
        etiqueta = (f"{'⚠️' if dif_c or nd_c or dif_a else '✅'} Verificación con el consolidado: "
                    f"{ok_c} de {len(filas)} datos coinciden con el consolidado"
                    + (f" · {nd_c} no encontrado{'s' if nd_c > 1 else ''}" if nd_c else "")
                    + (f" · {falta_c} falta{'n' if falta_c > 1 else ''} en el consolidado, pero coincide"
                       f"{'n' if falta_c > 1 else ''} con Indicadores y la autoevaluación" if falta_c else ""))
    if con_auto:
        etiqueta += f" · {ok_a} de {len(con_auto)} con la autoevaluación"
    elif comparacion is None:
        etiqueta += " · autoevaluación no cargada"
    cuerpo, filas_tabla = "", []
    for _, t, c, va, vc, e in filas:
        if c in por_celda_auto:
            v_auto, e_auto, conf = por_celda_auto[c]
            clase_a = {"ok": "v-ok", "dif": "v-dif"}.get(ESTADOS_AUTO[e_auto][1], "v-nd")
            texto_a = texto_auto(v_auto, conf)
        else:
            e_auto, clase_a, texto_a = None, "v-nd", "—"
        celda_auto = f"<td class='{clase_a}'>{esc(texto_a)}</td>"
        clase_c = {"ok": "v-ok", "dif": "v-dif", "vacio_con": "v-dif"}.get(e, "v-nd")
        problemas = []
        if e == "falta_con":                             # falta en el consolidado, pero Indicadores = autoevaluación
            estado = "✅ Coincide con la autoevaluación (falta en el consolidado)"
            cuerpo += (f"<tr><td>{esc(t)}</td><td>{esc(c)}</td><td><b>{esc(va)}</b></td>{celda_auto}"
                       f"<td class='v-nd'>{esc(vc)}</td><td>{estado}</td></tr>")
            filas_tabla.append((t, c, va, (texto_a, clase_a), (vc, "v-nd"), estado))
            continue
        if e == "director":
            estado = ("⚠️ Vacío en la autoevaluación" if e_auto and ESTADOS_AUTO[e_auto][1] == "dif"
                      else "✅ Válido: dato del Director (no se compara)")
            cuerpo += (f"<tr><td>{esc(t)}</td><td>{esc(c)}</td><td><b>{esc(va)}</b></td>{celda_auto}"
                       f"<td class='v-nd'>{esc(vc)}</td><td>{estado}</td></tr>")
            filas_tabla.append((t, c, va, (texto_a, clase_a), (vc, "v-nd"), estado))
            continue
        if e == "dif":
            problemas.append("consolidado")
        elif e in ("no_encontrado", "vacio_con"):
            problemas.append("no está en el consolidado")
        if e_auto and ESTADOS_AUTO[e_auto][1] == "dif":
            problemas.append("autoevaluación")
        if not problemas:
            estado = "✅ Coincide"
        elif problemas == ["no está en el consolidado"]:
            estado = "— No está en el consolidado"
        else:
            estado = "❌ Diferente en " + " y ".join(p for p in problemas if p != "no está en el consolidado")
        cuerpo += (f"<tr><td>{esc(t)}</td><td>{esc(c)}</td><td><b>{esc(va)}</b></td>{celda_auto}"
                   f"<td class='{clase_c}'>{esc(vc)}</td><td>{estado}</td></tr>")
        filas_tabla.append((t, c, va, (texto_a, clase_a), (vc, clase_c), estado))
    tabla = ("<div class='tabla-contenedor'><table class='tabla-excel tabla-verif'><thead><tr>"
             "<th>Dato de interés</th><th>Celda</th><th>Indicadores</th><th>Autoevaluación</th>"
             f"<th>Consolidado</th><th>Estado</th></tr></thead><tbody>{cuerpo}</tbody></table></div>")
    return etiqueta, bool(dif_c or dif_a), tabla, filas_tabla

LEYENDA_VERIFICACION = ("Autoevaluación y Consolidado en verde = coinciden con el archivo de Indicadores; "
                        "en rojo = no coinciden; «—» = sin dato equivalente.")
TEXTO_DATO_DIRECTOR = ("Datos proporcionados por el Director del Centro Escolar: no se comparan con Indicadores ni "
                       "Consolidado; cualquier dato escrito en la autoevaluación es válido")

def mostrar_verificacion(verif, nombre_hoja, comparacion=None):
    """Cuadro desplegable de verificación de la hoja seleccionada (abierto si hay diferencias)."""
    cuadro = preparar_verificacion(verif, nombre_hoja, comparacion)
    if not cuadro:
        return
    etiqueta, hay_dif, tabla, _ = cuadro
    with st.expander(etiqueta, expanded=hay_dif):
        st.markdown(tabla, unsafe_allow_html=True)
        st.caption(LEYENDA_VERIFICACION)

# Versión del cuadro para el RESUMEN DE CONCORDANCIA: dice de forma directa qué dato escribió mal el equipo
# directivo en la autoevaluación, cuál es el correcto (Indicadores y Consolidado) y qué debe sugerir el usuario.
CABECERA_RESUMEN = ["Dato de interés", "Celda", "Indicadores", "Consolidado",
                    "Autoevaluación (escrito por el equipo directivo)",
                    "Dato que debe escribirse (según Indicadores y Consolidado)", "Resultado"]
LEYENDA_RESUMEN = ("Rojo = dato erróneo en la autoevaluación (o en el consolidado); verde = coincide. "
                   "«Dato que debe escribirse» es el valor registrado en Indicadores y Consolidado.")

def verificacion_resumen(verif, nombre_hoja, comparacion=None):
    """{"etiqueta", "hay_error", "filas": [[(texto, clase)] por columna de CABECERA_RESUMEN], "tabla" (HTML),
    "indicacion": {"bloque", "corregir": [(dato, escrito, correcto)], "revisar": [texto]}} o None si la hoja
    no tiene datos de interés. clases: ref | v-ok | v-dif | v-nd | v-correcto | ""."""
    filas = filas_hoja(verif, nombre_hoja, comparacion)
    if not filas:
        return None
    cod = codigo_de_hoja(nombre_hoja)
    datos_auto = (comparacion or {}).get(cod)
    por_celda = {}
    if datos_auto and datos_auto["hoja"] == nombre_hoja:
        por_celda = {fa[2]: fa for fa in datos_auto["filas"] if fa[2]}
    conf = datos_auto["conf"] if datos_auto else {}
    filas_t, corregir, revisar = [], [], []
    for _, t, c, va, vc, e in filas:
        fa = por_celda.get(c)
        texto_a, clase_a, debe, clase_debe, correcto = "—", "v-nd", "—", "", "—"
        auto_mal = False
        if fa:
            etq, v_auto, _, ra, ea, rc, ec = fa
            texto_a = "(en blanco)" if vacio(v_auto) else texto_auto(v_auto, conf)
            auto_mal = ESTADOS_AUTO[ea][1] == "dif"
            clase_a = "v-dif" if auto_mal else ("v-ok" if ea == "ok" else "v-nd")
            if ra[0] == "valor":
                correcto = ("dejar en blanco (sin dato)" if es_sin_dato(ra[1]) or (conf.get("sin_dato_valido")
                                                                                    and vacio(ra[1]))
                            else texto_auto(ra[1], conf, True))
        if e == "director":                              # C6.2: dato del Director, no se compara
            if auto_mal:
                resultado = "❌ Vacío en la autoevaluación: el equipo directivo debe escribir el dato"
                debe, clase_debe = "Escribir el dato (cualquier valor es válido)", "v-correcto"
                corregir.append((fa[0], texto_a, "el dato que proporcione el Director"))
            else:
                resultado = "✅ Válido: dato proporcionado por el Director (no se compara)"
                clase_a = "v-ok" if fa else clase_a
        elif e == "falta_con":                           # falta en el consolidado, pero Indicadores = autoevaluación
            resultado = "✅ Correcto: coincide con Indicadores (el dato falta en el Consolidado; no es inconsistencia)"
        elif e == "dif":                                 # Indicadores y Consolidado no coinciden entre sí
            resultado = "⚠️ Indicadores y Consolidado no coinciden: confirme cuál es el dato correcto"
            debe, clase_debe = f"Revisar: Indicadores {va} · Consolidado {vc}", "v-dif"
            revisar.append(f"«{fa[0] if fa else t}»: Indicadores {va} · Consolidado {vc} · "
                           f"autoevaluación {texto_a}.")
        elif auto_mal:
            fuente = ("Indicadores y Consolidado" if e == "ok" else "Indicadores (el Consolidado no tiene el dato)"
                      if e == "vacio_con" else "Indicadores (el CE no está en el consolidado)")
            resultado = f"❌ Dato erróneo en la autoevaluación: no coincide con {fuente}"
            debe, clase_debe = correcto, "v-correcto"
            corregir.append((fa[0], texto_a, correcto))
        elif e in ("no_encontrado", "vacio_con"):
            resultado = "— No está en el consolidado"
        elif fa and ea == "ok":
            resultado = "✅ Correcto: coincide con Indicadores y Consolidado"
        else:
            resultado = "✅ Indicadores y Consolidado coinciden (sin dato en la autoevaluación)"
        clase_c = {"ok": "v-ok", "dif": "v-dif", "vacio_con": "v-dif"}.get(e, "v-nd")
        clase_r = "v-dif" if resultado[0] in "❌⚠" else ""
        filas_t.append([(t, ""), (c, ""), (va, "ref"), (vc, clase_c), (texto_a, clase_a), (debe, clase_debe),
                        (resultado, clase_r)])
    n = len(corregir)
    if n:
        etiqueta = (f"❌ Verificación con el consolidado: el equipo directivo escribió {n} dato"
                    f"{'s erróneos' if n > 1 else ' erróneo'} en la autoevaluación, distinto"
                    f"{'s' if n > 1 else ''} del dato correcto registrado en Indicadores y Consolidado")
    elif all(f[5] == "director" for f in filas):
        etiqueta = TEXTO_DATO_DIRECTOR
    else:
        ok_c = sum(1 for f in filas if f[5] == "ok")
        etiqueta = f"Verificación con el consolidado: {ok_c} de {len(filas)} datos coinciden con el consolidado"
    if revisar:
        etiqueta += f" · ⚠️ {len(revisar)} dato{'s' if len(revisar) > 1 else ''} con Indicadores y Consolidado distintos"
    if comparacion is None:
        etiqueta += " · autoevaluación no cargada"
    cuerpo = "".join(
        "<tr>" + "".join(f"<td class='{cl}'>{'<b>' + esc(tx) + '</b>' if cl in ('ref', 'v-correcto') else esc(tx)}</td>"
                         for tx, cl in fila) + "</tr>" for fila in filas_t)
    tabla = ("<div class='tabla-contenedor'><table class='tabla-excel tabla-verif'><thead><tr>"
             + "".join(f"<th>{esc(h)}</th>" for h in CABECERA_RESUMEN)
             + f"</tr></thead><tbody>{cuerpo}</tbody></table></div>")
    return {"etiqueta": etiqueta, "hay_error": bool(corregir or revisar), "filas": filas_t, "tabla": tabla,
            "indicacion": {"bloque": cod, "corregir": corregir, "revisar": revisar}}

def textos_indicacion(ind):
    """(título, [líneas]) de la indicación para el usuario, o None si no hay nada que corregir."""
    if not ind["corregir"] and not ind["revisar"]:
        return None
    lineas = [f"«{dato}»: escribió {escrito} → debe escribir {correcto}." for dato, escrito, correcto in ind["corregir"]]
    lineas += [f"Antes de sugerir un cambio, confirme el dato correcto de {r}" for r in ind["revisar"]]
    if ind["corregir"] and MAPA_AUTOEVALUACION.get(ind["bloque"], {}).get("dato_director"):
        titulo = (f"👉 Indicación: sugiera al equipo directivo que complete su autoevaluación (hoja «Datos de "
                  f"métricas», bloque {ind['bloque']}) con el dato que proporcione el Director:")
    elif ind["corregir"]:
        titulo = (f"👉 Indicación: sugiera al equipo directivo que corrija su autoevaluación (hoja «Datos de "
                  f"métricas», bloque {ind['bloque']}) y escriba el dato correcto según Indicadores y Consolidado:")
    else:
        titulo = "👉 Indicación: Indicadores y Consolidado no coinciden; confirme el dato correcto antes de sugerir cambios:"
    return titulo, lineas

def mostrar_verificacion_resumen(cuadro):
    st.markdown(f"<div class='verif-resumen {'mal' if cuadro['hay_error'] else ''}'>{esc(cuadro['etiqueta'])}</div>",
                unsafe_allow_html=True)
    st.markdown(cuadro["tabla"], unsafe_allow_html=True)
    ind = textos_indicacion(cuadro["indicacion"])
    if ind:
        lista = "".join(f"<li>{esc(l)}</li>" for l in ind[1])
        st.markdown(f"<div class='veredicto mal'><b style='display:inline'>{esc(ind[0])}</b><ul>{lista}</ul></div>",
                    unsafe_allow_html=True)
    st.caption(LEYENDA_RESUMEN)


# B.3c Archivo de autoevaluación (tercer archivo) ------------------------------
ESTADOS_AUTO = {"ok": ("✅ Coincide", "ok"), "dif": ("❌ Diferente", "dif"),
                "sin_dato": ("— Sin dato en ambos", "nd"), "falta_auto": ("⚠️ Vacío en la autoevaluación", "dif"),
                "ref_vacia": ("— Sin dato de referencia", "nd"), "sin_ref": ("— Sin equivalente", "nd"),
                "no_cargado": ("— Consolidado no cargado", "nd"), "no_encontrado": ("— CE no encontrado", "nd"),
                "director": ("✅ Válido (dato del Director)", "ok")}   # C6.2: no se compara

def mostrar_concordancia(libro, auto, nombre_archivo, codigo_ok, nombre_ok):
    if codigo_ok:
        aviso = "" if nombre_ok else (" <b style='display:inline'>Atención:</b> el nombre no coincide exactamente "
                                      f"con el del archivo del CE ({esc(libro['centro'])}).")
        st.markdown(f"<div class='veredicto {'bien' if nombre_ok else 'mal'}'>✅ Autoevaluación ({esc(nombre_archivo)}) "
                    f"concordante: {esc(auto['nombre'])} · código de infraestructura {esc(auto['codigo'])}.{aviso}</div>",
                    unsafe_allow_html=True)
    else:
        st.markdown(f"<div class='veredicto mal'>❌ La autoevaluación ({esc(nombre_archivo)}) corresponde a "
                    f"«{esc(auto['nombre'] or 'sin nombre')}» (código {esc(auto['codigo'] or 'sin código')}), "
                    f"no al CE cargado ({esc(libro['centro'] or 'sin código')}). No se comparan sus datos.</div>",
                    unsafe_allow_html=True)

def texto_auto(v, conf, es_referencia=False):
    """Valor para mostrar: porcentajes como «82.69 %» (las referencias se pasan a fracción con la escala)."""
    v = a_numero(v)
    if vacio(v):
        return "—"
    if es_numero(v) and conf.get("pct"):
        frac = v / conf.get("escala", 1) if es_referencia else v
        return formatear(round(frac * 100, 2)) + " %"
    return formatear(v)

def linea_referencia(nombre_ref, ref, estado, conf):
    """Línea dentro de la tarjeta: «Indicadores: ✔ 78» / «Consolidado: ✖ 80» / «Consolidado: sin equivalente»."""
    texto_ref = texto_auto(ref[1], conf, True) if ref[0] == "valor" else ""
    if estado == "director":
        return f"<div class='ref nd'>{nombre_ref}: {esc(texto_ref or '—')} (no se compara: dato del Director)</div>"
    if estado == "ok":
        return f"<div class='ref ok'>{nombre_ref}: ✔ {esc(texto_ref)}</div>"
    if ESTADOS_AUTO[estado][1] == "dif":
        return f"<div class='ref dif'>{nombre_ref}: ✖ {esc(texto_ref or '—')}</div>"
    textos = {"sin_dato": "sin dato en ninguno", "ref_vacia": "sin dato", "sin_ref": "sin equivalente",
              "no_cargado": "no cargado", "no_encontrado": "CE no encontrado"}
    return f"<div class='ref nd'>{nombre_ref}: {textos.get(estado, estado)}</div>"

def mostrar_datos_redactados(libro, nombre_hoja, comparacion):
    """Bajo «Datos de interés»: datos que el equipo directivo escribió en la autoevaluación («Datos de
    métricas») para el indicador de la hoja, en tarjetas verdes (concuerdan con el archivo de indicadores
    y el consolidado), rojas (alguna discrepancia) o grises (sin referencia para comparar)."""
    cod = codigo_de_hoja(nombre_hoja)
    if cod not in MAPA_AUTOEVALUACION or hoja_de_indicador(libro, cod) != nombre_hoja:
        return
    st.markdown("<div class='interes-titulo'>Datos redactados por el equipo directivo en la autoevaluación "
                "(hoja «Datos de métricas»)</div>", unsafe_allow_html=True)
    datos = (comparacion or {}).get(cod)
    if not datos:
        aviso = ("No se cargó la autoevaluación del Centro Escolar (paso 3, punto 2). Use «Cambiar archivos» "
                 "en la barra lateral para agregarla." if comparacion is None else
                 f"La autoevaluación no trae datos para {cod}.")
        st.markdown(f"<div class='pendiente'>{aviso}</div>", unsafe_allow_html=True)
        return
    conf, horarios = datos["conf"], datos["conf"].get("horarios")
    nombre_a = "Horarios" if horarios else "Indicadores"
    tarjetas = ""
    for etq, va, celda, ra, ea, rc, ec in datos["filas"]:
        clases = {ESTADOS_AUTO[ea][1], ESTADOS_AUTO[ec][1]}
        color = "discrepa" if "dif" in clases else ("concuerda" if "ok" in clases else "sinref")
        refs = linea_referencia(nombre_a, ra, ea, conf)
        if not horarios:
            refs += linea_referencia("Consolidado", rc, ec, conf)
        valor = texto_auto(va, conf)
        tarjetas += (f"<div class='tarjeta auto {color}'><div class='t'>{esc(etq)}</div>"
                     f"<div class='v{' largo' if len(valor) > 14 else ''}'>{esc(valor)}</div>"
                     f"<div class='c'>{'celda ' + esc(celda) if celda and not horarios else 'sin celda equivalente' if not horarios else 'comparación de horarios'}</div>"
                     f"{refs}</div>")
    st.markdown(f"<div class='tarjetas'>{tarjetas}</div>", unsafe_allow_html=True)
    res = datos["resultado"]
    res_txt = (formatear(round(res * 100, 2)) + " %") if es_numero(res) else (formatear(res) or "—")
    st.markdown(f"<div class='leyenda-auto'><span class='cuadro concuerda'></span>concuerda "
                f"<span class='cuadro discrepa'></span>discrepa <span class='cuadro sinref'></span>sin referencia"
                f" &nbsp;·&nbsp; Estado del dato: <b>{esc(datos['estado_dato'] or '—')}</b> &nbsp;·&nbsp; "
                f"Resultado de la métrica en la autoevaluación: <b>{esc(res_txt)}</b></div>", unsafe_allow_html=True)
    if horarios and not any(f[3][0] == "valor" for f in datos["filas"]):
        st.caption("Para comparar, suba arriba los horarios del Director y del TGE (archivos .xlsx).")

# B.3d Resumen de concordancia por hoja (marcas ✅/❌ en la lista y ventana de resumen) ----------
def concordancia_por_hoja(libro, verif, comparacion):
    """{hoja: [inconsistencias en texto]} solo para las hojas donde se comparó algún dato
    (lista vacía = todo concuerda). Junta la verificación con el consolidado y la autoevaluación."""
    resultado = {}
    for nombre_h, t, celda, va, vc, e in (verif or {}).get("filas", []):
        lista = resultado.setdefault(nombre_h, [])
        if e == "dif":
            lista.append(f"{t} (celda {celda}): Indicadores {va} · Consolidado {vc}")
        elif e == "no_encontrado":
            lista.append(f"{t} (celda {celda}): {vc} en el consolidado")
        elif e == "vacio_con":
            lista.append(f"{t} (celda {celda}): Indicadores {va} · sin dato en el consolidado")
        # «falta_con» (falta en el consolidado, pero Indicadores concuerda con la autoevaluación): no es inconsistencia
    for cod, datos in (comparacion or {}).items():
        if not datos["hoja"]:
            continue
        conf = datos["conf"]
        nombre_a = "Horarios" if conf.get("horarios") else "Indicadores"
        for etq, va, celda, ra, ea, rc, ec in datos["filas"]:
            comparado = [ESTADOS_AUTO[x][1] for x in (ea, ec)]
            if "ok" not in comparado and "dif" not in comparado:
                continue                                  # sin referencia: no cuenta
            lista = resultado.setdefault(datos["hoja"], [])
            if "dif" in comparado:
                lista.append(correccion_autoevaluacion(cod, etq, va, conf, nombre_a, ra, ea, rc, ec))
    return resultado

def correccion_autoevaluacion(cod, etq, va, conf, nombre_a, ra, ea, rc, ec):
    """Texto claro de qué escribió el equipo directivo y qué dato debe colocar según Indicadores/Consolidado.
    Ej.: «Corregir en la autoevaluación (hoja «Datos de métricas», C5.3) «…»: se escribió 15 → debe
    colocarse 0, según Indicadores y Consolidado.»"""
    escrito = "se dejó en blanco" if vacio(va) else f"se escribió {texto_auto(va, conf)}"
    if conf.get("sin_dato_valido") and sin_valor(ra[1]):     # C2.3 sin dato en Indicadores ni Consolidado
        return (f"Corregir en la autoevaluación (hoja «Datos de métricas», {cod}) «{etq}»: {escrito} → debe dejarse "
                f"en blanco: Indicadores y Consolidado no tienen dato para este CE.")
    if conf.get("dato_director"):                           # C6.2: solo puede fallar por quedar en blanco
        return (f"Completar en la autoevaluación (hoja «Datos de métricas», {cod}) «{etq}»: {escrito} → "
                f"escriba el dato que proporcione el Director (cualquier valor es válido; no se compara).")
    refs = []                                               # (fuente, valor esperado en texto)
    for nombre_ref, r, e in ((nombre_a, ra, ea), ("Consolidado", rc, ec)):
        if r[0] == "valor" and ESTADOS_AUTO[e][1] in ("ok", "dif"):
            refs.append((nombre_ref, "en blanco" if es_sin_dato(r[1]) else texto_auto(r[1], conf, True)))
    if refs and all(v == refs[0][1] for _, v in refs):     # Indicadores y Consolidado dicen lo mismo
        fuente = " y ".join(n for n, _ in refs)
        if nombre_a == "Horarios":
            fuente = fuente.replace("Horarios", "la comparación de horarios")
        debe = f"debe colocarse {refs[0][1]}, según {fuente}"
    elif refs:                                              # no coinciden entre sí: se muestran ambos
        debe = "debe colocarse " + " o ".join(f"{v} según {n}" for n, v in refs) + \
               " (Indicadores y Consolidado no coinciden: revise cuál es el correcto)"
    else:
        debe = "revise el dato"
    return (f"Corregir en la autoevaluación (hoja «Datos de métricas», {cod}) «{etq}»: "
            f"{escrito} → {debe}.")

# B.3f Ubicación exacta de cada dato con inconsistencia (por fuente) y muestra visual ------------
def recortar(v, n=34):
    t = " ".join(formatear(v).split())
    return t if len(t) <= n else t[:n - 1] + "…"

def muestra_celdas(valor, filas, columnas, foco):
    """Recorte tipo Excel: {"cols": [letras], "filas": [(n° de fila, [textos])], "foco": (fila, letra)}.
    valor(fila, col) entrega el valor de la celda (fila y columna desde 1)."""
    return {"cols": [get_column_letter(c) for c in columnas],
            "filas": [(f, [recortar(valor(f, c)) for c in columnas]) for f in filas], "foco": foco}

def columnas_alrededor(c, extra=None, max_col=None, ancho=2):
    cols = set(range(max(1, c - ancho), c + ancho + 1))
    if extra:
        cols.add(extra)
    return sorted(x for x in cols if not max_col or x <= max_col)

def ubicaciones_hoja(libro, nombre_hoja, verif, comparacion, consolidado, auto):
    """Para cada dato con inconsistencia de la hoja: dónde está en cada fuente y un recorte visual.
    [{"titulo", "fuentes": [(fuente, archivo · hoja, fila, columna, celda, valor, clase)],
      "muestras": [(fuente, subtítulo, recorte)]}]"""
    hoja = libro["hojas"].get(nombre_hoja)
    if not hoja:
        return []
    cod, codigo = codigo_de_hoja(nombre_hoja), codigo_ce(libro)
    grid, conf_di = hoja["grid"], DATOS_INTERES.get(nombre_hoja, {})
    tabla = (consolidado or {}).get(nombre_hoja)
    pos, fila_con = ubicar_ce(grid, tabla, codigo)
    clase = {"ok": "v-ok", "dif": "v-dif"}
    # datos de la verificación con el consolidado y de la autoevaluación, por celda del archivo de Indicadores
    orden, titulos, est_con, val_con = [], {}, {}, {}
    for h, t, c, va, vc, e in filas_hoja(verif, nombre_hoja, comparacion):
        if h == nombre_hoja:
            titulos[c], est_con[c], val_con[c] = t, e, vc
            if e in ("dif", "no_encontrado", "vacio_con"):
                orden.append(c)
    datos_auto = (comparacion or {}).get(cod)
    if not datos_auto or datos_auto["hoja"] != nombre_hoja:
        datos_auto = None
    por_celda_auto = {}
    if datos_auto:
        for k, (etq, va, celda, ra, ea, rc, ec) in enumerate(datos_auto["filas"]):
            clave = celda or f"#{k}"
            por_celda_auto[clave] = (k, etq, va, ea, ec)
            if "dif" in (ESTADOS_AUTO[ea][1], ESTADOS_AUTO[ec][1]) and clave not in orden:
                orden.append(clave)
    ind_auto = (auto or {}).get("indicadores", {}).get(cod, {})
    resultado = []
    for clave in orden:
        fuentes, muestras = [], []
        es_celda = bool(re.fullmatch(r"[A-Z]{1,3}\d+", clave))
        k_auto = por_celda_auto.get(clave)
        titulo = titulos.get(clave) or (k_auto[1] if k_auto else clave)
        if k_auto and titulos.get(clave) and titulos[clave] != k_auto[1]:
            titulo += f" — en la autoevaluación: «{k_auto[1]}»"
        # 1) Indicadores
        if es_celda:
            (f, c), = celdas_de_rango(clave)
            letra = get_column_letter(c)
            valor = texto_valor(valor_grid(grid, f, c), *formato_dato(conf_di, clave)) or "—"
            fuentes.append(("Indicadores", f"{libro['ruta']} · hoja «{nombre_hoja}»", f, letra, clave, valor, "ref"))
            h_enc = hoja["fila_encabezado"]
            filas = sorted({h_enc, f - 1, f} - {0}) if f - 1 > h_enc else sorted({h_enc, f})
            cols = columnas_alrededor(c, pos[1] + 1 if pos else None, len(grid[0]))
            muestras.append(("Indicadores", f"hoja «{nombre_hoja}»",
                             muestra_celdas(lambda r, cc: valor_grid(grid, r, cc), filas, cols, (f, letra))))
        elif clave == "horarios":
            fuentes.append(("Horarios", "Comparación de horarios Director vs TGE (hoja C4.2)", "—", "—", "—",
                            texto_auto(datos_auto["filas"][k_auto[0]][3][1], datos_auto["conf"], True)
                            if k_auto and datos_auto["filas"][k_auto[0]][3][0] == "valor" else "—", "ref"))
        # 2) Autoevaluación
        if k_auto:
            k, etq, va, ea, ec = k_auto
            filas_datos = ind_auto.get("filas_datos", [])
            hoja_m = (auto or {}).get("hoja_metricas", "Datos de métricas")
            if k < len(filas_datos):
                fa = filas_datos[k]
                fuentes.append(("Autoevaluación", f"{st.session_state.get('auto_nombre') or 'autoevaluación'} · "
                                f"hoja «{hoja_m}», bloque {cod}", fa, "C", f"C{fa}",
                                texto_auto(va, datos_auto["conf"]), clase.get(ESTADOS_AUTO[ea][1], "v-nd")))
                metricas = auto.get("metricas", {})
                ini, fin = ind_auto.get("fila_inicio", fa), ind_auto.get("fila_fin", fa)
                filas = sorted({ini} | set(range(max(ini, fa - 3), min(fin, fa + 3) + 1)))
                muestras.append(("Autoevaluación", f"hoja «{hoja_m}», bloque {cod}",
                                 muestra_celdas(lambda r, cc: (metricas.get(r) or [None] * 4)[cc - 1],
                                                filas, [1, 2, 3, 4], (fa, "C"))))
        # 3) Consolidado
        if es_celda and tabla and fila_con is not None:
            (f, c), = celdas_de_rango(clave)
            fr = fila_con + (f - 1 - pos[0]) + 1                 # fila en el Excel del consolidado
            letra = get_column_letter(c)
            valor = val_con.get(clave) or texto_valor(valor_tabla(tabla, pos, fila_con, f, c),
                                                      *formato_dato(conf_di, clave)) or "—"
            fuentes.append(("Consolidado", f"consolidado · hoja «{nombre_hoja}»", fr, letra, clave[:len(letra)] + str(fr),
                            valor, clase.get(est_con.get(clave), "v-nd")))
            h_enc = hoja["fila_encabezado"]
            def valor_con(r, cc):
                return tabla[r - 1][cc - 1] if 0 < r <= len(tabla) and cc - 1 < len(tabla[r - 1]) else None
            muestras.append(("Consolidado", f"hoja «{nombre_hoja}» (fila del CE {codigo})",
                             muestra_celdas(valor_con, [h_enc, fr], columnas_alrededor(c, pos[1] + 1),
                                            (fr, letra))))
        elif es_celda and tabla is not None:
            fuentes.append(("Consolidado", f"consolidado · hoja «{nombre_hoja}»", "—", "—", "—",
                            "CE no encontrado", "v-nd"))
        resultado.append({"titulo": titulo, "fuentes": fuentes, "muestras": muestras})
    return resultado

def html_ubicaciones(item):
    filas = "".join(
        f"<tr><td><b>{esc(fu)}</b></td><td>{esc(ar)}</td><td>{esc(fi)}</td><td>{esc(co)}</td>"
        f"<td><b>{esc(ce)}</b></td><td class='{'' if cl == 'ref' else cl}'>"
        f"{'<b>' + esc(va) + '</b>' if cl == 'ref' else esc(va)}</td></tr>"
        for fu, ar, fi, co, ce, va, cl in item["fuentes"])
    return ("<div class='tabla-contenedor'><table class='tabla-excel tabla-verif'><thead><tr><th>Fuente</th>"
            "<th>Archivo y hoja</th><th>Fila</th><th>Columna</th><th>Celda</th><th>Valor</th></tr></thead>"
            f"<tbody>{filas}</tbody></table></div>")

def html_muestra(m):
    cab = "".join(f"<th>{l}</th>" for l in m["cols"])
    cuerpo = ""
    for f, textos in m["filas"]:
        tds = "".join(f"<td class='{'foco' if (f, l) == m['foco'] else ''}'>{esc(t)}</td>"
                      for l, t in zip(m["cols"], textos))
        cuerpo += f"<tr><th>{f}</th>{tds}</tr>"
    return f"<div class='muestra-cont'><table class='muestra'><thead><tr><th></th>{cab}</tr></thead>" \
           f"<tbody>{cuerpo}</tbody></table></div>"

def mostrar_ubicaciones(items):
    if not items:
        return
    st.markdown("**Ubicación de los datos con inconsistencia en cada fuente**")
    for item in items:
        st.markdown(f"<div class='ubic-titulo'>📍 {esc(item['titulo'])}</div>", unsafe_allow_html=True)
        st.markdown(html_ubicaciones(item), unsafe_allow_html=True)
        if item["muestras"]:
            columnas = st.columns(len(item["muestras"]))
            for col, (fuente, sub, m) in zip(columnas, item["muestras"]):
                col.markdown(f"<div class='muestra-titulo'>{esc(fuente)} <span>{esc(sub)}</span></div>"
                             f"{html_muestra(m)}", unsafe_allow_html=True)
    st.caption("Muestra visual: recorte de cada archivo; la celda del dato está resaltada en amarillo. "
               "Las filas y columnas usan la numeración del Excel original.")

# «Hojas sin datos para comparar» del resumen: qué hojas son (por categoría) y qué datos aporta el Director -----------
# ACLARACIÓN DEL USUARIO (mantener en futuras actualizaciones): los datos del Director solo deben escribirse «si aplica»;
# los textos de la ventana y del informe PDF/PNG deben decir «solo se pide que no queden en blanco (si aplica)».
EXPLICACION_SIN_COMPARAR = """
**Qué cuenta esta cifra**
Las hojas del archivo de Indicadores que **no tienen datos de interés para comparar** con la autoevaluación ni con el
Consolidado. No son errores: la app no puede marcarlas como ✅ ni como ❌, por eso quedan aparte.

**Por qué una hoja queda sin comparar**

| Categoría | Qué es | Por qué no se compara |
|---|---|---|
| Descripción de los indicadores | La hoja con la métrica, el cálculo y la rúbrica de cada indicador | Es texto de referencia; no trae datos del CE. |
| Anexos | Hojas de respaldo de un indicador (p. ej. «5.3 Anexo»): el detalle por docente, estudiante o sección | El dato que se compara está en la hoja principal del indicador; el anexo solo lo respalda. |
| C4.2 · Horarios | Cumplimiento de horario | Se compara solo cuando el usuario sube los horarios del **Director** y del **TGE** en esa hoja. |
| Otras hojas | Hojas sin datos de interés definidos | No tienen un dato equivalente en la autoevaluación. |

Ejemplo: un archivo con 28 hojas, 20 comparadas y 8 sin comparar (la descripción, 6 anexos y C4.2 sin horarios).

**Datos que proporciona el Director**
Algunos datos de la autoevaluación los entrega el Director del Centro Escolar y no existe otra fuente con la cual
contrastarlos. La app **no los compara** y **cualquier dato escrito se toma como válido**; solo se pide que no queden en
blanco (si aplica). Están en la segunda tabla de abajo, con el valor que escribió el equipo directivo.

- **C6.2 Equipos operativos:** los cuatro datos (docentes y estudiantes PME, y cuántos tienen equipo operativo). Su hoja
  sí cuenta como comparada (✅), porque se revisa que los datos estén escritos.
- **C5.6 Seguimiento a la inasistencia:** «estudiantes con inasistencia > 50 % con seguimiento documentado». El total de
  estudiantes con inasistencia > 50 % sí se compara.
- **C4.1 Información actualizada de estudiantes:** «estudiantes PME registrados en SIGES». Los estudiantes PME en el LXP
  sí se comparan.
- **C4.2 Horarios:** el horario que propone el Director se contrasta con el validado por el TGE, no con el Consolidado.
"""

def categoria_sin_comparar(libro, nombre):
    """Categoría de una hoja que no se pudo comparar (ver EXPLICACION_SIN_COMPARAR)."""
    desc = buscar_hoja_descripcion(libro["hojas"])
    if desc and desc["nombre"] == nombre:
        return "Descripción de los indicadores"
    if "anexo" in quitar_acentos(nombre):
        return "Anexos"
    if codigo_de_hoja(nombre) == CODIGO_HOJA_HORARIOS:
        return "C4.2 · Horarios (faltan los horarios del Director y del TGE)"
    return "Otras hojas"

def hojas_sin_comparar(libro, estado):
    """Tabla (Categoría, Hoja, Indicador) de las hojas sin datos para comparar, ordenada por categoría."""
    sin = [n for n in libro["hojas"] if n not in estado]
    return pd.DataFrame({"Categoría": [categoria_sin_comparar(libro, n) for n in sin], "Hoja": sin,
                         "Indicador": [codigo_de_hoja(n) or "—" for n in sin]}).sort_values("Categoría", kind="stable")

def dibujar_desglose_sin_comparar(lz, libro, estado, comparacion, util):
    """En el informe PDF/PNG: hojas sin datos para comparar por categoría y datos proporcionados por el Director."""
    azul, blanco = COLORES["primario"], "white"
    sin = hojas_sin_comparar(libro, estado)
    lz.y += 10
    lz.texto(f"Hojas sin datos para comparar: {len(sin)}", 21, COLORES["texto_suave"], True, despues=2)
    lz.texto("No son errores: son hojas sin datos de interés para comparar (descripción, anexos de respaldo y C4.2 "
             "mientras no se suban los horarios del Director y del TGE).", 15, COLORES["texto_suave"], despues=4)
    if len(sin):
        anchos = [int(util * 0.42), int(util * 0.42)]
        anchos.append(util - sum(anchos))
        lz.fila(["Categoría", "Hoja", "Indicador"], anchos, {k: azul for k in range(3)}, {k: blanco for k in range(3)},
                True, tam=14)
        for _, r in sin.iterrows():
            lz.fila([r["Categoría"], r["Hoja"], r["Indicador"]], anchos, tam=14)
    filas = datos_del_director(comparacion)
    lz.y += 12
    lz.texto("Datos proporcionados por el Director", 21, COLORES["primario"], True, despues=2)
    lz.texto("No se comparan con Indicadores ni Consolidado: cualquier dato escrito es válido; solo se pide que no "
             "quede en blanco (si aplica).", 15, COLORES["texto_suave"], despues=4)
    if not filas:
        lz.texto("No se cargó la autoevaluación del Centro Escolar o no trae estos datos.", 15, COLORES["texto_suave"])
        return
    cols = list(filas[0])
    anchos = [int(util * p) for p in (0.30, 0.34, 0.14)]
    anchos.append(util - sum(anchos))
    lz.fila(cols, anchos, {k: azul for k in range(4)}, {k: blanco for k in range(4)}, True, tam=14)
    for f in filas:
        mal = f["Cómo se trata"].startswith("⚠")
        fondo, color = COLORES_INFORME["v-dif" if mal else "v-ok"]
        lz.fila([f[c] for c in cols], anchos, {3: fondo}, {3: color}, tam=14)
    lz.y += 10

def datos_del_director(comparacion):
    """Filas (indicador, dato, valor escrito en la autoevaluación, cómo se trata) de los datos que proporciona el Director."""
    filas = []
    for cod, conf in MAPA_AUTOEVALUACION.items():
        datos = (comparacion or {}).get(cod)
        if not datos:
            continue
        indices = range(len(datos["filas"])) if conf.get("dato_director") else conf.get("director", [])
        for k in indices:
            if k < len(datos["filas"]):
                etq, va = datos["filas"][k][:2]
                filas.append({"Indicador": f"{cod} · {datos['titulo']}", "Dato": etq,
                              "Valor en la autoevaluación": "(en blanco)" if vacio(va) else texto_auto(va, conf),
                              "Cómo se trata": ("⚠️ En blanco: escribirlo si aplica" if vacio(va) else
                                                "✅ Válido: no se compara")})
    return filas

def explicacion_sin_comparar(libro, estado, comparacion):
    st.markdown(EXPLICACION_SIN_COMPARAR)
    sin = hojas_sin_comparar(libro, estado)
    st.markdown(f"**Desglose de las {len(sin)} hojas sin datos para comparar de este archivo**")
    if len(sin):
        st.dataframe(sin, hide_index=True, use_container_width=True)
    st.markdown("**Datos proporcionados por el Director en esta autoevaluación**")
    filas = datos_del_director(comparacion)
    if filas:
        st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
    else:
        st.caption("No se cargó la autoevaluación del Centro Escolar o no trae estos datos.")

# Avatar de aviso por categoría: aparece arriba a la derecha del cuadro de la hoja en el Resumen de concordancia cuando
# esa hoja tiene inconsistencias, con un recordatorio para el líder de calidad sobre una confusión frecuente. Para agregar
# otro caso, añada una entrada en AVISOS_RESUMEN: {código: {"texto": HTML del recordatorio, "detectar": función opcional
# (libro, comparación) -> HTML con lo que se encontró en este CE, o ""}}.
AVATAR_AVISO_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">
<circle cx="60" cy="60" r="58" fill="#D4EFEA"/>
<path d="M22 112c4-22 20-32 38-32s34 10 38 32z" fill="#138D75"/>
<path d="M50 80l10 12 10-12z" fill="#FFFFFF"/>
<rect x="53" y="66" width="14" height="16" rx="5" fill="#C98E62"/>
<circle cx="60" cy="48" r="24" fill="#DDA77A"/>
<path d="M36 44c0-15 11-24 24-24s24 9 24 24c-3-6-8-10-14-11-5 4-13 6-22 5-5 1-9 3-12 6z" fill="#1E2A38"/>
<path d="M45 42q6-4 12 0M63 42q6-4 12 0" fill="none" stroke="#1E2A38" stroke-width="2" stroke-linecap="round"/>
<circle cx="51" cy="49" r="2.6" fill="#1E2A38"/><circle cx="69" cy="49" r="2.6" fill="#1E2A38"/>
<path d="M53 60q7 5 14 0" fill="none" stroke="#7B3F2A" stroke-width="2.4" stroke-linecap="round"/>
<circle cx="86" cy="88" r="13" fill="#FFFFFF" fill-opacity=".7" stroke="#F2B84B" stroke-width="4"/>
<path d="M95 97l10 10" stroke="#F2B84B" stroke-width="6" stroke-linecap="round"/>
<path d="M80 86h12M80 91h8" stroke="#138D75" stroke-width="2"/>
</svg>"""

def detectar_c56(libro, comparacion):
    """C5.6: ¿se escribió en «Total de estudiantes con inasistencia > 50 %» el «Total estudiantes (121 días)» (columna
    a la izquierda de D4 en Indicadores, es decir, la matrícula total del PME)?"""
    datos = (comparacion or {}).get("C5.6")
    hoja = libro["hojas"].get(datos["hoja"]) if datos and datos["hoja"] else None
    if not hoja or len(datos["filas"]) < 2:
        return ""
    etq, va, celda, ra = datos["filas"][1][:4]
    if not celda or ra[0] != "valor":
        return ""
    (f, c), = celdas_de_rango(celda)
    total = valor_grid(hoja["grid"], f, c - 1)
    va = a_numero(va)
    if not (es_numero(va) and es_numero(total) and es_numero(ra[1])) or valores_iguales(va, ra[1]) \
            or not valores_iguales(va, total):
        return ""
    celda_total = f"{get_column_letter(c - 1)}{f}"
    return (f"En esta autoevaluación se escribió <b>{esc(formatear(va))}</b> en «{esc(etq)}»: es el «Total estudiantes "
            f"(121 días)» de Indicadores (celda {celda_total}), no los estudiantes con inasistencia &gt; 50 %. Debe "
            f"escribirse <b>{esc(formatear(ra[1]))}</b> (celda {esc(celda)}).")

AVISOS_RESUMEN = {
    "C5.6": {"texto": ("<b>¡Atención, líder de calidad! 🔎</b><br>No confunda la columna <b>«Total estudiantes (121 "
                       "días)»</b> de Indicadores y Consolidado, que es el registro del PME de la <b>matrícula total</b> "
                       "del Centro Escolar, con <b>«Estudiantes con inasistencia &gt; 50%»</b>, que es el total registrado "
                       "por el PME de estudiantes con inasistencia mayor al 50 %. <b>Este último dato</b> es el que el "
                       "equipo directivo debe colocar en el campo <b>«Total de estudiantes con inasistencia &gt; 50 %»</b> "
                       "de la autoevaluación (hoja «Datos de métricas»)."),
             "detectar": detectar_c56},
}

def avatar_aviso_hoja(libro, nombre_hoja, comparacion):
    """Avatar con el recordatorio de AVISOS_RESUMEN para la categoría de la hoja (si tiene uno)."""
    aviso = AVISOS_RESUMEN.get(codigo_de_hoja(nombre_hoja))
    if not aviso:
        return
    try:
        caso = aviso["detectar"](libro, comparacion) if aviso.get("detectar") else ""
    except Exception:
        caso = ""
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_AVISO_SVG.encode("utf-8")).decode("ascii")
    st.markdown(f"<div class='avatar-aviso'><div class='cont'><img src='{img}' alt='Asistente'><div class='globo'>"
                f"{aviso['texto']}{f'<span class=caso>👉 {caso}</span>' if caso else ''}</div></div></div>",
                unsafe_allow_html=True)

# Avatar junto al título de la ventana «Resumen de concordancia»: recuerda al líder de calidad que un dato inconsistente
# puede venir de un archivo de Indicadores modificado por el equipo directivo. El link de consulta del consolidado NO
# está en el código (repositorio público): va en Secrets, ANTES de [auth]:  url_consolidado = "https://docs.google.com/…"
# Si falta, el avatar se muestra sin el botón.
def avatar_resumen():
    url = url_de_secrets("url_consolidado")
    boton = (f"<a href='{esc(url)}' target='_blank' rel='noopener noreferrer' style='display:inline-block;margin-top:6px;"
             "background:#138D75;color:#fff;text-decoration:none;font-weight:700;padding:4px 10px;border-radius:6px'>"
             "Abrir el archivo consolidado ↗</a>" if url else "")
    img = "data:image/svg+xml;base64," + base64.b64encode(AVATAR_AVISO_SVG.encode("utf-8")).decode("ascii")
    st.markdown(f"<div class='avatar-aviso avatar-resumen'><div class='cont'><img src='{img}' alt='Asistente'>"
                "<div class='globo'><b>Atención, líder de calidad 🔎</b><br>Si evidencia datos inconsistentes en el Excel "
                "de Indicadores entregado a cada CE, puede deberse a modificaciones realizadas al archivo por parte del "
                "cuerpo directivo. En tal sentido, verifique el dato proporcionado por el <b>Consolidado</b> y, para "
                f"mayor aclaración, consulte el enlace directo del archivo consolidado.<br>{boton}</div></div></div>",
                unsafe_allow_html=True)

def validadas():
    """Hojas que el líder de calidad marcó «Mantener dato, validado por supervisión» en esta sesión (para este CE)."""
    return st.session_state.setdefault("_validadas", set())

def _cambiar_validacion(hoja, clave):
    (validadas().add if st.session_state.get(clave) else validadas().discard)(hoja)
    st.session_state["_validacion_pendiente"] = True     # hay un cambio que aún no se registra (ver panel_registro)

def control_validacion(hoja):
    """Casilla «Mantener dato, validado por supervisión» de una hoja con inconsistencias (solo en la revisión Corregida).
    Se aplica al pulsar «💾 Registrar revisión corregida»: la hoja se guarda con ESTADO_VALIDADO."""
    if (st.session_state.get("tipo_revision") or "Inicial") != "Corregida":
        st.caption("«Mantener dato, validado por supervisión» está disponible al revisar la autoevaluación Corregida.")
        return
    clave = f"w_validar_{hoja}"
    st.checkbox("Mantener dato, validado por supervisión", value=hoja in validadas(), key=clave,
                on_change=_cambiar_validacion, args=(hoja, clave),
                help="Márquelo si, después de revisar con el equipo directivo, el dato que no concuerda se mantiene porque "
                     "supervisión lo validó. Se guarda al pulsar «💾 Registrar revisión corregida».")
    if hoja in validadas():
        st.markdown("<div class='veredicto validado'>🟣 <b style='display:inline'>Dato mantenido, validado por "
                    "supervisión.</b> Al pulsar «💾 Registrar revisión corregida» en la barra lateral, esta hoja se guarda "
                    "como «Validado por supervisión» (no como inconsistencia) y así se verá en el Registro de revisiones."
                    "</div>", unsafe_allow_html=True)

@st.dialog("Resumen de concordancia", width="large")
def ventana_resumen(libro, estado, verif=None, comparacion=None, consolidado=None, auto=None):
    avatar_resumen()                            # junto al título: datos de Indicadores modificados → ver el Consolidado
    correctas = [n for n in libro["hojas"] if n in estado and not estado[n]]
    incorrectas = [n for n in libro["hojas"] if estado.get(n)]
    sin_comparar = len(libro["hojas"]) - len(correctas) - len(incorrectas)
    c1, c2, c3 = st.columns(3)
    c1.metric("✅ Hojas correctas", len(correctas))
    c2.metric("❌ Hojas con inconsistencias", len(incorrectas))
    c3.metric("Hojas sin datos para comparar", sin_comparar)
    with c3.popover("ℹ️ Explicación y desglose"):
        explicacion_sin_comparar(libro, estado, comparacion)
    if not incorrectas:
        st.success("Todas las hojas comparadas concuerdan entre Indicadores, Autoevaluación y Consolidado.")
    else:
        st.markdown("**Hojas con inconsistencias que deben revisarse:**")
        for n in incorrectas:
            with st.expander(f"❌ {n} — {len(estado[n])} dato{'s' if len(estado[n]) != 1 else ''}"):
                control_validacion(n)                          # «Mantener dato, validado por supervisión»
                avatar_aviso_hoja(libro, n, comparacion)       # recordatorio de la categoría (AVISOS_RESUMEN)
                st.markdown("\n".join(f"- {esc(p)}" for p in estado[n]))
                cuadro = verificacion_resumen(verif, n, comparacion)   # qué dato está mal y cuál es el correcto
                if cuadro:
                    mostrar_verificacion_resumen(cuadro)
                mostrar_ubicaciones(ubicaciones_hoja(libro, n, verif, comparacion, consolidado, auto))
    st.caption("Se comparan los datos de interés de cada hoja con el consolidado y con la autoevaluación "
               "(si se cargaron). La hoja C4.2 se evalúa después de comparar los horarios.")
    if resumen_textos(auto) is not None:       # C Matriz (niveles 1 y 2), F.1 y F.2 de la autoevaluación
        st.markdown("**Autoevaluación: textos y prioridades (C Matriz y F Análisis)**")
        n = resumen_textos(auto)[0]
        with st.expander(titulo_textos(auto), expanded=bool(n)):
            contenido_textos(auto, st.session_state.get("auto_nombre", ""), "resumen")
    st.markdown("**Guardar los resultados**")
    if archivo_fuente() is None or archivo_fuente(True) is None:
        st.warning("No se encontró la fuente DejaVu Sans: en los archivos descargados las tildes pueden verse "
                   "como recuadros. Suba la carpeta «fuentes» junto a app_visualizador.py en GitHub.")
    try:
        imagen = dibujar_informe(libro, estado, verif, comparacion, consolidado, auto)
        base = f"resumen_concordancia_{codigo_ce(libro) or 'CE'}"
        c1, c2 = st.columns(2)
        c1.download_button("Descargar PDF", informe_pdf(imagen), f"{base}.pdf", "application/pdf",
                           icon=":material/picture_as_pdf:", on_click="ignore", use_container_width=True)
        c2.download_button("Descargar imagen PNG", informe_png(imagen), f"{base}.png", "image/png",
                           icon=":material/image:", on_click="ignore", use_container_width=True)
    except Exception as e:
        st.error(f"No se pudo preparar el archivo para descargar: {e}")

# B.3e Informe descargable del resumen (PNG y PDF, dibujado con Pillow) ------------------------
# Se dibuja una sola imagen larga (ancho de una hoja A4 a 150 ppp). El PNG es esa imagen; el PDF la
# reparte en páginas A4 cortando siempre entre líneas o filas, nunca a la mitad de un texto.
ANCHO_INFORME, ALTO_PAGINA, MARGEN_INFORME = 1240, 1754, 70
COLORES_INFORME = {"v-ok": ("#E2EFDA", "#375623"), "v-dif": ("#FDECEC", "#B42318"), "v-nd": ("#FFFFFF", "#5B6B7C"),
                   "v-correcto": ("#C6E0B4", "#1F4E1F")}

# La fuente de Pillow por defecto NO tiene tildes (salen como recuadros), por eso se busca DejaVu Sans en:
# 1) la carpeta «fuentes/» junto a esta app, 2) matplotlib, 3) el sistema, 4) descarga desde internet.
URL_FUENTE = "https://cdn.jsdelivr.net/gh/matplotlib/matplotlib@v3.10.6/lib/matplotlib/mpl-data/fonts/ttf/{}"

@st.cache_resource(show_spinner=False)
def archivo_fuente(negrita=False):
    """Ruta (o bytes descargados) de DejaVu Sans; None si no se encontró ninguna."""
    nombre = "DejaVuSans-Bold.ttf" if negrita else "DejaVuSans.ttf"
    rutas = [os.path.join(CARPETA, "fuentes", nombre)]
    try:
        import matplotlib
        rutas.append(os.path.join(matplotlib.get_data_path(), "fonts", "ttf", nombre))
    except Exception:
        pass
    rutas += [f"/usr/share/fonts/truetype/dejavu/{nombre}",
              r"C:\Windows\Fonts\arialbd.ttf" if negrita else r"C:\Windows\Fonts\arial.ttf"]
    for ruta in rutas:
        try:
            ImageFont.truetype(ruta, 12)
            return ruta
        except Exception:
            continue
    try:                                                # último recurso: descargar la fuente
        r = requests.get(URL_FUENTE.format(nombre), timeout=30)
        if r.ok:
            ImageFont.truetype(io.BytesIO(r.content), 12)
            return r.content
    except Exception:
        pass
    return None

def fuente_informe(tam, negrita=False):
    origen = archivo_fuente(negrita)
    if origen is None:
        return ImageFont.load_default(size=tam)         # sin tildes: se avisa en la ventana de resumen
    return ImageFont.truetype(io.BytesIO(origen) if isinstance(origen, bytes) else origen, tam)

def texto_informe(t):
    """Texto apto para la fuente del informe: emojis de color -> ✔ / ✖ / ⚠."""
    t = str(t).replace("✅", "✔").replace("❌", "✖").replace("⚠️", "⚠").replace("\ufe0f", "")
    return "".join(c for c in t if ord(c) <= 0xFFFF)

class LienzoInforme:
    def __init__(self):
        self.img = Image.new("RGB", (ANCHO_INFORME, 4000), "white")
        self.d = ImageDraw.Draw(self.img)
        self.y, self.cortes = MARGEN_INFORME, [MARGEN_INFORME]

    def asegurar(self, alto):
        if self.y + alto + MARGEN_INFORME > self.img.height:
            nueva = Image.new("RGB", (ANCHO_INFORME, max(self.img.height * 2, self.y + alto + 2000)), "white")
            nueva.paste(self.img, (0, 0))
            self.img, self.d = nueva, ImageDraw.Draw(nueva)

    def partir(self, texto, fuente, ancho):
        lineas = []
        for parrafo in texto_informe(texto).split("\n"):
            actual = ""
            for palabra in parrafo.split(" "):
                prueba = f"{actual} {palabra}".strip()
                if actual and self.d.textlength(prueba, font=fuente) > ancho:
                    lineas.append(actual)
                    actual = palabra
                else:
                    actual = prueba
            lineas.append(actual)
        return lineas

    def texto(self, texto, tam=20, color="#1E2A38", negrita=False, sangria=0, despues=6):
        fuente = fuente_informe(tam, negrita)
        alto = int(tam * 1.35)
        for linea in self.partir(texto, fuente, ANCHO_INFORME - 2 * MARGEN_INFORME - sangria):
            self.asegurar(alto)
            self.d.text((MARGEN_INFORME + sangria, self.y), linea, font=fuente, fill=color)
            self.y += alto
            self.cortes.append(self.y)
        self.y += despues

    def banda(self, titulo, subtitulo):
        self.asegurar(110)
        self.d.rounded_rectangle((MARGEN_INFORME, self.y, ANCHO_INFORME - MARGEN_INFORME, self.y + 100), 12,
                                 fill=COLORES["primario"])
        self.d.text((MARGEN_INFORME + 22, self.y + 16), texto_informe(titulo), font=fuente_informe(32, True), fill="white")
        self.d.text((MARGEN_INFORME + 22, self.y + 62), texto_informe(subtitulo), font=fuente_informe(18),
                    fill=COLORES["primario_claro"])
        self.y += 118
        self.cortes.append(self.y)

    def totales(self, cajas):
        ancho = (ANCHO_INFORME - 2 * MARGEN_INFORME - 20 * (len(cajas) - 1)) / len(cajas)
        self.asegurar(110)
        for k, (titulo, valor, fondo, color) in enumerate(cajas):
            x = MARGEN_INFORME + k * (ancho + 20)
            self.d.rounded_rectangle((x, self.y, x + ancho, self.y + 100), 10, fill=fondo)
            self.d.text((x + ancho / 2, self.y + 28), texto_informe(titulo), font=fuente_informe(18, True),
                        fill=color, anchor="mm")
            self.d.text((x + ancho / 2, self.y + 68), str(valor), font=fuente_informe(38, True), fill=color, anchor="mm")
        self.y += 120
        self.cortes.append(self.y)

    def fila(self, celdas, anchos, fondos=None, colores=None, negrita=False, tam=16):
        """Fila de tabla: celdas con salto de línea, todas del alto de la más alta."""
        fuente = fuente_informe(tam, negrita)
        alto_linea, pad = int(tam * 1.3), 7
        partes = [self.partir(t, fuente, w - 2 * pad) for t, w in zip(celdas, anchos)]
        alto = max(len(p) for p in partes) * alto_linea + 2 * pad
        self.asegurar(alto)
        x = MARGEN_INFORME
        for k, (lineas, w) in enumerate(zip(partes, anchos)):
            self.d.rectangle((x, self.y, x + w, self.y + alto), fill=(fondos or {}).get(k, "white"), outline="#C9D3DF")
            for i, linea in enumerate(lineas):
                self.d.text((x + pad, self.y + pad + i * alto_linea), linea, font=fuente,
                            fill=(colores or {}).get(k, "#1E2A38"))
            x += w
        self.y += alto
        self.cortes.append(self.y)

    def imagen(self):
        return self.img.crop((0, 0, ANCHO_INFORME, self.y + MARGEN_INFORME))

def dibujar_ubicaciones(lz, items, util):
    """En el informe: tabla «Fuente · Archivo y hoja · Fila · Columna · Celda · Valor» y, debajo, el recorte
    de cada archivo con la celda del dato resaltada."""
    if not items:
        return
    lz.y += 8
    lz.texto("Ubicación de los datos con inconsistencia en cada fuente", 17, COLORES["primario"], True, despues=4)
    anchos = [int(util * p) for p in (0.14, 0.40, 0.08, 0.10, 0.10)]
    anchos.append(util - sum(anchos))
    for item in items:
        lz.texto(f"• {item['titulo']}", 16, COLORES["primario"], True, despues=3)
        lz.fila(["Fuente", "Archivo y hoja", "Fila", "Columna", "Celda", "Valor"], anchos,
                {k: COLORES["primario"] for k in range(6)}, {k: "white" for k in range(6)}, True, tam=14)
        for fu, ar, fi, co, ce, va, cl in item["fuentes"]:
            fondo, color = COLORES_INFORME.get(cl, ("#FFFFFF", "#1E2A38"))
            lz.fila([fu, ar, fi, co, ce, va], anchos, {5: fondo}, {5: color}, tam=14)
        for fuente, sub, m in item["muestras"]:
            lz.y += 6
            lz.texto(f"Muestra · {fuente} ({sub})", 13, COLORES["texto_suave"], True, despues=2)
            ancho_col = min(170, int((util - 50) / max(1, len(m["cols"]))))
            anchos_m = [50] + [ancho_col] * len(m["cols"])
            gris = "#EEF3F9"
            lz.fila([""] + m["cols"], anchos_m, {k: gris for k in range(len(anchos_m))},
                    {k: COLORES["texto_suave"] for k in range(len(anchos_m))}, True, tam=12)
            for f, textos in m["filas"]:
                fondos, colores = {0: gris}, {0: COLORES["texto_suave"]}
                for k, l in enumerate(m["cols"], start=1):
                    if (f, l) == m["foco"]:
                        fondos[k], colores[k] = "#FFF2CC", "#B42318"
                lz.fila([str(f)] + [recortar(t, 22) for t in textos], anchos_m, fondos, colores, tam=12)
        lz.y += 8

def dibujar_informe(libro, estado, verif, comparacion, consolidado=None, auto=None):
    """Imagen (Pillow) con el resumen de concordancia completo."""
    correctas = [n for n in libro["hojas"] if n in estado and not estado[n]]
    incorrectas = [n for n in libro["hojas"] if estado.get(n)]
    sin_comparar = len(libro["hojas"]) - len(correctas) - len(incorrectas)
    lz = LienzoInforme()
    lz.banda("Resumen de concordancia", "Instrumento de verificación del proceso de autoevaluación de los Centros Escolares")
    lz.texto(libro["centro"] or "Centro escolar sin identificar", 22, COLORES["primario"], True, despues=2)
    lz.texto(f"Indicadores: {libro['ruta']} (huella {(libro.get('huella') or '—')[:6]})  ·  Autoevaluación: "
             f"{st.session_state.get('auto_nombre') or 'no cargada'} (huella {((auto or {}).get('huella') or '—')[:6]})"
             f"  ·  Consolidado: {'cargado' if verif else 'NO CARGADO'}", 16, COLORES["texto_suave"], despues=2)
    lz.texto(f"Generado el {dt.datetime.now().strftime('%d/%m/%Y %H:%M')}", 16, COLORES["texto_suave"], despues=14)
    lz.totales([("✔ Hojas correctas", len(correctas), "#E2EFDA", "#375623"),
                ("✖ Hojas con inconsistencias", len(incorrectas), "#FDECEC", "#B42318"),
                ("Hojas sin datos para comparar", sin_comparar, "#F2F4F7", COLORES["texto_suave"])])
    if not incorrectas:
        lz.texto("Todas las hojas comparadas concuerdan entre Indicadores, Autoevaluación y Consolidado.",
                 20, "#375623", True)
    else:
        lz.texto("Hojas con inconsistencias que deben revisarse:", 24, COLORES["primario"], True, despues=10)
        util = ANCHO_INFORME - 2 * MARGEN_INFORME
        anchos = [int(util * p) for p in (0.17, 0.06, 0.12, 0.12, 0.15, 0.16)]
        anchos.append(util - sum(anchos))
        k_col = len(CABECERA_RESUMEN)
        for n in incorrectas:
            lz.texto(f"✖ {n} — {len(estado[n])} dato{'s' if len(estado[n]) != 1 else ''}", 21, "#B42318", True, despues=4)
            if n in validadas() and st.session_state.get("tipo_revision") == "Corregida":
                lz.texto("Dato mantenido, validado por supervisión.", 17, COLOR_VALIDADO, True, despues=4)
            for p in estado[n]:
                lz.texto(f"•  {p}", 17, sangria=18, despues=2)
            cuadro = verificacion_resumen(verif, n, comparacion)
            if cuadro:
                lz.y += 6
                lz.texto(cuadro["etiqueta"], 16, "#B42318" if cuadro["hay_error"] else COLORES["primario"], True,
                         despues=4)
                lz.fila(CABECERA_RESUMEN, anchos, {k: COLORES["primario"] for k in range(k_col)},
                        {k: "white" for k in range(k_col)}, True, tam=14)
                for fila in cuadro["filas"]:
                    fondos = {k: COLORES_INFORME.get(cl, ("#FFFFFF", ""))[0] for k, (_, cl) in enumerate(fila)}
                    colores = {k: COLORES_INFORME.get(cl, ("", "#1E2A38"))[1] for k, (_, cl) in enumerate(fila)}
                    lz.fila([tx for tx, _ in fila], anchos, fondos, colores, tam=14)
                ind = textos_indicacion(cuadro["indicacion"])
                if ind:
                    lz.y += 6
                    lz.texto(ind[0], 16, "#B42318", True, despues=2)
                    for linea in ind[1]:
                        lz.texto(f"•  {linea}", 16, "#B42318", sangria=18, despues=2)
            dibujar_ubicaciones(lz, ubicaciones_hoja(libro, n, verif, comparacion, consolidado, auto), util)
            lz.y += 18
    if correctas:
        lz.texto("Hojas correctas:", 20, "#375623", True, despues=2)
        lz.texto(" · ".join(correctas), 16, despues=10)
    dibujar_textos_pendientes(lz, auto, ANCHO_INFORME - 2 * MARGEN_INFORME)
    dibujar_desglose_sin_comparar(lz, libro, estado, comparacion, ANCHO_INFORME - 2 * MARGEN_INFORME)
    lz.texto(LEYENDA_RESUMEN + " La hoja C4.2 se evalúa después de comparar los horarios.",
             14, COLORES["texto_suave"])
    return lz.imagen(), lz.cortes

ANCHOS_TEXTOS = {"codigo": 0.07, "subcategoria": 0.21, "resultado": 0.10, "nivel": 0.10}   # resto: columnas de texto

def dibujar_textos_pendientes(lz, auto, util):
    """En el informe PDF/PNG: filas de la C Matriz (niveles 1 y 2), F.1 y F.2 donde faltan textos o la prioridad
    (celda en rojo «falta…»; en verde, la obligatoria ya escrita) y la indicación para el líder de calidad."""
    textos = (auto or {}).get("textos")
    if not textos:
        return
    lz.y += 10
    lz.texto(titulo_textos(auto).replace("📝 ", ""), 21, COLORES["primario"], True, despues=2)
    lz.texto("Se revisa que el equipo directivo haya escrito los textos y elegido la prioridad donde el instrumento lo "
             "exige (no si el contenido es adecuado). Solo se muestran las filas con faltantes.", 15,
             COLORES["texto_suave"], despues=4)
    lz.texto(f"Indicación: {NOTA_SIN_ACCIONES}", 15, "#0E6655", True, despues=6)   # C2.3 (ver avatar_sin_acciones)
    rojo, verde = COLORES_INFORME["v-dif"], COLORES_INFORME["v-ok"]
    for clave, (titulo_t, columnas, requeridas, regla) in SECCIONES_TEXTOS.items():
        tabla = textos.get(clave)
        lz.texto(titulo_t, 17, COLORES["primario"], True, despues=2)
        lz.texto(regla, 14, COLORES["texto_suave"], despues=4)
        if not tabla:
            lz.texto("No se encontró esta tabla en el archivo de autoevaluación.", 15, COLORES["texto_suave"], despues=8)
            continue
        faltan = [f for f in tabla["filas"] if f["faltas"]]
        if not faltan:
            lz.texto("✔ Completo: no faltan textos ni prioridades." if tabla["filas"] else
                     "La tabla no tiene filas.", 15, "#375623", True, despues=8)
            continue
        fijos = 0.06 + sum(ANCHOS_TEXTOS.get(k, 0) for k in columnas)
        libres = [k for k in columnas if k not in ANCHOS_TEXTOS]
        anchos = [int(util * 0.06)] + [int(util * (ANCHOS_TEXTOS.get(k) or (1 - fijos) / len(libres))) for k in columnas]
        anchos[-1] += util - sum(anchos)
        cab = ["Fila"] + [f"{tabla['letras'][k]} · {tabla['encabezados'][k]}" for k in columnas]
        lz.fila(cab, anchos, {i: COLORES["primario"] for i in range(len(cab))}, {i: "white" for i in range(len(cab))},
                True, tam=13)
        for f in faltan:
            celdas, fondos, colores = [str(f["fila"])], {}, {}
            for i, k in enumerate(columnas, start=1):
                texto = valor_textos(k, f["valores"][k])
                if k in f["faltas"]:
                    texto = f"⚠ {requeridas[k]}" + (f" ({texto})" if texto else "")
                    fondos[i], colores[i] = rojo
                elif k in requeridas:
                    fondos[i], colores[i] = verde
                celdas.append(texto)
            lz.fila(celdas, anchos, fondos, colores, tam=13)
        lz.y += 4
        lz.texto(f"Indicación para el líder de calidad: pida al equipo directivo completar en la hoja «{tabla['hoja']}»:",
                 15, "#B42318", True, despues=2)
        for a, b in indicaciones_textos(tabla, faltan):
            lz.texto(f"•  {a} {b}", 14, "#B42318", sangria=18, despues=2)
        lz.y += 8

def informe_png(informe):
    buf = io.BytesIO()
    informe[0].save(buf, "PNG", optimize=True)
    return buf.getvalue()

def informe_pdf(informe):
    """Reparte la imagen en páginas A4 cortando en los límites de línea/fila guardados."""
    img, cortes = informe
    util, paginas, inicio = ALTO_PAGINA - 2 * MARGEN_INFORME, [], MARGEN_INFORME
    fin_total = img.height - MARGEN_INFORME
    while inicio < fin_total:
        fin = max((c for c in cortes if inicio < c <= inicio + util), default=min(inicio + util, fin_total))
        pagina = Image.new("RGB", (ANCHO_INFORME, ALTO_PAGINA), "white")
        pagina.paste(img.crop((0, inicio, ANCHO_INFORME, fin + 1)), (0, MARGEN_INFORME))   # +1: borde inferior
        paginas.append(pagina)
        inicio = fin
    buf = io.BytesIO()
    paginas[0].save(buf, "PDF", save_all=True, append_images=paginas[1:], resolution=150)
    return buf.getvalue()

# B.4 Tabla de datos (formato con pandas Styler) ------------------------------
ERRORES_EXCEL = {"#DIV/0!", "#REF!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!"}

def tabla_hoja(hoja, ocultar_vacias):
    """DataFrame con la letra de columna de Excel y el número de fila real.
    Las columnas numéricas conservan su valor original (sin redondear)."""
    columnas = list(range(len(hoja["columnas"])))
    if ocultar_vacias and hoja["filas"]:
        columnas = [j for j in columnas if any(not vacio(f["valores"][j]) for f in hoja["filas"])]
    datos = {"Fila": [f["excel"] for f in hoja["filas"]]}
    for j in columnas:
        col = hoja["columnas"][j]
        valores = [f["valores"][j] for f in hoja["filas"]]
        if all(es_numero(v) or vacio(v) for v in valores):          # columna numérica
            serie = [float(v) if es_numero(v) else None for v in valores]
        else:
            serie = [formatear(v) for v in valores]
        datos[f"{col['letra']} · {col['nombre']}"] = serie
    return pd.DataFrame(datos)

def es_columna_porcentaje(nombre, serie):
    """Columna de porcentajes guardados como fracción (título con % o 'pct' y valores entre 0 y 1.5)."""
    n = quitar_acentos(nombre)
    if not ("%" in n or "pct" in n or "porcentaje" in n) or not pd.api.types.is_numeric_dtype(serie):
        return False
    v = serie.dropna()
    return len(v) > 0 and v.between(0, 1.5).all()

def fmt_numero(v):
    if v is None or pd.isna(v):
        return ""
    return str(int(v)) if float(v).is_integer() else formatear(float(v))

def fmt_porcentaje(v):
    if v is None or pd.isna(v):
        return ""
    return formatear(round(float(v) * 100, 2)) + " %"

def estilo_tabla(df):
    """Styler de pandas: formato por tipo de columna y realce de errores del Excel."""
    formatos = {}
    for col in df.columns:
        if col == "Fila":
            formatos[col] = fmt_numero
        elif es_columna_porcentaje(col, df[col]):
            formatos[col] = fmt_porcentaje
        elif pd.api.types.is_numeric_dtype(df[col]):
            formatos[col] = fmt_numero
    numericas = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    texto = [c for c in df.columns if c not in numericas]
    sty = (df.style
             .format(formatos, na_rep="")
             .hide(axis="index")
             .set_table_attributes('class="tabla-excel"')
             .set_properties(subset=numericas, **{"text-align": "right", "white-space": "nowrap"}))
    if texto:
        sty = sty.map(lambda v: "color:#B42318; font-style:italic; background:#FDECEC;"
                      if isinstance(v, str) and v.strip() in ERRORES_EXCEL else "", subset=texto)
    if "Fila" in df.columns:
        sty = sty.set_properties(subset=["Fila"], **{"text-align": "center", "color": COLORES["texto_suave"],
                                                     "font-weight": "600"})
    return sty

def mostrar_tabla(hoja):
    c1, c2, c3 = st.columns([3, 2, 1.3])
    buscar = c1.text_input("Buscar en la tabla", key=f"buscar_{hoja['nombre']}", placeholder="Escriba un texto…")
    ocultar = c3.checkbox("Ocultar columnas vacías", value=True, key=f"ocultar_{hoja['nombre']}")
    df = tabla_hoja(hoja, ocultar)
    total = len(df)
    orden = c2.selectbox("Ordenar por", ["Fila (orden del Excel)"] + list(df.columns[1:]),
                         key=f"orden_{hoja['nombre']}")
    descendente = c3.checkbox("Descendente", key=f"desc_{hoja['nombre']}")
    if buscar.strip():
        q = quitar_acentos(buscar.strip())
        mascara = df.apply(lambda fila: any(q in quitar_acentos(fmt_numero(v) if isinstance(v, float) else v)
                                            for v in fila), axis=1)
        df = df[mascara] if len(df) else df
    col_orden = "Fila" if orden.startswith("Fila (") else orden
    if col_orden in df.columns and len(df):
        clave = None if pd.api.types.is_numeric_dtype(df[col_orden]) else \
            (lambda s: s.map(lambda v: quitar_acentos(v) if v else "￿"))
        df = df.sort_values(col_orden, ascending=not descendente, key=clave, na_position="last")
    st.markdown(f"<div class='tabla-contenedor'>{estilo_tabla(df).to_html()}</div>", unsafe_allow_html=True)
    st.caption(f"Filas mostradas: {len(df)} de {total}  ·  Columnas: {len(df.columns) - 1}  ·  "
               f"En celular, deslice la tabla hacia los lados para ver más columnas.")

# B.5 Comparación de horarios Director vs TGE (solo hoja C4.2) ---------------
# Cada Excel de horarios trae una hoja por grado/sección con columnas HORA, LUNES … VIERNES.
# Solo se contrastan las asignaturas clave; las demás se muestran en gris y no cuentan como diferencia.
CODIGO_HOJA_HORARIOS = "C4.2"
ASIGNATURAS_CLAVE = ["MATEMATICA", "LENGUAJE", "RE-MATEMATICA", "RE-LENGUAJE"]
DIAS_HORARIO = ["LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES"]
NOMBRE_DIA = {"LUNES": "Lunes", "MARTES": "Martes", "MIERCOLES": "Miércoles", "JUEVES": "Jueves", "VIERNES": "Viernes"}
COLOR_ASIGNATURA = {"MATEMATICA": "#BDD7EE", "RE-MATEMATICA": "#DDEBF7",
                    "LENGUAJE": "#C6E0B4", "RE-LENGUAJE": "#E2EFDA"}

def normalizar_asignatura(v):
    """' Re - Matemática ' -> 'RE-MATEMATICA' (sin acentos, mayúsculas, guion sin espacios)."""
    t = " ".join(quitar_acentos(formatear(v)).upper().split())
    return re.sub(r"\s*-\s*", "-", t)

PALABRAS_REFUERZO = {"RE", "REMEDIACION", "REFUERZO"}   # «Remediación», «Refuerzo» y «RE» se tratan igual

def asignatura_clave(v):
    """Asignatura clave de una celda del horario, sin importar mayúsculas, tildes ni plurales:
    'Matemáticas' -> MATEMATICA; 'Remediación Matemáticas', 'Refuerzo matemática', 'RE-Matemática'
    -> RE-MATEMATICA (igual con Lenguaje). Otras asignaturas -> ""."""
    palabras = re.sub(r"[^A-Z]+", " ", quitar_acentos(formatear(v)).upper()).split()
    palabras = [p[:-1] if len(p) > 3 and p.endswith("S") else p for p in palabras]   # plural -> singular
    mat, len_ = "MATEMATICA" in palabras, "LENGUAJE" in palabras
    if mat == len_:                                     # ninguna de las dos (o ambas: celda ambigua)
        return ""
    base = "MATEMATICA" if mat else "LENGUAJE"
    return f"RE-{base}" if PALABRAS_REFUERZO & set(palabras) else base

def normalizar_hora(v):
    return re.sub(r"[\s.]", "", formatear(v).lower())

@st.cache_data(show_spinner="Leyendo horarios…", ttl=TTL_CACHE, max_entries=MAX_CACHE)
def leer_horarios(contenido):
    """{nombre de hoja: {"titulo", "filas": [{"hora", "dias": {DIA: texto}}]}} de un Excel de horarios."""
    wb = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True)
    secciones = {}
    for ws in wb.worksheets:
        _, grid, _ = leer_cuadricula(ws, ws)            # celdas combinadas (p. ej. RECREO) rellenadas
        encabezado = None
        for i, fila in enumerate(grid[:30]):
            norm = [normalizar_asignatura(v) for v in fila]
            if "HORA" in norm and sum(d in norm for d in DIAS_HORARIO) >= 3:
                encabezado = (i, norm.index("HORA"), {d: norm.index(d) for d in DIAS_HORARIO if d in norm})
                break
        if not encabezado:
            continue
        i_enc, c_hora, c_dias = encabezado
        titulo = next((formatear(v) for fila in grid[:i_enc] for v in fila
                       if "grado" in quitar_acentos(formatear(v))), ws.title)
        filas, vacias = [], 0
        for fila in grid[i_enc + 1:]:
            if all(vacio(v) for v in fila):
                vacias += 1
                if vacias >= 3:
                    break
                continue
            vacias = 0
            filas.append({"hora": formatear(fila[c_hora]),
                          "dias": {d: formatear(fila[c]) for d, c in c_dias.items()}})
        secciones[ws.title] = {"titulo": titulo, "filas": filas}
    return secciones

def comparar_seccion(dir_, tge):
    """Une las filas por hora y devuelve (filas unidas, diferencias).
    filas unidas: [(hora, {DIA: (texto_director, texto_tge, hay_diferencia)})]."""
    por_hora_d = {normalizar_hora(f["hora"]): f for f in dir_["filas"]}
    por_hora_t = {normalizar_hora(f["hora"]): f for f in tge["filas"]}
    orden = list(dict.fromkeys([normalizar_hora(f["hora"]) for f in dir_["filas"]] +
                               [normalizar_hora(f["hora"]) for f in tge["filas"]]))
    filas, diferencias = [], []
    for h in orden:
        fd, ft = por_hora_d.get(h), por_hora_t.get(h)
        hora = (fd or ft)["hora"]
        celdas = {}
        for d in DIAS_HORARIO:
            vd = fd["dias"].get(d, "") if fd else ""
            vt = ft["dias"].get(d, "") if ft else ""
            distinto = asignatura_clave(vd) != asignatura_clave(vt)
            celdas[d] = (vd, vt, distinto)
            if distinto:
                diferencias.append((NOMBRE_DIA[d], hora, vd, vt))
        filas.append((hora, celdas))
    return filas, diferencias

def describir(v):
    clave = asignatura_clave(v)
    if clave:
        return clave
    return f"otra asignatura ({v.strip()})" if v.strip() else "sin clase"

def conteo_clave(seccion):
    cuenta = {a: 0 for a in ASIGNATURAS_CLAVE}
    for f in seccion["filas"]:
        for v in f["dias"].values():
            if asignatura_clave(v):
                cuenta[asignatura_clave(v)] += 1
    return cuenta

def html_horario(filas, lado):
    """Tabla HTML de un lado (0 = Director, 1 = TGE) con asignaturas clave en color y diferencias en rojo."""
    cab = "".join(f"<th>{NOMBRE_DIA[d]}</th>" for d in DIAS_HORARIO)
    cuerpo = ""
    for hora, celdas in filas:
        tds = ""
        for d in DIAS_HORARIO:
            texto, distinto = celdas[d][lado], celdas[d][2]
            clave = asignatura_clave(texto)
            clases = ("clave" if clave else "otra") + (" dif" if distinto else "")
            fondo = f" style='background:{COLOR_ASIGNATURA[clave]}'" if clave and not distinto else ""
            tds += f"<td class='{clases}'{fondo}>{esc(texto.strip())}</td>"
        cuerpo += f"<tr><td class='hora'>{esc(hora)}</td>{tds}</tr>"
    return f"<div class='horario-cont'><table class='horario'><thead><tr><th>Hora</th>{cab}</tr></thead>" \
           f"<tbody>{cuerpo}</tbody></table></div>"

def fuente_horario(etiqueta, clave, ayuda):
    """Archivo .xlsx de horarios subido desde la computadora. Se conserva al cambiar de hoja (los widgets se
    borran al no mostrarse, por eso se guarda aparte en la sesión).
    Devuelve una función que entrega los bytes del Excel, o None si aún no se subió nada."""
    st.markdown(f"**{etiqueta}**")
    k_subir = f"w{clave}_subir"
    ya_mostrado = k_subir in st.session_state           # False recién vuelto de otra hoja
    tenia_archivo = st.session_state.get(f"{clave}_en_uploader", False)
    subido = st.file_uploader("Excel (.xlsx)", type=["xlsx", "xlsm"], key=k_subir, help=ayuda)
    if subido:
        st.session_state[f"{clave}_archivo"] = (subido.getvalue(), subido.name)
    elif ya_mostrado and tenia_archivo:                  # el usuario quitó el archivo con la «x»
        st.session_state.pop(f"{clave}_archivo", None)
    st.session_state[f"{clave}_en_uploader"] = bool(subido)
    guardado = st.session_state.get(f"{clave}_archivo")
    if not guardado:
        return None
    if not subido:
        st.caption(f"Se usa el archivo ya subido: {guardado[1]} (suba otro para reemplazarlo).")
    return lambda: guardado[0]

def mostrar_comparacion_horarios():
    st.markdown("<div class='interes-titulo'>Comparación de horarios: Director vs TGE</div>"
                "<div class='paso'>Suba el archivo Excel (.xlsx) de cada horario. Se contrastan por grado "
                "las asignaturas <b style='display:inline'>MATEMATICA, LENGUAJE, RE-MATEMATICA y RE-LENGUAJE</b>; "
                "las demás se muestran en gris y no se comparan. No cuentan como diferencia las mayúsculas, "
                "tildes ni plurales (Matemáticas = Matemática), y «Remediación», «Refuerzo» y «RE» se toman "
                "como equivalentes (p. ej. Remediación Matemáticas = Refuerzo Matemática).</div>",
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        fuente_d = fuente_horario("1. Horarios proporcionados por el Director", "_horario_director",
                                  "Excel con una hoja por grado/sección (HORA, LUNES … VIERNES).")
    with c2:
        fuente_t = fuente_horario("2. Horarios validados por el TGE", "_horario_tge",
                                  "Excel con una hoja por grado/sección (HORA, LUNES … VIERNES).")
    if not (fuente_d and fuente_t):
        st.caption("Cuando estén subidos los dos archivos se mostrará la comparación.")
        return
    try:
        hor_d = leer_horarios(fuente_d())
    except Exception as e:
        st.error(f"Horarios del Director: {e}")
        return
    try:
        hor_t = leer_horarios(fuente_t())
    except Exception as e:
        st.error(f"Horarios del TGE: {e}")
        return
    if not hor_d or not hor_t:
        st.error("No se encontraron hojas con encabezado HORA, LUNES … VIERNES en "
                 + ("el archivo del Director." if not hor_d else "el archivo del TGE."))
        return

    titulos_t = {quitar_acentos(s["titulo"]): n for n, s in hor_t.items()}
    pares, usadas_t = [], set()
    for nombre, sec_d in hor_d.items():
        n_t = nombre if nombre in hor_t else titulos_t.get(quitar_acentos(sec_d["titulo"]))
        pares.append((nombre, sec_d, hor_t.get(n_t) if n_t else None))
        if n_t:
            usadas_t.add(n_t)
    pares += [(n, None, s) for n, s in hor_t.items() if n not in usadas_t]

    con_contraste = []
    for nombre, sec_d, sec_t in pares:
        titulo = (sec_d or sec_t)["titulo"]
        if not sec_d or not sec_t:
            falta = "del Director" if not sec_d else "del TGE"
            con_contraste.append(titulo)
            with st.expander(f"⚠️ {titulo} (hoja {nombre}) — falta en el archivo {falta}", expanded=True):
                st.markdown(f"<div class='veredicto mal'>Esta sección no aparece en el archivo {falta}; "
                            f"no se puede contrastar.</div>", unsafe_allow_html=True)
            continue
        filas, difs = comparar_seccion(sec_d, sec_t)
        if difs:
            con_contraste.append(titulo)
        icono = "⚠️" if difs else "✅"
        resumen = f"{len(difs)} diferencia{'s' if len(difs) != 1 else ''}" if difs else "sin diferencias"
        with st.expander(f"{icono} {titulo} (hoja {nombre}) — {resumen}", expanded=bool(difs)):
            col_d, col_t = st.columns(2)
            col_d.markdown(f"<div class='horario-titulo'>Propuesta del Director</div>{html_horario(filas, 0)}",
                           unsafe_allow_html=True)
            col_t.markdown(f"<div class='horario-titulo'>Validado por el TGE</div>{html_horario(filas, 1)}",
                           unsafe_allow_html=True)
            cd, ct = conteo_clave(sec_d), conteo_clave(sec_t)
            periodos = " · ".join(
                (f"<b style='color:#B42318'>{a}: Director {cd[a]} / TGE {ct[a]}</b>" if cd[a] != ct[a]
                 else f"{a}: {cd[a]}") for a in ASIGNATURAS_CLAVE)
            st.markdown(f"<div class='periodos'>Períodos por semana — {periodos}</div>", unsafe_allow_html=True)
            if not difs:
                st.markdown("<div class='veredicto bien'>✅ Similitud: el horario del Director y el validado por "
                            "el TGE coinciden en MATEMATICA, LENGUAJE, RE-MATEMATICA y RE-LENGUAJE.</div>",
                            unsafe_allow_html=True)
            else:
                lista = "".join(f"<li><b>{esc(dia)} {esc(hora)}:</b> Director → {esc(describir(vd))}; "
                                f"TGE → {esc(describir(vt))}</li>" for dia, hora, vd, vt in difs)
                st.markdown(f"<div class='veredicto mal'>⚠️ Diferencias entre la propuesta del Director y lo "
                            f"validado por el TGE:<ul>{lista}</ul></div>", unsafe_allow_html=True)

    total = len(pares)                          # secciones registradas (hojas de los archivos)
    coinciden = total - len(con_contraste)
    st.session_state["_resultado_horarios"] = (coinciden, total)   # lo usa la comparación con la autoevaluación
    detalle_total = ("" if len(hor_d) == len(hor_t) else
                     f"Hojas: Director {len(hor_d)} · TGE {len(hor_t)}")
    tarjetas = (
        f"<div class='tarjeta'><div class='t'>Secciones cuyo horario coincide con el horario registrado "
        f"en el PME</div><div class='v'>{coinciden}</div></div>"
        f"<div class='tarjeta'><div class='t'>Total de secciones del CE</div><div class='v'>{total}</div>"
        + (f"<div class='c'>{esc(detalle_total)}</div>" if detalle_total else "") + "</div>")
    st.markdown(f"<div class='horario-total'>Secciones con contrastes entre el Director y el TGE: "
                f"<b>{len(con_contraste)} de {total}</b>"
                + (f"<br><span>{esc(', '.join(con_contraste))}</span>" if con_contraste else
                   "<br><span>Todas las secciones coinciden.</span>")
                + f"<div class='horario-interes'>Datos de interés para la autoevaluación:</div>"
                  f"<div class='tarjetas'>{tarjetas}</div></div>", unsafe_allow_html=True)


# B.6 Registro de revisiones para supervisión (hoja de Google en la cuenta institucional) ----------
# La hoja de cálculo es del usuario institucional y tiene un Apps Script publicado como aplicación web
# (archivo registro_supervision_apps_script.gs). La página le envía las filas por HTTPS con un token
# secreto; el script, que se ejecuta como el dueño de la hoja, las agrega a la pestaña «registro».
# No se necesitan claves de cuenta de servicio. Configuración en Secrets (antes de [auth]):
#   registro_url   = "https://script.google.com/macros/s/…/exec"
#   registro_token = "el mismo texto largo guardado como propiedad TOKEN del script"
# Nunca se borran filas: si un CE se registra otra vez con el mismo tipo, supervisión usa el más reciente.
COLUMNAS_REGISTRO = ["registro_id", "fecha", "codigo_ce", "nombre_ce", "tipo_revision", "registrado_por",
                     "indicador", "hoja", "estado", "n_inconsistencias", "detalle"]
# «Mantener dato, validado por supervisión» (Resumen de concordancia, revisión Corregida): el líder de calidad confirma que
# el dato que no concuerda se mantiene. La hoja se registra con este estado en lugar de «Inconsistente": no cuenta como
# pendiente y se pinta con COLOR_VALIDADO en los gráficos y tablas de Supervisión.
ESTADO_VALIDADO = "Validado por supervisión"
COLOR_VALIDADO = "#8E44AD"
TIPOS_REVISION = {"Inicial": "Inicial: primera entrega del equipo directivo (puede tener inconsistencias)",
                  "Corregida": "Corregida: después de pedir al equipo directivo que solvente las inconsistencias"}
ZONA_HORARIA = dt.timezone(dt.timedelta(hours=-6))     # El Salvador (UTC-6); el servidor usa UTC

def registro_configurado():
    return bool(leer_secreto("registro_url")) and bool(leer_secreto("registro_token"))

def llamar_registro(accion, **datos):
    """POST a la aplicación web de Apps Script. El token va en el cuerpo (no en el link) y la respuesta es JSON."""
    try:
        r = requests.post(leer_secreto("registro_url"), timeout=60,
                          json={"token": leer_secreto("registro_token"), "accion": accion,
                                "columnas": COLUMNAS_REGISTRO, **datos})
    except requests.RequestException as e:
        raise ValueError(f"no se pudo conectar con la hoja de registro ({type(e).__name__}).")
    try:
        respuesta = r.json()
    except ValueError:
        raise ValueError("la aplicación web de la hoja no respondió como se esperaba. Revise que registro_url sea el "
                         "link que termina en /exec y que la implementación tenga acceso «Cualquier usuario».")
    if not respuesta.get("ok"):
        raise ValueError(f"la hoja de registro rechazó la solicitud: {respuesta.get('error', 'error desconocido')}.")
    return respuesta

@st.cache_data(ttl=60, show_spinner="Leyendo el registro de supervisión…")
def leer_registro():
    valores = llamar_registro("leer").get("filas", [])
    if len(valores) <= 1:
        return pd.DataFrame(columns=COLUMNAS_REGISTRO)
    filas = [[str(x) for x in f][:len(COLUMNAS_REGISTRO)] for f in valores[1:]]
    df = pd.DataFrame([f + [""] * (len(COLUMNAS_REGISTRO) - len(f)) for f in filas], columns=COLUMNAS_REGISTRO)
    df["n_inconsistencias"] = pd.to_numeric(df["n_inconsistencias"], errors="coerce").fillna(0).astype(int)
    # Un doble clic en «Registrar revisión» en el mismo segundo repite el registro_id (p. ej. CE 11486: 60 filas en un
    # registro de 20 indicadores): se deja una fila por registro e indicador.
    return df[df["codigo_ce"] != ""].drop_duplicates(["registro_id", "hoja"], keep="last")

def guardar_registro(filas):
    llamar_registro("agregar", filas=[[str(x) for x in f] for f in filas])
    leer_registro.clear()

def filas_registro(libro, auto, estado, tipo):
    """Una fila por hoja comparada: Correcto / Inconsistente / Validado por supervisión (hojas marcadas en el resumen,
    solo en la revisión Corregida), cuántos datos y cuáles."""
    marcadas = validadas() if tipo == "Corregida" else set()
    ahora = dt.datetime.now(ZONA_HORARIA)
    codigo = codigo_ce(libro)
    nombre = (auto or {}).get("nombre") or libro.get("centro", "").split("—")[-1].strip()
    rid = f"{codigo}-{tipo}-{ahora:%Y%m%d%H%M%S}"
    correo = str(st.user.get("email", "") or "")
    filas = []
    for hoja in libro["hojas"]:
        if hoja in estado:
            problemas = estado[hoja]
            filas.append([rid, f"{ahora:%Y-%m-%d %H:%M}", codigo, nombre, tipo, correo, codigo_de_hoja(hoja) or hoja,
                          hoja, (ESTADO_VALIDADO if hoja in marcadas else "Inconsistente") if problemas else "Correcto",
                          len(problemas), ((f"{ESTADO_VALIDADO} (se mantiene el dato): " if hoja in marcadas and problemas
                                            else "") + " | ".join(problemas))[:4000]])
    return filas

def registro_previo(codigo, tipo):
    """(fecha, registrado_por) del registro más reciente de este CE y tipo en la hoja de supervisión, o None.
    Si la hoja no responde, se devuelve None (el aviso se basa entonces solo en esta sesión)."""
    try:
        reg = leer_registro()
    except Exception:
        return None
    previo = reg[(reg["codigo_ce"] == codigo) & (reg["tipo_revision"] == tipo)]
    if previo.empty:
        return None
    ultimo = previo.loc[previo["registro_id"].idxmax()]
    return ultimo["fecha"], ultimo["registrado_por"]

def panel_registro(libro, auto, estado, codigo_ok, aviso):
    """Barra lateral: botón para guardar el resultado de esta revisión en el registro de supervisión.
    En «aviso» (un espacio de la página principal) recuerda registrar la revisión o avisa que ya se registró."""
    st.sidebar.header("Registro para supervisión")
    st.session_state["_registro_pendiente"] = None      # solo queda pendiente si abajo se ve que falta registrar
    if not registro_configurado():
        st.sidebar.caption("El registro para supervisión aún no está configurado en los Secrets.")
        return
    if not (auto and codigo_ok and estado):
        st.sidebar.caption("Cargue la autoevaluación del CE para poder registrar la revisión.")
        return
    if st.session_state.get("_consolidado_fallo"):
        st.sidebar.warning("No se puede registrar: falta el consolidado (recargue la página en unos minutos). Sin él, el "
                           "resultado sería distinto al de los demás usuarios.")
        return
    tipo = st.session_state.get("tipo_revision") or "Inicial"
    if st.sidebar.button(f"💾 Registrar revisión {tipo.lower()}", use_container_width=True):
        try:
            filas = filas_registro(libro, auto, estado, tipo)
            guardar_registro(filas)
            st.session_state["_registro_hecho"] = (tipo, filas[0][1])
            inconsistentes = sum(1 for f in filas if f[8] == "Inconsistente")
            n_val = sum(1 for f in filas if f[8] == ESTADO_VALIDADO)
            st.session_state["_validacion_pendiente"] = False
            st.sidebar.success(f"Registrada: {len(filas)} indicadores, {inconsistentes} con inconsistencias"
                               + (f", {n_val} validado{'s' if n_val != 1 else ''} por supervisión" if n_val else "") + ".")
        except Exception as e:
            st.sidebar.error(f"No se pudo registrar: {e}")
    hecho = st.session_state.get("_registro_hecho")
    previo = (hecho[1], "usted, en esta sesión") if hecho and hecho[0] == tipo else registro_previo(codigo_ce(libro), tipo)
    if st.session_state.get("_validacion_pendiente"):    # marcó o desmarcó «validado por supervisión»: falta registrarlo
        previo = None
    if previo:
        fecha, quien = previo
        st.sidebar.caption(f"✔ La revisión «{tipo}» de este CE ya está registrada ({fecha}). Si esa versión no presenta "
                           "errores, no es necesario cargar una nueva. Si el equipo directivo corrigió el archivo, "
                           "regístrelo otra vez: supervisión usa siempre el registro más reciente.")
        aviso.markdown(
            f"<div class='veredicto bien'>✅ <b style='display:inline'>La revisión {tipo.lower()} de este Centro Escolar "
            f"ya fue registrada</b> ({esc(fecha)}{' · ' + esc(quien) if quien else ''}). Si la versión de la "
            "autoevaluación ya registrada no presenta errores, <b style='display:inline'>no es necesario cargar una "
            "nueva</b>. Si el equipo directivo corrigió el archivo después de ese registro, cargue la nueva versión con "
            "<b style='display:inline'>«Cambiar archivos»</b> y pulse <b style='display:inline'>«💾 Registrar revisión "
            f"{tipo.lower()}»</b>: supervisión usa siempre el registro más reciente. Para consultar otro Centro Escolar o "
            "la otra revisión, pulse también <b style='display:inline'>«Cambiar archivos»</b> en la barra lateral."
            "</div>", unsafe_allow_html=True)
    else:
        st.session_state["_registro_pendiente"] = tipo
        st.sidebar.caption(f"Revisión «{tipo}». Si corresponde, compare primero los horarios (hoja C4.2).")
        aviso.markdown(
            f"<div class='veredicto mal'>💾 <b style='display:inline'>Recuerde registrar la revisión {tipo.lower()}:</b> "
            f"cuando termine de revisar, pulse <b style='display:inline'>«💾 Registrar revisión {tipo.lower()}»</b> en la "
            "barra lateral para que supervisión vea el resultado.<br><i>Si solo está consultando datos, no es necesario "
            "guardar.</i></div>", unsafe_allow_html=True)

# B.7 Pestaña de supervisión: analítica del antes (inicial) y el después (corregida) ----------
SIMBOLO_RESULTADO = {"Correcto en ambas": "✅", "Resuelta": "❌→✅", "Persiste": "❌→❌", "Nueva inconsistencia": "✅→❌",
                     "Sin revisión corregida": "❌ (falta corregida)", "Correcto (sin revisión corregida)": "✅ (falta corregida)",
                     "Sin revisión inicial": "(solo corregida)", ESTADO_VALIDADO: "🟣 validado por supervisión"}

def es_supervisor():
    correo = str(st.user.get("email", "") or "").strip().lower()
    return bool(correo) and correo in lista_correos("correos_supervision")

# B.5c Usuarios conectados (panel de Supervisión) ---------------------------------------------------------------------
# Solo en memoria del servidor (no se escribe en el Drive ni en archivos): cada pestaña del navegador con la sesión
# iniciada deja su correo, la sección en uso y la hora de su última acción. «Conectado» = la pestaña sigue abierta
# (el servidor mantiene viva su conexión); al cerrarla o reiniciarse la app desaparece de la lista.
MINUTOS_INACTIVO = 15                           # sin acciones en este tiempo: se muestra como «inactivo»

@st.cache_resource(show_spinner=False)
def registro_presencia():
    """{id de sesión: {"correo", "nombre", "rol", "seccion", "ce", "inicio", "ultimo"}} compartido por TODAS las
    sesiones del servidor."""
    return {"candado": threading.Lock(), "sesiones": {}}

def id_sesion():
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        ctx = get_script_run_ctx()
        return ctx.session_id if ctx else None
    except Exception:
        return None

def sesion_abierta(sid):
    """True si la pestaña de esa sesión sigue conectada. Si la versión de Streamlit no permite saberlo, se usa solo
    la última actividad."""
    try:
        from streamlit.runtime import Runtime
        return Runtime.instance().is_active_session(sid)
    except Exception:
        return None

def marcar_presencia(**datos):
    """Actualiza la presencia de esta sesión (correo, sección, CE abierto…) con la hora de esta acción."""
    sid = id_sesion()
    correo = str(st.user.get("email", "") or "").strip().lower()
    if not sid or not correo:
        return
    reg, ahora = registro_presencia(), time.time()
    with reg["candado"]:
        s = reg["sesiones"].setdefault(sid, {"inicio": ahora, "seccion": "", "ce": ""})
        s.update(correo=correo, nombre=str(st.user.get("name", "") or ""), ultimo=ahora,
                 rol="Supervisión" if es_supervisor() else "Revisor", **datos)

def conectados():
    """DataFrame con una fila por correo conectado (varias pestañas del mismo correo se juntan). Limpia las sesiones
    cerradas."""
    reg, ahora = registro_presencia(), time.time()
    with reg["candado"]:
        for sid in list(reg["sesiones"]):
            abierta = sesion_abierta(sid)
            if abierta is False or (abierta is None and ahora - reg["sesiones"][sid]["ultimo"] > MINUTOS_INACTIVO * 60):
                reg["sesiones"].pop(sid)
        sesiones = [dict(s) for s in reg["sesiones"].values()]
    filas = []
    for correo in sorted({s["correo"] for s in sesiones}):
        ss = sorted((s for s in sesiones if s["correo"] == correo), key=lambda s: s["ultimo"], reverse=True)
        ultimo = ss[0]["ultimo"]
        minutos = int((ahora - ultimo) // 60)
        filas.append({
            "Estado": "🟢 Activo" if minutos < MINUTOS_INACTIVO else "🟡 Inactivo",
            "Correo": correo, "Nombre": ss[0]["nombre"], "Rol": ss[0]["rol"],
            "Sección": ss[0]["seccion"] or "—", "CE abierto": ss[0]["ce"] or "—",
            "Última acción": "ahora" if minutos < 1 else f"hace {minutos} min",
            "Conectado desde": dt.datetime.fromtimestamp(min(s["inicio"] for s in ss), ZONA_HORARIA).strftime("%H:%M"),
            "Pestañas": len(ss), "_ultimo": ultimo})
    df = pd.DataFrame(filas, columns=["Estado", "Correo", "Nombre", "Rol", "Sección", "CE abierto", "Última acción",
                                      "Conectado desde", "Pestañas", "_ultimo"])
    df["_inactivo"] = df["Estado"] != "🟢 Activo"
    return df.sort_values(["_inactivo", "_ultimo"], ascending=[True, False]).drop(columns=["_ultimo", "_inactivo"])

@st.fragment
def panel_conectados():
    """Botón desplegable (arriba a la derecha de Supervisión) con los correos conectados en este momento. El botón
    «Actualizar» solo vuelve a dibujar este panel."""
    df = conectados()
    activos = int((df["Estado"] == "🟢 Activo").sum())
    with st.popover(f"🟢 Conectados ahora: {len(df)}", use_container_width=True,
                    help="Cuentas con la página abierta en este momento"):
        st.markdown(f"**Usuarios conectados** · {activos} activo(s), {len(df) - activos} inactivo(s)")
        if df.empty:
            st.caption("No hay otras sesiones abiertas.")
        else:
            st.dataframe(df, hide_index=True, use_container_width=True,
                         column_config={"Pestañas": st.column_config.NumberColumn(width="small")})
        c1, c2 = st.columns([1, 2])
        c1.button("🔄 Actualizar", key="act_conectados", use_container_width=True)
        c2.caption(f"Actualizado a las {dt.datetime.now(ZONA_HORARIA):%H:%M:%S}.")
        st.caption(f"🟢 Activo: hizo alguna acción en los últimos {MINUTOS_INACTIVO} min. 🟡 Inactivo: tiene la página "
                   "abierta pero sin acciones recientes. Al cerrar la pestaña desaparece de la lista. «CE abierto»: el "
                   "archivo de Indicadores cargado en la sección Revisión del CE. La lista se guarda solo en la memoria "
                   "del servidor (no queda registro) y se vacía si la app se reinicia.")

def orden_indicador(cod):
    """Clave de orden natural en texto: «C1.2» -> «001.002» (C1.2 antes de C1.10)."""
    return ".".join(f"{int(x):03d}" for x in re.findall(r"\d+", str(cod))) or "999"

def ultimo_por_tipo(df):
    """Solo el registro más reciente de cada CE y tipo de revisión (registro_id termina en fecha y hora)."""
    if df.empty:
        return df
    ultimos = df.groupby(["codigo_ce", "tipo_revision"])["registro_id"].max()
    return df[df["registro_id"].isin(ultimos.values)]

def antes_despues(ult):
    """Una fila por CE e indicador con el estado inicial, el corregido y el resultado."""
    base = ["codigo_ce", "hoja", "nombre_ce", "indicador", "estado", "n_inconsistencias", "detalle", "fecha",
            "registrado_por"]
    ini = ult[ult["tipo_revision"] == "Inicial"][base]
    cor = ult[ult["tipo_revision"] == "Corregida"][base]
    m = ini.merge(cor, on=["codigo_ce", "hoja"], how="outer", suffixes=("_ini", "_cor"))
    m["nombre_ce"] = m["nombre_ce_ini"].fillna(m["nombre_ce_cor"])
    m["indicador"] = m["indicador_ini"].fillna(m["indicador_cor"])
    m["resultado"] = m.apply(resultado_par, axis=1) if len(m) else pd.Series(dtype=str)
    m["_o"] = m["indicador"].map(orden_indicador)
    return m.sort_values(["codigo_ce", "_o"]).drop(columns="_o").reset_index(drop=True)

def resultado_par(r):
    """Resultado del antes y después de una fila con estado_ini y estado_cor («Correcto» / «Inconsistente» / vacío)."""
    ei, ec = r["estado_ini"], r["estado_cor"]
    if pd.isna(ec):
        return "Sin revisión corregida" if ei == "Inconsistente" else "Correcto (sin revisión corregida)"
    if ec == ESTADO_VALIDADO:
        return ESTADO_VALIDADO
    if pd.isna(ei):
        return "Sin revisión inicial"
    if ei == "Inconsistente":
        return "Resuelta" if ec == "Correcto" else "Persiste"
    return "Nueva inconsistencia" if ec == "Inconsistente" else "Correcto en ambas"

def resumen_por_ce(ult, ad):
    filas = []
    for cod, g in ult.groupby("codigo_ce"):
        fila = {"Código CE": cod, "Centro escolar": g["nombre_ce"].iloc[0]}
        for tipo in TIPOS_REVISION:
            t = g[g["tipo_revision"] == tipo]
            ok = int((t["estado"] == "Correcto").sum())
            fila[f"Fecha {tipo.lower()}"] = t["fecha"].iloc[0] if len(t) else ""
            fila[f"Indicadores correctos ({tipo.lower()})"] = ok if len(t) else None
            fila[f"Indicadores con inconsistencia ({tipo.lower()})"] = (int((t["estado"] == "Inconsistente").sum())
                                                                       if len(t) else None)
            if tipo == "Corregida":
                fila["Indicadores validados por supervisión (corregida)"] = (
                    int((t["estado"] == ESTADO_VALIDADO).sum()) if len(t) else None)
            fila[f"% correctos ({tipo.lower()})"] = round(100 * ok / len(t), 1) if len(t) else None
        r = ad[ad["codigo_ce"] == cod]["resultado"]
        for clave in ("Resuelta", "Persiste", "Nueva inconsistencia", ESTADO_VALIDADO):
            fila[{"Resuelta": "Resueltas", "Persiste": "Persisten", "Nueva inconsistencia": "Nuevas",
                  ESTADO_VALIDADO: "Validadas por supervisión"}[clave]] = int((r == clave).sum())
        filas.append(fila)
    df = pd.DataFrame(filas)
    for col in [c for c in df.columns if c.startswith("Indicadores ")]:   # incluye «validados por supervisión»
        df[col] = df[col].astype("Int64")                 # conteos sin decimales aunque falte una revisión
    if len(df):
        df.insert(2, COL_SITUACION, df["Código CE"].map(situacion_por_ce(ad)))
    return ordenar_por_situacion(df)

def resumen_por_indicador(ult, ad):
    """Por indicador: CE con cada revisión, cuántos con inconsistencia y qué % son (el % se calcula sobre los CE
    que tienen esa revisión registrada, así la corregida no «mejora» solo porque aún hay pocas registradas)."""
    filas = []
    for ind in sorted(ult["indicador"].unique(), key=orden_indicador):
        g = ult[ult["indicador"] == ind]
        r = ad[ad["indicador"] == ind]["resultado"]
        fila = {"Indicador": ind, "CE evaluados": g["codigo_ce"].nunique()}
        for tipo in TIPOS_REVISION:
            t = g[g["tipo_revision"] == tipo]
            n, mal = t["codigo_ce"].nunique(), int((t["estado"] == "Inconsistente").sum())
            fila[f"CE con revisión {tipo.lower()}"] = n
            fila[f"CE con inconsistencia ({tipo.lower()})"] = mal
            fila[f"% CE con inconsistencia ({tipo.lower()})"] = round(100 * mal / n, 1) if n else None
        fila.update({"Resueltas": int((r == "Resuelta").sum()), "Persisten": int((r == "Persiste").sum()),
                     "Nuevas": int((r == "Nueva inconsistencia").sum()),
                     "CE validados por supervisión": int((r == ESTADO_VALIDADO).sum())})
        filas.append(fila)
    return pd.DataFrame(filas)

def matriz_ce_indicador(ad):
    """Tabla CE × indicador con símbolos; la segunda columna es la situación del CE y las filas van agrupadas por ella."""
    if ad.empty:
        return pd.DataFrame()
    t = ad.assign(CE=ad["codigo_ce"] + " — " + ad["nombre_ce"].fillna(""), s=ad["resultado"].map(SIMBOLO_RESULTADO))
    mat = t.pivot_table(index="CE", columns="indicador", values="s", aggfunc="first", fill_value="")
    mat = mat[sorted(mat.columns, key=orden_indicador)].reset_index()
    mat.columns.name = None
    sit = situacion_por_ce(ad)
    mat.insert(1, COL_SITUACION, mat["CE"].str.split(" — ").str[0].map(sit))
    return ordenar_por_situacion(mat, "CE")

# Situación de cada CE después del proceso de corrección (separa en el mapa, las tablas y el Excel a los CE que ya
# solventaron sus inconsistencias de los que siguen con inconsistencias a pesar de la revisión corregida).
# {situación: (icono, color, color claro para Excel, nombre corto de hoja de Excel)}; el orden es el de los cuadros.
COL_SITUACION = "Situación del CE"
SITUACIONES_CE = {
    "Con inconsistencias después de la corrección": ("❌", "#B42318", "FDECEC", "CE con pendientes tras corregir"),
    "Sin revisión corregida (con inconsistencias en la inicial)": ("⏳", "#ED7D31", "FBE5D6", "CE sin revisión corregida"),
    "Solventado: sin inconsistencias en la corregida": ("✅", "#375623", "E2EFDA", "CE solventados"),
    "Correcto desde la inicial (falta la corregida)": ("✅", "#A9D08E", "F1F8EC", "CE correctos en la inicial"),
}

def situacion_por_ce(ad):
    """{código CE: situación} según el último registro inicial y corregido de cada CE:
    con revisión corregida → «Con inconsistencias después de la corrección» si algún indicador sigue inconsistente en la
    corregida, si no «Solventado»; sin revisión corregida → según la inicial tenga o no indicadores inconsistentes."""
    sit = {}
    for cod, g in ad.groupby("codigo_ce"):
        if g["estado_cor"].notna().any():
            sit[cod] = list(SITUACIONES_CE)[0 if (g["estado_cor"] == "Inconsistente").any() else 2]
        else:
            sit[cod] = list(SITUACIONES_CE)[1 if (g["estado_ini"] == "Inconsistente").any() else 3]
    return sit

def ordenar_por_situacion(df, col_ce="Código CE"):
    """Agrupa las filas por situación (en el orden de SITUACIONES_CE) sin cambiar el orden dentro de cada grupo."""
    if df.empty or COL_SITUACION not in df:
        return df
    orden = {s: i for i, s in enumerate(SITUACIONES_CE)}
    return (df.assign(_s=df[COL_SITUACION].map(orden).fillna(len(orden)), _i=range(len(df)))
            .sort_values(["_s", "_i"]).drop(columns=["_s", "_i"]).reset_index(drop=True))

def colorear_situacion(ws):
    """Excel: pinta cada celda de la columna «Situación del CE» con el color de su situación."""
    from openpyxl.styles import Font, PatternFill
    col = next((c.column for c in ws[1] if c.value == COL_SITUACION), None)
    if not col:
        return
    for fila in range(2, ws.max_row + 1):
        celda = ws.cell(fila, col)
        datos = SITUACIONES_CE.get(celda.value)
        if datos:
            celda.fill = PatternFill("solid", fgColor=datos[2])
            celda.font = Font(bold=True, color=datos[1].lstrip("#"))

def mapa_ce_indicador(alt, t, orden, tooltip_extra=()):
    """Mapa de calor CE × indicador (t = filas del antes y después con las columnas CE y pend).
    tooltip_extra = otras columnas para el cuadro que aparece al pasar el cursor (p. ej. los campos que faltan)."""
    orden_ce = (t.drop_duplicates("codigo_ce").assign(_l=lambda x: x["codigo_ce"].str.len())
                .sort_values(["pend", "_l", "codigo_ce"], ascending=[False, True, True])["CE"].tolist())
    t = t.assign(Inicial=t["estado_ini"].fillna("—"), Corregida=t["estado_cor"].fillna("—"),
                 reg_ini=(t["registrado_por_ini"].fillna("—") + " · " + t["fecha_ini"].fillna("—")),
                 reg_cor=(t["registrado_por_cor"].fillna("—") + " · " + t["fecha_cor"].fillna("—")))
    return alt.Chart(t).mark_rect(stroke="white", strokeWidth=1).encode(
        x=alt.X("indicador:N", sort=orden, title=None, axis=alt.Axis(orient="top", labelAngle=-90)),
        y=alt.Y("CE:N", sort=orden_ce, title=None, axis=alt.Axis(labelLimit=260)),
        color=alt.Color("resultado:N", title="Resultado", legend=alt.Legend(orient="bottom", columns=4),
                        scale=alt.Scale(domain=list(COLORES_MAPA), range=list(COLORES_MAPA.values()))),
        tooltip=["CE", alt.Tooltip(f"{COL_SITUACION}:N"), alt.Tooltip("indicador:N", title="Indicador"), "Inicial",
                 "Corregida", alt.Tooltip("resultado:N", title="Resultado"),
                 alt.Tooltip("pend:Q", title="Pendientes del CE"), alt.Tooltip("reg_ini:N", title="Registró la inicial"),
                 alt.Tooltip("reg_cor:N", title="Registró la corregida"), *tooltip_extra]
    ).properties(height=ALTO_FILA_MAPA * len(orden_ce),
                 # «fit-x»: solo el ancho se ajusta a la página. Con el «fit» que Streamlit usa por defecto, la altura
                 # también debía contener las etiquetas de arriba y la leyenda, y con pocos CE las filas se aplastaban.
                 autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def matriz_mapa(parte, orden):
    """Tabla del mapa de calor para Excel: una fila por CE (en el orden del mapa) y una columna por indicador con el
    resultado del antes y después (las celdas se colorean como en el mapa con excel_analisis(…, resultados=True))."""
    mat = parte.pivot_table(index="codigo_ce", columns="indicador", values="resultado", aggfunc="first", fill_value="")
    mat = mat[[c for c in orden if c in mat.columns] + sorted(set(mat.columns) - set(orden), key=orden_indicador)]
    info = parte.drop_duplicates("codigo_ce").set_index("codigo_ce")
    mat.insert(0, "Centro escolar", info["nombre_ce"].reindex(mat.index).fillna(""))
    mat.insert(1, COL_SITUACION, info[COL_SITUACION].reindex(mat.index))
    mat.insert(2, "Indicadores pendientes", info["pend"].reindex(mat.index).astype(int))
    mat = mat.reset_index().rename(columns={"codigo_ce": "Código CE"})
    mat.columns.name = None
    return (mat.assign(_l=mat["Código CE"].str.len())
            .sort_values(["Indicadores pendientes", "_l", "Código CE"], ascending=[False, True, True])
            .drop(columns="_l").reset_index(drop=True))

LEYENDA_MAPA_EXCEL = pd.DataFrame({
    "Resultado": ["Correcto en ambas", "Resuelta", "Correcto (sin revisión corregida)", "Persiste",
                  "Nueva inconsistencia", "Sin revisión corregida", "Sin revisión inicial", ESTADO_VALIDADO],
    "Significado": ["Sin inconsistencias en la inicial ni en la corregida.",
                    "Inconsistente en la inicial y correcto en la corregida.",
                    "Correcto en la inicial; aún no se registra la corregida.",
                    "Inconsistente en la inicial y en la corregida (pendiente).",
                    "Correcto en la inicial e inconsistente en la corregida (pendiente).",
                    "Inconsistente en la inicial; aún no se registra la corregida (pendiente).",
                    "Solo existe la revisión corregida.",
                    "Inconsistente, pero el líder de calidad mantuvo el dato porque supervisión lo validó (no es pendiente)."]})

def mostrar_mapas_por_situacion(alt, t, orden, clave, notas, detalle, nombre_excel, tooltip_extra=()):
    """Cifras y barra por situación del CE y un mapa de calor por situación (el primero abierto), cada uno con su
    descarga en Excel: hoja «Mapa» (CE × indicador, coloreada), «Detalle» (detalle(parte)) y «Leyenda».
    t = filas del antes y después con CE, pend y COL_SITUACION; notas = texto bajo cada mapa (una por situación)."""
    sit = t.drop_duplicates("codigo_ce").set_index("codigo_ce")[COL_SITUACION]
    n_sit, n_ce = sit.value_counts(), len(sit)
    k = st.container(key=f"cifras_ajuste_{clave}").columns(len(SITUACIONES_CE))   # textos completos (ver B.1)
    for col, (s, (icono, *_)) in zip(k, SITUACIONES_CE.items()):
        col.metric(f"{icono} {s}", int(n_sit.get(s, 0)),
                   f"{100 * n_sit.get(s, 0) / n_ce:.0f} % de {n_ce} CE" if n_ce else None, delta_color="off")
    d = pd.DataFrame({COL_SITUACION: list(SITUACIONES_CE), "CE": [int(n_sit.get(s, 0)) for s in SITUACIONES_CE]})
    d = d[d["CE"] > 0].assign(x="CE", orden=lambda x: x[COL_SITUACION].map(list(SITUACIONES_CE).index))
    st.altair_chart(alt.Chart(d).mark_bar(height=34).encode(
        x=alt.X("CE:Q", stack="normalize", axis=alt.Axis(format="%", title=None)),
        y=alt.Y("x:N", axis=None), order=alt.Order("orden:Q"),
        color=alt.Color(f"{COL_SITUACION}:N", title=None, legend=alt.Legend(orient="bottom", columns=2, labelLimit=400),
                        scale=alt.Scale(domain=list(SITUACIONES_CE), range=[v[1] for v in SITUACIONES_CE.values()])),
        tooltip=[COL_SITUACION, "CE"]).properties(height=90), use_container_width=True, key=f"barra_{clave}")
    st.caption("Cada CE aparece en un solo mapa, según su situación. Ábralos para ver qué indicadores siguen pendientes; "
               "cada mapa se descarga en Excel con el botón que tiene debajo.")
    for i, (s, (icono, _, _, corto)) in enumerate(SITUACIONES_CE.items()):
        parte = t[t[COL_SITUACION] == s]
        if parte.empty:
            continue
        with st.expander(f"{icono} {s} · {parte['codigo_ce'].nunique()} CE", expanded=i == 0):
            st.altair_chart(mapa_ce_indicador(alt, parte, orden, tooltip_extra), use_container_width=True,
                            key=f"mapa_{clave}_{i}")
            st.caption(notas[i] + " Ordenado de más a menos pendientes.")
            st.download_button(
                "Descargar este mapa en Excel (.xlsx)",
                excel_analisis({"Mapa": matriz_mapa(parte, orden), "Detalle": detalle(parte),
                                "Leyenda": LEYENDA_MAPA_EXCEL}, resultados=True),
                f"{nombre_excel}_{corto.replace(' ', '_')}_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx", MIME_XLSX,
                icon=":material/download:", key=f"dl_{clave}_{i}", on_click="ignore")

NOTAS_MAPA_REGISTRO = [
    "Estos CE ya registraron la revisión corregida, pero siguen con indicadores inconsistentes (rojo «Persiste» o "
    "naranja «Nueva inconsistencia»): son los que necesitan acompañamiento.",
    "Aún falta registrar su revisión corregida; los cuadros rosados son las inconsistencias de la inicial por corregir.",
    "Registraron la revisión corregida y ya no tienen indicadores inconsistentes: verde oscuro = resuelto en la corregida.",
    "Sin inconsistencias en la revisión inicial; aún no registran la corregida."]
def notas_mapa_textos(que, hoja):
    """Texto bajo cada mapa (uno por situación) del mapa de textos de una hoja de la autoevaluación."""
    return [f"Estos CE ya registraron la revisión corregida, pero en la versión guardada aún falta {que} (rojo "
            "«Persiste» o naranja «Nueva inconsistencia»): son los que necesitan acompañamiento.",
            f"Aún falta registrar su revisión corregida; los cuadros rosados son las subcategorías de {hoja} que tenían "
            "campos vacíos en la inicial.",
            f"Registraron la revisión corregida y ya tienen completa {hoja}: verde oscuro = completado en la corregida.",
            f"{hoja[0].upper() + hoja[1:]} estaba completa en la revisión inicial; aún no registran la corregida."]

# El mapa de textos se muestra en dos partes separadas: C Matriz y F Análisis (F.1 y F.2). Cada parte tiene su propia
# situación del CE, sus propios mapas y su propia descarga en Excel. «secciones» = secciones del perfil de llenado.
PARTES_TEXTOS = {
    "C": {"titulo": "Parte 1 · C Matriz: evidencia y prioridad en el plan (subcategorías en nivel 1 y 2)",
          "color": "#1F4E79", "secciones": ("C",), "clave": "mapa_textos_c", "excel": "mapa_textos_C_Matriz",
          "sin_oblig": "ninguna subcategoría en nivel 1 o 2 en la C Matriz",
          "notas": notas_mapa_textos("la evidencia o la prioridad (Sí/No) de la C Matriz", "la C Matriz")},
    "F": {"titulo": "Parte 2 · F Análisis: F.1 Brechas priorizadas (causa y acciones) y F.2 Buenas prácticas (práctica "
                    "y cómo se sostiene)",
          "color": "#7030A0", "secciones": ("F", "F2"), "clave": "mapa_textos_f", "excel": "mapa_textos_F_Analisis",
          "sin_oblig": "ninguna brecha en F.1 ni buena práctica en F.2",
          "notas": notas_mapa_textos("algún texto de F.1 o F.2 en F Análisis", "la hoja F Análisis")},
}

# Mapa de C Matriz y F Análisis (textos y prioridades que el equipo directivo debe completar, ver A.6e): se calcula con
# el perfil de llenado de la versión GUARDADA de cada revisión (la autoevaluación cargada al pulsar «💾 Registrar
# revisión …»; si se registró varias veces, la del registro más reciente), igual que el registro de revisiones.
def faltantes_perfil(perfil, secciones=("C", "F", "F2")):
    """{subcategoría: [campos que faltan]} de un perfil de llenado, con los criterios de «Revisión del CE»:
    C Matriz en nivel 1 o 2 → «Evidencia y razón del nivel» y prioridad Sí/No; F.1 → causa principal y posibles
    acciones; F.2 → práctica y cómo se sostiene. Solo aparecen las subcategorías con algún campo obligatorio
    (lista vacía = completa). «secciones» limita la revisión a C (C Matriz) o a F y F2 (F Análisis).
    C2.3 (SUBCATEGORIAS_SIN_ACCIONES) no se exige en la C Matriz ni en F.1, aunque esté en nivel 1 o 2."""
    res = {}
    perfil = {k: v for k, v in perfil.items() if k in secciones}
    for sc, v in (perfil.get("C") or {}).items():
        if sc in SUBCATEGORIAS_SIN_ACCIONES:
            continue
        try:
            if es_numero(v[0]) and int(v[0]) in (1, 2):
                f = res.setdefault(sc, [])
                if not v[2]:
                    f.append("C Matriz: evidencia y razón del nivel")
                if quitar_acentos(str(v[3])).strip() not in ("si", "no"):
                    f.append("C Matriz: prioridad en el plan (Sí/No)")
        except (IndexError, TypeError, ValueError):
            continue
    for sc, v in (perfil.get("F") or {}).items():
        if len(v) >= 5 and sc not in SUBCATEGORIAS_SIN_ACCIONES:
            f = res.setdefault(sc, [])
            if not v[3]:
                f.append("F.1: causa principal identificada")
            if not v[4]:
                f.append("F.1: posibles acciones")
    for sc, v in (perfil.get("F2") or {}).items():
        if len(v) >= 3:
            f = res.setdefault(sc, [])
            if not v[1]:
                f.append("F.2: práctica que explica el resultado")
            if not v[2]:
                f.append("F.2: cómo se sostiene sin acompañamiento")
    return res

def antes_despues_textos(codigos=None, secciones=("C", "F", "F2")):
    """(antes y después de C Matriz y/o F Análisis por CE y subcategoría, CE con perfil sin campos obligatorios, CE
    registrados sin perfil guardado). Mismas columnas que antes_despues (estado_ini/cor, detalle = campos que faltan).
    «secciones» = ("C",) para la C Matriz o ("F", "F2") para F Análisis (ver PARTES_TEXTOS)."""
    comp = leer_completitud()
    filas, con_perfil, sin_oblig = {}, {"ini": set(), "cor": set()}, set()
    for tipo, suf in (("Inicial", "ini"), ("Corregida", "cor")):
        for cod, pf in perfiles_guardados(comp, tipo).items():
            if codigos is not None and cod not in codigos:
                continue
            con_perfil[suf].add(cod)
            falt = faltantes_perfil(pf.get("perfil") or {}, secciones)
            if not falt:
                sin_oblig.add(cod)
            for sc, lista in falt.items():
                r = filas.setdefault((cod, sc), {"codigo_ce": cod, "nombre_ce": pf["nombre"], "indicador": sc})
                r.update({f"estado_{suf}": "Inconsistente" if lista else "Correcto",
                          f"detalle_{suf}": "; ".join(lista) or "Completo",
                          f"fecha_{suf}": pf["fecha"], f"registrado_por_{suf}": pf["registrado_por"]})
    cols = ["codigo_ce", "nombre_ce", "indicador"] + [f"{c}_{s}" for s in ("ini", "cor")
                                                      for c in ("estado", "detalle", "fecha", "registrado_por")]
    ad = pd.DataFrame(list(filas.values())).reindex(columns=cols)
    for suf in ("ini", "cor"):                          # revisión con perfil, pero la subcategoría ya no pide campos
        falta = ad[f"estado_{suf}"].isna() & ad["codigo_ce"].isin(con_perfil[suf])
        ad.loc[falta, f"estado_{suf}"] = "Correcto"
        ad.loc[falta, f"detalle_{suf}"] = "No aplica (la subcategoría no pide textos en esta revisión)"
    ad["resultado"] = ad.apply(resultado_par, axis=1) if len(ad) else pd.Series(dtype=str)
    ad = (ad.assign(_o=ad["indicador"].map(orden_indicador)).sort_values(["codigo_ce", "_o"]).drop(columns="_o")
          .reset_index(drop=True))
    todos = con_perfil["ini"] | con_perfil["cor"]
    return ad, len(sin_oblig - set(ad["codigo_ce"])), len((codigos or todos) - todos)

def detalle_textos(parte):
    """Hoja «Detalle» del Excel del mapa de C Matriz y F Análisis: una fila por CE y subcategoría."""
    t = parte.rename(columns={"codigo_ce": "Código CE", "nombre_ce": "Centro escolar", "indicador": "Subcategoría",
                              "estado_ini": "Estado inicial", "detalle_ini": "Campos que faltan (inicial)",
                              "estado_cor": "Estado corregida", "detalle_cor": "Campos que faltan (corregida)",
                              "resultado": "Resultado", "fecha_ini": "Fecha inicial",
                              "registrado_por_ini": "Registrado por (inicial)", "fecha_cor": "Fecha corregida",
                              "registrado_por_cor": "Registrado por (corregida)"})
    return t[["Código CE", "Centro escolar", COL_SITUACION, "Subcategoría", "Estado inicial",
              "Campos que faltan (inicial)", "Estado corregida", "Campos que faltan (corregida)", "Resultado",
              "Fecha inicial", "Registrado por (inicial)", "Fecha corregida", "Registrado por (corregida)"]]

def preparar_mapa(ad):
    """Filas del antes y después con la etiqueta del CE, sus pendientes y su situación (para mostrar_mapas_por_situacion).
    Un solo nombre por código de CE: la autoevaluación inicial y la corregida pueden traer el nombre escrito distinto
    (p. ej. con o sin tilde o punto). Con dos nombres, el mapa partía el CE en dos filas y la altura, calculada por
    código, no alcanzaba: las filas se apretaban y no se veían todos los CE del eje Y."""
    nombres = ad[ad["nombre_ce"].fillna("").astype(str).str.strip() != ""].groupby("codigo_ce")["nombre_ce"].agg(
        lambda s: s.value_counts().index[0])                    # el nombre más repetido de cada CE
    ad = ad.assign(nombre_ce=ad["codigo_ce"].map(nombres).fillna(ad["nombre_ce"]))
    sit = situacion_por_ce(ad)
    n_pend = ad[ad["resultado"].isin(PENDIENTES)].groupby("codigo_ce").size()
    return ad.assign(CE=[etiqueta_ce(c, n) for c, n in zip(ad["codigo_ce"], ad["nombre_ce"])],
                     pend=ad["codigo_ce"].map(n_pend).fillna(0).astype(int), **{COL_SITUACION: ad["codigo_ce"].map(sit)})

# Avance del proceso: qué CE del consolidado ya registraron su revisión inicial y su revisión corregida.
ESTADOS_AVANCE = {"Inicial y corregida": "#1F4E79", "Solo inicial (falta corregida)": "#9DC3E6",
                  "Solo corregida (falta inicial)": "#FFC000", "Sin registrar": "#D9D9D9"}
# Resultados que siguen pendientes de solución (para el mapa de calor).
PENDIENTES = {"Persiste": "#B42318", "Nueva inconsistencia": "#ED7D31", "Sin revisión corregida": "#F1A9A0"}
ALTO_FILA_MAPA = 22                                   # px por CE en el mapa (las etiquetas y la leyenda van aparte)
COLORES_MAPA = {"Correcto en ambas": "#A9D08E", "Resuelta": "#548235", ESTADO_VALIDADO: COLOR_VALIDADO, "Correcto (sin revisión corregida)": "#E2EFDA",
                **PENDIENTES, "Sin revisión inicial": "#BFBFBF"}

def consolidado_de_secrets():
    """Consolidado configurado en Secrets (consolidado_drive o consolidado_ruta), sin dibujar nada; o None."""
    link, ruta = leer_secreto("consolidado_drive"), leer_secreto("consolidado_ruta")
    if link:
        return leer_consolidado(descargar_de_drive(link))
    if ruta:
        ruta = ruta if os.path.isabs(ruta) else os.path.join(CARPETA, ruta)
        if os.path.exists(ruta):
            with open(ruta, "rb") as f:
                return leer_consolidado(f.read())
    return None

def ce_del_consolidado(consolidado):
    """{código: nombre} de todos los CE que aparecen en las hojas del consolidado."""
    ces = {}
    for filas in (consolidado or {}).values():
        for fila in filas[:FILAS_BUSQUEDA_ENCABEZADO]:
            nombres = [quitar_acentos(formatear(v)).strip() for v in fila]
            i_cod = next((i for i, n in enumerate(nombres) if n in COLUMNAS_CODIGO_CE), None)
            if i_cod is None:
                continue
            i_nom = next((i for i, n in enumerate(nombres) if n in COLUMNAS_NOMBRE_CE), None)
            for f in filas:
                cod = formatear(f[i_cod]).replace(" ", "").split(".")[0] if i_cod < len(f) else ""
                if re.fullmatch(r"\d{3,}", cod) and cod not in ces:
                    nom = f[i_nom] if i_nom is not None and i_nom < len(f) else ""
                    ces[cod] = " ".join(formatear(nom).split())
            break
    return ces

def avance_ce(ult, universo):
    """Una fila por CE (del consolidado y/o registrados) con sus fechas y en qué etapa va."""
    tipos = ult.groupby("codigo_ce")["tipo_revision"].agg(set).to_dict() if len(ult) else {}
    fechas = ult.groupby(["codigo_ce", "tipo_revision"])["fecha"].first().to_dict() if len(ult) else {}
    nombres = ult.groupby("codigo_ce")["nombre_ce"].last().to_dict() if len(ult) else {}
    filas = []
    for cod in sorted(set(universo) | set(tipos), key=lambda c: (len(c), c)):
        t = tipos.get(cod, set())
        etapa = ("Inicial y corregida" if {"Inicial", "Corregida"} <= t else "Solo inicial (falta corregida)"
                 if "Inicial" in t else "Solo corregida (falta inicial)" if "Corregida" in t else "Sin registrar")
        filas.append({"Código CE": cod, "Centro escolar": universo.get(cod) or nombres.get(cod, ""),
                      "Avance": etapa, "Fecha inicial": fechas.get((cod, "Inicial"), ""),
                      "Fecha corregida": fechas.get((cod, "Corregida"), "")})
    return pd.DataFrame(filas, columns=["Código CE", "Centro escolar", "Avance", "Fecha inicial", "Fecha corregida"])

def etiqueta_ce(codigo, nombre, largo=38):
    nombre = "" if pd.isna(nombre) else str(nombre)
    t = f"{codigo} — {nombre}".strip(" —")
    return t if len(t) <= largo else t[:largo - 1] + "…"

NOMBRES_DETALLE = {"codigo_ce": "Código CE", "nombre_ce": "Centro escolar", "indicador": "Indicador", "hoja": "Hoja",
                   "estado_ini": "Estado inicial", "estado_cor": "Estado corregida", "resultado": "Resultado",
                   "n_inconsistencias_ini": "Datos inconsistentes (inicial)",
                   "n_inconsistencias_cor": "Datos inconsistentes (corregida)",
                   "fecha_ini": "Fecha inicial", "registrado_por_ini": "Registrado por (inicial)",
                   "fecha_cor": "Fecha corregida", "registrado_por_cor": "Registrado por (corregida)",
                   "detalle_ini": "Detalle inicial", "detalle_cor": "Detalle corregida"}

def detalle_antes_despues(ad, con_hoja=True):
    """Tabla del antes y después con todas las variables, incluido quién registró cada revisión y cuándo."""
    cols = [c for c in NOMBRES_DETALLE if con_hoja or c != "hoja"]
    t = ad[cols].rename(columns=NOMBRES_DETALLE)
    for col in ("Datos inconsistentes (inicial)", "Datos inconsistentes (corregida)"):
        t[col] = pd.to_numeric(t[col], errors="coerce").astype("Int64")   # sin decimales aunque falte una revisión
    if len(t):
        t.insert(2, COL_SITUACION, t["Código CE"].map(situacion_por_ce(ad)))
    return ordenar_por_situacion(t)

# Vistas de inconsistencias por CE e indicador (inicial vs corregida), a partir del registro del Google Sheet ---------
COLORES_REVISION = {"Inicial": "#ED7D31", "Corregida": "#1F4E79"}
COL_LISTA = {"Inicial": "Indicadores con inconsistencia (inicial)", "Corregida": "Indicadores con inconsistencia (corregida)"}
COL_N = {"Inicial": "N.º inconsistentes (inicial)", "Corregida": "N.º inconsistentes (corregida)"}

def inconsistencias_por_ce(ad):
    """Una fila por CE: qué indicadores quedaron inconsistentes en la inicial y en la corregida, y el resultado.
    Ordenada de más a menos pendientes (los de la corregida si existe; si no, los de la inicial)."""
    cols = ["Código CE", "Centro escolar", COL_LISTA["Inicial"], COL_N["Inicial"], COL_LISTA["Corregida"],
            COL_N["Corregida"], "Resueltos", "Persisten", "Nuevos", "Indicadores validados por supervisión"]
    filas = []
    for cod, g in ad.groupby("codigo_ce"):
        g = g.sort_values("indicador", key=lambda s: s.map(orden_indicador))
        fila = {"Código CE": cod, "Centro escolar": g["nombre_ce"].iloc[0]}
        for tipo, sufijo, falta in (("Inicial", "ini", "Falta inicial"), ("Corregida", "cor", "Falta corregida")):
            estado = g[f"estado_{sufijo}"]
            mal = g.loc[estado == "Inconsistente", "indicador"].tolist()
            hay = estado.notna().any()
            fila[COL_LISTA[tipo]] = (", ".join(mal) or "Ninguno") if hay else falta
            fila[COL_N[tipo]] = len(mal) if hay else None
        r = g["resultado"]
        fila.update({"Resueltos": int((r == "Resuelta").sum()), "Persisten": int((r == "Persiste").sum()),
                     "Nuevos": int((r == "Nueva inconsistencia").sum()),
                     "Indicadores validados por supervisión": ", ".join(g.loc[r == ESTADO_VALIDADO, "indicador"]) or "—"})
        filas.append(fila)
    df = pd.DataFrame(filas, columns=cols)
    for c in COL_N.values():
        df[c] = df[c].astype("Int64")
    df.insert(2, COL_SITUACION, df["Código CE"].map(situacion_por_ce(ad)))
    pend = df[COL_N["Corregida"]].fillna(df[COL_N["Inicial"]]).fillna(0).astype(int)
    return ordenar_por_situacion(df.assign(_p=pend, _l=df["Código CE"].str.len())
                                 .sort_values(["_p", "_l", "Código CE"], ascending=[False, True, True])
                                 .drop(columns=["_p", "_l"]).reset_index(drop=True))

def grafico_antes_despues_ce(alt, tabla):
    """Puntos unidos por una línea: indicadores con inconsistencia en la inicial (naranja) y en la corregida (azul).
    Solo CE con al menos una inconsistencia en alguna de las dos; devuelve None si no hay ninguno."""
    d = tabla[(tabla[COL_N["Inicial"]].fillna(0) + tabla[COL_N["Corregida"]].fillna(0)) > 0]
    if d.empty:
        return None
    d = d.assign(CE=[etiqueta_ce(c, n) for c, n in zip(d["Código CE"], d["Centro escolar"])])
    orden_ce = d["CE"].tolist()
    largo = pd.DataFrame([{"CE": f["CE"], "Revisión": tipo, "n": int(f[COL_N[tipo]]), "Indicadores": f[COL_LISTA[tipo]]}
                          for _, f in d.iterrows() for tipo in COLORES_REVISION if pd.notna(f[COL_N[tipo]])])
    ambos = d.dropna(subset=[COL_N["Inicial"], COL_N["Corregida"]])
    ambos = pd.DataFrame({"CE": ambos["CE"], "ini": ambos[COL_N["Inicial"]].astype(int),
                          "cor": ambos[COL_N["Corregida"]].astype(int)})
    y = alt.Y("CE:N", sort=orden_ce, title=None, axis=alt.Axis(labelLimit=260))
    x_titulo = "Indicadores con inconsistencia"
    linea = alt.Chart(ambos).mark_rule(color="#BFBFBF", strokeWidth=3).encode(
        x=alt.X("ini:Q", title=x_titulo), x2="cor:Q", y=y)
    puntos = alt.Chart(largo).mark_circle(size=150, opacity=1).encode(
        x=alt.X("n:Q", title=x_titulo, axis=alt.Axis(tickMinStep=1, format="d")), y=y,
        color=alt.Color("Revisión:N", title=None, legend=alt.Legend(orient="bottom"),
                        scale=alt.Scale(domain=list(COLORES_REVISION), range=list(COLORES_REVISION.values()))),
        order=alt.Order("Revisión:N", sort="descending"),          # la corregida se dibuja encima de la inicial
        tooltip=["CE", "Revisión", alt.Tooltip("n:Q", title=x_titulo), "Indicadores"])
    return (linea + puntos).properties(
        height=ALTO_FILA_MAPA * len(orden_ce), autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def grafico_por_indicador(alt, por_ind, orden):
    """Barras agrupadas por indicador: cuántos CE lo tenían inconsistente en la inicial y cuántos en la corregida."""
    largo = pd.DataFrame([{"Indicador": f["Indicador"], "Revisión": tipo,
                           "CE": int(f[f"CE con inconsistencia ({tipo.lower()})"]),
                           "Con revisión": int(f[f"CE con revisión {tipo.lower()}"]),
                           "%": f[f"% CE con inconsistencia ({tipo.lower()})"]}
                          for _, f in por_ind.iterrows() for tipo in COLORES_REVISION])
    if "CE validados por supervisión" in por_ind and por_ind["CE validados por supervisión"].sum():
        largo = pd.concat([largo, pd.DataFrame([{"Indicador": f["Indicador"], "Revisión": ESTADO_VALIDADO,
                                                 "CE": int(f["CE validados por supervisión"]),
                                                 "Con revisión": int(f["CE con revisión corregida"])}
                                                for _, f in por_ind.iterrows()])], ignore_index=True)
    series = {**COLORES_REVISION, ESTADO_VALIDADO: COLOR_VALIDADO}
    return alt.Chart(largo).mark_bar().encode(
        x=alt.X("Indicador:N", sort=orden, title=None, axis=alt.Axis(labelAngle=-45)),
        xOffset=alt.XOffset("Revisión:N", sort=list(series)),
        y=alt.Y("CE:Q", title="CE con inconsistencia", axis=alt.Axis(tickMinStep=1, format="d")),
        color=alt.Color("Revisión:N", title=None, legend=alt.Legend(orient="bottom"),
                        scale=alt.Scale(domain=[s for s in series if s in set(largo["Revisión"])],
                                        range=[c for s, c in series.items() if s in set(largo["Revisión"])])),
        tooltip=["Indicador", "Revisión", alt.Tooltip("CE:Q", title="CE"),
                 alt.Tooltip("Con revisión:Q", title="CE con esta revisión registrada"),
                 alt.Tooltip("%:Q", title="% de CE con inconsistencia", format=".1f")]
    ).properties(height=280)

def excel_supervision(registro, ult, ad, por_ce, por_ind, matriz, avance, incons=None):
    """Libro Excel con el avance, los resúmenes, el antes/después, la matriz, el registro completo y un gráfico."""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, PatternFill, Alignment
    salida = detalle_antes_despues(ad)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        if incons is not None and len(incons):            # situación de los CE: resumen y una hoja por situación
            n_sit = incons[COL_SITUACION].value_counts()
            pd.DataFrame({COL_SITUACION: list(SITUACIONES_CE),
                          "CE": [int(n_sit.get(s, 0)) for s in SITUACIONES_CE],
                          "% de los CE registrados": [round(100 * n_sit.get(s, 0) / len(incons), 1)
                                                      for s in SITUACIONES_CE]}
                         ).to_excel(w, sheet_name="Situación de los CE", index=False)
        avance.to_excel(w, sheet_name="Avance por CE", index=False)
        por_ce.to_excel(w, sheet_name="Resumen por CE", index=False)
        if incons is not None:
            incons.to_excel(w, sheet_name="Inconsistencias por CE", index=False)
            for s, (_, _, _, hoja_s) in SITUACIONES_CE.items():
                parte = incons[incons[COL_SITUACION] == s]
                if len(parte):
                    parte.to_excel(w, sheet_name=hoja_s, index=False)
        por_ind.to_excel(w, sheet_name="Resumen por indicador", index=False)
        salida.to_excel(w, sheet_name="Antes y después", index=False)
        matriz.to_excel(w, sheet_name="Matriz CE x indicador", index=False)
        registro.to_excel(w, sheet_name="Registro completo", index=False)
        for ws in w.book.worksheets:                           # encabezados en azul y anchos legibles
            for c in ws[1]:
                c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E79")
                c.alignment = Alignment(wrap_text=True, vertical="top")
            for col in ws.columns:
                largo = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(60, max(10, largo + 2))
            ws.freeze_panes = "C2" if ws.title == "Matriz CE x indicador" else "A2"
            colorear_situacion(ws)                             # «Situación del CE» con el color de cada situación
        hoja = w.book["Resumen por indicador"]
        if len(por_ind):
            graf = BarChart()
            graf.title, graf.y_axis.title = "% de CE con inconsistencia por indicador", "% de CE"
            columnas = list(por_ind.columns)
            for tipo in TIPOS_REVISION:                       # % inicial y % corregida
                k = columnas.index(f"% CE con inconsistencia ({tipo.lower()})") + 1
                graf.add_data(Reference(hoja, min_col=k, min_row=1, max_row=len(por_ind) + 1), titles_from_data=True)
            graf.set_categories(Reference(hoja, min_col=1, min_row=2, max_row=len(por_ind) + 1))
            graf.width, graf.height = 26, 12
            hoja.add_chart(graf, f"{get_column_letter(len(columnas) + 2)}2")
    return buf.getvalue()

# Explicación para el equipo de supervisión (recuadro desplegable al inicio de cada pestaña) -----------------
EXPLICACION_REGISTRO = """
**¿De dónde salen los datos?** Cada vez que un revisor carga en «Revisión del CE» el archivo de Indicadores y la
autoevaluación de un Centro Escolar y pulsa **«💾 Registrar revisión inicial / corregida»**, la página guarda una fila por
cada indicador (hoja) que pudo comparar, con su estado, cuántos datos fallaron, el detalle, la fecha y el correo de quien
registró. Si un CE no aparece aquí es porque nadie pulsó ese botón para él.

**¿Cuándo un indicador queda «Correcto» o «Inconsistente»?** Para cada indicador se comparan sus datos de interés:
- lo que el equipo directivo escribió en la hoja «Datos de métricas» de la autoevaluación contra el archivo de
  **Indicadores** del CE y contra el **Consolidado**;
- el archivo de Indicadores contra el Consolidado. Si el dato **falta en el Consolidado** (el CE no aparece o la celda
  está vacía) pero existe en Indicadores y **coincide con lo escrito en la autoevaluación**, no cuenta como
  inconsistencia; si no coincide, o la autoevaluación no trae ese dato, sí cuenta.

Basta un dato distinto para que el indicador quede **Inconsistente**; si todos coinciden queda **Correcto**. Diferencias que
**no** cuentan como error: porcentajes que difieren hasta 0.05 puntos por el redondeo de la autoevaluación; en C5.4, horas
que la autoevaluación redondeó al entero (8.5 guardado como 9); y celdas en blanco cuando Indicadores dice «Dato no
disponible» o solo tiene un guion «—»; y en C2.3 Remediación, cuando Indicadores, Consolidado y autoevaluación no
tienen dato (los institutos no llevan remediación; también cuenta si el CE no aparece en esa hoja). La hoja C4.2 se compara con el resultado de la comparación de horarios Director vs TGE, solo si el revisor subió
los horarios antes de registrar. Los datos sin referencia para comparar no cuentan. Los datos que proporciona el
Director (los cuatro de C6.2 Equipos operativos, el seguimiento documentado de C5.6 y los estudiantes registrados en
SIGES de C4.1) no se comparan: cualquier dato
escrito es válido, y en C6.2 solo cuenta como inconsistencia dejarlo en blanco.

**Validado por supervisión (🟣 morado).** En la revisión **Corregida**, si el líder de calidad marca en el «Resumen de
concordancia» la casilla **«Mantener dato, validado por supervisión»** de una hoja con inconsistencias y luego pulsa
«💾 Registrar revisión corregida», esa hoja se guarda como **«Validado por supervisión»**: el dato que no concuerda se
mantiene porque supervisión lo confirmó. No cuenta como inconsistencia ni como pendiente (el CE puede quedar
«Solventado») y su detalle empieza con «Validado por supervisión (se mantiene el dato)».

**¿Qué se muestra?**
- **Avance del registro:** los CE del consolidado según tengan revisión inicial, corregida, ambas o ninguna.
- Si un CE se registró varias veces con el mismo tipo, se usa **el registro más reciente** de ese tipo.
- **Indicadores correctos (inicial / corregida):** % de filas «Correcto» entre todos los indicadores registrados.
- **Antes y después** de cada CE e indicador: **Resuelta** (inconsistente en la inicial y correcto en la corregida),
  **Persiste** (inconsistente en ambas), **Nueva inconsistencia** (correcto en la inicial e inconsistente en la corregida),
  **Correcto en ambas**, y **Sin revisión corregida** cuando aún falta registrar la corregida.
- **Antes y después por CE:** por cada CE con alguna inconsistencia, cuántos indicadores la tenían en la inicial
  (punto naranja) y cuántos en la corregida (punto azul).
- **Indicadores con inconsistencia por CE:** la lista de indicadores inconsistentes de cada CE en la inicial y en la
  corregida, con cuántos se resolvieron, persisten o son nuevos.
- **Indicadores con inconsistencia: inicial vs corregida:** por indicador, cuántos CE lo tenían inconsistente en cada
  revisión.
- **Situación del CE:** cada CE queda en una sola situación:
  - **❌ Con inconsistencias después de la corrección:** ya registró la corregida y algún indicador sigue inconsistente;
  - **⏳ Sin revisión corregida (con inconsistencias en la inicial):** aún falta registrar la corregida;
  - **✅ Solventado:** registró la corregida y ya no tiene indicadores inconsistentes;
  - **✅ Correcto desde la inicial (falta la corregida):** sin inconsistencias en la inicial.

  Las tablas y el Excel traen la columna «Situación del CE» y agrupan las filas por ella.
- **Mapa por CE e indicador:** un mapa separado por cada situación, con un cuadro por CE e indicador pintado según su
  resultado y ordenado de más a menos pendientes. Cada mapa se descarga en Excel.
- **Mapa de textos y prioridades (C Matriz y F Análisis):** los mismos mapas por situación, pero con los textos y la
  prioridad que exige el instrumento, en dos partes separadas:
  - **Parte 1 · C Matriz:** evidencia y prioridad (Sí/No) en las subcategorías de nivel 1 y 2;
  - **Parte 2 · F Análisis:** causa y acciones en F.1, y práctica y «cómo se sostiene» en F.2.

  Cada parte tiene su propia situación del CE, sus mapas y su Excel. Se usa la autoevaluación que estaba cargada al
  registrar cada revisión.
- **Resumen por indicador:** el % de CE con inconsistencia se calcula solo sobre los CE que ya tienen esa revisión
  registrada.
"""

EXPLICACION_ANALISIS = """
**¿Qué archivos se analizan?** La **primera** autoevaluación de cada CE cargada como «Inicial» en «Revisión del CE»
(la entrega original de la semana de formación). Al cargarla, la página guarda automáticamente su **perfil de llenado**:
qué campos se llenaron y cuántas palabras tiene cada texto, no el archivo. Las cargas posteriores y las «Corregida» no la
reemplazan. También se pueden subir archivos aquí (.xlsx o .zip) para analizarlos sin guardarlos.

**¿Qué mide?** Si los campos que el instrumento pide completar están llenos y cuánto se escribió. **No revisa si los
datos son correctos**; eso se ve en «Datos de métricas consistentes», que viene de la pestaña «Registro de revisiones».

**Puntaje de llenado de cada hoja** (0–100 = % de campos requeridos llenos):
- **A. Datos generales:** todos los campos menos Subdirector(a). El índice global del año anterior solo cuenta si no es la
  primera autoevaluación del CE.
- **B. Equipo:** nombre, cargo y categorías a cargo de cada integrante anotado. Sin integrantes, el puntaje es 0.
- **Datos de métricas:** cada subcategoría con su estado del dato elegido y, si es «Con dato», con todos sus valores de
  entrada escritos.
- **C Matriz:** evidencia escrita y prioridad elegida en cada subcategoría valorada (las N/A no cuentan).
- **F.1 Brechas priorizadas:** causa principal y posibles acciones escritas en cada brecha (subcategorías en nivel 1 y 2).
- **F.2 Buenas prácticas:** práctica y cómo se sostiene escritas en cada subcategoría en nivel 4.

F.1 y F.2 se llenan solas según los niveles, así que si el CE no tiene filas en esa tabla, no cuenta.

**Índice de efectividad del CE:** el promedio de los puntajes de las hojas que le aplican. Niveles: **Completo** 90–100,
**Casi completo** 70–89, **Incompleto** 50–69, **Muy incompleto** menos de 50.

**Palabras escritas:** se cuentan las palabras de cada celda de texto; una celda vacía tiene 0 palabras. Los promedios y
diagramas de caja de palabras usan solo las celdas con texto.

**Líderes de calidad:** la página de Formación de Directores indica qué grupo de capacitación (trío o cuarteto de
facilitadores y apoyos, p. ej. AC-01) capacitó a cada CE. Cada CE cuenta para todos los integrantes de su grupo.
- **Índice promedio (CE con archivo):** el promedio del índice de los CE del líder que tienen autoevaluación analizada.
- **Índice promedio (asignados; sin archivo = 0):** el mismo promedio, pero los CE sin autoevaluación cuentan como 0.

**Datos de métricas consistentes:** el % de indicadores «Correcto» en la **primera** revisión inicial registrada del CE en
«Registro de revisiones» (vacío si el CE no se ha registrado).

Los filtros de grupo de capacitación y de líder cambian todos los gráficos y tablas de esta pestaña.

**Cuadros de las secciones 5 (Datos de métricas), 6 (C Matriz) y 7 (F.1 Brechas priorizadas y F.2 Buenas
prácticas):** bajo cada gráfico hay
dos cuadros: cuántos CE hay en cada categoría del gráfico (estado del dato, métrica completa o incompleta, consistencia,
nivel, prioridad, evidencia vacía o escrita, nivel de la brecha, tramo del resultado obtenido, nivel 3 o 4 y textos
de la buena práctica) por
subcategoría, y la lista de esos CE con su grupo de capacitación y sus líderes de calidad. Sus propios filtros
(subcategoría, categoría, grupo y líder) solo cambian esos cuadros. Cada tabla se descarga en
Excel (.xlsx) con el botón que tiene debajo.
"""

EXPLICACION_CAMPO = """
**Objetivo:** monitorear los mismos indicadores del análisis de la etapa inicial, pero con las autoevaluaciones
**corregidas** durante la visita en campo, y ver el desempeño de las **parejas de líderes de calidad** que acompañaron
la corrección en cada CE.

**¿Qué archivos se analizan?** La **versión corregida guardada** de cada CE: la autoevaluación que estaba cargada como
«Corregida» en «Revisión del CE» cuando el usuario pulsó **«💾 Registrar revisión corregida»**. Si se registró varias
veces, cuenta la del registro más reciente. Los archivos que solo se cargaron sin registrar la revisión **no cuentan**, ni
las cargas «Inicial». De cada versión se usa su **perfil de llenado** (qué campos se llenaron y cuántas palabras tiene
cada texto), no el archivo. También se pueden subir archivos en esta pestaña (.xlsx o .zip) para analizarlos sin
guardarlos.

**¿En qué se diferencia del análisis de la etapa inicial?**

| | Etapa inicial | Visita en campo |
|---|---|---|
| Archivo de cada CE | Primera carga «Inicial» | Versión «Corregida» guardada con «Registrar revisión corregida» (la más reciente) |
| Líderes de cada CE | Grupo de capacitación (Formación de Directores) | Pareja de visita (Programación de Visitas) |
| Datos de métricas consistentes | Primera revisión inicial registrada | Revisión corregida más reciente registrada |

Los puntajes, el índice de efectividad, los gráficos y los cuadros se calculan exactamente igual, así que los resultados
de las dos pestañas se pueden comparar para ver cuánto mejoró el llenado con la visita.

**¿Qué mide?** Si los campos que el instrumento pide completar están llenos y cuánto se escribió. **No revisa si los
datos son correctos**; eso se ve en «Datos de métricas consistentes», que viene de la pestaña «Registro de revisiones».

**Puntaje de llenado de cada hoja** (0–100 = % de campos requeridos llenos):
- **A. Datos generales:** todos los campos menos Subdirector(a). El índice global del año anterior solo cuenta si no es la
  primera autoevaluación del CE.
- **B. Equipo:** nombre, cargo y categorías a cargo de cada integrante anotado. Sin integrantes, el puntaje es 0.
- **Datos de métricas:** cada subcategoría con su estado del dato elegido y, si es «Con dato», con todos sus valores de
  entrada escritos.
- **C Matriz:** evidencia escrita y prioridad elegida en cada subcategoría valorada (las N/A no cuentan).
- **F.1 Brechas priorizadas:** causa principal y posibles acciones escritas en cada brecha (subcategorías en nivel 1 y 2).
- **F.2 Buenas prácticas:** práctica y cómo se sostiene escritas en cada subcategoría en nivel 4.

F.1 y F.2 se llenan solas según los niveles, así que si el CE no tiene filas en esa tabla, no cuenta.

**Índice de efectividad del CE:** el promedio de los puntajes de las hojas que le aplican. Niveles: **Completo** 90–100,
**Casi completo** 70–89, **Incompleto** 50–69, **Muy incompleto** menos de 50.

**Palabras escritas:** se cuentan las palabras de cada celda de texto; una celda vacía tiene 0 palabras. Los promedios y
diagramas de caja de palabras usan solo las celdas con texto.

**Líderes de calidad:** la Programación de Visitas indica qué **pareja de visita** (p. ej. P01, por lo general dos
líderes) visitó a cada CE. Cada CE cuenta para todos los integrantes de su pareja.
- **Índice promedio (CE con archivo):** el promedio del índice de los CE del líder que tienen autoevaluación corregida
  analizada.
- **Índice promedio (asignados; sin archivo = 0):** el mismo promedio, pero los CE sin autoevaluación corregida guardada
  cuentan como 0.

**Datos de métricas consistentes:** el % de indicadores «Correcto» en la revisión **corregida más reciente** registrada del
CE en «Registro de revisiones» (vacío si el CE no tiene revisión corregida registrada).

Los filtros de pareja de visita y de líder cambian todos los gráficos y tablas de esta pestaña.

**Cuadros de las secciones 5, 6 y 7:** bajo cada gráfico hay dos cuadros: cuántos CE hay en cada categoría del gráfico
por subcategoría, y la lista de esos CE con su pareja de visita y sus líderes de calidad. Sus propios filtros
(subcategoría, categoría, pareja y líder) solo cambian esos cuadros. Cada tabla se descarga en Excel (.xlsx) con el botón
que tiene debajo.
"""

# Explicación de cada gráfico y tabla de Supervisión (botón «ℹ️ Explicación…» que se despliega al pulsarlo).
# Si se modifica un gráfico o una tabla, actualice aquí su texto. {clave: (complemento del botón, texto)}
EXPLICACIONES = {
    # --- Registro de revisiones ---
    "reg_avance": ("del gráfico", """
**Qué muestra**
En qué etapa del registro está cada Centro Escolar. La barra representa el 100 % de los CE y se divide por colores:

| Color | Etapa | Qué significa |
|---|---|---|
| Azul oscuro | Inicial y corregida | Ya se registraron las dos revisiones: el CE terminó el proceso. |
| Azul claro | Solo inicial (falta corregida) | Se registró la primera entrega, pero falta la autoevaluación corregida. |
| Amarillo | Solo corregida (falta inicial) | Se registró la corregida sin registrar antes la inicial. |
| Gris | Sin registrar | Nadie pulsó «💾 Registrar revisión» para ese CE. |

**Qué CE cuentan**
Todos los CE del consolidado, más los registrados que no estén en él. Si elige CE en «Centros escolares», solo cuentan
esos. Sin el consolidado configurado, solo aparecen los CE ya registrados y no se ve quién falta.

**Las cifras de arriba**
- **Centros Escolares:** total de CE considerados.
- **Con revisión inicial:** CE con la inicial registrada (incluye los que ya tienen ambas). El % es sobre el total.
- **Con revisión corregida:** lo mismo, para la corregida.
- **Sin registrar:** CE sin ninguna revisión.

Ejemplo: 194 CE, 150 con inicial y 40 con corregida → 77 % y 21 %; quedan 44 CE sin registrar.

**Cómo usarlo**
Pase el cursor sobre la barra para ver cuántos CE hay en cada etapa. La lista con los nombres de los que faltan está
justo debajo, en «CE con registro pendiente».
"""),
    "reg_pendientes": ("de la tabla", """
**Qué muestra**
La lista de los CE que todavía **no tienen las dos revisiones** registradas: todos los que no están en «Inicial y
corregida».

**Columnas**
- **Código CE** y **Centro escolar.**
- **Avance:** qué le falta al CE: «Solo inicial (falta corregida)», «Solo corregida (falta inicial)» o «Sin registrar».
- **Fecha inicial / Fecha corregida:** cuándo se registró cada revisión. Vacía = esa revisión no existe. Si se
  registró varias veces, se muestra la más reciente.

**Cómo usarla**
- Haga clic en el encabezado «Avance» para agrupar, por ejemplo, a los CE que esperan la corregida.
- Úsela para saber a qué CE o revisor dar seguimiento.
- Se descarga en Excel con el botón de abajo.
"""),
    "reg_visitas": ("del cuadro de verificación de visitas", """
**Qué muestra**
Los Centros Escolares que se visitarán cada día (lunes 14 a jueves 17 de diciembre) y, para cada uno, en qué situación
está hoy en la página: si ya tiene su **revisión inicial registrada**, si su archivo **solo se cargó sin guardarse** o si
**no hay nada**.

**De dónde sale**
- **Día y pareja de visita:** la «Programación de Visitas al 14-17 Dic» (archivo programacion_visitas.cifrado).
- **Registro inicial:** la hoja de registro de revisiones, donde queda cada «💾 Registrar revisión» de tipo Inicial.
- **Cargas:** cada vez que alguien carga una autoevaluación en «Revisión del CE», la página guarda una copia de su
  llenado (pestaña «completitud»), **aunque después no pulse «Registrar revisión»**. Así se sabe quién cargó sin guardar.

**Cómo se decide el estado de cada CE**

| Estado | ¿Tiene registro inicial? | ¿Se cargó su archivo? | Qué significa |
|---|---|---|---|
| Registro inicial | Sí | Sí | El CE ya tiene su revisión inicial guardada. |
| Solo cargado (no guardado) | No | Sí | Alguien cargó el archivo pero no pulsó «Registrar revisión». |
| Sin registrar | No | No | Nadie ha cargado ni registrado el archivo del CE. |

Ejemplo: si el CE 11340 se visita el martes 15, su archivo se cargó 2 veces y nadie lo registró, aparece en «Martes 15
dic» con estado «Solo cargado (no guardado)» y «Veces cargado en la página» = 2.

**Resumen por día**
Una fila por día con cuántos CE están programados y cuántos hay en cada estado. La fila «Total» suma los cuatro días.
«% con registro inicial» = CE con registro inicial ÷ CE programados ese día × 100. Ejemplo: 25 de 32 → **78.1 %**.

**Columnas del detalle**
- **Día programado, Pareja de visita, Líderes de la visita:** cuándo y quiénes visitan al CE.
- **Código CE, Centro escolar, Departamento, Distrito.**
- **Estado** y las tres columnas de verificación **Registro inicial / Solo cargado y no guardado / Sin registrar**
  (Sí o No; en cada fila solo una de las tres dice «Sí»).
- **Fecha del registro inicial, Registrado por:** el registro inicial más reciente.
- **Veces cargado en la página, Última carga, Tipo de la última carga, Cargado por, Archivo de la última carga:** todas
  las cargas del CE, se hayan registrado o no.
- **Observación:** avisa si el CE ya tiene revisión corregida registrada o si lo último que se cargó fue como
  «Corregida».

**Cómo usarlo**
- Filtre por día para preparar la jornada: los CE en «Solo cargado» o «Sin registrar» deben llevar su autoevaluación
  revisada y registrada.
- En «Solo cargado», la columna «Cargado por» indica a quién recordarle que pulse «Registrar revisión».
- Pulse «Actualizar datos» (arriba) para traer los registros más recientes.
- El botón de descarga genera un Excel con dos hojas: el detalle (con los filtros aplicados) y el resumen por día.
"""),
    "reg_clave": ("de los indicadores clave", """
**De dónde salen**
Del **registro más reciente** de cada CE y tipo de revisión: si un CE se registró dos veces como «Inicial», cuenta la
última.

**Indicadores correctos (inicial / corregida)**
Cada fila del registro es un par CE × indicador. Esta cifra es el % de esas filas que quedó «Correcto».
Ejemplo: 10 CE × 20 indicadores = 200 filas; si 150 son correctas → **75 %**.

**Resultados del antes y después**
Las otras cuatro cifras comparan, para cada par CE–indicador, la revisión inicial con la corregida:

| Cifra | Inicial | Corregida | Significado |
|---|---|---|---|
| ✅ Resueltas | Inconsistente | Correcto | El equipo directivo corrigió el dato. |
| ❌ Persisten | Inconsistente | Inconsistente | El error sigue. |
| ⚠️ Nuevas | Correcto | Inconsistente | Apareció un error al corregir. |
| ⏳ Sin corregida | Inconsistente | No registrada | Falta registrar la corregida. |
| 🟣 Validadas por supervisión | Cualquiera | Validado por supervisión | El dato no concuerda, pero supervisión lo validó y se mantiene. |

Las validadas no cuentan como «Correcto» en el % de indicadores correctos, pero tampoco como pendientes.

**Cuándo un indicador es «Inconsistente»**
Si al menos un dato de interés no coincide entre la autoevaluación, el archivo de Indicadores y el consolidado. Hay
tolerancias (redondeo de porcentajes, horas redondeadas en C5.4, celdas en blanco cuando no hay dato); vea «¿Cómo se
obtienen estos resultados?» al inicio de la pestaña.

**Cómo leerlas**
Lo ideal: muchas «Resueltas» y pocas «Persisten» y «Nuevas». Muchas «Sin corregida» indican que faltan revisiones por
registrar, no que haya errores nuevos.
"""),
    "reg_antes_despues": ("del gráfico", """
**Qué muestra**
Cada fila es un **CE con al menos un indicador inconsistente** en alguna de sus revisiones:
- **Punto naranja:** cuántos indicadores tenían inconsistencia en la revisión **inicial**.
- **Punto azul:** cuántos quedan con inconsistencia en la **corregida**.
- **Línea gris:** une los dos puntos; su largo es lo que se corrigió.

**Cómo leer cada fila**

| Lo que se ve | Significa |
|---|---|
| Naranja a la derecha y azul a la izquierda | El CE corrigió parte de sus errores. |
| Azul en 0 | El CE corrigió todo. |
| Solo el punto naranja | Falta registrar la corregida. |
| Solo el punto azul | El número no cambió (el azul tapa al naranja) o falta la inicial. |
| Azul a la derecha del naranja | La corregida tiene más indicadores inconsistentes que la inicial. |

Ejemplo: naranja en 5 y azul en 1 → el CE tenía 5 indicadores con error y le queda 1.

**Orden**
Agrupado por la «Situación del CE» (primero los que siguen con inconsistencias después de la corrección, luego los que
aún no registran la corregida y al final los solventados) y, dentro de cada situación, de más a menos indicadores
pendientes (los de la corregida si existe; si no, los de la inicial). Los CE sin ninguna inconsistencia no aparecen;
debajo del gráfico se indica cuántos son.

**Cómo usarlo**
Pase el cursor sobre un punto para ver qué indicadores son. La lista completa está en la tabla «Indicadores con
inconsistencia por CE».
"""),
    "reg_incons": ("de la tabla", """
**Qué muestra**
Una fila por CE con **qué indicadores** quedaron inconsistentes en cada revisión. Las filas van agrupadas por la
«Situación del CE» y, dentro de cada una, de más a menos pendientes.

**Columnas**
- **Situación del CE:** separa a los CE que ya solventaron sus inconsistencias de los que siguen con ellas:

| Situación | Cuándo | Qué hacer |
|---|---|---|
| ❌ Con inconsistencias después de la corrección | Ya registró la corregida y algún indicador sigue inconsistente. | Dar acompañamiento: el proceso de corrección no resolvió todo. |
| ⏳ Sin revisión corregida | Tiene inconsistencias en la inicial y aún falta registrar la corregida. | Recordar que se corrija y se registre. |
| ✅ Solventado | Registró la corregida y ya no tiene indicadores inconsistentes. | Nada: el CE terminó el proceso. |
| ✅ Correcto desde la inicial | Sin inconsistencias en la inicial; falta registrar la corregida. | Registrar la corregida si corresponde. |

- **Indicadores con inconsistencia (inicial / corregida):** los códigos, p. ej. «C1.2, C4.3».
  - «Ninguno» = todos los indicadores de esa revisión quedaron correctos.
  - «Falta inicial» / «Falta corregida» = esa revisión aún no se registra.
- **N.º inconsistentes (inicial / corregida):** cuántos indicadores son.
- **Indicadores validados por supervisión:** indicadores que en la corregida se mantuvieron porque supervisión validó el
  dato; no cuentan como inconsistentes.
- **Resueltos:** inconsistentes en la inicial y correctos en la corregida.
- **Persisten:** inconsistentes en ambas.
- **Nuevos:** correctos en la inicial e inconsistentes en la corregida.

Ejemplo: inicial «C1.2, C4.3, C5.4» y corregida «C4.3» → Resueltos 2, Persisten 1, Nuevos 0.

**Cómo usarla**
- La columna **corregida** es lo que sigue pendiente: es lo que hay que pedirle al CE. Si aún no hay corregida, lo
  pendiente es la columna inicial.
- Qué dato exacto falló se ve en «Detalle de cada indicador (antes y después)».
- Se descarga en Excel con el botón de abajo.
"""),
    "reg_por_indicador": ("del gráfico", """
**Qué muestra**
Por cada indicador (C1.1, C1.2, …), dos barras:
- **Naranja:** cuántos CE lo tuvieron **inconsistente** en la revisión **inicial**.
- **Azul:** cuántos lo tienen inconsistente en la **corregida**.

**Cómo leerlo**
- Una barra naranja alta = indicador que a muchos CE les cuesta reportar bien.
- Si la azul es mucho más baja que la naranja, los CE corrigieron ese indicador.
- Si la azul es igual o mayor, el error se mantiene o aparece al corregir.

**Cuidado al comparar**
La barra azul solo cuenta los CE que ya tienen la corregida registrada; mientras sean pocos, será baja aunque no haya
mejora. Por eso, al pasar el cursor se ve:
- cuántos CE tienen esa revisión registrada;
- el **% de CE con inconsistencia** sobre ellos. Este % sí se puede comparar entre las dos revisiones.

Ejemplo: C4.3 inconsistente en 30 de 100 CE en la inicial (30 %) y en 3 de 20 en la corregida (15 %). La mejora real es
de 30 % a 15 %, no de 30 a 3.
"""),
    "reg_mapa": ("del gráfico", """
**Qué muestra**
Primero, cuántos CE hay en cada **situación** (cifras y barra de colores). Debajo, **un mapa separado por situación**,
para no mezclar a los CE que ya solventaron sus inconsistencias con los que siguen con ellas:

| Situación | Cuándo | Qué hacer |
|---|---|---|
| ❌ Con inconsistencias después de la corrección | Ya registró la corregida y algún indicador sigue inconsistente. | Dar acompañamiento: el proceso de corrección no resolvió todo. |
| ⏳ Sin revisión corregida | Tiene inconsistencias en la inicial y aún falta registrar la corregida. | Recordar que se corrija y se registre. |
| ✅ Solventado | Registró la corregida y ya no tiene indicadores inconsistentes. | Nada: el CE terminó el proceso. |
| ✅ Correcto desde la inicial | Sin inconsistencias en la inicial; falta registrar la corregida. | Registrar la corregida si corresponde. |

Solo viene abierto el mapa de los CE con inconsistencias después de la corrección; pulse los demás para abrirlos.

**Los cuadros de cada mapa**
Un cuadro por cada **CE (filas)** e **indicador (columnas)**, pintado según el resultado del antes y después:

| Color | Resultado | Significado |
|---|---|---|
| Verde oscuro | Resuelta | Inconsistente en la inicial, correcto en la corregida. |
| Verde | Correcto en ambas | Sin errores. |
| Verde muy claro | Correcto (sin revisión corregida) | Correcto en la inicial; falta la corregida. |
| Rojo | Persiste | Inconsistente en las dos revisiones. |
| Naranja | Nueva inconsistencia | Correcto en la inicial, inconsistente en la corregida. |
| Rosado | Sin revisión corregida | Inconsistente en la inicial; falta la corregida. |
| Gris | Sin revisión inicial | Solo existe la corregida. |
| Morado | Validado por supervisión | El dato no concuerda, pero el líder de calidad lo mantuvo porque supervisión lo validó. |

Rojo, naranja y rosado son los **pendientes**; el morado no es pendiente.

**Orden**
Dentro de cada mapa, los CE van de más a menos pendientes. Ejemplo: en el mapa «❌ Con inconsistencias después de la
corrección», un CE con 3 cuadros rojos aparece antes que uno con 1.

**Cómo leerlo**
- Una **fila** con mucho rojo = CE que necesita acompañamiento.
- Una **columna** con mucho rojo = indicador que a los CE les cuesta reportar bien.

Pase el cursor sobre un cuadro para ver la situación del CE, el estado inicial y el corregido, cuántos pendientes tiene
el CE y quién registró cada revisión y cuándo.

**Descarga en Excel**
Debajo de cada mapa está el botón «Descargar este mapa en Excel (.xlsx)». El archivo trae solo los CE de ese mapa, en
tres hojas:
- **Mapa:** una fila por CE y una columna por indicador con el resultado («Resuelta», «Persiste», …), pintado con el
  mismo color del mapa. También trae el centro escolar, la situación del CE y cuántos indicadores tiene pendientes.
- **Detalle:** una fila por CE e indicador con los estados, el resultado, cuántos datos fallaron, la fecha, quién
  registró cada revisión y el detalle de qué dato no coincidió.
- **Leyenda:** qué significa cada resultado.
"""),
    "reg_mapa_textos": ("del gráfico", """
**Qué muestra**
Los mismos mapas de calor por situación, pero con los **textos y prioridades** que el equipo directivo debe completar en
la autoevaluación (la revisión «📝 Textos y prioridades» de «Revisión del CE»). Cada cuadro es un **CE (fila)** y una
**subcategoría (columna)**.

**Dos partes separadas**
Para distinguir dónde está la inconsistencia, los resultados se muestran en dos partes independientes:

| Parte | Hoja | Qué revisa |
|---|---|---|
| Parte 1 · C Matriz (franja azul) | C Matriz | Evidencia y prioridad (Sí/No) de las subcategorías en nivel 1 y 2. |
| Parte 2 · F Análisis (franja morada) | F Análisis | F.1 (causa y acciones de cada brecha) y F.2 (práctica y «cómo se sostiene» de cada buena práctica). |

Cada parte tiene sus propias cifras por situación, sus propios mapas y su propia descarga en Excel. Por eso un mismo CE
puede estar en situaciones distintas en cada parte. Ejemplo: un CE que completó la C Matriz en la corregida, pero dejó
vacías las causas de F.1, queda «✅ Solventado» en la Parte 1 y «❌ Con inconsistencias después de la corrección» en la
Parte 2.

**Qué se exige en cada subcategoría**

| Hoja de la autoevaluación | Cuándo se exige | Qué debe estar escrito o elegido |
|---|---|---|
| C Matriz | Subcategoría en nivel 1 o 2 | «Evidencia y razón del nivel» y «Prioridad en el plan» (Sí o No) |
| F Análisis · F.1 Brechas priorizadas | Cada brecha de la tabla | «Causa principal identificada» y «Posibles acciones» |
| F Análisis · F.2 Buenas prácticas | Cada subcategoría en nivel 4 | «Práctica que explica el resultado» y «Cómo se sostiene sin acompañamiento» |

Si falta al menos uno de esos campos, la subcategoría queda **Inconsistente** en esa revisión; si están todos, queda
**Correcto**. En los niveles 3 y 4 de la C Matriz la evidencia y la prioridad son opcionales. Solo se revisa que el texto
exista, no si su contenido es adecuado.

**Excepción: C2.3 Remediación.** No aplica incluir acciones de mejora para C2.3 aunque haya puntuado 1 o 2, porque estos
CE no impartirán Remediación para toda el aula en 2027. Por eso C2.3 no se exige ni en la C Matriz (evidencia y
prioridad) ni en F.1 (causa y acciones), y no aparece en estos mapas.

**De dónde salen los datos**
Del perfil de llenado de la autoevaluación que estaba cargada cuando se pulsó **«💾 Registrar revisión inicial /
corregida»** (si se registró varias veces, la del registro más reciente de cada tipo, igual que en los mapas de arriba).
El perfil se guarda solo al cargar el archivo en «Revisión del CE»; no se guarda el archivo.

**Colores y situación del CE**
Los mismos de los mapas de arriba: rojo «Persiste» y naranja «Nueva inconsistencia» = faltan textos en la corregida;
rosado = faltaban en la inicial y aún no hay corregida; verde oscuro «Resuelta» = se completaron en la corregida. Cada CE
queda en una sola situación dentro de cada parte:

| Situación | Cuándo |
|---|---|
| ❌ Con inconsistencias después de la corrección | En la corregida guardada aún falta algún texto o prioridad de esa hoja. |
| ⏳ Sin revisión corregida | Faltaban textos de esa hoja en la inicial y aún no se registra la corregida. |
| ✅ Solventado | En la corregida guardada esa hoja tiene completos todos sus textos y prioridades. |
| ✅ Correcto desde la inicial | Esa hoja ya estaba completa en la inicial; falta registrar la corregida. |

Ejemplo: un CE con C3.1 en nivel 1 y la evidencia vacía en la inicial, que en la corregida ya la escribió, muestra C3.1 en
verde oscuro («Resuelta») en la Parte 1. Si en la corregida sigue vacía, se ve en rojo («Persiste») y el CE queda en el
mapa ❌ de la Parte 1.

**Qué CE no aparecen**
- En la Parte 1, los que no tienen ninguna subcategoría en nivel 1 o 2 en la C Matriz.
- En la Parte 2, los que no tienen brechas en F.1 ni buenas prácticas en F.2.
- En ambas, los registrados antes de que la página guardara el perfil de llenado.

Debajo de los mapas de cada parte se indica cuántos son.

**Cómo usarlo**
- Pase el cursor sobre un cuadro para ver **qué campos faltan** en la inicial y en la corregida, y quién registró cada
  revisión.
- Cada mapa se descarga en Excel con el botón que tiene debajo (el nombre del archivo indica la parte: «C_Matriz» o
  «F_Analisis»):
  - hoja «Mapa»: CE × subcategoría, con los colores del mapa;
  - hoja «Detalle»: una fila por CE y subcategoría, con los campos que faltan en cada revisión;
  - hoja «Leyenda».
"""),
    "reg_matriz": ("de la tabla", """
**Qué muestra**
La misma información del mapa de colores, en tabla y con símbolos: una fila por CE y una columna por indicador. La
segunda columna es la **Situación del CE** y las filas van agrupadas por ella (❌ con inconsistencias después de la
corrección, ⏳ sin revisión corregida, ✅ solventado, ✅ correcto desde la inicial).

| Símbolo | Significado |
|---|---|
| ✅ | Correcto en ambas revisiones. |
| ❌→✅ | Resuelta. |
| ❌→❌ | Persiste. |
| ✅→❌ | Nueva inconsistencia. |
| ❌ (falta corregida) | Inconsistente en la inicial; falta la corregida. |
| ✅ (falta corregida) | Correcto en la inicial; falta la corregida. |
| (solo corregida) | Falta la revisión inicial. |
| 🟣 validado por supervisión | En la corregida se mantuvo el dato porque supervisión lo validó (no es pendiente). |
| Celda vacía | Ese indicador no se registró para el CE. |

**Cómo usarla**
Para revisar un CE completo de un vistazo, o para descargarla en Excel y filtrar por situación o por indicador. En el
Excel, la columna «Situación del CE» lleva el color de cada situación.
"""),
    "reg_por_ce": ("de la tabla", """
**Qué muestra**
Una fila por CE con el resumen de cada revisión; se usa el registro más reciente de cada tipo. La columna **Situación
del CE** indica si el CE ya solventó sus inconsistencias o si sigue con ellas después de la corrección; las filas van
agrupadas por ella.

**Columnas de la inicial y de la corregida**
- **Fecha:** cuándo se registró.
- **Indicadores correctos:** cuántos quedaron «Correcto».
- **Indicadores con inconsistencia:** cuántos quedaron «Inconsistente».
- **Indicadores validados por supervisión (solo corregida):** cuántos se mantuvieron porque supervisión validó el dato.
- **% correctos:** correctos ÷ indicadores registrados × 100.

Si una revisión no existe, sus columnas quedan vacías.

**Columnas del antes y después**
- **Resueltas, Persisten, Nuevas:** pares CE–indicador al comparar la inicial con la corregida (vea «Indicadores
  clave»).

Ejemplo: inicial con 16 de 20 correctos (80 %) y corregida con 19 de 20 (95 %) → Resueltas 3, Persisten 1.

**Cómo usarla**
Para comparar el avance de los CE entre sí: ordene por «% correctos (corregida)» o por «Persisten». Se descarga en Excel
con el botón de abajo.
"""),
    "reg_por_ind": ("de la tabla", """
**Qué muestra**
Una fila por indicador con cuántos CE tuvieron problemas en cada revisión. Es la tabla del gráfico «Indicadores con
inconsistencia: inicial vs corregida».

**Columnas**
- **CE evaluados:** CE con alguna revisión registrada de ese indicador.
- **CE con revisión inicial / corregida:** cuántos tienen cada revisión.
- **CE con inconsistencia (inicial / corregida):** cuántos quedaron «Inconsistente».
- **% CE con inconsistencia (inicial / corregida):** CE con inconsistencia ÷ CE con esa revisión × 100.
- **Resueltas, Persisten, Nuevas:** pares CE–indicador del antes y después.

**Por qué el % se calcula así**
Se divide solo entre los CE que tienen esa revisión, para que la corregida no parezca mejor solo porque hay pocas
registradas. Ejemplo: 30 de 100 CE inconsistentes en la inicial (30 %) y 3 de 20 en la corregida (15 %).

**Cómo usarla**
Ordene por «% CE con inconsistencia (inicial)» para ver qué indicadores requieren más orientación a los equipos
directivos.
"""),
    "reg_detalle": ("de la tabla", """
**Qué muestra**
La tabla más completa: una fila por CE e indicador con todo el antes y después.

**Columnas**
- **Código CE, Centro escolar, Situación del CE, Indicador.** Las filas van agrupadas por la situación del CE.
- **Estado inicial / Estado corregida:** «Correcto», «Inconsistente» o «Validado por supervisión» (vacío si esa
  revisión no existe).
- **Resultado:** Correcto en ambas, Resuelta, Persiste, Nueva inconsistencia, Sin revisión corregida, Validado por
  supervisión (en morado), etc.
- **Datos inconsistentes (inicial / corregida):** cuántos datos de interés de ese indicador no coincidieron.
- **Fecha** y **Registrado por** (correo) de cada revisión.
- **Detalle inicial / corregida:** qué dato no coincidió y con qué valores. Ejemplo: «Corregir en la autoevaluación
  (hoja «Datos de métricas», C5.3) «…»: se escribió 15 → debe colocarse 0, según Indicadores y Consolidado».

**Cómo usarla**
- Para preparar la retroalimentación a un CE: busque su código con la lupa de la tabla (arriba a la derecha) o
  descárguela en Excel y filtre.
- Para saber quién registró cada revisión y cuándo.
"""),
    # --- Análisis exhaustivo: panorama e índice ---
    "an_panorama": ("de los indicadores", """
**Qué muestran**
Las cifras generales del llenado de las autoevaluaciones iniciales, según los filtros de grupo y líder elegidos arriba.

- **CE en la muestra:** CE de los grupos de capacitación, más los CE con archivo que no estén en ningún grupo.
- **CE con archivo analizado:** cuántos tienen su autoevaluación inicial analizada; debajo, el % de la muestra.
- **Índice de efectividad promedio:** promedio del índice de los CE con archivo.
- **Mediana del índice:** el índice del CE que queda en el medio al ordenarlos. Si es muy distinta del promedio, hay CE
  con valores extremos que lo jalan hacia arriba o hacia abajo.
- **CE completos (≥ 90):** CE con índice de 90 o más.

**Cómo se calcula el índice de un CE (0–100)**
1. En cada hoja que le aplica se calcula el % de campos requeridos llenos: A, B, Datos de métricas, C Matriz, y F.1 y
   F.2 solo si el CE tiene filas en esas tablas.
2. El índice es el promedio de esos porcentajes.

Ejemplo: A 100, B 50, Métricas 80, C 70, F.1 60 y sin filas en F.2 → (100 + 50 + 80 + 70 + 60) ÷ 5 = **72** (Casi
completo).

El texto gris de abajo detalla qué campos se exigen en cada hoja.
"""),
    "an_llenado_hoja": ("del gráfico", """
**Qué muestra**
Una barra por hoja del instrumento con el **promedio del puntaje de llenado** (0–100) de los CE con archivo.
Ejemplo: 80 en «B. Equipo» = en promedio, los CE llenaron el 80 % de lo que pide esa hoja.

**Qué se exige en cada hoja**

| Hoja | Campos que cuentan |
|---|---|
| A. Datos generales | Todos menos Subdirector(a); el índice del año anterior solo si no es la primera autoevaluación. |
| B. Equipo | Nombre, cargo y categorías a cargo de cada integrante anotado (sin integrantes = 0). |
| Datos de métricas | Estado del dato elegido y, si es «Con dato», todos los valores de entrada. |
| C Matriz | Evidencia escrita y prioridad elegida en cada subcategoría que no es N/A. |
| F.1 Brechas | Causa principal y posibles acciones de cada brecha. |
| F.2 Buenas prácticas | Práctica y «cómo se sostiene» de cada subcategoría en nivel 4. |

**Cómo leerlo**
F.1 y F.2 promedian solo los CE que tienen filas en esa tabla. La barra más baja es la hoja que más cuesta completar y
donde conviene reforzar la orientación a los directores.
"""),
    "an_nivel_llenado": ("del gráfico", """
**Qué muestra**
Cuántos CE de la muestra hay en cada nivel, según su índice de efectividad:

| Nivel | Índice | Color |
|---|---|---|
| Completo | 90–100 | Verde oscuro |
| Casi completo | 70–89 | Verde claro |
| Incompleto | 50–69 | Naranja |
| Muy incompleto | Menos de 50 | Rojo |
| Sin archivo | — | Gris |

«Sin archivo» son los CE de la muestra cuya autoevaluación inicial aún no se ha analizado: no se cargó en «Revisión
del CE» ni se subió en esta pestaña.

**Cómo leerlo**
Lo ideal es que la mayoría quede en verde. Una barra gris alta indica que faltan autoevaluaciones por cargar, no que
estén mal llenadas. Pase el cursor para ver cuántos CE hay en cada nivel.
"""),
    "an_distribucion": ("del gráfico", """
**Qué muestra**
Un histograma: cuántos CE con archivo tienen su índice de efectividad en cada tramo de 10 puntos (0–10, 10–20, …,
90–100).

**Cómo leerlo**
- Barras concentradas a la derecha: la mayoría de los CE llenó casi todo.
- Barras repartidas en todo el ancho: resultados muy desiguales entre los CE.
- Barras a la izquierda: CE que dejaron gran parte del instrumento vacío y necesitan apoyo.

Complementa al gráfico «CE por nivel de llenado»: aquí se ve, por ejemplo, si los «Casi completo» están más cerca de 70
o de 89. Los CE sin archivo no aparecen. Pase el cursor sobre una barra para ver cuántos CE son.
"""),
    "an_cuadrantes": ("del gráfico", """
**Qué muestra**
Cuatro cuadrantes, uno por nivel de llenado:
- arriba: **Completo** (90–100) y **Casi completo** (70–89);
- abajo: **Incompleto** (50–69) y **Muy incompleto** (menos de 50).

Cada cuadrante indica cuántos CE tiene y qué % son de los CE con archivo.

**Las burbujas**
- Cada **burbuja es un CE** con archivo.
- Dentro del cuadrante van de mayor a menor índice: de izquierda a derecha y de arriba abajo.
- La burbuja es más grande cuanto mayor es el índice.
- En los cuadrantes con pocos CE, las burbujas son más grandes y muestran el índice dentro.

**Cómo usarlo**
Pase el cursor sobre una burbuja para ver el código y el nombre del CE, su índice, su grupo de capacitación y sus
líderes. Los CE del cuadrante «Muy incompleto» son los primeros a los que conviene dar acompañamiento. Los CE sin
archivo no aparecen.
"""),
    "an_tabla_indice": ("de la tabla", """
**Qué muestra**
Una fila por CE de la muestra, de mayor a menor índice; los CE sin archivo van al final.

**Columnas**
- **Datos del CE:** código, nombre, grupo de capacitación, líderes de calidad, departamento y distrito.
- **Origen del archivo:** «Página web (Revisión del CE)», «Subido en esta pestaña» o «Sin archivo»; con la fecha, quién
  lo registró y el nombre del archivo.
- **Puntaje de cada hoja** (0–100, con barra): A, B, Datos de métricas, C Matriz, F.1 y F.2. F.1 o F.2 quedan vacíos
  si el CE no tiene filas en esa tabla.
- **Índice de efectividad** y **Nivel de llenado.**
- **Datos de métricas consistentes (revisión inicial, %):** % de indicadores «Correcto» en la primera revisión inicial
  registrada del CE. Vacío si aún no se registra.
- **Conteos:**
  - integrantes del equipo (hoja B);
  - evidencias escritas en la C Matriz y palabras promedio por evidencia escrita;
  - brechas en F.1, y cuántas tienen causa y acciones escritas;
  - buenas prácticas en F.2, y cuántas tienen práctica y «cómo se sostiene» escritos.

Ejemplo: «Brechas en F.1» = 5 y «Causas escritas (F.1)» = 2 → el CE analizó la causa de solo 2 de sus 5 brechas.

**Cómo usarla**
Haga clic en un encabezado para ordenar, o use la lupa para buscar un CE. Se descarga en Excel con el botón de abajo.
"""),
    # --- Líderes de calidad ---
    "an_lideres_graf": ("del gráfico", """
**Qué muestra**
Una fila por líder de calidad (facilitadores y apoyos de los grupos de capacitación):
- **Barra azul claro:** índice promedio de sus CE con archivo.
- **Puntos azul oscuro:** el índice de cada uno de esos CE.
- **Entre paréntesis:** cuántos de sus CE asignados tienen archivo, p. ej. «(5 de 7)».

**Cómo se asignan los CE**
Cada CE pertenece a un grupo de capacitación (p. ej. AC-01) y cuenta para **todos** los integrantes de ese grupo. Si un
grupo tiene 3 integrantes y 7 CE, cada integrante aparece con esos 7 CE.

**Cómo leerlo**
- Puntos juntos: resultados parejos entre sus CE.
- Puntos muy separados: algunos CE llenaron bien y otros no.
- Un promedio alto con pocos CE con archivo, p. ej. «(1 de 7)», es poco representativo.

Ordenado de mayor a menor promedio. Pase el cursor sobre la barra o los puntos para ver los datos.
"""),
    "an_tabla_lideres": ("de la tabla", """
**Qué muestra**
Una fila por líder de calidad, ordenada por el índice promedio con los CE sin archivo contados como 0.

**Columnas**
- **Grupo(s) de capacitación** del líder.
- **CE asignados**, **CE con archivo** y **% de CE con archivo.**
- **Índice promedio (CE con archivo):** promedio solo de los CE con autoevaluación analizada.
- **Índice promedio (asignados; sin archivo = 0):** promedio de todos sus CE, contando como 0 los que no tienen archivo.
- **Índice mínimo y máximo** de sus CE con archivo.
- **CE completos (≥ 90).**
- **Promedio de cada hoja** (A, B, Datos de métricas, C Matriz, F.1 y F.2) entre sus CE con archivo.

**Por qué hay dos promedios**
Ejemplo: 4 CE asignados, 2 con archivo con índices 80 y 90.
- Con archivo: (80 + 90) ÷ 2 = **85**.
- Asignados: (80 + 90 + 0 + 0) ÷ 4 = **42.5**.

El segundo baja cuando faltan autoevaluaciones de sus CE, así que refleja también el avance en la entrega.
"""),
    "an_grupos": ("de la tabla", """
**Qué muestra**
Una fila por grupo de capacitación (p. ej. AC-01), ordenada de mayor a menor índice promedio.

**Columnas**
- **Líderes de calidad:** integrantes del grupo.
- **CE asignados:** CE que capacitó el grupo (dentro de los filtros elegidos).
- **CE con archivo:** cuántos tienen autoevaluación analizada.
- **Índice promedio (CE con archivo):** promedio del índice de esos CE.

**Cómo usarla**
Para comparar los grupos entre sí. A diferencia de la tabla por líder, aquí cada CE cuenta una sola vez. Un grupo con
pocos CE con archivo tiene un promedio poco representativo.
"""),
    # --- A-B Datos ---
    "an_a": ("del gráfico", """
**Qué muestra**
Por cada campo de «A. Datos generales del Centro Escolar», el **% de CE con archivo que lo llenó**.
Ejemplo: 85 en «Fecha de aplicación» = 85 de cada 100 CE escribieron la fecha.

**Cuándo un campo cuenta como lleno**
Si la celda a la derecha de su etiqueta (p. ej. a la derecha de «Nombre del CE») tiene algo escrito.

**Campos que no siempre cuentan en el índice**
- **Subdirector(a):** algunos CE no tienen; aparece en el gráfico, pero no baja el puntaje.
- **Índice global del año anterior:** solo se exige si el CE respondió «No» en «¿Es la primera autoevaluación del CE?».

**Cómo leerlo**
La barra más baja es el campo que más se deja vacío; conviene recordarlo en la orientación a los directores.
"""),
    "an_b": ("del gráfico y la tabla", """
**Qué muestra**
El llenado del cuadro «B. Equipo que participa en la autoevaluación».

**El gráfico**
Cuántos CE anotaron 0, 1, 2, 3… integrantes. Una barra en 0 = CE que dejaron el cuadro vacío (su puntaje de B es 0).

**Las cifras**
- **Integrantes promedio:** integrantes anotados por CE con archivo.
- **Filas completas:** % de integrantes con nombre, cargo y categorías a cargo.
- **Sin «Categorías a cargo»:** % de integrantes a los que les falta ese dato.

**La tabla**
Los 10 cargos más escritos y cuántos integrantes los tienen. Se pasan a mayúsculas para que «Docente» y «DOCENTE»
cuenten igual. «(SIN CARGO)» = integrante con el cargo vacío.

**Cómo se calcula el puntaje de B**
Cada integrante aporta 3 campos: nombre, cargo y categorías a cargo. Ejemplo: 4 integrantes = 12 campos; si llenó 9 →
**75**.
"""),
    # --- Datos de métricas ---
    "an_estado": ("del gráfico", """
**Qué muestra**
Por subcategoría (C1.1, C1.2, …), cómo se reparten los CE con archivo según el **estado del dato** que eligieron en la
hoja «Datos de métricas». Cada barra completa es el 100 % de los CE.

| Color | Estado | Significado |
|---|---|---|
| Azul | Con dato | El CE tiene el dato y debe escribir sus valores de entrada. |
| Naranja claro | Sin registro | El CE no registró ese dato. |
| Gris | No disponible | El dato no está disponible para el CE. |
| Rojo | Sin elegir | El CE dejó el estado vacío. |

**Cómo leerlo**
- Mucho rojo = subcategoría que los CE no completan; el estado vacío hace que la métrica quede incompleta.
- Mucho naranja o gris = dato que muchos CE no tienen; puede indicar un problema con la fuente del dato.

Pase el cursor para ver cuántos CE hay en cada parte. Los nombres de los CE están en los cuadros de abajo.
"""),
    "an_completas": ("del gráfico", """
**Qué mide**
Si el CE llenó cada métrica como pide el instrumento. **No revisa si los datos son correctos**; eso lo muestra el
gráfico «Consistencia con el archivo de Indicadores».

**Cuándo una métrica cuenta como «Completa»**
Se revisa cada subcategoría (C1.1, C1.2, …) de la hoja «Datos de métricas» de cada CE:

| Estado del dato elegido | Valores de entrada | Resultado |
|---|---|---|
| Con dato | Todos escritos | ✅ Completa |
| Con dato | Falta al menos uno | ❌ Incompleta |
| Sin registro o No disponible | No se exigen | ✅ Completa |
| Sin elegir (estado vacío) | Da igual | ❌ Incompleta |

- **Valores de entrada:** las filas del bloque entre el código de la subcategoría y «Resultado de la métrica».
- **Cuándo cuenta como escrito:** si su celda de la columna C tiene algo.
- **El resultado no se revisa:** «Resultado de la métrica» se calcula solo, así que no cuenta.

**El gráfico**
Muestra, por subcategoría, el % de CE con la métrica completa. Por ejemplo, 60 en C2.4 quiere decir que 6 de cada 10 CE
llenaron bien ese bloque. Una barra baja señala una métrica que a los CE les cuesta completar.

Es la misma regla que da el puntaje de «Datos de métricas» dentro del índice de efectividad: el puntaje de un CE es el %
de sus subcategorías completas.
"""),
    "an_consistencia": ("del gráfico", """
**Qué mide**
Si los datos que el CE escribió en «Datos de métricas» son **correctos**: si coinciden con su archivo de
**Indicadores** y con el **Consolidado**. Es el complemento de «Métricas completas», que solo revisa si se llenaron.

**De dónde sale**
De la pestaña «Registro de revisiones». Se usa la **primera** revisión inicial registrada de cada CE (la entrega
original). En ella, cada indicador quedó:
- **Correcto:** todos sus datos de interés coinciden (con las tolerancias de redondeo explicadas en esa pestaña);
- **Inconsistente:** al menos un dato no coincide.

**El gráfico**
Por subcategoría, el **% de CE revisados cuyo indicador quedó «Correcto»**.
Ejemplo: 75 en C1.2 con 40 CE revisados = 30 CE escribieron bien ese dato y 10 no.

**Cuidado**
- Solo cuentan los CE con revisión inicial registrada; el cursor muestra cuántos son. Un % con pocos CE revisados es
  poco representativo.
- Con filtro de grupo o líder, se calcula solo con sus CE.
- Si un CE se volvió a registrar después, aquí sigue contando la primera revisión; la pestaña «Registro de revisiones»
  usa la más reciente.
"""),
    "cu_estado": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Estado del dato elegido por subcategoría», con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE eligieron cada estado (Con dato, Sin registro, No disponible y Sin elegir), y el total.
Ejemplo: C2.4 con Con dato 30, Sin registro 5, No disponible 0 y Sin elegir 3 → 38 CE.

**Lista de CE**
Una fila por CE y subcategoría, con:
- el **estado del dato** elegido;
- **valores de entrada:** cuántos valores pide el bloque;
- **valores llenos:** cuántos escribió el CE;
- código, nombre del CE, grupo de capacitación y líderes de calidad.

**Filtros**
Los filtros de este cuadro (subcategoría, estado, grupo y líder) cambian solo estas dos tablas, no el gráfico.

**Cómo usarlos**
- Estado «Sin elegir» y un grupo = CE de ese grupo que deben elegir el estado.
- Estado «Con dato»: compare «Valores de entrada» con «Valores llenos» para ver a quién le faltan datos.
- Las dos tablas se descargan en Excel.
"""),
    "cu_completa": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Métricas completas», con los nombres de los CE. La regla de completa o incompleta es la del
gráfico (vea su explicación).

**Conteo**
Por subcategoría, cuántos CE la tienen **Completa**, cuántos **Incompleta**, y el total.

**Lista de CE**
Una fila por CE y subcategoría, con:
- si está completa o incompleta;
- el estado del dato elegido;
- valores de entrada, es decir, cuántos pide el bloque;
- valores llenos, es decir, cuántos escribió el CE;
- código, nombre del CE, grupo de capacitación y líderes de calidad.

Si la métrica es «Con dato» con 4 valores de entrada y 2 llenos, faltan 2 datos. Si el estado es «Sin elegir», el CE no
indicó si tenía el dato.

**Cómo usarlos**
Para pedir correcciones a un grupo, filtre «Métrica» por **Incompleta** y el grupo o líder. La lista le da los CE y las
subcategorías a completar, y se descarga en Excel.
"""),
    "cu_consistencia": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Consistencia con el archivo de Indicadores», con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE quedaron **Correcto** y cuántos **Inconsistente** en su primera revisión inicial
registrada, y el total de CE revisados.

**Lista de CE**
Una fila por CE y subcategoría revisada, con el resultado (Correcto o Inconsistente), el código y el nombre del CE, el
grupo de capacitación y los líderes de calidad.

**Qué no muestran**
Qué dato exacto no coincidió. Eso está en «Registro de revisiones», tabla «Detalle de cada indicador (antes y
después)». Esa tabla usa el registro **más reciente** de cada revisión; estos cuadros, el **primero**.

**Cómo usarlos**
Filtre «Inconsistente» y un grupo o líder para saber qué CE de ese grupo escribieron datos que no coinciden con sus
Indicadores. Los CE sin revisión inicial registrada no aparecen.
"""),
    # --- C Matriz ---
    "an_nivel": ("del gráfico", """
**Qué muestra**
Por subcategoría, cómo se reparten los CE con archivo según el **nivel** (1 a 4) que la hoja «C Matriz» calcula sola a
partir del resultado de la métrica. Cada barra es el 100 % de los CE.

| Color | Nivel | Qué pasa después |
|---|---|---|
| Rojo | 1 | Brecha: pasa a la tabla F.1 (primero). |
| Naranja claro | 2 | Brecha: pasa a la tabla F.1 (después de las de nivel 1). |
| Verde claro | 3 | No pasa a F.1 ni a F.2. |
| Verde oscuro | 4 | Buena práctica: pasa a la tabla F.2. |
| Gris | N/A | La subcategoría no aplica al CE. |
| Gris muy claro | Sin nivel | La celda quedó vacía o sin número; por lo general la métrica no tiene resultado porque faltan datos. |

**Cómo leerlo**
- Mucho rojo y naranja = subcategoría donde la mayoría de los CE tiene brechas.
- Mucho «Sin nivel» = CE que no completaron los datos de esa métrica (compárelo con «Métricas completas»).

Pase el cursor para ver cuántos CE hay en cada nivel. Los nombres de los CE están en los cuadros de abajo.
"""),
    "an_prioridad": ("del gráfico", """
**Qué muestra**
Por subcategoría, si el líder de calidad y el Director la marcaron como **prioridad en el plan** en la hoja «C
Matriz». Cada barra es el 100 % de los CE, sin contar las subcategorías en N/A.

| Color | Prioridad | Significado |
|---|---|---|
| Azul oscuro | Sí | La subcategoría entra en el plan. |
| Azul claro | No | Se decidió no priorizarla. |
| Rosado | Vacía | No se eligió: decisión pendiente. |

**Cómo leerlo**
- Mucho rosado = subcategoría en la que los CE no tomaron la decisión. La prioridad vacía también baja el puntaje de la
  C Matriz.
- Conviene que las subcategorías con más brechas (nivel 1 y 2) tengan más «Sí». Para revisarlo CE por CE, use la
  columna «Nivel» del cuadro de prioridad.

Pase el cursor para ver cuántos CE hay en cada parte.
"""),
    "cu_nivel": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Nivel del CE (automático) por subcategoría», con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE están en Nivel 1, 2, 3, 4, N/A y Sin nivel, y el total.
Ejemplo: C3.1 con Nivel 1 = 12 y Nivel 2 = 8 → 20 CE tienen esa brecha en F.1.

**Lista de CE**
Una fila por CE y subcategoría con su nivel, el código y el nombre del CE, el grupo de capacitación y los líderes de
calidad.

**Cómo usarlos**
- Una subcategoría y el Nivel 1 = CE con esa brecha más marcada.
- Agregue un líder para ver solo sus CE.
- «Sin nivel» = CE a los que les falta completar la métrica.
- Las dos tablas se descargan en Excel.
"""),
    "cu_prioridad": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Prioridad en el plan», con los nombres de los CE. Como en el gráfico, no se incluyen las
subcategorías en N/A.

**Conteo**
Por subcategoría, cuántos CE marcaron **Sí**, **No** o la dejaron **Vacía**, y el total.

**Lista de CE**
Una fila por CE y subcategoría con la prioridad elegida, el **nivel** de esa subcategoría, el código y el nombre del
CE, el grupo y los líderes.

**Cómo usarlos para revisar la coherencia**

| Nivel | Prioridad | Qué revisar |
|---|---|---|
| 1 o 2 | No | Brecha que no se priorizó: ¿hay una razón? |
| 3 o 4 | Sí | Se prioriza algo que ya va bien. |
| Cualquiera | Vacía | Decisión pendiente: pedir que la completen. |

Filtre la prioridad y luego ordene la lista por «Nivel» (clic en el encabezado).
"""),
    "an_ev_vacias": ("del gráfico", """
**Qué muestra**
Por subcategoría, dos barras sobre la celda «Evidencia y razón del nivel» de la hoja «C Matriz»:
- **Roja (Vacía):** % de CE con archivo que la dejaron vacía.
- **Azul (Escrita):** % de CE que sí escribieron evidencia.

Las dos suman 100 %.

**Las etiquetas**
Junto a cada barra se lee el % y, entre paréntesis, **cuántos CE** son. Ejemplo: «25 % (10)» en rojo y «75 % (30)» en
azul = de 40 CE, 10 dejaron la evidencia vacía. El cursor muestra también el total de CE de la subcategoría.

**Cuándo cuenta como escrita**
Si la celda tiene al menos una palabra (letras o números).

**Cómo leerlo**
Una barra roja larga = subcategoría en la que los CE asignaron un nivel sin justificarlo. Aquí se cuentan todas las
subcategorías, también las N/A; en el puntaje de la C Matriz las N/A no cuentan. Qué CE son se ve en los cuadros de
abajo.
"""),
    "cu_evidencia": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico de evidencia vacía o escrita, con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE dejaron la evidencia **Vacía**, cuántos la tienen **Escrita**, y el total.

**Lista de CE**
Una fila por CE y subcategoría con:
- la situación de la evidencia (Vacía o Escrita);
- el **nivel** de la subcategoría (incluye N/A, como el gráfico);
- las **palabras** escritas en la evidencia (0 = vacía);
- código, nombre del CE, grupo de capacitación y líderes de calidad.

**Cómo usarlos**
- Filtre «Vacía» y un grupo o líder para saber a qué CE pedirles la evidencia.
- Filtre «Escrita» y ordene por palabras para encontrar evidencias muy cortas (1 o 2 palabras), que probablemente no
  explican el nivel.
- Si no le interesan las N/A, identifíquelas con la columna «Nivel».
"""),
    "an_ev_palabras": ("del gráfico", """
**Qué muestra**
Cuántas palabras escribieron los CE en «Evidencia y razón del nivel», por subcategoría. Solo cuentan las celdas con
texto; las vacías están en el gráfico de la izquierda.

**Cómo leer el diagrama de caja**
- La **caja** abarca la mitad central de los CE: del CE en el 25 % al CE en el 75 %, ordenados por palabras.
- La **línea de adentro** es la mediana: la mitad de los CE escribió menos y la otra mitad, más.
- Los **bigotes** llegan al mínimo y al máximo.

Ejemplo: caja de 5 a 20 con mediana 10 = la mitad central de los CE escribió entre 5 y 20 palabras, y lo típico son 10.

**Cómo usarlo**
Una caja pegada a la izquierda indica evidencias muy cortas, que difícilmente justifican el nivel. Un bigote muy largo
indica algún CE con un texto mucho más extenso que el resto. Pase el cursor para ver los valores exactos.

**Cómo se cuentan las palabras:** cada grupo seguido de letras o números es una palabra; por ejemplo, «85 % de
asistencia» = 3 palabras.
"""),
    # --- F Análisis ---
    "f1_nivel": ("del gráfico", """
**Qué muestra**
Por subcategoría, cuántos CE la tienen como **brecha** en la tabla F.1 «Brechas priorizadas», separados por nivel:
- **Rojo:** nivel 1.
- **Naranja:** nivel 2.

**De dónde salen las brechas**
La tabla F.1 se llena sola con las subcategorías que la C Matriz dejó en nivel 1 y luego las de nivel 2. El CE solo
debe escribir la causa principal y las posibles acciones.

**Cómo leerlo**
Las barras más largas son las brechas más comunes entre los CE: temas donde conviene un apoyo común. Mucho rojo indica
una brecha marcada. Ejemplo: C3.1 con 12 en rojo y 8 en naranja = 20 CE tienen esa brecha.

Pase el cursor para ver los números. Los nombres de los CE están en los cuadros de abajo.
"""),
    "f1_resultado": ("del gráfico", """
**Qué muestra**
Cada **punto es un CE** con esa brecha, ubicado según el **resultado obtenido** en la métrica (en %) y coloreado por
nivel: **rojo** nivel 1, **naranja** nivel 2.

**Cómo leerlo**
- Puntos amontonados a la izquierda = la mayoría de los CE con esa brecha tiene resultados muy bajos.
- Un punto lejos del resto = CE con un resultado muy distinto a los demás; conviene revisarlo.
- Los puntos son semitransparentes: un punto más oscuro indica varios CE con el mismo resultado.

Los CE sin resultado calculado no aparecen aquí; en el cuadro por tramos se cuentan como «Sin resultado».

Pase el cursor sobre un punto para ver el CE, la subcategoría, el nivel y el resultado exacto.
"""),
    "f1_vacias": ("del gráfico", """
**Qué muestra**
Por subcategoría, cuatro barras sobre las brechas de la tabla F.1 (cada brecha es un CE):

| Color | Celda | Situación |
|---|---|---|
| Rojo | Causa principal identificada | Vacía |
| Azul oscuro | Causa principal identificada | Escrita |
| Naranja | Posibles acciones | Vacía |
| Azul claro | Posibles acciones | Escrita |

La vacía y la escrita de una misma celda suman 100 %.

**Las etiquetas**
Junto a cada barra se lee el % y, entre paréntesis, **cuántos CE** son. Ejemplo: en una subcategoría con 20 brechas,
«40 % (8)» en rojo y «60 % (12)» en azul oscuro = 8 CE no escribieron la causa. El cursor muestra también el total de
CE con esa brecha.

**Cuándo cuenta como escrita**
Si la celda tiene al menos una palabra.

**Cómo leerlo**
Una barra roja o naranja alta = los CE tienen la brecha, pero no la analizaron. Lo ideal es que dominen las barras
azules. Qué CE son se ve en los cuadros de abajo (columnas de palabras; 0 = vacía).
"""),
    "f1_palabras": ("del gráfico", """
**Qué muestra**
Cuántas palabras escribieron los CE en la **causa principal** (azul oscuro) y en las **posibles acciones** (azul
claro) de cada brecha, por subcategoría. Solo cuentan las celdas con texto; las vacías están en el gráfico de la
izquierda.

**Cómo leer el diagrama de caja**
- La **caja** abarca la mitad central de los CE (del 25 % al 75 %, ordenados por palabras).
- La **línea de adentro** es la mediana: lo típico.
- Los **bigotes** llegan al mínimo y al máximo.

Ejemplo: acciones con caja de 3 a 12 y mediana 6 = la mayoría escribió las acciones en una sola frase corta.

**Cómo usarlo**
Textos muy cortos sugieren un análisis poco desarrollado: una causa de 2 o 3 palabras difícilmente explica la brecha.
Para ver qué CE son, ordene por palabras la lista del cuadro «CE con brecha por nivel». Pase el cursor para ver los
valores exactos.
"""),
    "cu_f1_nivel": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Brechas por subcategoría y nivel», con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE la tienen como brecha en **Nivel 1** y en **Nivel 2**, y el total.

**Lista de CE**
Una fila por CE y brecha con:
- el **nivel** (1 o 2);
- el **resultado obtenido** de la métrica, en %;
- la **prioridad** elegida en F.1;
- las **palabras** escritas en «Causa principal identificada» y en «Posibles acciones» (0 = vacía);
- código, nombre del CE, grupo de capacitación y líderes de calidad.

Ejemplo: Nivel 1, resultado 35 % y causa con 0 palabras = brecha marcada que el CE no analizó.

**Cómo usarlos**
- Una subcategoría y el Nivel 1 = CE con esa brecha más marcada.
- Un grupo o líder = las brechas de sus CE.
- Ordene por las columnas de palabras para encontrar brechas sin analizar (0).
"""),
    "cu_f1_resultado": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «Resultado obtenido en las brechas» por **tramos de 20 puntos** del resultado de la métrica:
- **0–20 %, 20–40 %, 40–60 %, 60–80 % y 80–100 %:** el tramo donde cae el resultado. Un resultado justo en el límite va
  al tramo de arriba (40 % va a 40–60 %); 100 % o más va a 80–100 %.
- **Sin resultado:** la métrica no tiene resultado calculado (faltan datos).

**Conteo**
Por subcategoría, cuántos CE con esa brecha quedaron en cada tramo, y el total.
Ejemplo: C3.1 con 0–20 % = 6 y 20–40 % = 4 → 10 CE tienen esa brecha con resultados por debajo de 40 %.

**Lista de CE**
Una fila por CE y brecha con el tramo, el **resultado** exacto en %, el nivel, la prioridad, el código y el nombre del
CE, el grupo y los líderes.

**Cómo usarlos**
- Filtre «0–20 %» para encontrar los CE más rezagados en cada subcategoría.
- Filtre «Sin resultado» para saber a qué CE les faltan datos para calcular la métrica.
- Un resultado alto (80–100 %) con nivel 1 o 2 merece revisarse contra la rúbrica de esa subcategoría.
"""),
    "f2_cantidad": ("del gráfico", """
**Qué muestra**
Por subcategoría, dos barras con cuántos CE la tienen en:
- **Nivel 3** (verde claro): resultado bueno, cerca de ser buena práctica;
- **Nivel 4** (verde oscuro): buena práctica; **pasa a la tabla F.2** para documentarla y transferirla.

El número junto a cada barra es la cantidad de CE.

**De dónde sale**
Del nivel que calcula la hoja «C Matriz» de cada CE. La tabla F.2 del instrumento solo se llena con el nivel 4, por eso
el nivel 3 se toma de la C Matriz.

**Cómo leerlo**
- Barras de nivel 4 largas = temas en los que muchos CE pueden compartir su experiencia con otros.
- Muchos CE en nivel 3 y pocos en 4 = subcategoría cerca de mejorar; un apoyo puntual puede llevarlos al nivel 4.

Pase el cursor para ver los números. Los nombres de los CE están en los cuadros de abajo.
"""),
    "f2_metricas": ("de los indicadores", """
**Qué muestran**
- **Buenas prácticas listadas:** filas de la tabla F.2, sumando todos los CE con archivo (un CE con 3 subcategorías en
  nivel 4 aporta 3).
- **Con práctica escrita:** % de esas filas con «Práctica que explica el resultado» escrita.
- **Con «cómo se sostiene»:** % con «Cómo se sostiene sin acompañamiento» escrito.

Debajo: cuántos CE tienen al menos una subcategoría en nivel 4 y cuántas tienen en promedio.

Ejemplo: 40 buenas prácticas listadas y 30 % con práctica escrita = solo 12 de las 40 se documentaron.

**Cómo leerlas**
Un % bajo indica que los CE llegan al nivel 4, pero no explican cómo lo lograron, así que esa experiencia no se puede
transferir a otros CE. El detalle por subcategoría está en el gráfico de celdas vacías y escritas.
"""),
    "f2_vacias": ("del gráfico", """
**Qué muestra**
Por subcategoría, cuatro barras sobre las buenas prácticas de la tabla F.2 (cada una es un CE en nivel 4):

| Color | Celda | Situación |
|---|---|---|
| Rojo | Práctica que explica el resultado | Vacía |
| Azul oscuro | Práctica que explica el resultado | Escrita |
| Naranja | Cómo se sostiene sin acompañamiento | Vacía |
| Azul claro | Cómo se sostiene sin acompañamiento | Escrita |

La vacía y la escrita de una misma celda suman 100 %.

**Las etiquetas**
Junto a cada barra se lee el % y, entre paréntesis, **cuántos CE** son. Ejemplo: en una subcategoría con 10 buenas
prácticas, «70 % (7)» en rojo = 7 CE no explicaron su práctica. El cursor muestra también el total.

**Cómo leerlo**
Una barra roja o naranja alta = el CE llegó a nivel 4, pero no documentó cómo; esa experiencia no se puede transferir.
Lo ideal es que dominen las barras azules. Qué CE son se ve en los cuadros de abajo.
"""),
    "f2_palabras": ("del gráfico", """
**Qué muestra**
Cuántas palabras escribieron los CE en la **práctica** (azul oscuro) y en **cómo se sostiene** (azul claro) de cada
buena práctica, por subcategoría. Solo cuentan las celdas con texto.

**Cómo leer el diagrama de caja**
- La **caja** abarca la mitad central de los CE (del 25 % al 75 %, ordenados por palabras).
- La **línea de adentro** es la mediana: lo típico.
- Los **bigotes** llegan al mínimo y al máximo.

**Cómo usarlo**
Textos muy cortos difícilmente permiten que otro CE replique la práctica. Para ver qué CE son, ordene por palabras la
lista de los cuadros de abajo. Pase el cursor para ver los valores exactos.
"""),
    "cu_f2_nivel": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico «CE en nivel 3 y nivel 4 por subcategoría», con los nombres de los CE.

**Conteo**
Por subcategoría, cuántos CE están en **Nivel 3** y en **Nivel 4**, y el total.

**Lista de CE**
Una fila por CE y subcategoría con:
- el **nivel** (3 o 4, según la C Matriz);
- el **resultado obtenido** de la métrica, en %;
- las **palabras** escritas en F.2 en la práctica y en «cómo se sostiene» (0 = vacía). En nivel 3 quedan vacías porque
  esa subcategoría no pasa a F.2;
- código, nombre del CE, grupo de capacitación y líderes de calidad.

**Cómo usarlos**
- Filtre el Nivel 3 para ver los CE cercanos a una buena práctica en cada subcategoría.
- Filtre el Nivel 4 y ordene por palabras para revisar si documentaron su práctica.
"""),
    "cu_f2_textos": ("de los cuadros", """
**Qué muestran**
El desglose del gráfico de celdas vacías y escritas de F.2, con los nombres de los CE. Cada buena práctica se clasifica
según sus dos textos:

| Situación | Práctica que explica el resultado | Cómo se sostiene sin acompañamiento |
|---|---|---|
| Ambas escritas | Escrita | Escrita |
| Solo la práctica escrita | Escrita | Vacía |
| Solo «cómo se sostiene» escrito | Vacía | Escrita |
| Ambas vacías | Vacía | Vacía |

**Conteo**
Por subcategoría, cuántos CE hay en cada situación, y el total.

**Lista de CE**
Una fila por CE y buena práctica con la situación, las palabras de cada texto, el código y el nombre del CE, el grupo y
los líderes.

**Cómo usarlos**
Filtre «Ambas vacías» y un grupo o líder para saber a qué CE pedirles que documenten su práctica. Se descargan en Excel.
"""),
    "an_sub": ("de la tabla", """
**Qué muestra**
Una fila por subcategoría con lo principal de cada hoja, para ver en una sola fila cómo le fue a cada subcategoría. Los
% se calculan sobre los CE con archivo, dentro de los filtros elegidos.

**Datos de métricas**
- **% con estado «Con dato».**
- **% completas** (misma regla del gráfico «Métricas completas»).
- **% de CE consistentes (revisión inicial)** (del gráfico de consistencia).

**C Matriz**
- **Nivel promedio (sin N/A)** y **% en nivel 1–2** (brechas).
- **Resultado promedio** de la métrica, como fracción (0.65 = 65 %).
- **% evidencia vacía**, y palabras de las evidencias escritas: promedio, mediana y máximo.
- **% prioridad vacía** y **% prioridad «Sí»** (sin N/A).

**F.1 Brechas priorizadas**
- **CE con esta brecha.**
- **% causa vacía** y **% acciones vacías**, y las palabras promedio escritas en cada una.

**F.2 Buenas prácticas**
- **CE con esta buena práctica** (nivel 4).
- **% práctica vacía** y **% «cómo se sostiene» vacío**, y las palabras promedio escritas en cada una.

**Cómo usarla**
Ordene por una columna para encontrar las subcategorías más débiles, p. ej. por «C: % en nivel 1–2» o por «F.1: % causa
vacía». Se descarga en Excel con el botón de abajo.
"""),
}

def explicacion(clave, donde=st):
    """Botón «ℹ️ Explicación del gráfico / de la tabla…» que al pulsarlo despliega el texto de EXPLICACIONES."""
    tipo, texto = EXPLICACIONES[clave]
    with donde.popover(f"ℹ️ Explicación {tipo}"):
        st.markdown(texto_etapa(texto))

def mostrar_explicacion(texto):
    with st.expander("ℹ️ ¿Cómo se obtienen estos resultados?"):
        st.markdown(texto)

# Verificación de las visitas programadas (pestaña «Registro de revisiones») ----------------------------
# Cruza la programación de visitas (día y pareja de cada CE) con lo que la página tiene hoy: el registro de revisiones
# (pestaña «registro») y las cargas de archivos (pestaña «completitud», se guarda al cargar aunque no se registre).
DIAS_VISITA = ["Lunes 14 dic", "Martes 15 dic", "Miércoles 16 dic", "Jueves 17 dic"]   # campo «d» = 0 … 3
ESTADOS_VISITA = {"Registro inicial": "#375623", "Solo cargado (no guardado)": "#ED7D31",
                  "Sin registrar": "#B42318"}

def dia_visita(d):
    try:
        return DIAS_VISITA[int(d)]
    except (TypeError, ValueError, IndexError):
        return "Sin día"

def verificacion_visitas(prog, registro, completitud):
    """(cuadro por CE programado, resumen por día). Estado de cada CE:
    «Registro inicial» = alguien pulsó «Registrar revisión» con la autoevaluación Inicial;
    «Solo cargado (no guardado)» = sin registro inicial, pero su archivo se cargó en la página al menos una vez;
    «Sin registrar» = ni registro inicial ni cargas."""
    reg = registro.sort_values("registro_id", kind="stable") if len(registro) else registro
    ini = reg[reg["tipo_revision"] == "Inicial"] if len(reg) else reg
    cor = reg[reg["tipo_revision"] == "Corregida"] if len(reg) else reg
    ult_ini = ini.groupby("codigo_ce")[["fecha", "registrado_por"]].last() if len(ini) else pd.DataFrame()
    ult_cor = cor.groupby("codigo_ce")["fecha"].last() if len(cor) else pd.Series(dtype=str)
    cargas = completitud[completitud["codigo_ce"] != ""].drop_duplicates(["codigo_ce", "fecha", "huella"])
    cargas = cargas.sort_values("fecha", kind="stable")
    n_cargas = cargas.groupby("codigo_ce").size()
    ult_carga = cargas.groupby("codigo_ce")[["fecha", "tipo_revision", "registrado_por", "archivo"]].last()
    filas = []
    for p in prog:
        cod = str(p.get("codigo", "")).strip()
        con_ini = cod in ult_ini.index
        n = int(n_cargas.get(cod, 0))
        estado = ("Registro inicial" if con_ini else "Solo cargado (no guardado)" if n else "Sin registrar")
        uc = ult_carga.loc[cod] if n else None
        obs = []
        if cod in ult_cor.index:
            obs.append(f"Tiene revisión corregida registrada ({ult_cor[cod]})")
        if not con_ini and n and uc["tipo_revision"] == "Corregida":
            obs.append("Lo último que se cargó fue como «Corregida»")
        filas.append({
            "Día programado": dia_visita(p.get("dia")), "Pareja de visita": p.get("grupo", ""),
            "Líderes de la visita": " / ".join(p.get("lideres", [])), "Código CE": cod,
            "Centro escolar": p.get("centro", ""), "Departamento": p.get("departamento", ""),
            "Distrito": p.get("distrito", ""), "Estado": estado,
            "Registro inicial": "Sí" if con_ini else "No",
            "Fecha del registro inicial": ult_ini.loc[cod, "fecha"] if con_ini else "",
            "Registrado por": ult_ini.loc[cod, "registrado_por"] if con_ini else "",
            "Solo cargado y no guardado": "Sí" if estado == "Solo cargado (no guardado)" else "No",
            "Sin registrar": "Sí" if estado == "Sin registrar" else "No",
            "Veces cargado en la página": n,
            "Última carga": uc["fecha"] if n else "", "Tipo de la última carga": uc["tipo_revision"] if n else "",
            "Cargado por": uc["registrado_por"] if n else "", "Archivo de la última carga": uc["archivo"] if n else "",
            "Observación": "; ".join(obs)})
    orden_dia = {d: i for i, d in enumerate(DIAS_VISITA + ["Sin día"])}
    ver = pd.DataFrame(filas)
    if ver.empty:
        return ver, ver
    ver = (ver.assign(_d=ver["Día programado"].map(orden_dia), _l=ver["Código CE"].str.len())
           .sort_values(["_d", "Pareja de visita", "_l", "Código CE"]).drop(columns=["_d", "_l"]))
    res = (ver.groupby("Día programado")["Estado"].value_counts().unstack(fill_value=0)
           .reindex(columns=list(ESTADOS_VISITA), fill_value=0))
    res = res.reindex([d for d in orden_dia if d in res.index])
    res.columns.name = None
    res.loc["Total"] = res.sum()
    res.insert(0, "CE programados", res.sum(axis=1))
    res["% con registro inicial"] = (100 * res["Registro inicial"] / res["CE programados"]).round(1)
    return ver.reset_index(drop=True), res.reset_index()

def mostrar_verificacion_visitas(registro):
    """Sección «Verificación de visitas programadas»: cuadro por CE y resumen por día, con descarga en Excel."""
    st.markdown("<div class='interes-titulo'>Verificación de visitas programadas (14 al 17 de diciembre)</div>",
                unsafe_allow_html=True)
    explicacion("reg_visitas")
    if not st.toggle("Preparar el cuadro de verificación de visitas", key="sup_visitas"):
        st.caption("Actívelo para comparar los CE que se visitarán cada día con lo que la página tiene registrado y "
                   "cargado.")
        return
    try:
        prog, origen = obtener_programacion("campo")
    except Exception as e:
        st.error(f"No se pudo leer la programación de visitas: {e}")
        return
    if not prog:
        st.info("No se encontró la programación de visitas (programacion_visitas.cifrado junto a la app).")
        return
    if not any(p.get("dia") is not None for p in prog):
        st.warning("El archivo de programación no trae el día de cada visita: vuelva a cifrarlo con "
                   "cifrar_programacion.py y súbalo a GitHub.")
        return
    try:
        completitud = leer_completitud()
    except Exception as e:
        st.error(f"No se pudieron leer las cargas de archivos (pestaña «completitud»): {e}")
        return
    ver, res = verificacion_visitas(prog, registro, completitud)
    st.caption(f"Programación: {origen} · {len(ver)} CE programados. Registro y cargas: datos actuales de la página "
               "(pulse «Actualizar datos» arriba para refrescarlos).")
    e = ver["Estado"].value_counts()
    k = st.container(key="cifras_ajuste_visitas").columns(4)   # textos completos, sin «…» (ver B.1)
    k[0].metric("CE programados", len(ver))
    for i, est in enumerate(ESTADOS_VISITA, 1):
        k[i].metric(est, int(e.get(est, 0)),
                    f"{100 * e.get(est, 0) / len(ver):.0f} % de {len(ver)}" if len(ver) else None, delta_color="off")
    st.markdown("**Resumen por día programado**")
    st.dataframe(res, hide_index=True, use_container_width=True)
    f = st.columns(3)
    dias = f[0].multiselect("Día programado", [d for d in res["Día programado"] if d != "Total"],
                            placeholder="Todos los días", key="sup_visitas_dia")
    ests = f[1].multiselect("Estado", list(ESTADOS_VISITA), placeholder="Todos los estados", key="sup_visitas_estado")
    pars = f[2].multiselect("Pareja de visita", sorted(set(ver["Pareja de visita"])), placeholder="Todas las parejas",
                            key="sup_visitas_pareja")
    t = ver
    if dias:
        t = t[t["Día programado"].isin(dias)]
    if ests:
        t = t[t["Estado"].isin(ests)]
    if pars:
        t = t[t["Pareja de visita"].isin(pars)]
    st.markdown(f"**Detalle por Centro Escolar** ({len(t)} de {len(ver)})")
    with st.container(key="xlsx_reg_visitas"):
        st.dataframe(t, hide_index=True, use_container_width=True)
        st.download_button("Descargar verificación de visitas en Excel (.xlsx)",
                           excel_analisis({"Verificación por CE": t, "Resumen por día": res}),
                           f"verificacion_visitas_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx", MIME_XLSX,
                           icon=":material/download:", key="dl_reg_visitas", on_click="ignore", type="primary")

def mostrar_supervision():
    """Tres pestañas: el registro de revisiones (antes y después), el análisis exhaustivo de la etapa inicial y el de
    la visita en campo. Solo se dibuja la pestaña abierta (cada análisis lee y calcula mucho)."""
    usar_etapa("inicial")
    _, derecha = st.columns([3, 1])
    with derecha:                                        # panel desplegable: correos conectados en este momento
        panel_conectados()
    registro, analisis, campo = st.tabs(["📋 Registro de revisiones", f"🔎 {TITULO_ANALISIS}", f"🚗 {TITULO_CAMPO}"],
                                        key="pestana_supervision", on_change="rerun")
    if registro.open is not False:
        with registro:
            mostrar_registro_revisiones()
    if analisis.open is not False:
        with analisis:
            mostrar_analisis_exhaustivo("inicial")
    if campo.open is not False:
        with campo:
            mostrar_analisis_exhaustivo("campo")
        usar_etapa("inicial")

def mostrar_registro_revisiones():
    import altair as alt
    alt.data_transformers.disable_max_rows()             # 194 CE × 20 indicadores supera el límite por defecto
    st.markdown("<div class='paso'><b>Supervisión · Registro de revisiones de los Centros Escolares</b>"
                "Antes = autoevaluación inicial (con posibles inconsistencias). Después = autoevaluación corregida "
                "por el equipo directivo. Se usa el registro más reciente de cada CE y tipo.</div>",
                unsafe_allow_html=True)
    mostrar_explicacion(EXPLICACION_REGISTRO)
    if not registro_configurado():
        st.error("El registro aún no está configurado: agregue registro_url y registro_token en los *Secrets* de la "
                 "app (vea el archivo `secrets_ejemplo.toml`).")
        return
    if st.button("Actualizar datos", icon=":material/refresh:"):
        leer_registro.clear()
    try:
        registro = leer_registro()
    except Exception as e:
        st.error(f"No se pudo leer el registro de Google Sheets: {e}")
        return
    try:                                                 # lista completa de CE (para ver quién falta registrar)
        universo = ce_del_consolidado(consolidado_de_secrets())
    except Exception as e:
        universo = {}
        st.caption(f"No se pudo leer el consolidado para obtener la lista completa de CE: {e}")
    if registro.empty and not universo:
        st.info("Aún no hay revisiones registradas. Se agregan con «Registrar revisión» en la barra lateral de la "
                "sección «Revisión del CE».")
        return
    registro_todo = registro                         # la verificación de visitas usa todos los CE
    nombres = {**universo, **registro.groupby("codigo_ce")["nombre_ce"].last().to_dict()}
    elegidos = st.multiselect("Centros escolares", sorted(nombres, key=lambda c: (len(c), c)),
                              format_func=lambda c: f"{c} — {nombres[c]}", placeholder="Todos los Centros Escolares")
    if elegidos:
        registro = registro[registro["codigo_ce"].isin(elegidos)]
        universo = {c: nombres[c] for c in elegidos}
    ult = ultimo_por_tipo(registro)
    avance = avance_ce(ult, universo)

    # 1) Avance del proceso -------------------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Avance del registro</div>", unsafe_allow_html=True)
    explicacion("reg_avance")
    n_total, etapas = len(avance), avance["Avance"].value_counts()
    con_ini = int(etapas.get("Inicial y corregida", 0) + etapas.get("Solo inicial (falta corregida)", 0))
    con_cor = int(etapas.get("Inicial y corregida", 0) + etapas.get("Solo corregida (falta inicial)", 0))
    pct_de = lambda n: f"{100 * n / n_total:.0f} % de {n_total}" if n_total else None
    k = st.columns(4)
    k[0].metric("Centros Escolares", n_total, help="CE del consolidado más los registrados que no estén en él.")
    k[1].metric("Con revisión inicial", con_ini, pct_de(con_ini), delta_color="off")
    k[2].metric("Con revisión corregida", con_cor, pct_de(con_cor), delta_color="off")
    k[3].metric("Sin registrar", int(etapas.get("Sin registrar", 0)), delta_color="off")
    d = pd.DataFrame({"Avance": list(ESTADOS_AVANCE), "CE": [int(etapas.get(e, 0)) for e in ESTADOS_AVANCE]})
    d = d[d["CE"] > 0].assign(x="CE", orden=lambda t: t["Avance"].map(list(ESTADOS_AVANCE).index))
    st.altair_chart(alt.Chart(d).mark_bar(height=34).encode(
        x=alt.X("CE:Q", stack="normalize", axis=alt.Axis(format="%", title=None)),
        y=alt.Y("x:N", axis=None), order=alt.Order("orden:Q"),
        color=alt.Color("Avance:N", title=None, legend=alt.Legend(orient="bottom"),
                        scale=alt.Scale(domain=list(ESTADOS_AVANCE), range=list(ESTADOS_AVANCE.values()))),
        tooltip=["Avance", "CE"]).properties(height=70), use_container_width=True)
    if not universo:
        st.caption("Configure el consolidado en los *Secrets* (consolidado_drive) para ver también los CE que aún no "
                   "se registran.")
    pendientes_reg = avance[avance["Avance"] != "Inicial y corregida"]
    if len(pendientes_reg):
        with st.expander(f"CE con registro pendiente ({len(pendientes_reg)})"):
            explicacion("reg_pendientes")
            tabla_xlsx(pendientes_reg, "CE con registro pendiente", "reg_pendientes")
    mostrar_verificacion_visitas(registro_todo)
    if registro.empty:
        st.info("Aún no hay revisiones registradas para los CE seleccionados.")
        return
    ad = antes_despues(ult)
    por_ce, por_ind, matriz = resumen_por_ce(ult, ad), resumen_por_indicador(ult, ad), matriz_ce_indicador(ad)

    # Indicadores clave ---------------------------------------------------------------------------
    ini, cor = ult[ult["tipo_revision"] == "Inicial"], ult[ult["tipo_revision"] == "Corregida"]
    pct = lambda t: f"{100 * (t['estado'] == 'Correcto').mean():.0f} %" if len(t) else "—"
    r = ad["resultado"].value_counts()
    k = st.container(key="cifras_ajuste_clave").columns(7)   # textos completos, sin «…» (ver B.1)
    k[0].metric("Indicadores correctos (inicial)", pct(ini))
    k[1].metric("Indicadores correctos (corregida)", pct(cor))
    k[2].metric("✅ Resueltas", int(r.get("Resuelta", 0)))
    k[3].metric("❌ Persisten", int(r.get("Persiste", 0)))
    k[4].metric("⚠️ Nuevas", int(r.get("Nueva inconsistencia", 0)))
    k[5].metric("⏳ Sin corregida", int(r.get("Sin revisión corregida", 0)))
    k[6].metric("🟣 Validadas por supervisión", int(r.get(ESTADO_VALIDADO, 0)))
    explicacion("reg_clave")

    orden = sorted(ult["indicador"].unique(), key=orden_indicador)
    incons = inconsistencias_por_ce(ad)

    # Antes y después por CE (puntos unidos) ------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Antes y después por CE</div>", unsafe_allow_html=True)
    explicacion("reg_antes_despues")
    graf = grafico_antes_despues_ce(alt, incons)
    if graf is None:
        st.caption("Ningún CE tiene indicadores con inconsistencia.")
    else:
        st.altair_chart(graf, use_container_width=True)
        n_sin = int(((incons[COL_N["Inicial"]].fillna(0) + incons[COL_N["Corregida"]].fillna(0)) == 0).sum())
        st.caption("Cada fila es un CE: el punto naranja indica cuántos indicadores tenían inconsistencia en la revisión "
                   "inicial y el azul cuántos quedan en la corregida; la línea gris es el avance. Si solo se ve el punto "
                   "naranja, falta registrar la corregida; si solo se ve el azul, el número no cambió. Agrupado por la "
                   "situación del CE (primero los que siguen con inconsistencias después de la corrección) y, dentro de "
                   "cada situación, de más a menos pendientes." + (f" No se muestran {n_sin} CE sin inconsistencias." if n_sin else ""))

    # Tabla: qué indicadores fallan en cada CE --------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Indicadores con inconsistencia por CE</div>", unsafe_allow_html=True)
    explicacion("reg_incons")
    tabla_xlsx(incons, "Inconsistencias por CE", "reg_incons")
    st.caption("Indica qué solicitarle a cada CE: los indicadores de la columna «corregida» siguen pendientes. "
               "«Falta corregida» = aún no se registra la autoevaluación corregida. Las filas van agrupadas por la "
               "«Situación del CE»: primero los que siguen con inconsistencias después de la corrección.")

    # Barras por indicador: inicial vs corregida ------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Indicadores con inconsistencia: inicial vs corregida</div>",
                unsafe_allow_html=True)
    explicacion("reg_por_indicador")
    st.altair_chart(grafico_por_indicador(alt, por_ind, orden), use_container_width=True)
    st.caption("Número de CE con el indicador inconsistente en cada revisión: muestra qué indicadores les cuestan más a "
               "los CE. Mientras pocos CE tengan la corregida registrada, la barra azul será baja aunque no haya mejora; "
               "el % sobre los CE con esa revisión aparece al pasar el cursor.")

    # Mapa de calor CE × indicador -------------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Mapa por CE e indicador</div>", unsafe_allow_html=True)
    explicacion("reg_mapa")
    mostrar_mapas_por_situacion(alt, preparar_mapa(ad), orden, "mapa_reg", NOTAS_MAPA_REGISTRO,
                                lambda parte: detalle_antes_despues(parte, con_hoja=False), "mapa_registro")
    with st.expander("Matriz en tabla (símbolos)"):
        st.caption("✅ correcto en ambas · ❌→✅ resuelta · ❌→❌ persiste · ✅→❌ nueva inconsistencia · "
                   "«falta corregida» = aún no se registró la autoevaluación corregida. Las filas van agrupadas por la "
                   "«Situación del CE».")
        explicacion("reg_matriz")
        tabla_xlsx(matriz, "Matriz CE x indicador", "reg_matriz")
    with st.expander("Resumen por CE"):
        explicacion("reg_por_ce")
        tabla_xlsx(por_ce, "Resumen por CE", "reg_por_ce")
    with st.expander("Resumen por indicador"):
        explicacion("reg_por_ind")
        tabla_xlsx(por_ind, "Resumen por indicador", "reg_por_ind")
    with st.expander("Detalle de cada indicador (antes y después)"):
        st.caption("Una fila por CE e indicador con el último registro inicial y corregido: estados, resultado, cuántos "
                   "datos inconsistentes hubo, fecha, correo de quien registró cada revisión y el detalle.")
        explicacion("reg_detalle")
        tabla_xlsx(detalle_antes_despues(ad, con_hoja=False), "Detalle antes y despues", "reg_detalle")

    # Mapa de C Matriz y F Análisis (textos y prioridades) -------------------------------------------
    st.markdown("<div class='interes-titulo'>Mapa por CE y subcategoría: textos y prioridades de la C Matriz y F "
                "Análisis</div>", unsafe_allow_html=True)
    explicacion("reg_mapa_textos")
    st.caption("Los resultados van en dos partes separadas, cada una con su propia situación del CE, sus mapas y su "
               "descarga en Excel: Parte 1 · C Matriz y Parte 2 · F Análisis (F.1 y F.2).")
    n_sin_perfil = 0
    for parte_t in PARTES_TEXTOS.values():
        st.markdown(f"<div class='paso' style='border-left-color:{parte_t['color']}'><b style='color:{parte_t['color']}'>"
                    f"{esc(parte_t['titulo'])}</b></div>", unsafe_allow_html=True)
        try:
            ad_t, n_sin_oblig, n_sin_perfil = antes_despues_textos(set(ult["codigo_ce"]), parte_t["secciones"])
        except Exception as e:
            st.caption(f"No se pudieron leer los perfiles de llenado guardados (pestaña «completitud»): {e}")
            continue
        if ad_t.empty:
            st.caption("Aún no hay perfiles de llenado guardados con campos obligatorios en esta hoja.")
        else:
            orden_t = sorted(ad_t["indicador"].unique(), key=orden_indicador)
            mostrar_mapas_por_situacion(
                alt, preparar_mapa(ad_t), orden_t, parte_t["clave"], parte_t["notas"], detalle_textos, parte_t["excel"],
                tooltip_extra=(alt.Tooltip("detalle_ini:N", title="Faltan (inicial)"),
                               alt.Tooltip("detalle_cor:N", title="Faltan (corregida)")))
        if n_sin_oblig:
            st.caption(f"{n_sin_oblig} CE no aparecen en esta parte porque no tienen campos obligatorios en ella "
                       f"({parte_t['sin_oblig']}).")
    if n_sin_perfil:
        st.caption(f"{n_sin_perfil} CE registrados no tienen guardado el perfil de llenado de la versión que se "
                   "registró, por eso no aparecen en ninguna de las dos partes.")
    st.download_button("Exportar a Excel", excel_supervision(registro, ult, ad, por_ce, por_ind, matriz, avance, incons),
                       f"supervision_autoevaluacion_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       icon=":material/download:", type="primary")


# B.7b Análisis exhaustivo de la autoevaluación inicial (segunda pestaña de Supervisión) ----------------
# Fuentes: (1) el perfil de llenado de cada autoevaluación que recibe la página (se guarda solo al cargarla en
# «Revisión del CE», en la pestaña «completitud» de la hoja de registro); (2) archivos que el supervisor sube aquí
# (.xlsx o .zip), que no se guardan; (3) los grupos de capacitación de Formación de Directores: qué líderes de
# calidad (capacitadores) capacitaron a cada CE; (4) el registro de revisiones (consistencia de «Datos de métricas» en la revisión inicial).
TITULO_ANALISIS = ("Análisis exhaustivo de autoevaluación etapa inicial "
                   "(proceso finalizado en semana de formación)")
COLUMNAS_COMPLETITUD = ["fecha", "codigo_ce", "nombre_ce", "tipo_revision", "registrado_por", "archivo", "huella",
                        "seccion", "datos"]
PESTANA_COMPLETITUD = "completitud"
SECCIONES_PERFIL = ("A", "B", "M", "C", "F", "F2")
COMPONENTES = {"A": "A. Datos generales", "B": "B. Equipo", "M": "Datos de métricas", "C": "C Matriz",
               "F": "F.1 Brechas priorizadas", "F2": "F.2 Buenas prácticas"}
NIVELES_LLENADO = {"Completo (90–100)": "#375623", "Casi completo (70–89)": "#A9D08E",
                   "Incompleto (50–69)": "#F4B183", "Muy incompleto (<50)": "#B42318", "Sin archivo": "#D9D9D9"}
COLORES_NIVEL_C = {"1": "#B42318", "2": "#F4B183", "3": "#A9D08E", "4": "#375623", "N/A": "#BFBFBF",
                   "Sin nivel": "#E7E6E6"}
COLORES_ESTADO_M = {"Con dato": "#2E75B6", "Sin registro": "#F4B183", "No disponible": "#BFBFBF",
                    "Sin elegir": "#B42318"}
COLORES_PRIORIDAD = {"Sí": "#1F4E79", "No": "#9DC3E6", "Vacía": "#F1A9A0"}
ARCHIVO_PROGRAMACION = os.path.join(CARPETA, "grupos_formacion.cifrado")   # cifrar_programacion.py

# Análisis de la visita en campo: el mismo análisis, con las autoevaluaciones CORREGIDAS y las parejas de líderes que
# visitaron a cada CE (página «Programación de Visitas…» o su versión cifrada «programacion_visitas.cifrado»).
TITULO_CAMPO = ("Análisis exhaustivo de autoevaluación visita en campo "
                "(proceso de corrección con visita a los CE)")
ARCHIVO_VISITAS = os.path.join(CARPETA, "programacion_visitas.cifrado")   # cifrar_programacion.py
ETAPAS = {
    "inicial": {"titulo": TITULO_ANALISIS, "tipo": "Inicial", "cual": "primera", "col_grupo": "Grupo de capacitación",
                "archivo": ARCHIVO_PROGRAMACION, "html": "formacion", "clave": "analisis", "revision": "revisión inicial",
                "excel": "analisis_autoevaluacion_inicial"},
    "campo": {"titulo": TITULO_CAMPO, "tipo": "Corregida", "cual": "ultima", "col_grupo": "Pareja de visita",
              "archivo": ARCHIVO_VISITAS, "html": "visita", "clave": "campo", "revision": "revisión corregida",
              "excel": "analisis_autoevaluacion_visita_campo"},
}
# Análisis que se está dibujando (lo fija usar_etapa). Se guarda POR HILO y no en una variable global: Streamlit
# atiende a cada usuario en su propio hilo, y con una global un supervisor que abre «visita en campo» le cambiaba la
# etapa (nombres de columna y textos) a otro que en ese momento dibujaba la «etapa inicial».
_ETAPA_HILO = threading.local()

def etapa_actual():
    return getattr(_ETAPA_HILO, "etapa", "inicial")

def col_grupo():
    """Nombre de la columna de grupo de la etapa actual: «Grupo de capacitación» o «Pareja de visita»."""
    return ETAPAS[etapa_actual()]["col_grupo"]

def usar_etapa(etapa):
    """Fija el análisis que se va a dibujar en esta sesión: cambia el nombre de la columna de grupo (col_grupo) y los
    textos que dependen de la etapa (texto_etapa). Devuelve su configuración."""
    _ETAPA_HILO.etapa = etapa
    return ETAPAS[etapa]

def col_consistencia():
    return f"Datos de métricas consistentes ({ETAPAS[etapa_actual()]['revision']}, %)"

# Textos del análisis inicial que cambian en el de la visita en campo (de lo más específico a lo más general). Los
# espacios entre palabras también aceptan saltos de línea, porque los textos de EXPLICACIONES están partidos en líneas.
SUSTITUCIONES_CAMPO = [
    ("Cada CE pertenece a un grupo de capacitación (p. ej. AC-01) y cuenta para **todos** los integrantes de ese grupo. "
     "Si un grupo tiene 3 integrantes y 7 CE, cada integrante aparece con esos 7 CE.",
     "Cada CE pertenece a una pareja de visita (p. ej. P01) y cuenta para **todos** los integrantes de esa pareja. Si "
     "una pareja tiene 2 integrantes y 4 CE, cada integrante aparece con esos 4 CE."),
    ("facilitadores y apoyos de los grupos de capacitación", "líderes que visitaron a los CE, organizados en parejas"),
    ("Cada líder suma los CE que capacitó su grupo (el CE cuenta para todos los integrantes del grupo)",
     "Cada líder suma los CE que visitó su pareja (el CE cuenta para todos los integrantes de la pareja)"),
    ("Se usa la **primera** revisión inicial registrada de cada CE (la entrega original). En ella,",
     "Se usa la revisión **corregida más reciente** registrada de cada CE (la versión corregida con la visita). En ella,"),
    ("Si un CE se volvió a registrar después, aquí sigue contando la primera revisión; la pestaña «Registro de "
     "revisiones» usa la más reciente.",
     "Si un CE se registró varias veces como «Corregida», cuenta la más reciente, igual que en la pestaña «Registro de "
     "revisiones»."),
    ("Esa tabla usa el registro **más reciente** de cada revisión; estos cuadros, el **primero**.",
     "Esa tabla también usa el registro más reciente de cada revisión."),
    ("% de indicadores «Correcto» en la primera revisión inicial registrada del CE",
     "% de indicadores «Correcto» en la revisión corregida más reciente registrada del CE"),
    ("Según la primera revisión inicial registrada de cada CE",
     "Según la revisión corregida más reciente registrada de cada CE"),
    ("en su primera revisión inicial registrada", "en su revisión corregida más reciente"),
    ("Ningún CE del grupo o líder elegido tiene revisión inicial registrada",
     "Ningún CE de la pareja o líder elegido tiene revisión corregida registrada"),
    ("Una fila por grupo de capacitación (p. ej. AC-01)", "Una fila por pareja de visita (p. ej. P01)"),
    ("Grupo(s) de capacitación", "Pareja(s) de visita"),
    ("Grupos de capacitación", "Parejas de visita"),
    ("Grupo de capacitación", "Pareja de visita"),
    ("grupos de capacitación", "parejas de visita"),
    ("grupo de capacitación", "pareja de visita"),
    ("revisión inicial registrada", "revisión corregida registrada"),
    ("revisiones iniciales registradas", "revisiones corregidas registradas"),
    ("(revisión inicial, %)", "(revisión corregida, %)"),
    ("(revisión inicial)", "(revisión corregida)"),
    ("cuya autoevaluación inicial aún no se ha analizado: no se cargó en «Revisión del CE» ni se subió en esta pestaña.",
     "cuya autoevaluación corregida aún no se ha guardado: nadie registró su revisión «Corregida» en «Revisión del CE» "
     "y tampoco se subió en esta pestaña."),
    ("«Página web (Revisión del CE)», «Subido en esta pestaña» o «Sin archivo»; con la fecha, quién lo registró",
     "«Página web (revisión corregida registrada)», «Subido en esta pestaña» o «Sin archivo»; con la fecha del registro, "
     "quién lo registró"),
    ("autoevaluaciones iniciales", "autoevaluaciones corregidas"),
    ("autoevaluación inicial", "autoevaluación corregida"),
    ("(capacitadores)", "(acompañantes de la visita)"),
    ("y su grupo de líderes", "y su pareja de visita"),
    ("(con grupo y", "(con pareja de visita y"),
    ("Todos los grupos", "Todas las parejas"),
    ("Resumen por grupo", "Resumen por pareja"),
    ("integrantes del grupo", "integrantes de la pareja"),
    ("CE que capacitó el grupo", "CE que visitó la pareja"),
    ("Para comparar los grupos entre sí", "Para comparar las parejas entre sí"),
    ("Un grupo con pocos CE", "Una pareja con pocos CE"),
    ("y un grupo = CE de ese grupo", "y una pareja = CE de esa pareja"),
    ("(subcategoría, estado, grupo y líder)", "(subcategoría, estado, pareja y líder)"),
    ("Para pedir correcciones a un grupo", "Para pedir correcciones a una pareja"),
    ("y el grupo o líder", "y la pareja o líder"),
    ("y un grupo o líder", "y una pareja o líder"),
    ("CE de ese grupo", "CE de esa pareja"),
    ("Con filtro de grupo o líder", "Con filtro de pareja o líder"),
    ("filtros de grupo y líder", "filtros de pareja y líder"),
    ("en ningún grupo", "en ninguna pareja"),
    ("el grupo y los líderes", "la pareja y los líderes"),
    ("Un grupo o líder", "Una pareja o líder"),
    ("«(5 de 7)»", "«(3 de 4)»"),
    ("«(1 de 7)»", "«(1 de 4)»"),
]
_PATRONES_CAMPO = [(re.compile(r"\s+".join(re.escape(w) for w in a.split())), b) for a, b in SUSTITUCIONES_CAMPO]

def texto_etapa(texto):
    """El texto tal cual en el análisis inicial; en el de la visita en campo, con las SUSTITUCIONES_CAMPO."""
    if etapa_actual() != "campo":
        return texto
    for patron, nuevo in _PATRONES_CAMPO:
        texto = patron.sub(lambda m: nuevo, texto)
    return texto

def expander_etapa(titulo, **opciones):
    return st.expander(texto_etapa(titulo), **opciones)

def guardar_perfil(auto, nombre_archivo, tipo):
    """Guarda el perfil de llenado de la autoevaluación cargada (6 filas: A, B, M, C, F, F2) en «completitud»."""
    ahora = dt.datetime.now(ZONA_HORARIA)
    correo = str(st.user.get("email", "") or "")
    filas = [[f"{ahora:%Y-%m-%d %H:%M:%S}", auto["codigo"], auto["nombre"], tipo, correo, nombre_archivo,
              auto.get("huella", ""), sec, json.dumps(auto["perfil"].get(sec, {}), ensure_ascii=False,
                                                      separators=(",", ":"))]
             for sec in SECCIONES_PERFIL]
    llamar_registro("agregar", columnas=COLUMNAS_COMPLETITUD, pestana=PESTANA_COMPLETITUD, filas=filas)
    leer_completitud.clear()

def guardar_perfil_una_vez(auto, nombre_archivo):
    """Al cargar la autoevaluación en «Revisión del CE»: guarda su perfil una sola vez por sesión, archivo y tipo."""
    tipo = st.session_state.get("tipo_revision") or "Inicial"
    marca = (auto.get("huella"), tipo)
    if not auto.get("perfil") or not registro_configurado() or st.session_state.get("_perfil_guardado") == marca:
        return
    st.session_state["_perfil_guardado"] = marca          # aunque falle, no se reintenta en cada clic
    try:
        guardar_perfil(auto, nombre_archivo, tipo)
    except Exception as e:
        st.sidebar.caption(f"No se pudo guardar el perfil de llenado para supervisión: {e}")

@st.cache_data(ttl=60, show_spinner="Leyendo los perfiles de llenado…")
def leer_completitud():
    valores = llamar_registro("leer", columnas=COLUMNAS_COMPLETITUD, pestana=PESTANA_COMPLETITUD).get("filas", [])
    filas = [[str(x) for x in f][:len(COLUMNAS_COMPLETITUD)] for f in valores[1:]]
    return pd.DataFrame([f + [""] * (len(COLUMNAS_COMPLETITUD) - len(f)) for f in filas],
                        columns=COLUMNAS_COMPLETITUD)

def perfiles_del_registro(df, tipo="Inicial", cual="primera"):
    """{código: datos de la PRIMERA (cual="primera") o la ÚLTIMA (cual="ultima") carga de ese CE y tipo} a partir de
    la pestaña «completitud». El análisis inicial usa la primera, para que sea siempre la entrega original aunque
    después alguien vuelva a cargar como «Inicial» un archivo ya corregido; el de la visita en campo usa la última
    «Corregida» (la versión final después de la visita)."""
    df = df[(df["tipo_revision"] == tipo) & (df["codigo_ce"] != "")]
    if df.empty:
        return {}
    perfiles = {}
    for cod, grupo in df.sort_values("fecha", kind="stable").groupby("codigo_ce"):
        primera = grupo.iloc[0 if cual == "primera" else -1]   # misma fecha y archivo = las 6 filas de esa carga
        grupo = grupo[(grupo["fecha"] == primera["fecha"]) & (grupo["huella"] == primera["huella"])]
        perfil = {}
        for _, fila in grupo.iterrows():
            try:
                perfil[fila["seccion"]] = json.loads(fila["datos"])
            except ValueError:
                pass
        f = grupo.iloc[0]
        perfiles[cod] = {"nombre": f["nombre_ce"], "perfil": perfil, "origen": "Página web (Revisión del CE)",
                         "fecha": f["fecha"], "registrado_por": f["registrado_por"], "archivo": f["archivo"]}
    return perfiles

def perfiles_guardados(df, tipo="Corregida"):
    """{código: perfil de la versión GUARDADA de ese CE y tipo}: la que estaba cargada cuando el usuario pulsó
    «💾 Registrar revisión …» (si se registró varias veces, la del registro más reciente). Las cargas que nadie
    registró no cuentan. El perfil se guarda en «completitud» al cargar el archivo y el registro se hace después en
    la misma sesión, así que se toma la última carga de ese CE hecha hasta la hora exacta del registro (registro_id
    termina en AAAAMMDDhhmmss), de preferencia del mismo usuario que registró."""
    try:
        reg = leer_registro()
    except Exception:
        return {}
    reg = reg[reg["tipo_revision"] == tipo] if len(reg) else reg
    df = df[(df["tipo_revision"] == tipo) & (df["codigo_ce"] != "")]
    if reg.empty or df.empty:
        return {}
    df = df.sort_values("fecha", kind="stable")
    perfiles = {}
    for cod, rid in reg.groupby("codigo_ce")["registro_id"].max().items():
        r = reg[reg["registro_id"] == rid].iloc[0]
        m = re.search(r"(\d{14})$", str(rid))
        cargas = df[df["codigo_ce"] == cod]
        if m:
            hora = dt.datetime.strptime(m.group(1), "%Y%m%d%H%M%S").strftime("%Y-%m-%d %H:%M:%S")
            cargas = cargas[cargas["fecha"] <= hora]
        mismas = cargas[cargas["registrado_por"] == r["registrado_por"]]
        cargas = mismas if len(mismas) else cargas
        if cargas.empty:
            continue
        ultima = cargas.iloc[-1]                     # misma fecha y archivo = las 6 filas de esa carga
        grupo = cargas[(cargas["fecha"] == ultima["fecha"]) & (cargas["huella"] == ultima["huella"])]
        perfil = {}
        for _, fila in grupo.iterrows():
            try:
                perfil[fila["seccion"]] = json.loads(fila["datos"])
            except ValueError:
                pass
        perfiles[cod] = {"nombre": ultima["nombre_ce"], "perfil": perfil,
                         "origen": f"Página web (revisión {tipo.lower()} registrada)", "fecha": r["fecha"],
                         "registrado_por": r["registrado_por"], "archivo": ultima["archivo"]}
    return perfiles

# Grupos de capacitación (líderes de calidad por CE) ----------------------------------------------
# Fuente: la página «Formacion_Directores_7_11_Dic… .html». Cada CE pertenece a un grupo de capacitación (p. ej.
# AC-01) con sus integrantes (facilitadores y apoyos: tríos o cuartetos); todos cuentan como líderes del CE.
def grupos_de_html(texto):
    """Lista de CE de la página «Formación de Directores» (objeto JSON «const D = {sedes, groups, ces, …}»).
    Solo se toma lo que usa el análisis: código, nombre, grupo, integrantes, departamento y distrito."""
    m = re.search(r"const\s+D\s*=\s*", texto)
    if not m:
        raise ValueError("no se encontraron los datos de los grupos de capacitación en el archivo HTML.")
    datos, _ = json.JSONDecoder().raw_decode(texto[m.end():])
    integrantes = {g["id"]: [p.get("n", "").strip() for p in g.get("lead", []) if p.get("n", "").strip()]
                   for g in datos.get("groups", [])}
    return [{"codigo": str(c.get("c", "")).strip(), "centro": c.get("n", ""), "grupo": c.get("g", ""),
             "lideres": integrantes.get(c.get("g", ""), []), "departamento": c.get("dep", ""),
             "distrito": c.get("dist", "")} for c in datos.get("ces", [])]

def visitas_de_html(texto):
    """Lista de CE de la página «Programación de Visitas» (JSON dentro de <script id="data">): cada visita trae el
    código y nombre del CE, la pareja (p. ej. P01) y sus integrantes («who», separados por «/»). Solo se toma lo que
    usa el análisis; NO teléfonos, direcciones ni directores."""
    m = re.search(r'<script id="data" type="application/json">(.*?)</script>', texto, re.S)
    if not m:
        raise ValueError("no se encontraron los datos de las visitas en el archivo HTML.")
    datos = json.loads(m.group(1))
    return [{"codigo": str(v.get("c", "")).strip(), "centro": v.get("n", ""), "grupo": v.get("p", ""),
             "lideres": [x.strip() for x in str(v.get("who", "")).split("/") if x.strip()],
             "departamento": v.get("dep", ""), "distrito": v.get("dis", ""), "dia": v.get("d")}
            for v in datos.get("v", [])]

@st.cache_data(show_spinner=False, ttl=3600, max_entries=4)
def leer_programacion(contenido):
    """Acepta la página HTML de Formación de Directores o de Programación de Visitas, o su archivo cifrado con
    cifrar_programacion.py (JSON)."""
    datos = descifrar(contenido) if es_cifrado(contenido) else contenido
    texto = datos.decode("utf-8", errors="replace")
    if texto.lstrip().startswith("["):
        return json.loads(texto)
    if re.search(r'<script id="data" type="application/json">', texto):
        return visitas_de_html(texto)
    return grupos_de_html(texto)

def obtener_programacion(etapa="inicial"):
    """(lista de CE con sus líderes, origen) desde el archivo subido en la pestaña, el cifrado junto a la app o el HTML
    local: grupos de capacitación (etapa inicial) o parejas de visita (visita en campo)."""
    conf = ETAPAS[etapa]
    subido = st.session_state.get(f"_programacion_subida_{etapa}")
    if subido:
        return leer_programacion(subido[0]), subido[1]
    candidatos = [conf["archivo"]] + sorted(
        os.path.join(CARPETA, n) for n in os.listdir(CARPETA)
        if n.lower().endswith(".html") and conf["html"] in quitar_acentos(n))
    error = None
    for ruta in candidatos:
        if os.path.exists(ruta):
            try:
                with open(ruta, "rb") as f:
                    return leer_programacion(f.read()), os.path.basename(ruta)
            except Exception as e:              # p. ej., falta la clave: se prueba el siguiente archivo
                error = e
    if error:
        raise error
    return [], ""

# Archivos subidos en la pestaña (uno o varios .xlsx, o un .zip) ----------------------------------
def archivos_de_zip(contenido):
    """[(nombre, bytes)] de los .xlsx del zip. Si hay archivos «Instrumento…»/«…autoevaluación…», solo esos."""
    import zipfile
    with zipfile.ZipFile(io.BytesIO(contenido)) as z:
        nombres = [n for n in z.namelist() if n.lower().endswith((".xlsx", ".xlsm"))
                   and not os.path.basename(n).startswith("~$")]
        clave = [n for n in nombres if re.search(r"instrumento|autoevaluaci", quitar_acentos(os.path.basename(n)))]
        return [(n, z.read(n)) for n in (clave or nombres)]

def perfiles_subidos(archivos):
    """{código: datos del perfil} de los archivos subidos en la pestaña; y la lista de los que no se pudieron leer."""
    perfiles, errores, lista = {}, [], []
    for a in archivos:
        contenido = a.getvalue()
        lista += archivos_de_zip(contenido) if a.name.lower().endswith(".zip") else [(a.name, contenido)]
    barra = st.progress(0.0, text="Leyendo los archivos de autoevaluación…") if len(lista) > 3 else None
    for i, (nombre, contenido) in enumerate(lista, start=1):
        try:
            cod, nom, perfil = perfil_de_archivo(contenido)
            if not cod:                              # sin código en D5: se toma del nombre del archivo o carpeta
                en_nombre = re.findall(r"(?<!\d)(\d{5})(?!\d)", nombre)
                cod = en_nombre[-1] if en_nombre else ""
            if not cod:
                raise ValueError("no tiene el código de infraestructura (D5 de «A-B Datos») ni en el nombre")
            perfiles[cod] = {"nombre": nom, "perfil": perfil, "origen": "Subido en esta pestaña", "fecha": "",
                             "registrado_por": "", "archivo": os.path.basename(nombre)}
        except Exception as e:
            errores.append(f"{os.path.basename(nombre)}: {e}")
        if barra:
            barra.progress(i / len(lista), text=f"Leyendo los archivos de autoevaluación… {i} de {len(lista)}")
    if barra:
        barra.empty()
    return perfiles, errores

# Puntajes de llenado e índice de efectividad -----------------------------------------------------
def es_na(v):
    return quitar_acentos(v).strip() in ("n/a", "na", "no aplica")

def puntajes_perfil(p):
    """{componente: fracción 0–1 de campos requeridos llenos, o None si no aplica}. Reglas:
    A: los 16 campos menos Subdirector(a) (puede no existir); el índice del año anterior solo si NO es la primera
       autoevaluación. B: nombre, cargo y categorías de cada integrante anotado (sin integrantes = 0).
    Métricas: cada subcategoría con estado elegido y, si es «Con dato», con todos sus valores de entrada.
    C Matriz: evidencia y prioridad de cada subcategoría valorada (sin N/A). F.1: causa y acciones de cada brecha
    (si el CE no tiene brechas, no aplica). F.2: práctica y cómo se sostiene de cada subcategoría en nivel 4 (si
    no tiene ninguna, no aplica)."""
    a = p.get("A") or {}
    primera = quitar_acentos(a.get("_primera", "")).strip()
    req_a = [c for c in CAMPOS_A if c != CAMPO_SUBDIRECTOR and (c != CAMPO_INDICE_ANTERIOR or primera == "no")]
    b, m = p.get("B") or [], p.get("M") or {}
    c = [v for v in (p.get("C") or {}).values() if not es_na(v[0])]
    f = list((p.get("F") or {}).values())
    f2 = list((p.get("F2") or {}).values())
    return {"A": sum(a.get(k, 0) for k in req_a) / len(req_a) if a else 0.0,
            "B": sum(sum(x[:3]) for x in b) / (3 * len(b)) if b else 0.0,
            "M": (sum(1 for e, req, llenos in m.values() if e and (e != "Con dato" or llenos >= req)) / len(m)
                  if m else 0.0),
            "C": (sum((v[2] > 0) + (not vacio(v[3])) for v in c) / (2 * len(c))) if c else 0.0,
            "F": (sum((v[3] > 0) + (v[4] > 0) for v in f) / (2 * len(f))) if f else None,
            "F2": (sum((v[1] > 0) + (v[2] > 0) for v in f2) / (2 * len(f2))) if f2 else None}

def nivel_llenado(indice):
    if indice is None or pd.isna(indice):
        return "Sin archivo"
    return ("Completo (90–100)" if indice >= 90 else "Casi completo (70–89)" if indice >= 70
            else "Incompleto (50–69)" if indice >= 50 else "Muy incompleto (<50)")

def tablas_analisis(perfiles, programacion, consistencia):
    """DataFrames del análisis: uno por CE (índice) y uno largo por hoja (A, B, métricas, C, F.1, F.2)."""
    prog = {x["codigo"]: x for x in programacion}
    filas, a_l, b_l, m_l, c_l, f_l, f2_l = [], [], [], [], [], [], []
    for cod in sorted(set(prog) | set(perfiles), key=lambda c: (len(c), c)):
        x, pf = prog.get(cod, {}), perfiles.get(cod)
        fila = {"Código CE": cod, "Centro escolar": x.get("centro") or (pf or {}).get("nombre", ""),
                col_grupo(): x.get("grupo") or x.get("pareja", ""),
                "Líderes de calidad": " / ".join(x.get("lideres", [])),
                "Departamento": x.get("departamento", ""), "Distrito": x.get("distrito", ""),
                "Origen del archivo": pf["origen"] if pf else "Sin archivo",
                "Fecha": pf["fecha"] if pf else "", "Registrado por": pf["registrado_por"] if pf else "",
                "Archivo": pf["archivo"] if pf else ""}
        if pf:
            p = pf["perfil"]
            pts = puntajes_perfil(p)
            validos = [v for v in pts.values() if v is not None]
            fila.update({COMPONENTES[k]: (round(100 * v, 1) if v is not None else None) for k, v in pts.items()})
            fila["Índice de efectividad"] = round(100 * sum(validos) / len(validos), 1)
            c_vals = list((p.get("C") or {}).values())
            f_vals = list((p.get("F") or {}).values())
            f2_vals = list((p.get("F2") or {}).values())
            fila.update({"Integrantes del equipo": len(p.get("B") or []),
                         "Evidencias escritas (C)": sum(v[2] > 0 for v in c_vals),
                         "Palabras promedio por evidencia escrita": (round(sum(v[2] for v in c_vals) /
                                                                     max(1, sum(v[2] > 0 for v in c_vals)), 1)),
                         "Brechas en F.1": len(f_vals),
                         "Causas escritas (F.1)": sum(v[3] > 0 for v in f_vals),
                         "Acciones escritas (F.1)": sum(v[4] > 0 for v in f_vals),
                         "Buenas prácticas en F.2": len(f2_vals),
                         "Prácticas escritas (F.2)": sum(v[1] > 0 for v in f2_vals),
                         "«Cómo se sostiene» escrito (F.2)": sum(v[2] > 0 for v in f2_vals)})
            base = {"Código CE": cod, "Centro escolar": fila["Centro escolar"]}
            a = p.get("A") or {}
            for campo in CAMPOS_A:
                a_l.append({**base, "Campo": campo, "Lleno": a.get(campo, 0)})
            for i, (n, cg, e, cargo) in enumerate(p.get("B") or [], start=1):
                b_l.append({**base, "Integrante": i, "Nombre": n, "Cargo": cg, "Categorías a cargo": e,
                            "Cargo escrito": cargo, "Fila completa": int(n + cg + e == 3)})
            for sc, (estado, req, llenos) in (p.get("M") or {}).items():
                m_l.append({**base, "Subcategoría": sc, "Estado del dato": estado or "Sin elegir",
                            "Valores de entrada": req, "Valores llenos": llenos,
                            "Completa": int(bool(estado) and (estado != "Con dato" or llenos >= req))})
            for sc, (nivel, res, pal, prio) in (p.get("C") or {}).items():
                c_l.append({**base, "Subcategoría": sc,
                            "Nivel": "N/A" if es_na(nivel) else (str(int(nivel)) if es_numero(nivel) else "Sin nivel"),
                            "Resultado": res if es_numero(res) else None, "Palabras de la evidencia": pal,
                            "Prioridad en el plan": prio if prio in ("Sí", "No") else ("Vacía" if not prio else prio)})
            for sc, (nivel, res, prio, p_causa, p_acc) in (p.get("F") or {}).items():
                f_l.append({**base, "Subcategoría": sc, "Nivel": str(int(nivel)) if es_numero(nivel) else str(nivel),
                            "Resultado": res if es_numero(res) else None, "Prioridad": prio or "Vacía",
                            "Palabras de la causa": p_causa, "Palabras de las acciones": p_acc})
            for sc, (nivel, p_prac, p_sost) in (p.get("F2") or {}).items():
                f2_l.append({**base, "Subcategoría": sc, "Nivel": str(int(nivel)) if es_numero(nivel) else str(nivel),
                             "Palabras de la práctica": p_prac, "Palabras de «cómo se sostiene»": p_sost})
        else:
            fila["Índice de efectividad"] = None
        fila["Nivel de llenado"] = nivel_llenado(fila["Índice de efectividad"])
        fila[col_consistencia()] = consistencia.get(cod)
        filas.append(fila)
    columnas = (["Código CE", "Centro escolar", col_grupo(), "Líderes de calidad", "Departamento",
                 "Distrito", "Origen del archivo", "Fecha", "Registrado por", "Archivo"] + list(COMPONENTES.values())
                + ["Índice de efectividad", "Nivel de llenado", col_consistencia(),
                   "Integrantes del equipo", "Evidencias escritas (C)", "Palabras promedio por evidencia escrita",
                   "Brechas en F.1", "Causas escritas (F.1)", "Acciones escritas (F.1)", "Buenas prácticas en F.2",
                   "Prácticas escritas (F.2)", "«Cómo se sostiene» escrito (F.2)"])
    ce = pd.DataFrame(filas).reindex(columns=columnas)
    for col in columnas[10:]:                    # columnas numéricas (vacías = NaN), aunque ningún CE tenga archivo
        if col != "Nivel de llenado":
            ce[col] = pd.to_numeric(ce[col], errors="coerce")
    largas = [pd.DataFrame(x) for x in (a_l, b_l, m_l, c_l, f_l, f2_l)]
    return (ce, *largas)

def consistencia_inicial(tipo="Inicial", cual="primera"):
    """({código: % de indicadores correctos}, {indicador: % de CE correctos}, detalle por CE e indicador) de la
    PRIMERA revisión inicial registrada de cada CE (igual que los perfiles de llenado: la entrega original). Con
    tipo="Corregida" y cual="ultima" (visita en campo): la revisión corregida más reciente de cada CE."""
    try:
        reg = leer_registro()
    except Exception:
        return {}, pd.DataFrame(), pd.DataFrame()
    ini = reg[reg["tipo_revision"] == tipo] if len(reg) else reg
    if ini.empty:
        return {}, pd.DataFrame(), pd.DataFrame()
    primeros = ini.groupby("codigo_ce")["registro_id"].agg("min" if cual == "primera" else "max")   # termina en fecha y hora
    ini = ini[ini["registro_id"].isin(primeros.values)]
    ok = ini["estado"].isin(["Correcto", ESTADO_VALIDADO])         # validado por supervisión = dato aceptado
    por_ce = (ini.assign(ok=ok).groupby("codigo_ce")["ok"].mean() * 100).round(1)
    por_ind = (ini.assign(ok=ok).groupby("indicador")
               .agg(CE=("codigo_ce", "nunique"), pct=("ok", "mean")).reset_index())
    por_ind["% de CE con datos consistentes"] = (por_ind.pop("pct") * 100).round(1)
    detalle = pd.DataFrame({"Código CE": ini["codigo_ce"].astype(str), "Centro escolar": ini["nombre_ce"],
                            "Subcategoría": ini["indicador"],
                            "Consistencia": ini["estado"].where(ini["estado"].isin(["Correcto", ESTADO_VALIDADO]),
                                                                "Inconsistente")})
    return (por_ce.to_dict(), por_ind.rename(columns={"indicador": "Subcategoría", "CE": "CE revisados"}),
            detalle.drop_duplicates(["Código CE", "Subcategoría"]))

def resumen_lideres(ce):
    """Una fila por líder de calidad con los CE que apoyó y el índice de efectividad de esos CE."""
    filas = []
    for _, x in ce.iterrows():
        for lider in [l.strip() for l in str(x["Líderes de calidad"] or "").split("/") if l.strip()]:
            filas.append({"Líder de calidad": lider, col_grupo(): x[col_grupo()], "Código CE": x["Código CE"],
                          "Índice": x["Índice de efectividad"],
                          **{k: x[k] for k in COMPONENTES.values()}})
    if not filas:
        return pd.DataFrame(), pd.DataFrame()
    t = pd.DataFrame(filas)
    def agregar(g):
        con = g["Índice"].dropna()
        return pd.Series({col_grupo(): " / ".join(sorted(set(g[col_grupo()]))), "CE asignados": len(g),
                          "CE con archivo": len(con), "% de CE con archivo": round(100 * len(con) / len(g), 1),
                          "Índice promedio (CE con archivo)": round(con.mean(), 1) if len(con) else None,
                          "Índice promedio (asignados; sin archivo = 0)": round(g["Índice"].fillna(0).mean(), 1),
                          "Índice mínimo": round(con.min(), 1) if len(con) else None,
                          "Índice máximo": round(con.max(), 1) if len(con) else None,
                          "CE completos (≥ 90)": int((con >= 90).sum()),
                          **{f"{k} (promedio)": round(g[k].dropna().mean(), 1) if g[k].notna().any() else None
                             for k in COMPONENTES.values()}})
    lideres = pd.DataFrame([{"Líder de calidad": n, **agregar(g)} for n, g in t.groupby("Líder de calidad")])
    for col in lideres.columns[2:]:
        lideres[col] = pd.to_numeric(lideres[col], errors="coerce")
    lideres = lideres.sort_values(["Índice promedio (asignados; sin archivo = 0)", "Líder de calidad"],
                                  ascending=[False, True])
    return lideres, t

def promedio_escritas(df, col):
    """Palabras promedio de las celdas con texto de una columna (None si ninguna tiene texto)."""
    if not len(df) or not (df[col] > 0).any():
        return None
    return round(df.loc[df[col] > 0, col].mean(), 1)

def resumen_subcategorias(m_l, c_l, f_l, f2_l, por_ind_consistencia):
    """Una fila por subcategoría con lo principal de Datos de métricas, C Matriz y F Análisis (F.1 y F.2)."""
    subs = sorted(set(c_l.get("Subcategoría", [])) | set(m_l.get("Subcategoría", [])), key=orden_indicador)
    filas = []
    for sc in subs:
        m = m_l[m_l["Subcategoría"] == sc] if len(m_l) else m_l
        c = c_l[c_l["Subcategoría"] == sc] if len(c_l) else c_l
        f = f_l[f_l["Subcategoría"] == sc] if len(f_l) else f_l
        f2 = f2_l[f2_l["Subcategoría"] == sc] if len(f2_l) else f2_l
        cv = c[c["Nivel"] != "N/A"] if len(c) else c
        pal = c["Palabras de la evidencia"] if len(c) else pd.Series(dtype=float)
        filas.append({"Subcategoría": sc,
                      "Métricas: % con estado «Con dato»": round(100 * (m["Estado del dato"] == "Con dato").mean(), 1) if len(m) else None,
                      "Métricas: % completas": round(100 * m["Completa"].mean(), 1) if len(m) else None,
                      "C: nivel promedio (sin N/A)": round(pd.to_numeric(cv["Nivel"], errors="coerce").mean(), 2) if len(cv) else None,
                      "C: % en nivel 1–2": round(100 * cv["Nivel"].isin(["1", "2"]).mean(), 1) if len(cv) else None,
                      "C: resultado promedio": round(c["Resultado"].dropna().mean(), 3) if len(c) and c["Resultado"].notna().any() else None,
                      "C: % evidencia vacía": round(100 * (pal == 0).mean(), 1) if len(pal) else None,
                      "C: palabras promedio (evidencias escritas)": round(pal[pal > 0].mean(), 1) if (pal > 0).any() else 0,
                      "C: palabras mediana (escritas)": float(pal[pal > 0].median()) if (pal > 0).any() else 0,
                      "C: palabras máximo": int(pal.max()) if len(pal) else 0,
                      "C: % prioridad vacía": round(100 * (cv["Prioridad en el plan"] == "Vacía").mean(), 1) if len(cv) else None,
                      "C: % prioridad «Sí»": round(100 * (cv["Prioridad en el plan"] == "Sí").mean(), 1) if len(cv) else None,
                      "F.1: CE con esta brecha": len(f),
                      "F.1: % causa vacía": round(100 * (f["Palabras de la causa"] == 0).mean(), 1) if len(f) else None,
                      "F.1: palabras promedio causa (escritas)": round(f.loc[f["Palabras de la causa"] > 0, "Palabras de la causa"].mean(), 1) if len(f) and (f["Palabras de la causa"] > 0).any() else None,
                      "F.1: % acciones vacías": round(100 * (f["Palabras de las acciones"] == 0).mean(), 1) if len(f) else None,
                      "F.1: palabras promedio acciones (escritas)": round(f.loc[f["Palabras de las acciones"] > 0, "Palabras de las acciones"].mean(), 1) if len(f) and (f["Palabras de las acciones"] > 0).any() else None,
                      "F.2: CE con esta buena práctica": len(f2),
                      "F.2: % práctica vacía": round(100 * (f2["Palabras de la práctica"] == 0).mean(), 1) if len(f2) else None,
                      "F.2: palabras promedio práctica (escritas)": promedio_escritas(f2, "Palabras de la práctica"),
                      "F.2: % «cómo se sostiene» vacío": round(100 * (f2["Palabras de «cómo se sostiene»"] == 0).mean(), 1) if len(f2) else None,
                      "F.2: palabras promedio «cómo se sostiene» (escritas)": promedio_escritas(f2, "Palabras de «cómo se sostiene»")})
    t = pd.DataFrame(filas)
    if len(por_ind_consistencia) and len(t):
        t = t.merge(por_ind_consistencia[["Subcategoría", "% de CE con datos consistentes"]], on="Subcategoría",
                    how="left").rename(columns={"% de CE con datos consistentes":
                                                f"Métricas: % de CE consistentes ({ETAPAS[etapa_actual()]['revision']})"})
    return t

def colorear_resultados(ws):
    """Excel de los mapas de calor: pinta cada celda con un resultado del antes y después («Resuelta», «Persiste», …)
    con el color que tiene en el mapa."""
    from openpyxl.styles import Font, PatternFill
    oscuros = {"Resuelta", "Persiste", "Nueva inconsistencia", ESTADO_VALIDADO}
    for fila in ws.iter_rows(min_row=2):
        for celda in fila:
            color = COLORES_MAPA.get(celda.value) if isinstance(celda.value, str) else None
            if color:
                celda.fill = PatternFill("solid", fgColor=color.lstrip("#"))
                celda.font = Font(bold=celda.value in oscuros, color="FFFFFF" if celda.value in oscuros else "1E2A38")

def es_validado(valor):
    """True si la celda indica «Validado por supervisión» (estado, resultado o símbolo de la matriz)."""
    return isinstance(valor, str) and ESTADO_VALIDADO.lower() in valor.lower() and len(valor) < 60

def colorear_validado(ws):
    """Excel: pinta en morado las celdas que dicen «Validado por supervisión»."""
    from openpyxl.styles import Font, PatternFill
    for fila in ws.iter_rows(min_row=2):
        for celda in fila:
            if es_validado(celda.value):
                celda.fill = PatternFill("solid", fgColor=COLOR_VALIDADO.lstrip("#"))
                celda.font = Font(bold=True, color="FFFFFF")

def estilo_validado(df):
    """Tabla en pantalla: las celdas «Validado por supervisión» en morado (solo si hay alguna)."""
    if df is None or df.empty or not df.astype(str).map(es_validado).any().any():
        return df
    return df.style.map(lambda v: f"background-color:{COLOR_VALIDADO}; color:white; font-weight:bold"
                        if es_validado(v) else "")

def excel_analisis(hojas, resultados=False):
    """Libro Excel con una hoja por tabla del análisis (encabezados en azul, anchos legibles). Con resultados=True,
    las celdas con un resultado del antes y después se pintan con el color del mapa de calor (colorear_resultados)."""
    from openpyxl.styles import Font, PatternFill, Alignment
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            if df is not None and len(df):
                df.to_excel(w, sheet_name=nombre[:31], index=False)
        if not w.book.worksheets:
            pd.DataFrame({"Sin datos": []}).to_excel(w, sheet_name="Sin datos", index=False)
        for ws in w.book.worksheets:
            for c in ws[1]:
                c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E79")
                c.alignment = Alignment(wrap_text=True, vertical="top")
            for col in ws.columns:
                largo = max((len(str(c.value)) for c in list(col)[:200] if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(45, max(9, largo + 2))
            ws.freeze_panes = "C2"
            colorear_situacion(ws)                             # tablas de Supervisión con «Situación del CE»
            if resultados:
                colorear_resultados(ws)
            colorear_validado(ws)                              # «validado por supervisión» en morado
    return buf.getvalue()

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def tabla_xlsx(df, nombre, clave, donde=st, **opciones):
    """Tabla con un botón para descargarla en Excel (.xlsx). El botón de descarga CSV de la barra de la tabla se
    oculta con CSS (contenedores «xlsx_…», ver B.1) para que la única descarga sea en Excel."""
    with donde.container(key=f"xlsx_{clave}"):
        st.dataframe(estilo_validado(df), hide_index=True, use_container_width=True, **opciones)
        st.download_button("Descargar tabla en Excel (.xlsx)", excel_analisis({nombre: df}),
                           f"{nombre}_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx", MIME_XLSX,
                           icon=":material/download:", key=f"dl_{clave}", on_click="ignore")

def cuadros_ce_por_categoria(c_l, ce, columna, categorias, orden_sub, clave, extra=(), etiqueta=None, ayuda=None):
    """Cuadros bajo un gráfico de la C Matriz: (1) cuántos CE hay en cada categoría (nivel o prioridad) por
    subcategoría y (2) qué CE son, con su grupo de capacitación y sus líderes de calidad. Los filtros cambian ambos."""
    if ayuda:
        explicacion(ayuda)
    info = ce[["Código CE", col_grupo(), "Líderes de calidad"]].drop_duplicates("Código CE")
    t = c_l.merge(info, on="Código CE", how="left")
    t = t[["Subcategoría", columna, *extra, "Código CE", "Centro escolar", col_grupo(), "Líderes de calidad"]]
    t[[col_grupo(), "Líderes de calidad"]] = t[[col_grupo(), "Líderes de calidad"]].fillna("")
    presentes = [c for c in categorias if c in set(t[columna])] + sorted(set(t[columna]) - set(categorias))
    lideres = sorted({l.strip() for v in t["Líderes de calidad"] for l in v.split("/") if l.strip()})
    f = st.columns(4)
    sub = f[0].multiselect("Subcategoría", [s for s in orden_sub if s in set(t["Subcategoría"])],
                           placeholder="Todas", key=f"{clave}_sub")
    cat = f[1].multiselect(columna, presentes, placeholder="Todos", key=f"{clave}_cat")
    gru = f[2].multiselect(col_grupo(), sorted(g for g in set(t[col_grupo()]) if g), placeholder="Todos",
                           key=f"{clave}_grupo")
    lid = f[3].multiselect("Líder de calidad", lideres, placeholder="Todos", key=f"{clave}_lider")
    if sub:
        t = t[t["Subcategoría"].isin(sub)]
    if cat:
        t = t[t[columna].isin(cat)]
    if gru:
        t = t[t[col_grupo()].isin(gru)]
    if lid:
        t = t[t["Líderes de calidad"].apply(lambda v: any(l in v for l in lid))]
    if t.empty:
        st.caption("Ningún CE cumple los filtros elegidos.")
        return
    orden_c = {c: i for i, c in enumerate(presentes)}
    t = t.assign(_s=t["Subcategoría"].map(orden_indicador), _c=t[columna].map(orden_c),
                 _l=t["Código CE"].str.len()).sort_values(["_s", "_c", "_l", "Código CE"]).drop(columns=["_s", "_c", "_l"])
    conteo = (t.pivot_table(index="Subcategoría", columns=columna, values="Código CE", aggfunc="count", fill_value=0)
              .reindex(columns=cat or list(categorias) + presentes[len([c for c in presentes if c in categorias]):],
                       fill_value=0))
    conteo = conteo.reindex(sorted(conteo.index, key=orden_indicador))
    conteo.columns = [f"{columna} {c}" if columna == "Nivel" else str(c) for c in conteo.columns]
    conteo = conteo.assign(**{"Total de CE": conteo.sum(axis=1)}).reset_index()
    conteo.columns.name = None
    etiqueta = etiqueta or columna.lower()
    st.markdown(f"**Cuántos CE hay en cada {etiqueta}, por subcategoría**")
    tabla_xlsx(conteo, f"Conteo {columna}", f"{clave}_conteo")
    st.markdown(f"**Centros Escolares por subcategoría y {etiqueta}** · {len(t)} filas · "
                f"{t['Código CE'].nunique()} CE")
    tabla_xlsx(t, f"CE por {columna}", f"{clave}_detalle", height=420)

def barra_porcentaje(alt, df, x, y, titulo_x, orden=None, color="#2E75B6", alto_fila=24, tooltip=None):
    """Barras horizontales 0–100 % con la etiqueta del valor."""
    base = alt.Chart(df).encode(
        y=alt.Y(f"{y}:N", sort=orden or "-x", title=None, axis=alt.Axis(labelLimit=280)),
        x=alt.X(f"{x}:Q", title=titulo_x, scale=alt.Scale(domain=[0, 100])),
        tooltip=tooltip or [y, alt.Tooltip(f"{x}:Q", format=".1f")])
    graf = base.mark_bar(color=color) + base.mark_text(align="left", dx=3, fontSize=11).encode(
        text=alt.Text(f"{x}:Q", format=".0f"))
    return graf.properties(height=alto_fila * max(1, df[y].nunique()),
                           autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def barras_apiladas(alt, df, y, color, colores, orden_y, titulo, alto_fila=22):
    """Barras 100 % apiladas por subcategoría (p. ej., niveles o estados), con conteo en el tooltip."""
    d = df.groupby([y, color]).size().reset_index(name="CE")
    d["orden"] = d[color].map({k: i for i, k in enumerate(colores)}).fillna(len(colores))
    return alt.Chart(d).mark_bar().encode(
        y=alt.Y(f"{y}:N", sort=orden_y, title=None),
        x=alt.X("CE:Q", stack="normalize", title=titulo, axis=alt.Axis(format="%")),
        color=alt.Color(f"{color}:N", title=None, legend=alt.Legend(orient="bottom"),
                        scale=alt.Scale(domain=list(colores), range=list(colores.values()))),
        order=alt.Order("orden:Q"), tooltip=[y, color, "CE"]
    ).properties(height=alto_fila * max(1, d[y].nunique()),
                 autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

COLORES_EVIDENCIA = {"Vacía": "#B42318", "Escrita": "#2E75B6"}
TRAMOS_RESULTADO = ("0–20 %", "20–40 %", "40–60 %", "60–80 %", "80–100 %", "Sin resultado")

def tramo_resultado(v):
    """Resultado de la métrica (fracción 0–1) -> tramo de 20 puntos («0–20 %» … «80–100 %») o «Sin resultado»."""
    if v is None or pd.isna(v):
        return "Sin resultado"
    return TRAMOS_RESULTADO[min(4, max(0, int(v * 100 // 20)))]

def grafico_evidencia(alt, c_ev, orden_y, alto_fila=34):
    """Dos barras por subcategoría: % de CE con la evidencia vacía (rojo) y con evidencia escrita (azul); la
    etiqueta muestra el % y, entre paréntesis, cuántos CE son."""
    d = c_ev.groupby(["Subcategoría", "Evidencia"]).size().reset_index(name="CE")
    tot = c_ev.groupby("Subcategoría").size()
    d = (d.set_index(["Subcategoría", "Evidencia"])
         .reindex(pd.MultiIndex.from_product([tot.index, list(COLORES_EVIDENCIA)], names=["Subcategoría", "Evidencia"]),
                  fill_value=0).reset_index())
    d["Total de CE"] = d["Subcategoría"].map(tot)
    d["% de CE"] = (100 * d["CE"] / d["Total de CE"]).round(1)
    d["Etiqueta"] = d["% de CE"].map("{:.0f} %".format) + " (" + d["CE"].astype(str) + ")"
    orden_e = list(COLORES_EVIDENCIA)
    base = alt.Chart(d).encode(
        y=alt.Y("Subcategoría:N", sort=orden_y, title=None, axis=alt.Axis(labelLimit=280)),
        yOffset=alt.YOffset("Evidencia:N", sort=orden_e),
        x=alt.X("% de CE:Q", title="% de CE", scale=alt.Scale(domain=[0, 115]),
                axis=alt.Axis(values=list(range(0, 101, 20)))),
        tooltip=["Subcategoría", "Evidencia", "CE", "Total de CE", alt.Tooltip("% de CE:Q", format=".1f")])
    barras = base.mark_bar().encode(color=alt.Color(
        "Evidencia:N", title=None, legend=alt.Legend(orient="bottom"),
        scale=alt.Scale(domain=orden_e, range=list(COLORES_EVIDENCIA.values()))))
    textos = base.mark_text(align="left", dx=3, fontSize=10).encode(text="Etiqueta:N")
    return (barras + textos).properties(height=alto_fila * max(1, d["Subcategoría"].nunique()),
                                        autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

SITUACIONES_F2 = ("Ambas escritas", "Solo la práctica escrita", "Solo «cómo se sostiene» escrito", "Ambas vacías")

def situacion_textos(p_practica, p_sostiene):
    """Situación de los dos textos de una buena práctica de F.2 según sus palabras (0 = celda vacía)."""
    return SITUACIONES_F2[0 if p_practica > 0 and p_sostiene > 0 else 1 if p_practica > 0
                          else 2 if p_sostiene > 0 else 3]

def grafico_niveles_34(alt, n34, orden_y, alto_fila=34):
    """Dos barras por subcategoría: CE en nivel 3 (verde claro) y en nivel 4 (verde oscuro, pasan a F.2), con el
    número de CE y el % que representan de los CE valorados en esa subcategoría."""
    d = n34.groupby(["Subcategoría", "Nivel"]).size()
    subs = sorted(n34["Subcategoría"].unique(), key=orden_indicador)
    d = d.reindex(pd.MultiIndex.from_product([subs, ["3", "4"]], names=["Subcategoría", "Nivel"]),
                  fill_value=0).reset_index(name="CE")
    d["Etiqueta"] = d["CE"].astype(str)
    base = alt.Chart(d).encode(
        y=alt.Y("Subcategoría:N", sort=orden_y, title=None), yOffset=alt.YOffset("Nivel:N", sort=["3", "4"]),
        x=alt.X("CE:Q", title="Centros Escolares", axis=alt.Axis(tickMinStep=1, format="d"),
                scale=alt.Scale(domainMax=max(1, int(d["CE"].max())) * 1.12)),
        tooltip=["Subcategoría", "Nivel", "CE"])
    barras = base.mark_bar().encode(color=alt.Color(
        "Nivel:N", title="Nivel", legend=alt.Legend(orient="bottom"),
        scale=alt.Scale(domain=["3", "4"], range=[COLORES_NIVEL_C["3"], COLORES_NIVEL_C["4"]])))
    textos = base.mark_text(align="left", dx=3, fontSize=10).encode(text="Etiqueta:N")
    return (barras + textos).properties(height=alto_fila * max(1, len(subs)),
                                        autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def caja_palabras(alt, df, y, x, orden_y, titulo, alto_fila=22):
    """Diagrama de caja de las palabras escritas (solo celdas con texto) por subcategoría."""
    d = df[df[x] > 0]
    if d.empty:
        return None
    return alt.Chart(d).mark_boxplot(extent="min-max", color="#2E75B6", size=12).encode(
        y=alt.Y(f"{y}:N", sort=orden_y, title=None), x=alt.X(f"{x}:Q", title=titulo)
    ).properties(height=alto_fila * max(1, d[y].nunique()),
                 autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def grafico_vacias_escritas(alt, largo, orden_col, orden_y, nombre_filas):
    """Cuatro barras por subcategoría: % de celdas vacías (rojo / naranja) y con texto escrito (azul oscuro / azul
    claro) de cada columna; la etiqueta muestra el % y, entre paréntesis, cuántos CE son."""
    d = largo.assign(Situación=largo["Palabras"].gt(0).map({True: "escrita", False: "vacía"}))
    d = d.groupby(["Subcategoría", "Columna", "Situación"]).size()
    tot = largo.groupby(["Subcategoría", "Columna"]).size()
    d = d.reindex(pd.MultiIndex.from_product([sorted(tot.index.get_level_values(0).unique()), orden_col,
                                              ["vacía", "escrita"]],
                                             names=["Subcategoría", "Columna", "Situación"]), fill_value=0
                  ).reset_index(name="CE")
    d["Total de CE"] = [int(tot.get((s, c), 0)) for s, c in zip(d["Subcategoría"], d["Columna"])]
    d = d[d["Total de CE"] > 0]
    d["% de CE"] = (100 * d["CE"] / d["Total de CE"]).round(1)
    d["Celda"] = d["Columna"] + ": " + d["Situación"]
    d["Etiqueta"] = d["% de CE"].map("{:.0f} %".format) + " (" + d["CE"].astype(str) + ")"
    series = [f"{c}: {s}" for c in orden_col for s in ("vacía", "escrita")]
    colores = ["#B42318", "#2E75B6", "#ED7D31", "#9DC3E6"][:len(series)]
    base = alt.Chart(d).encode(
        y=alt.Y("Subcategoría:N", sort=orden_y, title=None), yOffset=alt.YOffset("Celda:N", sort=series),
        x=alt.X("% de CE:Q", title=f"% de {nombre_filas}", scale=alt.Scale(domain=[0, 118]),
                axis=alt.Axis(values=list(range(0, 101, 20)))),
        tooltip=["Subcategoría", "Columna", "Situación", "CE", "Total de CE", alt.Tooltip("% de CE:Q", format=".1f")])
    barras = base.mark_bar().encode(color=alt.Color(
        "Celda:N", title=None, sort=series, legend=alt.Legend(orient="bottom", columns=2, labelLimit=300),
        scale=alt.Scale(domain=series, range=colores)))
    textos = base.mark_text(align="left", dx=3, fontSize=9).encode(text="Etiqueta:N")
    return (barras + textos).properties(height=56 * max(1, d["Subcategoría"].nunique()),
                                        autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def graficos_textos(alt, df, columnas, orden_y, nombre_filas, g1, g2, ayudas=None, escritas=False):
    """Dos gráficos para columnas de texto por subcategoría: % de celdas vacías (g1) y palabras escritas (g2).
    columnas = {columna de palabras: nombre que se muestra}; nombre_filas = «brechas» o «buenas prácticas».
    Con escritas=True, g1 muestra además las barras azules de las celdas con texto escrito (con % y n.º de CE)."""
    largo = df.melt(id_vars=["Código CE", "Subcategoría"], value_vars=list(columnas), var_name="Columna",
                    value_name="Palabras")
    largo["Columna"] = largo["Columna"].map(columnas)
    orden_col = list(columnas.values())                 # colores y leyenda en el orden de las columnas de la hoja
    nombres = " y ".join(orden_col)
    vac = (largo.assign(v=largo["Palabras"] == 0).groupby(["Subcategoría", "Columna"])["v"].mean() * 100
           ).reset_index(name="% vacías")
    g1.markdown(f"**{nombres}: celdas vacías** (rojo y naranja) **y con texto escrito** (azul) (% de las {nombre_filas})"
                if escritas else f"**{nombres}: celdas vacías** (% de las {nombre_filas})")
    if ayudas:
        explicacion(ayudas[0], g1)
    if escritas:
        g1.altair_chart(grafico_vacias_escritas(alt, largo, orden_col, orden_y, nombre_filas), use_container_width=True)
    else:
        g1.altair_chart(alt.Chart(vac).mark_bar().encode(
            y=alt.Y("Subcategoría:N", sort=orden_y, title=None), yOffset=alt.YOffset("Columna:N", sort=orden_col),
            x=alt.X("% vacías:Q", scale=alt.Scale(domain=[0, 100]), title=f"% de {nombre_filas} con la celda vacía"),
            color=alt.Color("Columna:N", title=None, legend=alt.Legend(orient="bottom", labelLimit=260),
                            scale=alt.Scale(domain=orden_col, range=["#B42318", "#ED7D31"])),
            tooltip=["Subcategoría", "Columna", alt.Tooltip("% vacías:Q", format=".1f")]).properties(
                height=30 * max(1, vac["Subcategoría"].nunique()),
                autosize=alt.AutoSizeParams(type="fit-x", contains="padding")), use_container_width=True)
    g2.markdown(f"**{nombres}: palabras escritas** (solo celdas con texto)")
    if ayudas:
        explicacion(ayudas[1], g2)
    d = largo[largo["Palabras"] > 0]
    if d.empty:
        g2.caption("Ningún CE escribió en estas celdas.")
        return
    g2.altair_chart(alt.Chart(d).mark_boxplot(extent="min-max", size=10).encode(
        y=alt.Y("Subcategoría:N", sort=orden_y, title=None), yOffset=alt.YOffset("Columna:N", sort=orden_col),
        x=alt.X("Palabras:Q", title="Palabras por celda"),
        color=alt.Color("Columna:N", title=None, legend=alt.Legend(orient="bottom", labelLimit=260),
                        scale=alt.Scale(domain=orden_col, range=["#1F4E79", "#9DC3E6"]))).properties(
            height=30 * max(1, d["Subcategoría"].nunique()),
            autosize=alt.AutoSizeParams(type="fit-x", contains="padding")), use_container_width=True)

# Mapa de cuadrantes del índice: un cuadrante por nivel de llenado y una burbuja por CE.
CUADRANTES = [("Completo (90–100)", 0, 1), ("Casi completo (70–89)", 1, 1),       # (nivel, columna, fila desde abajo)
              ("Incompleto (50–69)", 0, 0), ("Muy incompleto (<50)", 1, 0)]
TEXTO_CUADRANTE = {"Completo (90–100)": "#375623", "Casi completo (70–89)": "#548235",
                   "Incompleto (50–69)": "#C55A11", "Muy incompleto (<50)": "#B42318"}
ANCHO_CUADRANTE, ALTO_CUADRANTE = 520, 240          # px aproximados de cada cuadrante (para el tamaño de las burbujas)

def grafico_cuadrantes(alt, gi):
    """Cuadrícula 2 × 2 (Completo, Casi completo, Incompleto, Muy incompleto). En cada cuadrante, las burbujas de sus CE
    se acomodan en filas, de mayor a menor índice; el área de la burbuja crece con el índice y se ajusta al espacio del
    cuadrante (con pocos CE las burbujas son grandes y muestran el índice dentro)."""
    import math
    total, puntos, fondos = len(gi), [], []
    for nivel, cx, cy in CUADRANTES:
        g = gi[gi["Nivel de llenado"] == nivel].sort_values(["Índice de efectividad", "Código CE"],
                                                            ascending=[False, True])
        n = len(g)
        fondos.append({"Nivel": nivel, "x0": cx, "x1": cx + 1, "y0": cy, "y1": cy + 1, "xt": cx + 0.03,
                       "yt": cy + 0.93, "color": TEXTO_CUADRANTE[nivel], "Rótulo": f"{nivel} · {n} CE ({100 * n / total:.0f} %)" if total else nivel})
        if not n:
            continue
        cols = max(1, math.ceil(math.sqrt(n * ANCHO_CUADRANTE / ALTO_CUADRANTE)))
        filas = math.ceil(n / cols)
        celda = min(ANCHO_CUADRANTE * 0.92 / cols, ALTO_CUADRANTE * 0.76 / filas)
        diam_max = min(0.9 * celda, 60)              # px; tope para que una sola burbuja no ocupe el cuadrante
        for i, (_, r) in enumerate(g.iterrows()):
            fila, col = divmod(i, cols)
            diam = diam_max * math.sqrt(0.3 + 0.7 * r["Índice de efectividad"] / 100)
            puntos.append({"Código CE": r["Código CE"], "Centro escolar": r["Centro escolar"] or "",
                           col_grupo(): r[col_grupo()] if isinstance(r[col_grupo()], str) else "",
                           "Líderes de calidad": r["Líderes de calidad"] if isinstance(r["Líderes de calidad"], str) else "",
                           "Índice de efectividad": r["Índice de efectividad"], "Nivel de llenado": nivel, "area": diam ** 2,
                           "Etiqueta": f"{r['Índice de efectividad']:.0f}" if diam >= 24 else "",
                           "x": cx + 0.04 + 0.92 * (col + 0.5) / cols, "y": cy + 0.82 - 0.76 * (fila + 0.5) / filas})
    niveles = [c[0] for c in CUADRANTES]
    escala_x, escala_y = alt.Scale(domain=[0, 2], nice=False), alt.Scale(domain=[0, 2], nice=False)
    fondo = alt.Chart(pd.DataFrame(fondos)).mark_rect(opacity=0.10, stroke="#8497B0", strokeWidth=1).encode(
        x=alt.X("x0:Q", scale=escala_x, axis=None), x2="x1:Q", y=alt.Y("y0:Q", scale=escala_y, axis=None), y2="y1:Q",
        color=alt.Color("Nivel:N", legend=None, scale=alt.Scale(domain=niveles, range=[NIVELES_LLENADO[n] for n in niveles])))
    rotulos = alt.Chart(pd.DataFrame(fondos)).mark_text(align="left", baseline="top", fontSize=13, fontWeight="bold").encode(
        x=alt.X("xt:Q", scale=escala_x), y=alt.Y("yt:Q", scale=escala_y), text="Rótulo:N",
        color=alt.Color("color:N", legend=None, scale=None))
    capas = [fondo, rotulos]
    if puntos:
        d = pd.DataFrame(puntos)
        burbujas = alt.Chart(d).mark_circle(opacity=0.85, stroke="white", strokeWidth=1).encode(
            x=alt.X("x:Q", scale=escala_x), y=alt.Y("y:Q", scale=escala_y),
            size=alt.Size("area:Q", legend=None, scale=None),
            color=alt.Color("Nivel de llenado:N", legend=None,
                            scale=alt.Scale(domain=niveles, range=[NIVELES_LLENADO[n] for n in niveles])),
            tooltip=["Código CE:N", "Centro escolar:N", f"{col_grupo()}:N", "Líderes de calidad:N",
                     alt.Tooltip("Índice de efectividad:Q", format=".1f"), "Nivel de llenado:N"])
        capas.append(burbujas)
        if d["Etiqueta"].ne("").any():               # burbujas grandes: el índice se lee dentro
            capas.append(alt.Chart(d[d["Etiqueta"] != ""]).mark_text(fontSize=11, fontWeight="bold", color="#1E2A38"
                                                                    ).encode(
                x=alt.X("x:Q", scale=escala_x), y=alt.Y("y:Q", scale=escala_y), text="Etiqueta:N",
                tooltip=["Código CE:N", "Centro escolar:N", alt.Tooltip("Índice de efectividad:Q", format=".1f")]))
    return alt.layer(*capas).properties(height=2 * ALTO_CUADRANTE,
                                        autosize=alt.AutoSizeParams(type="fit-x", contains="padding"))

def mostrar_analisis_exhaustivo(etapa="inicial"):
    """Análisis exhaustivo de la etapa inicial (primera carga «Inicial» de cada CE; grupos de capacitación) o de la
    visita en campo (última carga «Corregida»; parejas de visita). Ambos muestran los mismos indicadores."""
    import altair as alt
    alt.data_transformers.disable_max_rows()
    conf = usar_etapa(etapa)
    T = texto_etapa
    if etapa == "inicial":
        st.markdown(f"<div class='paso'><b>{TITULO_ANALISIS}</b>Revisión del nivel de llenado de los archivos de "
                    "autoevaluación (hojas A-B Datos, Datos de métricas, C Matriz y F Análisis) de los Centros Escolares "
                    "de la muestra, el índice de efectividad de cada CE y el desempeño de los grupos de líderes de calidad "
                    "(tríos o cuartetos) que capacitaron a cada CE. El proceso se realizó el miércoles 16 y el jueves 17 de diciembre (semana de "
                    "formación).</div>", unsafe_allow_html=True)
        mostrar_explicacion(EXPLICACION_ANALISIS)
    else:
        st.markdown(f"<div class='paso'><b>{TITULO_CAMPO}</b>Revisión del nivel de llenado de las autoevaluaciones "
                    "<b style='display:inline'>corregidas</b> (hojas A-B Datos, Datos de métricas, C Matriz y F Análisis) "
                    "de los Centros Escolares visitados, el índice de efectividad de cada CE y el desempeño de las parejas "
                    "de líderes de calidad que visitaron a cada CE para acompañar la corrección. Las visitas se realizaron "
                    "del 14 al 17 de diciembre.</div>", unsafe_allow_html=True)
        mostrar_explicacion(EXPLICACION_CAMPO)

    # Fuentes ------------------------------------------------------------------------------------------
    perfiles, aviso_registro = {}, ""
    if registro_configurado():
        try:
            perfiles = (perfiles_del_registro(leer_completitud(), conf["tipo"], conf["cual"]) if etapa == "inicial"
                        else perfiles_guardados(leer_completitud(), conf["tipo"]))
        except Exception as e:
            aviso_registro = (f"No se pudieron leer los perfiles guardados por la página ({e}) Si el mensaje habla de "
                              "encabezados o de la pestaña «registro», actualice el código del Apps Script "
                              "(registro_supervision_apps_script.gs) y publique una nueva versión.")
    else:
        aviso_registro = "El registro aún no está configurado en los Secrets: solo se analizan los archivos subidos aquí."
    with st.expander("Fuentes de datos y archivos adicionales", expanded=not perfiles):
        st.caption(("Se analiza la PRIMERA carga de cada CE marcada como «Inicial» en «Revisión del CE» (las cargas "
                    "posteriores y las «Corregida» no la reemplazan). " if etapa == "inicial" else
                    "Se analiza la versión corregida GUARDADA de cada CE: la autoevaluación que estaba cargada como "
                    "«Corregida» en «Revisión del CE» cuando el usuario pulsó «💾 Registrar revisión corregida» (si "
                    "se registró varias veces, la del registro más reciente). Los archivos cargados sin registrar y las "
                    "cargas «Inicial» no cuentan. ") +
                   "Cada autoevaluación que se carga en «Revisión del CE» guarda automáticamente su perfil de llenado "
                   "(no el archivo). Aquí también puede subir archivos de autoevaluación (.xlsx) o un .zip con varios, "
                   "para analizarlos sin que pasen por la revisión; no se guardan. Si un CE está en ambos, se usa el "
                   "archivo subido aquí.")
        subidos = st.file_uploader("Archivos de autoevaluación (.xlsx o .zip)", type=["xlsx", "xlsm", "zip"],
                                   accept_multiple_files=True, key=f"{conf['clave']}_archivos")
        prog_subida = st.file_uploader("Grupos de capacitación (página .html de Formación de Directores), solo si "
                                       "quiere usar una versión más reciente" if etapa == "inicial" else
                                       "Parejas de visita (página .html de Programación de Visitas), solo si quiere "
                                       "usar una versión más reciente", type=["html", "htm"],
                                       key=f"{conf['clave']}_programacion")
        if prog_subida:
            st.session_state[f"_programacion_subida_{etapa}"] = (prog_subida.getvalue(), prog_subida.name)
    if aviso_registro:
        st.caption(aviso_registro)
    if subidos:
        extra, errores = perfiles_subidos(subidos)
        perfiles.update(extra)
        if errores:
            with st.expander(f"Archivos que no se pudieron leer ({len(errores)})"):
                st.write("\n".join(f"- {e}" for e in errores))
    try:
        programacion, origen_prog = obtener_programacion(etapa)
    except Exception as e:
        programacion, origen_prog = [], ""
        st.warning(T(f"No se pudieron leer los grupos de capacitación: {e}"))
    if not programacion:
        st.caption(T("No se encontraron los grupos de capacitación (líderes por CE): se analizan solo los CE con "
                     "archivo. Suba la página en «Fuentes de datos y archivos adicionales»."))
    if not perfiles and not programacion:
        st.info("Aún no hay autoevaluaciones para analizar.")
        return
    consistencia, por_ind_cons, det_cons = consistencia_inicial(conf["tipo"], conf["cual"])
    ce, a_l, b_l, m_l, c_l, f_l, f2_l = tablas_analisis(perfiles, programacion, consistencia)

    # Filtros --------------------------------------------------------------------------------------------
    f1, f2 = st.columns(2)
    grupos_todos = sorted(p for p in ce[col_grupo()].dropna().unique() if p)
    nombres_grupo = ce.dropna(subset=[col_grupo()]).groupby(col_grupo())["Líderes de calidad"].first().to_dict()
    grupo = f1.multiselect(col_grupo(), grupos_todos, placeholder=T("Todos los grupos"), key=f"{conf['clave']}_grupos",
                           format_func=lambda p: f"{p} — {nombres_grupo.get(p, '')}")
    lideres_todos = sorted({l.strip() for v in ce["Líderes de calidad"].dropna() for l in str(v).split("/") if l.strip()})
    lider = f2.multiselect("Líder de calidad", lideres_todos, placeholder="Todos los líderes", key=f"{conf['clave']}_lideres")
    if grupo:
        ce = ce[ce[col_grupo()].isin(grupo)]
    if lider:
        ce = ce[ce["Líderes de calidad"].fillna("").apply(lambda v: any(l in v for l in lider))]
    codigos = set(ce["Código CE"])
    a_l, b_l, m_l, c_l, f_l, f2_l = [t[t["Código CE"].isin(codigos)] if len(t) else t
                                     for t in (a_l, b_l, m_l, c_l, f_l, f2_l)]
    if (grupo or lider) and len(det_cons):
        det_cons = det_cons[det_cons["Código CE"].isin(codigos)]
        por_ind_cons = (det_cons.assign(ok=det_cons["Consistencia"].isin(["Correcto", ESTADO_VALIDADO]))
                        .groupby("Subcategoría")
                        .agg(**{"CE revisados": ("Código CE", "nunique"), "pct": ("ok", "mean")}).reset_index())
        por_ind_cons["% de CE con datos consistentes"] = (por_ind_cons.pop("pct") * 100).round(1)
    con = ce[ce["Índice de efectividad"].notna()]
    orden_sub = sorted(set(c_l.get("Subcategoría", [])) | set(m_l.get("Subcategoría", [])), key=orden_indicador)

    # 1) Panorama general ----------------------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>1. Panorama general</div>", unsafe_allow_html=True)
    k = st.columns(5)
    k[0].metric("CE en la muestra", len(ce), help=T(f"Grupos de capacitación: {origen_prog or 'no disponible'}."))
    k[1].metric("CE con archivo analizado", len(con),
                f"{100 * len(con) / len(ce):.0f} %" if len(ce) else None, delta_color="off")
    k[2].metric("Índice de efectividad promedio", f"{con['Índice de efectividad'].mean():.1f}" if len(con) else "—")
    k[3].metric("Mediana del índice", f"{con['Índice de efectividad'].median():.1f}" if len(con) else "—")
    k[4].metric("CE completos (≥ 90)", int((con["Índice de efectividad"] >= 90).sum()))
    explicacion("an_panorama")
    st.caption("Índice de efectividad (0–100) = promedio del llenado de los campos requeridos en cada parte del "
               "archivo: A. Datos generales, B. Equipo, Datos de métricas, C Matriz, F.1 Brechas priorizadas y F.2 "
               "Buenas prácticas (F.1 y F.2 no cuentan si el CE no tiene filas en esa tabla). Campos requeridos: A, todos menos Subdirector(a) y el índice del año anterior solo "
               "si no es la primera autoevaluación; B, nombre, cargo y categorías de cada integrante; Métricas, estado "
               "del dato y, si es «Con dato», todos los valores de entrada; C, evidencia y prioridad de cada "
               "subcategoría valorada (sin N/A); F.1, causa principal y posibles acciones de cada brecha; F.2, "
               "práctica que explica el resultado y cómo se sostiene sin acompañamiento de cada subcategoría en nivel 4.")
    if len(con):
        g1, g2 = st.columns(2)
        prom = pd.DataFrame({"Hoja": list(COMPONENTES.values()),
                             "Llenado promedio (%)": [con[v].dropna().mean() if con[v].notna().any() else 0
                                                      for v in COMPONENTES.values()]})
        g1.markdown("**Llenado promedio por hoja**")
        explicacion("an_llenado_hoja", g1)
        g1.altair_chart(barra_porcentaje(alt, prom, "Llenado promedio (%)", "Hoja", "% de campos requeridos llenos",
                                         orden=list(COMPONENTES.values()), alto_fila=34), use_container_width=True)
        dist = ce.groupby("Nivel de llenado").size().reindex(list(NIVELES_LLENADO), fill_value=0).reset_index(name="CE")
        g2.markdown("**CE por nivel de llenado**")
        explicacion("an_nivel_llenado", g2)
        g2.altair_chart(alt.Chart(dist).mark_bar().encode(
            x=alt.X("Nivel de llenado:N", sort=list(NIVELES_LLENADO), title=None,      # «Completo» y «(90–100)» en 2 líneas
                  axis=alt.Axis(labelAngle=0, labelLimit=130, labelExpr="split(replace(datum.label, ' (', '|('), '|')")),
            y=alt.Y("CE:Q", title="Centros Escolares"),
            color=alt.Color("Nivel de llenado:N", legend=None,
                            scale=alt.Scale(domain=list(NIVELES_LLENADO), range=list(NIVELES_LLENADO.values()))),
            tooltip=["Nivel de llenado", "CE"]).properties(height=240), use_container_width=True)
        explicacion("an_distribucion")
        st.altair_chart(alt.Chart(con).mark_bar(color="#2E75B6").encode(
            x=alt.X("Índice de efectividad:Q", bin=alt.Bin(extent=[0, 100], step=10), title="Índice de efectividad"),
            y=alt.Y("count():Q", title="Centros Escolares"), tooltip=[alt.Tooltip("count():Q", title="CE")]
        ).properties(height=200, title="Distribución del índice de efectividad"), use_container_width=True)

    # 2) Índice de efectividad por CE ------------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>2. Índice de efectividad por Centro Escolar</div>", unsafe_allow_html=True)
    vista = ce.sort_values(["Índice de efectividad", "Código CE"], ascending=[False, True], na_position="last")
    gi = vista.dropna(subset=["Índice de efectividad"])
    if len(gi):
        st.markdown("**Mapa de cuadrantes: nivel del índice de efectividad de cada Centro Escolar**")
        explicacion("an_cuadrantes")
        st.altair_chart(grafico_cuadrantes(alt, gi), use_container_width=True)
        sin_arch = len(ce) - len(gi)
        st.caption("Cada burbuja es un CE con archivo analizado, ubicada en el cuadrante de su nivel; dentro de cada cuadrante "
                   "van de mayor a menor índice (de izquierda a derecha y de arriba abajo) y el tamaño de la burbuja crece con "
                   f"el índice (en los cuadrantes con pocos CE las burbujas son más grandes y muestran el índice). Índice promedio: {gi['Índice de efectividad'].mean():.1f}. Pase el cursor sobre una burbuja "
                   + T("para ver el nombre del CE y su grupo de líderes.")
                   + (f" {sin_arch} CE sin archivo no aparecen en el gráfico." if sin_arch else ""))
    barra = st.column_config.ProgressColumn
    explicacion("an_tabla_indice")
    tabla_xlsx(vista, "Índice por CE", "indice_ce", column_config={
        "Índice de efectividad": barra("Índice de efectividad", min_value=0, max_value=100, format="%.1f"),
        **{v: barra(v, min_value=0, max_value=100, format="%.0f") for v in COMPONENTES.values()}})

    # 3) Líderes de calidad ----------------------------------------------------------------------------
    st.markdown(T("<div class='interes-titulo'>3. Desempeño de los líderes de calidad (capacitadores)</div>"),
                unsafe_allow_html=True)
    lideres, detalle_lider = resumen_lideres(ce)
    if lideres.empty:
        st.caption(T("Sin los grupos de capacitación no se puede vincular a los líderes con los CE."))
    else:
        explicacion("an_lideres_graf")
        st.caption(T("Cada líder suma los CE que capacitó su grupo (el CE cuenta para todos los integrantes del grupo). "
                     "Barra = índice promedio de sus CE con archivo; punto = cada CE; entre paréntesis, cuántos de sus CE "
                     "asignados tienen archivo."))
        rotulo = {r["Líder de calidad"]: f"{r['Líder de calidad']} ({int(r['CE con archivo'])} de "
                                         f"{int(r['CE asignados'])})" for _, r in lideres.iterrows()}
        lid = lideres.assign(Líder=lideres["Líder de calidad"].map(rotulo))
        orden_l = lid.sort_values("Índice promedio (CE con archivo)", ascending=False, na_position="last")["Líder"].tolist()
        barras = alt.Chart(lid).mark_bar(color="#9DC3E6").encode(
            y=alt.Y("Líder:N", sort=orden_l, title=None, axis=alt.Axis(labelLimit=320)),
            x=alt.X("Índice promedio (CE con archivo):Q", title="Índice de efectividad", scale=alt.Scale(domain=[0, 100])),
            tooltip=["Líder de calidad", col_grupo(), "CE asignados", "CE con archivo",
                     "Índice promedio (CE con archivo)", "Índice promedio (asignados; sin archivo = 0)"])
        puntos = alt.Chart(detalle_lider.dropna(subset=["Índice"]).assign(
            Líder=lambda t: t["Líder de calidad"].map(rotulo))).mark_circle(size=40, color="#1F4E79").encode(
            y=alt.Y("Líder:N", sort=orden_l), x="Índice:Q",
            tooltip=["Líder de calidad:N", "Código CE:N", alt.Tooltip("Índice:Q", format=".1f")])
        st.altair_chart((barras + puntos).properties(
            height=22 * len(orden_l), autosize=alt.AutoSizeParams(type="fit-x", contains="padding")),
            use_container_width=True)
        explicacion("an_tabla_lideres")
        tabla_xlsx(lideres, "Líderes de calidad", "lideres", column_config={
            "Índice promedio (CE con archivo)": barra("Índice promedio (CE con archivo)", min_value=0, max_value=100,
                                                      format="%.1f"),
            "% de CE con archivo": barra("% de CE con archivo", min_value=0, max_value=100, format="%.0f")})
        grupos = (ce[ce[col_grupo()].fillna("") != ""].groupby(col_grupo())
                   .agg(**{"Líderes de calidad": ("Líderes de calidad", lambda s: " · ".join(sorted(set(s)))),
                           "CE asignados": ("Código CE", "count"), "CE con archivo": ("Índice de efectividad", "count"),
                           "Índice promedio (CE con archivo)": ("Índice de efectividad", "mean")})
                   .round(1).reset_index().sort_values("Índice promedio (CE con archivo)", ascending=False))
        with expander_etapa("Resumen por grupo de capacitación"):
            explicacion("an_grupos")
            tabla_xlsx(grupos, T("Resumen por grupo"), "grupos")
    if len(con):
        # 4) A-B Datos ---------------------------------------------------------------------------------
        st.markdown("<div class='interes-titulo'>4. A-B Datos</div>", unsafe_allow_html=True)
        g1, g2 = st.columns(2)
        pa = (a_l.groupby("Campo")["Lleno"].mean() * 100).reindex(CAMPOS_A).reset_index(name="% de CE con el campo lleno")
        g1.markdown("**A. Datos generales del Centro Escolar** · % de CE con cada campo lleno")
        explicacion("an_a", g1)
        g1.altair_chart(barra_porcentaje(alt, pa, "% de CE con el campo lleno", "Campo", "% de CE", orden=CAMPOS_A),
                        use_container_width=True)
        g1.caption("Subdirector(a) no cuenta en el índice (puede no existir); el índice global del año anterior solo "
                   "cuenta si no es la primera autoevaluación del CE.")
        g2.markdown("**B. Equipo que participa en la autoevaluación**")
        explicacion("an_b", g2)
        tam = con["Integrantes del equipo"].fillna(0).astype(int).value_counts().sort_index().reset_index()
        tam.columns = ["Integrantes", "CE"]
        g2.altair_chart(alt.Chart(tam).mark_bar(color="#2E75B6").encode(
            x=alt.X("Integrantes:O", title="Integrantes anotados", axis=alt.Axis(labelAngle=0)),
            y=alt.Y("CE:Q", title="Centros Escolares"), tooltip=["Integrantes", "CE"]).properties(height=200),
            use_container_width=True)
        if len(b_l):
            kb = g2.columns(3)
            kb[0].metric("Integrantes promedio", f"{con['Integrantes del equipo'].mean():.1f}")
            kb[1].metric("Filas completas", f"{100 * b_l['Fila completa'].mean():.0f} %",
                         help="Integrantes con nombre, cargo y categorías a cargo.")
            kb[2].metric("Sin «Categorías a cargo»", f"{100 * (b_l['Categorías a cargo'] == 0).mean():.0f} %")
            cargos = (b_l["Cargo escrito"].replace("", "(sin cargo)").str.upper().str.strip().value_counts()
                      .head(10).reset_index())
            cargos.columns = ["Cargo escrito", "Integrantes"]
            tabla_xlsx(cargos, "Cargos B Equipo", "cargos", donde=g2)
        else:
            g2.caption("Ningún CE anotó integrantes en el cuadro B.")

        # 5) Datos de métricas -----------------------------------------------------------------------------
        st.markdown("<div class='interes-titulo'>5. Datos de métricas</div>", unsafe_allow_html=True)
        g1, g2 = st.columns(2)
        if len(m_l):
            g1.markdown("**Estado del dato elegido por subcategoría**")
            explicacion("an_estado", g1)
            g1.altair_chart(barras_apiladas(alt, m_l, "Subcategoría", "Estado del dato", COLORES_ESTADO_M, orden_sub,
                                            "% de CE"), use_container_width=True)
            pm = (m_l.groupby("Subcategoría")["Completa"].mean() * 100).reset_index(name="% de CE con la métrica completa")
            g2.markdown("**Métricas completas** (estado elegido y, con dato, todos los valores de entrada)")
            explicacion("an_completas", g2)
            g2.altair_chart(barra_porcentaje(alt, pm, "% de CE con la métrica completa", "Subcategoría", "% de CE",
                                             orden=orden_sub, alto_fila=22), use_container_width=True)
            with expander_etapa("📋 Cuadros: CE por estado del dato en cada subcategoría (con grupo y líderes de "
                             "calidad)", expanded=True):
                cuadros_ce_por_categoria(m_l, ce, "Estado del dato", list(COLORES_ESTADO_M), orden_sub, "m_estado", ayuda="cu_estado",
                                         extra=("Valores de entrada", "Valores llenos"), etiqueta="estado del dato")
            with expander_etapa("📋 Cuadros: CE con la métrica completa o incompleta en cada subcategoría (con grupo y "
                             "líderes de calidad)", expanded=True):
                st.caption("Completa = estado del dato elegido y, si es «Con dato», todos los valores de entrada "
                           "escritos.")
                m_c = m_l.assign(**{"Métrica": m_l["Completa"].map({1: "Completa", 0: "Incompleta"})})
                cuadros_ce_por_categoria(m_c, ce, "Métrica", ["Completa", "Incompleta"], orden_sub, "m_completa", ayuda="cu_completa",
                                         extra=("Estado del dato", "Valores de entrada", "Valores llenos"),
                                         etiqueta="situación (métrica completa o incompleta)")
        if len(por_ind_cons):
            pc = por_ind_cons[por_ind_cons["Subcategoría"].isin(orden_sub)] if orden_sub else por_ind_cons
            st.markdown(T("**Consistencia con el archivo de Indicadores** (revisión inicial registrada en la página)"))
            explicacion("an_consistencia")
            st.altair_chart(barra_porcentaje(alt, pc, "% de CE con datos consistentes", "Subcategoría", "% de CE revisados",
                                             orden=sorted(pc["Subcategoría"], key=orden_indicador), alto_fila=22,
                                             color="#548235", tooltip=["Subcategoría", "CE revisados",
                                                                       alt.Tooltip("% de CE con datos consistentes:Q", format=".1f")]),
                            use_container_width=True)
            with expander_etapa("📋 Cuadros: CE con datos consistentes o inconsistentes en cada subcategoría (con grupo "
                             "y líderes de calidad)", expanded=True):
                st.caption(T("Según la primera revisión inicial registrada de cada CE en «Registro de revisiones»."))
                dc = det_cons[det_cons["Subcategoría"].isin(pc["Subcategoría"])]
                cuadros_ce_por_categoria(dc, ce, "Consistencia", ["Correcto", ESTADO_VALIDADO, "Inconsistente"],
                                         sorted(pc["Subcategoría"], key=orden_indicador), "m_consistencia", ayuda="cu_consistencia",
                                         etiqueta="resultado de consistencia (correcto o inconsistente)")
        else:
            st.caption(T("Ningún CE del grupo o líder elegido tiene revisión inicial registrada, así que no hay datos "
                         "de consistencia." if grupo or lider else
                         "La consistencia de los datos de métricas aparece cuando hay revisiones iniciales registradas "
                         "(pestaña «Registro de revisiones»)."))

        # 6) C Matriz ------------------------------------------------------------------------------------
        st.markdown("<div class='interes-titulo'>6. C Matriz de valoración por subcategoría</div>", unsafe_allow_html=True)
        if len(c_l):
            g1, g2 = st.columns(2)
            g1.markdown("**Nivel del CE (automático) por subcategoría**")
            explicacion("an_nivel", g1)
            g1.altair_chart(barras_apiladas(alt, c_l, "Subcategoría", "Nivel", COLORES_NIVEL_C, orden_sub, "% de CE"),
                            use_container_width=True)
            g2.markdown("**Prioridad en el plan (líder de calidad y Director)**")
            explicacion("an_prioridad", g2)
            g2.altair_chart(barras_apiladas(alt, c_l[c_l["Nivel"] != "N/A"], "Subcategoría", "Prioridad en el plan",
                                            COLORES_PRIORIDAD, orden_sub, "% de CE (sin N/A)"), use_container_width=True)
            with expander_etapa("📋 Cuadros: CE por nivel en cada subcategoría (con grupo y líderes de calidad)",
                             expanded=True):
                cuadros_ce_por_categoria(c_l, ce, "Nivel", list(COLORES_NIVEL_C), orden_sub, "c_nivel", ayuda="cu_nivel")
            with expander_etapa("📋 Cuadros: CE por prioridad en el plan en cada subcategoría (con grupo y líderes de "
                             "calidad)", expanded=True):
                st.caption("Como en el gráfico, no se incluyen las subcategorías en N/A.")
                cuadros_ce_por_categoria(c_l[c_l["Nivel"] != "N/A"], ce, "Prioridad en el plan",
                                         list(COLORES_PRIORIDAD), orden_sub, "c_prioridad", extra=("Nivel",), ayuda="cu_prioridad")
            g1, g2 = st.columns(2)
            c_ev = c_l.assign(Evidencia=c_l["Palabras de la evidencia"].gt(0).map({True: "Escrita", False: "Vacía"}))
            g1.markdown("**Evidencia y razón del nivel: celdas vacías** (rojo) **y con evidencia escrita** (azul)")
            explicacion("an_ev_vacias", g1)
            g1.altair_chart(grafico_evidencia(alt, c_ev, orden_sub), use_container_width=True)
            g2.markdown("**Evidencia y razón del nivel: palabras escritas** (solo celdas con texto)")
            explicacion("an_ev_palabras", g2)
            caja = caja_palabras(alt, c_l, "Subcategoría", "Palabras de la evidencia", orden_sub, "Palabras por celda")
            if caja is None:
                g2.caption("Ningún CE escribió evidencias.")
            else:
                g2.altair_chart(caja, use_container_width=True)
            with expander_etapa("📋 Cuadros: CE con la evidencia vacía o escrita en cada subcategoría (con grupo y "
                             "líderes de calidad)", expanded=True):
                cuadros_ce_por_categoria(c_ev, ce, "Evidencia", list(COLORES_EVIDENCIA), orden_sub, "c_evidencia",
                                         extra=("Nivel", "Palabras de la evidencia"),
                                         etiqueta="situación de la evidencia (vacía o escrita)", ayuda="cu_evidencia")
        else:
            st.caption("No hay datos de la hoja C Matriz.")

        # 7) F Análisis ----------------------------------------------------------------------------------
        st.markdown("<div class='interes-titulo'>7. F. Análisis de resultados</div>", unsafe_allow_html=True)
        st.markdown("**F.1 Brechas priorizadas** (subcategorías en nivel 1 y luego 2)")
        if len(f_l):
            g1, g2 = st.columns(2)
            g1.markdown("**Brechas por subcategoría y nivel**")
            explicacion("f1_nivel", g1)
            nf = f_l.groupby(["Subcategoría", "Nivel"]).size().reset_index(name="CE")
            g1.altair_chart(alt.Chart(nf).mark_bar().encode(
                y=alt.Y("Subcategoría:N", sort=orden_sub, title=None),
                x=alt.X("CE:Q", title="CE con la brecha", axis=alt.Axis(tickMinStep=1, format="d")),
                color=alt.Color("Nivel:N", title="Nivel", legend=alt.Legend(orient="bottom"),
                                scale=alt.Scale(domain=["1", "2"], range=["#B42318", "#F4B183"])),
                tooltip=["Subcategoría", "Nivel", "CE"]).properties(
                    height=22 * max(1, nf["Subcategoría"].nunique()),
                    autosize=alt.AutoSizeParams(type="fit-x", contains="padding")), use_container_width=True)
            g2.markdown("**Resultado obtenido en las brechas** (cada punto es un CE)")
            explicacion("f1_resultado", g2)
            g2.altair_chart(alt.Chart(f_l.dropna(subset=["Resultado"])).mark_circle(size=50, opacity=0.6).encode(
                y=alt.Y("Subcategoría:N", sort=orden_sub, title=None),
                x=alt.X("Resultado:Q", title="Resultado obtenido", axis=alt.Axis(format="%")),
                color=alt.Color("Nivel:N", legend=None, scale=alt.Scale(domain=["1", "2"], range=["#B42318", "#F4B183"])),
                tooltip=["Centro escolar", "Subcategoría", "Nivel", alt.Tooltip("Resultado:Q", format=".1%")]
            ).properties(height=22 * max(1, f_l["Subcategoría"].nunique()),
                         autosize=alt.AutoSizeParams(type="fit-x", contains="padding")), use_container_width=True)
            g1, g2 = st.columns(2)
            graficos_textos(alt, f_l, {"Palabras de la causa": "Causa principal identificada",
                                       "Palabras de las acciones": "Posibles acciones"}, orden_sub, "brechas", g1, g2,
                            ayudas=("f1_vacias", "f1_palabras"), escritas=True)
            f1_t = f_l.assign(**{"Resultado (%)": (f_l["Resultado"] * 100).round(1),
                                 "Tramo del resultado": f_l["Resultado"].map(tramo_resultado)})
            with expander_etapa("📋 Cuadros: CE con brecha por nivel en cada subcategoría (con grupo y líderes de "
                             "calidad)", expanded=True):
                cuadros_ce_por_categoria(f1_t, ce, "Nivel", ["1", "2"], orden_sub, "f1_nivel_c",
                                         extra=("Resultado (%)", "Prioridad", "Palabras de la causa",
                                                "Palabras de las acciones"),
                                         etiqueta="nivel de brecha", ayuda="cu_f1_nivel")
            with expander_etapa("📋 Cuadros: CE con brecha según el resultado obtenido en cada subcategoría (con grupo y "
                             "líderes de calidad)", expanded=True):
                cuadros_ce_por_categoria(f1_t, ce, "Tramo del resultado", list(TRAMOS_RESULTADO), orden_sub,
                                         "f1_resultado_c", extra=("Resultado (%)", "Nivel", "Prioridad"),
                                         etiqueta="tramo del resultado obtenido", ayuda="cu_f1_resultado")
        else:
            st.caption("No hay brechas en la tabla F.1 de los archivos analizados (o los archivos no tienen los "
                       "resultados calculados: deben guardarse desde Excel o Google Sheets).")
        st.markdown("**F.2 Buenas prácticas para documentar y transferir** (subcategorías en nivel 4)")
        n34 = c_l[c_l["Nivel"].isin(["3", "4"])] if len(c_l) else c_l
        if len(n34) or len(f2_l):
            g1, g2 = st.columns(2)
            if len(n34):
                g1.markdown("**CE en nivel 3 y nivel 4 por subcategoría** (el nivel 4 pasa a F.2)")
                explicacion("f2_cantidad", g1)
                g1.altair_chart(grafico_niveles_34(alt, n34, orden_sub), use_container_width=True)
            if len(f2_l):
                k2 = g2.columns(3)
                k2[0].metric("Buenas prácticas listadas", len(f2_l), help="Filas de F.2 en todos los CE analizados.")
                k2[1].metric("Con práctica escrita", f"{100 * (f2_l['Palabras de la práctica'] > 0).mean():.0f} %")
                k2[2].metric("Con «cómo se sostiene»", f"{100 * (f2_l['Palabras de «cómo se sostiene»'] > 0).mean():.0f} %")
                explicacion("f2_metricas", g2)
                por_ce2 = f2_l.groupby("Código CE").size()
                g2.caption(f"{len(por_ce2)} CE tienen al menos una subcategoría en nivel 4 (promedio "
                           f"{por_ce2.mean():.1f} por CE).")
                g1, g2 = st.columns(2)
                graficos_textos(alt, f2_l, {"Palabras de la práctica": "Práctica que explica el resultado",
                                            "Palabras de «cómo se sostiene»": "Cómo se sostiene sin acompañamiento"},
                                orden_sub, "buenas prácticas", g1, g2, ayudas=("f2_vacias", "f2_palabras"), escritas=True)
            else:
                g2.caption("No hay subcategorías en nivel 4 en la tabla F.2 de los archivos analizados (o los archivos "
                           "no tienen los resultados calculados).")
            if len(n34):
                pal_f2 = f2_l[["Código CE", "Subcategoría", "Palabras de la práctica",
                               "Palabras de «cómo se sostiene»"]] if len(f2_l) else pd.DataFrame(
                    columns=["Código CE", "Subcategoría", "Palabras de la práctica", "Palabras de «cómo se sostiene»"])
                f2_n = n34.merge(pal_f2, on=["Código CE", "Subcategoría"], how="left")
                f2_n = f2_n.assign(**{"Resultado (%)": (f2_n["Resultado"] * 100).round(1),
                                      "Palabras de la práctica": f2_n["Palabras de la práctica"].astype("Int64"),
                                      "Palabras de «cómo se sostiene»": f2_n["Palabras de «cómo se sostiene»"].astype("Int64")})
                with expander_etapa("📋 Cuadros: CE en nivel 3 y nivel 4 en cada subcategoría (con grupo y líderes de "
                                 "calidad)", expanded=True):
                    cuadros_ce_por_categoria(f2_n, ce, "Nivel", ["3", "4"], orden_sub, "f2_nivel_c",
                                             extra=("Resultado (%)", "Palabras de la práctica",
                                                    "Palabras de «cómo se sostiene»"),
                                             etiqueta="nivel (3 o 4)", ayuda="cu_f2_nivel")
            if len(f2_l):
                f2_t = f2_l.assign(**{"Textos de la buena práctica": [
                    situacion_textos(a, b) for a, b in zip(f2_l["Palabras de la práctica"],
                                                           f2_l["Palabras de «cómo se sostiene»"])]})
                with expander_etapa("📋 Cuadros: buenas prácticas con la práctica y «cómo se sostiene» vacíos o escritos "
                                 "en cada subcategoría (con grupo y líderes de calidad)", expanded=True):
                    cuadros_ce_por_categoria(f2_t, ce, "Textos de la buena práctica", list(SITUACIONES_F2), orden_sub,
                                             "f2_textos_c", extra=("Palabras de la práctica",
                                                                   "Palabras de «cómo se sostiene»"),
                                             etiqueta="situación de los textos", ayuda="cu_f2_textos")
        else:
            st.caption("No hay subcategorías en nivel 3 ni 4 en los archivos analizados (o los archivos no tienen los "
                       "resultados calculados).")
        sub = resumen_subcategorias(m_l, c_l, f_l, f2_l, por_ind_cons)
        with st.expander("Estadística por subcategoría (tabla)"):
            explicacion("an_sub")
            tabla_xlsx(sub, "Por subcategoría", "por_subcategoria")

    hojas = {"Índice por CE": vista, "Líderes de calidad": lideres,
             "Por subcategoría": resumen_subcategorias(m_l, c_l, f_l, f2_l, por_ind_cons) if len(con) else None,
             "A Datos generales": a_l, "B Equipo": b_l, "Datos de métricas": m_l, "C Matriz": c_l,
             "F.1 Brechas priorizadas": f_l, "F.2 Buenas prácticas": f2_l}
    st.download_button("Exportar análisis a Excel", excel_analisis(hojas),
                       f"{conf['excel']}_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       icon=":material/download:", type="primary", key=f"{conf['clave']}_excel")


# =====================================================================
# PARTE C · EJECUCIÓN
# =====================================================================
def main():
    st.set_page_config(page_title="Instrumento de verificación del proceso de autoevaluación de los Centros Escolares", page_icon="📊",
                       layout="wide", initial_sidebar_state="auto")   # en celular la barra lateral empieza cerrada
    aplicar_estilos()
    st.markdown("<div class='cabecera'>Instrumento de verificación del proceso de autoevaluación de los Centros Escolares"
                "<span>Diagnóstico de directores · Visualizador de datos</span></div>", unsafe_allow_html=True)
    if not pedir_inicio_sesion():           # paso 1: cuenta de Google
        return
    if not verificar_correo():              # paso 1b: la cuenta debe estar en correos_autorizados
        return
    if not pedir_contrasena():              # paso 2: contraseña de acceso
        return
    avatar_seguimiento()                    # avatar arriba a la derecha: registro de seguimiento de la visita de campo
    if es_supervisor():                     # pestaña extra solo para los correos de supervisión
        seccion = st.sidebar.radio("Sección", ["📄 Revisión del CE", "📊 Supervisión"], key="seccion")
        # Al cambiar de sección, Streamlit deja la pantalla anterior (carga de archivos, barra lateral…) a media
        # transparencia hasta que termina de dibujar la nueva, y Supervisión tarda unos segundos (lee el registro).
        # En esa ejecución se ocultan los elementos «viejos» de inmediato. Siempre se dibuja en la misma posición,
        # para que en la ejecución siguiente la regla se reemplace por un estilo vacío al instante.
        cambio = st.session_state.get("_seccion_previa", seccion) != seccion
        st.session_state["_seccion_previa"] = seccion
        st.markdown("<style>[data-stale='true']{display:none !important;}</style>" if cambio else "<style></style>",
                    unsafe_allow_html=True)
        if seccion == "📊 Supervisión":
            marcar_presencia(seccion="Supervisión", ce="")
            atender_salida()                # recordatorio al cerrar sesión / cerrar la página sin registrar
            mostrar_supervision()
            return
    libro, auto, nombre_auto = elegir_archivo()   # paso 3: indicadores (1) y autoevaluación (2)
    marcar_presencia(seccion="Revisión del CE", ce=(libro or {}).get("centro", "") or "")   # panel «Conectados ahora»
    if not libro:
        atender_salida()
        return
    if libro["centro"]:
        st.markdown(f"<div class='centro'>{esc(libro['centro'])}</div>", unsafe_allow_html=True)
    st.session_state.pop("_consolidado_fallo", None)
    consolidado = obtener_consolidado()     # verificación de datos de interés (opcional)
    if consolidado is None and st.session_state.get("_consolidado_fallo"):
        st.markdown("<div class='veredicto mal'>⚠️ <b style='display:inline'>No se pudo cargar el consolidado.</b> Los "
                    "resultados de esta pantalla NO incluyen la verificación con el consolidado, así que pueden ser "
                    "distintos a los que ve otro usuario del mismo CE. Recargue la página en unos minutos; mientras "
                    "tanto no se permite registrar la revisión.</div>", unsafe_allow_html=True)
    verif = verificar_con_consolidado(libro, consolidado) if consolidado else None
    codigo_ok = False
    if auto:
        codigo_ok, nombre_ok = concordancia_autoevaluacion(libro, auto)
        mostrar_concordancia(libro, auto, nombre_auto, codigo_ok, nombre_ok)
        if codigo_ok:                       # perfil de llenado para el análisis de Supervisión (B.7b)
            guardar_perfil_una_vez(auto, nombre_auto)
    aviso = st.empty()                      # recordatorio de registrar la revisión (lo llena panel_registro)
    if auto and codigo_ok:                  # C Matriz (niveles 1 y 2), F.1 y F.2: aviso que lleva a la sección aparte
        aviso_textos(auto)
    def comparar():                         # None = no hay autoevaluación del mismo CE
        return (comparar_autoevaluacion(libro, auto, consolidado, st.session_state.get("_resultado_horarios"))
                if auto and codigo_ok else None)
    comparacion = comparar()
    verif = ajustar_falta_consolidado(verif, comparacion)   # falta en el consolidado pero concuerda: no es inconsistencia
    estado = concordancia_por_hoja(libro, verif, comparacion) if (verif or (auto and codigo_ok)) else {}
    hay_dialogo = False
    if estado:                              # resumen: se abre solo al obtener los resultados y con un botón
        if st.sidebar.button("📋 Resumen de concordancia", use_container_width=True):
            hay_dialogo = True
            ventana_resumen(libro, estado, verif, comparacion, consolidado, auto if codigo_ok else None)
        elif not st.session_state.get("_resumen_visto"):
            st.session_state["_resumen_visto"] = True
            hay_dialogo = True
            ventana_resumen(libro, estado, verif, comparacion, consolidado, auto if codigo_ok else None)
    panel_registro(libro, auto, estado, codigo_ok, aviso)   # guarda el resultado para la pestaña de supervisión
    if st.session_state.get("_registro_pendiente"):   # avatar abajo a la derecha hasta que se registre la revisión
        avatar_registro_flotante(st.session_state["_registro_pendiente"])
    atender_salida(hay_dialogo)             # recordatorio al cerrar sesión, cambiar archivos o cerrar la página
    nombre = elegir_hoja(libro, estado, auto if codigo_ok else None)
    if nombre == SECCION_TEXTOS:            # sección aparte: textos y prioridades de la autoevaluación
        mostrar_seccion_textos(auto, nombre_auto)
        return
    hoja = libro["hojas"][nombre]
    if verif:                               # Indicadores · Autoevaluación · Consolidado de la hoja seleccionada
        mostrar_verificacion(verif, nombre, comparar())
    es_horarios = codigo_de_hoja(nombre) == CODIGO_HOJA_HORARIOS
    mostrar_ficha(libro, hoja, verif)
    if es_horarios:                         # C4.2: contraste de horarios y luego lo redactado en la autoevaluación
        mostrar_comparacion_horarios()
    mostrar_datos_redactados(libro, nombre, comparar())   # bajo «Datos de interés» (en C4.2, bajo los horarios)
    mostrar_tabla(hoja)

main()
