# =====================================================================
# VISUALIZADOR DE DATOS – DIAGNÓSTICO DE DIRECTORES (versión web, Streamlit)
# Lee un libro de Excel (link de Google Drive, archivo subido o ejemplo local)
# y muestra cada hoja en una página web.
#
# Para abrirla:   streamlit run app_visualizador.py
# La página se adapta a computadora, tableta y celular (estilos en B.1).
# =====================================================================

# =====================================================================
# PARTE 0 · CONFIGURACIÓN
# =====================================================================
import os, re, io, html, hmac, hashlib, threading, time, unicodedata, datetime as dt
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
    "C 2.3 Remediación":              {"titulos": "U3:V3", "valores": "U4:V4",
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
    "C6.2 Equipos operativos":        {"titulos": "C6:F6", "valores": "C7:F7"},   # valores los llena el Director
    "C 6.3 Acceso a la plataforma":   {"titulos": "G1:H1", "valores": "G2:H2", "formato": "fraccion"},
}

# Archivo de AUTOEVALUACIÓN (tercer archivo, p. ej. «iaac2v.xlsx»): hoja «Datos de métricas».
# Para cada indicador, la celda del archivo del CE que corresponde a cada dato de entrada, EN EL MISMO
# ORDEN en que aparecen en la autoevaluación. None = sin equivalente en el archivo del CE.
#   "escala": 100 si el archivo del CE guarda el porcentaje como 82.69 y la autoevaluación como 0.8269.
#   "pct": True si los datos de la autoevaluación son porcentajes guardados como fracción (se muestran con %).
#   "horarios": True -> se compara con el resultado de la comparación de horarios (hoja C4.2).
MAPA_AUTOEVALUACION = {
    "C1.1": {"celdas": ["C3", "D3", "E3", "F3", "G3", "H3"], "escala": 100, "pct": True},
    "C1.2": {"celdas": ["S4", "T4"]},
    "C2.1": {"celdas": ["U4", "V4"]},
    "C2.2": {"celdas": ["U6", "V6"]},
    "C2.3": {"celdas": ["U4", "V4"]},
    "C2.4": {"celdas": ["V6", "W6", "X6", "Y6", "Z6", "AA6"], "pct": True},
    "C2.5": {"celdas": ["F5", "J5"]},                 # Medio+Alto final · docentes con TEACH inicial y final
    "C3.1": {"celdas": ["F3", "G3"], "pct": True},     # Matemáticas · Lenguaje
    "C3.3": {"celdas": ["S3", "T3"], "pct": True},
    "C3.5": {"celdas": ["E2", "F2"], "pct": True},
    "C4.1": {"celdas": [None, "C2", None]},            # SIGES (sin dato en el CE) · LXP · ajuste
    "C4.2": {"horarios": True},                        # secciones que coinciden · total de secciones
    "C4.3": {"celdas": ["F4", "D4"], "escala": 100, "pct": True},   # Matemáticas · Lenguaje (orden invertido)
    "C5.2": {"celdas": ["C5", None, "F5", "H5", "J5", "L5", "N5"]},  # TEACH inicial · may (no hay) · jun … oct
    "C5.3": {"celdas": ["D5", "C5"]},                  # con retroalimentación · total (orden invertido)
    "C5.4": {"celdas": ["J2", "K2", "L2"]},
    "C5.5": {"celdas": ["F5", "E5"]},                  # ejecutadas · totales (orden invertido)
    "C5.6": {"celdas": [None, "D4"]},                  # con seguimiento (dato del Director) · total
    "C6.1": {"celdas": ["G2", "F2"]},                  # días con internet · días monitoreados
    "C6.2": {"celdas": ["C7", "E7", "D7", "F7"]},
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

def construir_hoja(nombre, ws_val, ws_form):
    original, grid, formulas = leer_cuadricula(ws_val, ws_form)
    if not grid:
        return None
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
            "indicadores": leer_indicadores(desc)}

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
    m = re.search(r"\d{3,}", libro.get("centro", ""))
    return m.group(0) if m else ""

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
    "por_celda": {(hoja, celda): (estado, valor consolidado)}}. estado: ok | dif | no_encontrado."""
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
            if fila_con is None:
                estado, texto_con = "no_encontrado", ("hoja no encontrada" if not tabla else "CE no encontrado")
            else:
                vi = valor_grid(grid, f, c)
                vc = valor_tabla(tabla, pos, fila_con, f, c)
                estado = "ok" if valores_iguales(vi, vc) else "dif"
                texto_con = texto_valor(vc, *formato_dato(conf, celda)) or "—"
            filas.append((nombre, titulo, celda, texto, texto_con, estado))
            por_celda[(nombre, celda)] = (estado, texto_con)
    return {"codigo": codigo, "filas": filas, "por_celda": por_celda}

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
    return {"nombre": nombre, "codigo": codigo, "indicadores": indicadores,
            "hoja_metricas": ws_m.title, "metricas": metricas}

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
TEXTOS_SIN_DATO = {"dato no disponible"}

def es_sin_dato(v):
    return isinstance(v, str) and " ".join(quitar_acentos(v).split()) in TEXTOS_SIN_DATO

def estado_autoevaluacion(va, ref, escala, pct=False):
    """Compara un dato de la autoevaluación con su referencia (tipo, valor).
    Con pct=True (porcentajes) tolera hasta ±0.05 puntos porcentuales por el redondeo de la autoevaluación.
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
            pct = bool(conf.get("pct"))
            filas.append((etiqueta, va, celda, ref_a, estado_autoevaluacion(va, ref_a, escala, pct),
                          ref_c, estado_autoevaluacion(va, ref_c, escala, pct)))
        resultado[cod] = {"hoja": nombre_hoja, "titulo": ind["titulo"], "estado_dato": ind["estado"],
                          "resultado": ind["resultado"], "conf": conf, "filas": filas}
    return resultado

# A.7 Descarga desde Google Drive -----------------------------------------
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
    for url in urls:
        r = requests.get(url, timeout=60)
        if r.ok and (r.content[:2] == b"PK" or es_cifrado(r.content)):   # .xlsx (ZIP, «PK») o consolidado cifrado
            return r.content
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
      .horario-total {{ background:{c['primario']}; color:white; border-radius:8px; padding:12px 16px;
                        font-size:1.05rem; margin:12px 0 18px; }}
      .horario-total span {{ font-size:0.85rem; color:{c['primario_claro']}; }}
      .horario-interes {{ font-weight:700; font-size:0.95rem; margin:12px 0 6px; }}
      .horario-total .tarjetas {{ margin-bottom:0; }}

      /* Selector de hoja para celular: oculto en pantallas grandes (allí está la lista lateral) */
      .st-key-nav_movil {{ display:none; }}

      /* ---------- Tabletas y celulares ---------- */
      @media (max-width: 768px) {{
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

def pedir_inicio_sesion():
    """Paso 1: exige entrar con una cuenta de Google. Devuelve True si el usuario ya inició sesión."""
    if not login_configurado():
        st.error("El inicio de sesión con Google aún no está configurado. Agregue la sección [auth] "
                 "en los *Secrets* de la app (vea el archivo `secrets_ejemplo.toml`).")
        return False
    if st.user.get("is_logged_in", False):
        st.sidebar.markdown(f"<div class='usuario'>👤 {esc(st.user.get('name', ''))}<br>"
                            f"<span>{esc(st.user.get('email', ''))}</span></div>", unsafe_allow_html=True)
        st.sidebar.button("Cerrar sesión", on_click=cerrar_sesion, use_container_width=True)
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

CLAVES_ARCHIVOS = ("libro", "auto", "auto_nombre", "_resultado_horarios", "_resumen_visto", "tipo_revision",
                   "_registro_hecho")
CLAVES_HORARIOS = ("_link_horario_director", "_link_horario_tge")   # ver fuente_horario (hoja C4.2)

def claves_horario(clave):
    """Todo lo que fuente_horario guarda en la sesión para un archivo de horarios (link, archivo subido,
    origen elegido y los propios controles)."""
    return (clave, f"{clave}_origen", f"{clave}_archivo", f"{clave}_en_uploader",
            f"w{clave}_origen", f"w{clave}_link", f"w{clave}_subir")

def origen_archivo(clave, con_ejemplo=False):
    """Radio «Subir archivo / Link de Google Drive» con su campo. Devuelve una función que, al llamarla,
    entrega (bytes, nombre) del archivo elegido, o (None, "") si no se eligió nada."""
    opciones = ["Subir archivo", "Link de Google Drive"]
    if con_ejemplo and os.path.exists(ARCHIVO_EJEMPLO):
        opciones.append("Archivo de ejemplo")
    origen = st.radio("Origen", opciones, horizontal=True, label_visibility="collapsed", key=f"origen_{clave}")
    if origen == "Subir archivo":
        subido = st.file_uploader("Excel (.xlsx)", type=["xlsx", "xlsm"], key=f"subir_{clave}")
        return lambda: (subido.getvalue(), subido.name) if subido else (None, "")
    if origen == "Link de Google Drive":
        link = st.text_input("Link del archivo en Google Drive", key=f"link_{clave}",
                             placeholder="https://drive.google.com/file/d/…")
        st.caption("El archivo debe estar compartido como «Cualquier persona con el enlace».")
        return lambda: (descargar_de_drive(link.strip()), "Google Drive") if link.strip() else (None, "")
    st.caption(f"Se usará {os.path.basename(ARCHIVO_EJEMPLO)}.")
    return lambda: (open(ARCHIVO_EJEMPLO, "rb").read(), os.path.basename(ARCHIVO_EJEMPLO))

def elegir_archivo():
    """Paso 3: (1) archivo de indicadores del CE y (2) autoevaluación del CE; se cargan con «Continuar».
    Devuelve (libro, autoevaluación o None, nombre del archivo de autoevaluación). Quedan guardados en la
    sesión y en la barra lateral aparece «Cambiar archivos» para volver a este paso."""
    if st.session_state.get("libro"):
        libro, auto = st.session_state["libro"], st.session_state.get("auto")
        st.sidebar.header("Archivos cargados")
        st.sidebar.caption(f"1. Indicadores: {libro['ruta']}")
        st.sidebar.caption(f"2. Autoevaluación: {st.session_state.get('auto_nombre') or 'no cargada'}")
        st.sidebar.caption(f"3. Revisión: {st.session_state.get('tipo_revision', 'Inicial')}")
        st.sidebar.button("Cambiar archivos", use_container_width=True, on_click=olvidar_archivos)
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

def pedir_archivos():
    """Pantalla del paso 3. Devuelve (libro, autoevaluación o None, nombre) al pulsar «Continuar» con
    archivos válidos y del mismo CE; si no, None (los errores se muestran en pantalla)."""
    st.markdown("<div class='paso'><b>Paso 3 · Archivos del Centro Escolar</b>"
                "Suba cada archivo Excel (.xlsx) o escriba su link de Google Drive y pulse «Continuar».</div>",
                unsafe_allow_html=True)
    st.markdown("<div class='interes-titulo'>1. Subir archivo de indicadores del Centro Escolar</div>",
                unsafe_allow_html=True)
    elegir_indicadores = origen_archivo("indicadores", con_ejemplo=True)
    st.markdown("<div class='interes-titulo'>2. Subir autoevaluación del Centro Escolar</div>",
                unsafe_allow_html=True)
    st.caption("Archivo con las hojas «A-B Datos» y «Datos de métricas». Debe corresponder al mismo "
               "Centro Escolar (mismo código).")
    elegir_auto = origen_archivo("autoevaluacion")
    st.markdown("<div class='interes-titulo'>3. ¿Qué autoevaluación está revisando?</div>", unsafe_allow_html=True)
    tipo = st.radio("Tipo de revisión", list(TIPOS_REVISION), format_func=TIPOS_REVISION.get, key="w_tipo_revision",
                    label_visibility="collapsed")
    st.caption("Cargue primero la autoevaluación inicial (con posibles inconsistencias) y, cuando el equipo directivo "
               "la corrija, vuelva a cargarla como «Corregida». Así supervisión ve el antes y el después.")
    if not st.button("Continuar", type="primary", icon=":material/arrow_forward:"):
        return None
    try:
        contenido, nombre = elegir_indicadores()
        if not contenido:
            st.error("Falta el paso 1: suba el archivo de indicadores del Centro Escolar o pegue su link.")
            return None
        libro = cargar_libro(contenido, nombre)
    except Exception as e:
        st.error(f"Archivo de indicadores: {e}")
        return None
    auto, nombre_auto = None, ""
    try:
        contenido, nombre_auto = elegir_auto()
        if contenido:
            auto = leer_autoevaluacion(contenido)
    except Exception as e:
        st.error(f"Autoevaluación: {e}")
        return None
    if auto and not concordancia_autoevaluacion(libro, auto)[0]:
        st.error(f"La autoevaluación corresponde a «{auto['nombre'] or 'sin nombre'}» (código "
                 f"{auto['codigo'] or 'sin código'}), pero el archivo de indicadores es de "
                 f"{libro['centro'] or 'otro CE'}. Revise que ambos archivos sean del mismo Centro Escolar.")
        return None
    return libro, auto, nombre_auto, tipo

def _sincronizar(origen, destino):
    st.session_state[destino] = st.session_state[origen]

def elegir_hoja(libro, estado=None):
    """Lista de hojas en la barra lateral y, en celulares, un selector arriba de la ficha.
    Ambos controles están sincronizados. Con «estado» (concordancia_por_hoja) cada hoja comparada
    lleva ✅ si concuerda o ❌ si tiene datos sin concordancia."""
    nombres = list(libro["hojas"])
    if st.session_state.get("hoja_lateral") not in nombres:
        st.session_state["hoja_lateral"] = st.session_state["hoja_movil"] = nombres[0]
    estado = estado or {}
    def marca(n):
        return "" if n not in estado else ("❌ " if estado[n] else "✅ ")
    etiqueta = lambda n: f"{marca(n)}{n}  ({len(libro['hojas'][n]['filas'])})"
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

def obtener_consolidado():
    """Consolidado desde Secrets (consolidado_drive = link de Drive, o consolidado_ruta = archivo local)
    o, si no está configurado, subido en la barra lateral. Devuelve {hoja: filas} o None."""
    st.sidebar.header("Consolidado de corroboración")
    link, ruta = leer_secreto("consolidado_drive"), leer_secreto("consolidado_ruta")
    if ruta and not os.path.isabs(ruta):
        ruta = os.path.join(CARPETA, ruta)
    try:
        if link:
            contenido = descargar_de_drive(link)
            consolidado = leer_consolidado(contenido)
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

def preparar_verificacion(verif, nombre_hoja, comparacion=None):
    """Cuadro «Verificación con el consolidado» de una hoja: valor del archivo de Indicadores, lo escrito en
    la Autoevaluación (si se cargó y tiene un dato equivalente) y el Consolidado. Autoevaluación y
    Consolidado se pintan de verde si coinciden con Indicadores y de rojo si no.
    Devuelve (etiqueta, hay diferencias, tabla HTML) o None si la hoja no tiene datos de interés."""
    filas = [f for f in (verif or {}).get("filas", []) if f[0] == nombre_hoja]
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
    dif_c = sum(1 for f in filas if f[5] == "dif")
    nd_c = len(filas) - ok_c - dif_c
    con_auto = [por_celda_auto[f[2]] for f in filas if f[2] in por_celda_auto]
    ok_a = sum(1 for _, e, _ in con_auto if e == "ok")
    dif_a = sum(1 for _, e, _ in con_auto if ESTADOS_AUTO[e][1] == "dif")
    if nd_c == len(filas):
        etiqueta = (f"⚠️ Verificación con el consolidado: el CE {verif['codigo'] or '(sin código)'} "
                    f"no aparece en esta hoja del consolidado")
    else:
        etiqueta = (f"{'⚠️' if dif_c or nd_c or dif_a else '✅'} Verificación con el consolidado: "
                    f"{ok_c} de {len(filas)} datos coinciden con el consolidado"
                    + (f" · {nd_c} no encontrado{'s' if nd_c > 1 else ''}" if nd_c else ""))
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
        clase_c = {"ok": "v-ok", "dif": "v-dif"}.get(e, "v-nd")
        problemas = []
        if e == "dif":
            problemas.append("consolidado")
        elif e == "no_encontrado":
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
    filas = [f for f in (verif or {}).get("filas", []) if f[0] == nombre_hoja]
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
                correcto = ("dejar en blanco (Dato no disponible)" if es_sin_dato(ra[1])
                            else texto_auto(ra[1], conf, True))
        if e == "dif":                                   # Indicadores y Consolidado no coinciden entre sí
            resultado = "⚠️ Indicadores y Consolidado no coinciden: confirme cuál es el dato correcto"
            debe, clase_debe = f"Revisar: Indicadores {va} · Consolidado {vc}", "v-dif"
            revisar.append(f"«{fa[0] if fa else t}»: Indicadores {va} · Consolidado {vc} · "
                           f"autoevaluación {texto_a}.")
        elif auto_mal:
            fuente = "Indicadores y Consolidado" if e == "ok" else "Indicadores (el CE no está en el consolidado)"
            resultado = f"❌ Dato erróneo en la autoevaluación: no coincide con {fuente}"
            debe, clase_debe = correcto, "v-correcto"
            corregir.append((fa[0], texto_a, correcto))
        elif e == "no_encontrado":
            resultado = "— No está en el consolidado"
        elif fa and ea == "ok":
            resultado = "✅ Correcto: coincide con Indicadores y Consolidado"
        else:
            resultado = "✅ Indicadores y Consolidado coinciden (sin dato en la autoevaluación)"
        clase_c = {"ok": "v-ok", "dif": "v-dif"}.get(e, "v-nd")
        clase_r = "v-dif" if resultado[0] in "❌⚠" else ""
        filas_t.append([(t, ""), (c, ""), (va, "ref"), (vc, clase_c), (texto_a, clase_a), (debe, clase_debe),
                        (resultado, clase_r)])
    n = len(corregir)
    if n:
        etiqueta = (f"❌ Verificación con el consolidado: el equipo directivo escribió {n} dato"
                    f"{'s erróneos' if n > 1 else ' erróneo'} en la autoevaluación, distinto"
                    f"{'s' if n > 1 else ''} del dato correcto registrado en Indicadores y Consolidado")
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
    if ind["corregir"]:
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
                "no_cargado": ("— Consolidado no cargado", "nd"), "no_encontrado": ("— CE no encontrado", "nd")}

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
        st.caption("Para comparar, cargue arriba los horarios del Director y del TGE (link de Drive o archivo .xlsx).")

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
    for h, t, c, va, vc, e in (verif or {}).get("filas", []):
        if h == nombre_hoja:
            titulos[c], est_con[c], val_con[c] = t, e, vc
            if e in ("dif", "no_encontrado"):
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
        if k_auto and titulos.get(clave):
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

@st.dialog("Resumen de concordancia", width="large")
def ventana_resumen(libro, estado, verif=None, comparacion=None, consolidado=None, auto=None):
    correctas = [n for n in libro["hojas"] if n in estado and not estado[n]]
    incorrectas = [n for n in libro["hojas"] if estado.get(n)]
    sin_comparar = len(libro["hojas"]) - len(correctas) - len(incorrectas)
    c1, c2, c3 = st.columns(3)
    c1.metric("✅ Hojas correctas", len(correctas))
    c2.metric("❌ Hojas con inconsistencias", len(incorrectas))
    c3.metric("Hojas sin datos para comparar", sin_comparar)
    if not incorrectas:
        st.success("Todas las hojas comparadas concuerdan entre Indicadores, Autoevaluación y Consolidado.")
    else:
        st.markdown("**Hojas con inconsistencias que deben revisarse:**")
        for n in incorrectas:
            with st.expander(f"❌ {n} — {len(estado[n])} dato{'s' if len(estado[n]) != 1 else ''}"):
                st.markdown("\n".join(f"- {esc(p)}" for p in estado[n]))
                cuadro = verificacion_resumen(verif, n, comparacion)   # qué dato está mal y cuál es el correcto
                if cuadro:
                    mostrar_verificacion_resumen(cuadro)
                mostrar_ubicaciones(ubicaciones_hoja(libro, n, verif, comparacion, consolidado, auto))
    st.caption("Se comparan los datos de interés de cada hoja con el consolidado y con la autoevaluación "
               "(si se cargaron). La hoja C4.2 se evalúa después de comparar los horarios.")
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
    lz.banda("Resumen de concordancia", "Ejercitación modelada y autónoma: Autoevaluación · Diagnóstico de directores")
    lz.texto(libro["centro"] or "Centro escolar sin identificar", 22, COLORES["primario"], True, despues=2)
    lz.texto(f"Indicadores: {libro['ruta']}  ·  Autoevaluación: {st.session_state.get('auto_nombre') or 'no cargada'}"
             f"  ·  Consolidado: {'cargado' if verif else 'no cargado'}", 16, COLORES["texto_suave"], despues=2)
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
    lz.texto(LEYENDA_RESUMEN + " La hoja C4.2 se evalúa después de comparar los horarios.",
             14, COLORES["texto_suave"])
    return lz.imagen(), lz.cortes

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
    """Link de Google Drive o archivo .xlsx subido para un archivo de horarios. Lo elegido se conserva al
    cambiar de hoja (los widgets se borran al no mostrarse, por eso se guarda aparte en la sesión).
    Devuelve una función que entrega los bytes del Excel, o None si aún no se eligió nada."""
    st.markdown(f"**{etiqueta}**")
    opciones = ["Link de Google Drive", "Subir archivo"]
    k_origen, k_link, k_subir = f"w{clave}_origen", f"w{clave}_link", f"w{clave}_subir"
    if k_origen not in st.session_state:                 # se restaura lo elegido antes de cambiar de hoja
        st.session_state[k_origen] = st.session_state.get(f"{clave}_origen", opciones[0])
    if k_link not in st.session_state:
        st.session_state[k_link] = st.session_state.get(clave, "")
    origen = st.radio(etiqueta, opciones, horizontal=True, label_visibility="collapsed", key=k_origen)
    st.session_state[f"{clave}_origen"] = origen
    if origen == "Link de Google Drive":
        link = st.text_input("Link del archivo en Google Drive", key=k_link, help=ayuda,
                             placeholder="https://drive.google.com/file/d/…").strip()
        st.session_state[clave] = link
        return (lambda: descargar_de_drive(link)) if link else None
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
                "<div class='paso'>Para cada archivo de horarios, pegue su link de Google Drive (compartido como "
                "«Cualquier persona con el enlace») o suba el archivo Excel (.xlsx). Se contrastan por grado "
                "las asignaturas <b style='display:inline'>MATEMATICA, LENGUAJE, RE-MATEMATICA y RE-LENGUAJE</b>; "
                "las demás se muestran en gris y no se comparan. No cuentan como diferencia las mayúsculas, "
                "tildes ni plurales (Matemáticas = Matemática), y «Remediación», «Refuerzo» y «RE» se toman "
                "como equivalentes (p. ej. Remediación Matemáticas = Refuerzo Matemática).</div>",
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        fuente_d = fuente_horario("1. Horarios proporcionados por el Director", "_link_horario_director",
                                  "Excel con una hoja por grado/sección (HORA, LUNES … VIERNES).")
    with c2:
        fuente_t = fuente_horario("2. Horarios validados por el TGE", "_link_horario_tge",
                                  "Excel con una hoja por grado/sección (HORA, LUNES … VIERNES).")
    if not (fuente_d and fuente_t):
        st.caption("Cuando estén los dos archivos (link o archivo subido) se mostrará la comparación.")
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
    return df[df["codigo_ce"] != ""]

def guardar_registro(filas):
    llamar_registro("agregar", filas=[[str(x) for x in f] for f in filas])
    leer_registro.clear()

def filas_registro(libro, auto, estado, tipo):
    """Una fila por hoja comparada: Correcto / Inconsistente, cuántos datos y cuáles."""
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
                          hoja, "Inconsistente" if problemas else "Correcto", len(problemas),
                          " | ".join(problemas)[:4000]])
    return filas

def panel_registro(libro, auto, estado, codigo_ok):
    """Barra lateral: botón para guardar el resultado de esta revisión en el registro de supervisión."""
    st.sidebar.header("Registro para supervisión")
    if not registro_configurado():
        st.sidebar.caption("El registro para supervisión aún no está configurado en los Secrets.")
        return
    if not (auto and codigo_ok and estado):
        st.sidebar.caption("Cargue la autoevaluación del CE para poder registrar la revisión.")
        return
    tipo = st.session_state.get("tipo_revision", "Inicial")
    hecho = st.session_state.get("_registro_hecho")
    if hecho:
        st.sidebar.caption(f"✔ Ya registrada como «{hecho[0]}» ({hecho[1]}). Si cambió algo, puede registrar de "
                           "nuevo: supervisión usa el registro más reciente.")
    else:
        st.sidebar.caption(f"Revisión «{tipo}». Si corresponde, compare primero los horarios (hoja C4.2).")
    if st.sidebar.button(f"💾 Registrar revisión {tipo.lower()}", use_container_width=True):
        try:
            filas = filas_registro(libro, auto, estado, tipo)
            guardar_registro(filas)
            st.session_state["_registro_hecho"] = (tipo, filas[0][1])
            inconsistentes = sum(1 for f in filas if f[8] == "Inconsistente")
            st.sidebar.success(f"Registrada: {len(filas)} indicadores, {inconsistentes} con inconsistencias.")
        except Exception as e:
            st.sidebar.error(f"No se pudo registrar: {e}")

# B.7 Pestaña de supervisión: analítica del antes (inicial) y el después (corregida) ----------
COLORES_RESULTADO = {"Resuelta": "#548235", "Persiste": "#B42318", "Nueva inconsistencia": "#ED7D31",
                     "Sin revisión corregida": "#8497B0"}
SIMBOLO_RESULTADO = {"Correcto en ambas": "✅", "Resuelta": "❌→✅", "Persiste": "❌→❌", "Nueva inconsistencia": "✅→❌",
                     "Sin revisión corregida": "❌ (falta corregida)", "Correcto (sin revisión corregida)": "✅ (falta corregida)",
                     "Sin revisión inicial": "(solo corregida)"}

def es_supervisor():
    correo = str(st.user.get("email", "") or "").strip().lower()
    return bool(correo) and correo in lista_correos("correos_supervision")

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
    base = ["codigo_ce", "hoja", "nombre_ce", "indicador", "estado", "n_inconsistencias", "detalle", "fecha"]
    ini = ult[ult["tipo_revision"] == "Inicial"][base]
    cor = ult[ult["tipo_revision"] == "Corregida"][base]
    m = ini.merge(cor, on=["codigo_ce", "hoja"], how="outer", suffixes=("_ini", "_cor"))
    m["nombre_ce"] = m["nombre_ce_ini"].fillna(m["nombre_ce_cor"])
    m["indicador"] = m["indicador_ini"].fillna(m["indicador_cor"])
    def resultado(r):
        ei, ec = r["estado_ini"], r["estado_cor"]
        if pd.isna(ec):
            return "Sin revisión corregida" if ei == "Inconsistente" else "Correcto (sin revisión corregida)"
        if pd.isna(ei):
            return "Sin revisión inicial"
        if ei == "Inconsistente":
            return "Resuelta" if ec == "Correcto" else "Persiste"
        return "Nueva inconsistencia" if ec == "Inconsistente" else "Correcto en ambas"
    m["resultado"] = m.apply(resultado, axis=1) if len(m) else pd.Series(dtype=str)
    m["_o"] = m["indicador"].map(orden_indicador)
    return m.sort_values(["codigo_ce", "_o"]).drop(columns="_o").reset_index(drop=True)

def resumen_por_ce(ult, ad):
    filas = []
    for cod, g in ult.groupby("codigo_ce"):
        fila = {"Código CE": cod, "Centro escolar": g["nombre_ce"].iloc[0]}
        for tipo in TIPOS_REVISION:
            t = g[g["tipo_revision"] == tipo]
            ok = int((t["estado"] == "Correcto").sum())
            fila[f"Fecha {tipo.lower()}"] = t["fecha"].iloc[0] if len(t) else ""
            fila[f"Indicadores correctos ({tipo.lower()})"] = ok if len(t) else None
            fila[f"Indicadores con inconsistencia ({tipo.lower()})"] = int(len(t) - ok) if len(t) else None
            fila[f"% correctos ({tipo.lower()})"] = round(100 * ok / len(t), 1) if len(t) else None
        r = ad[ad["codigo_ce"] == cod]["resultado"]
        for clave in ("Resuelta", "Persiste", "Nueva inconsistencia"):
            fila[{"Resuelta": "Resueltas", "Persiste": "Persisten", "Nueva inconsistencia": "Nuevas"}[clave]] = int((r == clave).sum())
        filas.append(fila)
    df = pd.DataFrame(filas)
    for col in [c for c in df.columns if c.startswith("Indicadores ")]:
        df[col] = df[col].astype("Int64")                 # conteos sin decimales aunque falte una revisión
    return df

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
                     "Nuevas": int((r == "Nueva inconsistencia").sum())})
        filas.append(fila)
    return pd.DataFrame(filas)

def matriz_ce_indicador(ad):
    if ad.empty:
        return pd.DataFrame()
    t = ad.assign(CE=ad["codigo_ce"] + " — " + ad["nombre_ce"].fillna(""), s=ad["resultado"].map(SIMBOLO_RESULTADO))
    mat = t.pivot_table(index="CE", columns="indicador", values="s", aggfunc="first", fill_value="")
    return mat[sorted(mat.columns, key=orden_indicador)]

# Avance del proceso: qué CE del consolidado ya registraron su revisión inicial y su revisión corregida.
ESTADOS_AVANCE = {"Inicial y corregida": "#1F4E79", "Solo inicial (falta corregida)": "#9DC3E6",
                  "Solo corregida (falta inicial)": "#FFC000", "Sin registrar": "#D9D9D9"}
# Resultados que siguen pendientes de solución (para el mapa de calor y el top de CE).
PENDIENTES = {"Persiste": "#B42318", "Nueva inconsistencia": "#ED7D31", "Sin revisión corregida": "#F1A9A0"}
COLORES_MAPA = {"Correcto en ambas": "#A9D08E", "Resuelta": "#548235", "Correcto (sin revisión corregida)": "#E2EFDA",
                **PENDIENTES, "Sin revisión inicial": "#BFBFBF"}
RANGOS_CORRECTOS = ["0–49 %", "50–69 %", "70–89 %", "90–99 %", "100 %"]
COLORES_CAMBIO = {"Mejoró": "#548235", "Sin cambio": "#8497B0", "Empeoró": "#B42318"}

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

def rango_correctos(p):
    if p >= 100:
        return RANGOS_CORRECTOS[4]
    return RANGOS_CORRECTOS[0 if p < 50 else 1 if p < 70 else 2 if p < 90 else 3]

def excel_supervision(registro, ult, ad, por_ce, por_ind, matriz, avance):
    """Libro Excel con el avance, los resúmenes, el antes/después, la matriz, el registro completo y un gráfico."""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, PatternFill, Alignment
    salida = ad.rename(columns={"codigo_ce": "Código CE", "nombre_ce": "Centro escolar", "indicador": "Indicador",
                                "hoja": "Hoja", "fecha_ini": "Fecha inicial", "estado_ini": "Estado inicial",
                                "n_inconsistencias_ini": "Datos inconsistentes (inicial)", "detalle_ini": "Detalle inicial",
                                "fecha_cor": "Fecha corregida", "estado_cor": "Estado corregida",
                                "n_inconsistencias_cor": "Datos inconsistentes (corregida)", "detalle_cor": "Detalle corregida",
                                "resultado": "Resultado"})
    salida = salida[["Código CE", "Centro escolar", "Indicador", "Hoja", "Estado inicial", "Estado corregida", "Resultado",
                     "Datos inconsistentes (inicial)", "Datos inconsistentes (corregida)", "Fecha inicial",
                     "Fecha corregida", "Detalle inicial", "Detalle corregida"]]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        avance.to_excel(w, sheet_name="Avance por CE", index=False)
        por_ce.to_excel(w, sheet_name="Resumen por CE", index=False)
        por_ind.to_excel(w, sheet_name="Resumen por indicador", index=False)
        salida.to_excel(w, sheet_name="Antes y después", index=False)
        matriz.to_excel(w, sheet_name="Matriz CE x indicador")
        registro.to_excel(w, sheet_name="Registro completo", index=False)
        for ws in w.book.worksheets:                           # encabezados en azul y anchos legibles
            for c in ws[1]:
                c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E79")
                c.alignment = Alignment(wrap_text=True, vertical="top")
            for col in ws.columns:
                largo = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(60, max(10, largo + 2))
            ws.freeze_panes = "B2" if ws.title == "Matriz CE x indicador" else "A2"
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

def mostrar_supervision():
    import altair as alt
    alt.data_transformers.disable_max_rows()             # 194 CE × 20 indicadores supera el límite por defecto
    st.markdown("<div class='paso'><b>Supervisión · Registro de revisiones de los Centros Escolares</b>"
                "Antes = autoevaluación inicial (con posibles inconsistencias). Después = autoevaluación corregida "
                "por el equipo directivo. Se usa el registro más reciente de cada CE y tipo.</div>",
                unsafe_allow_html=True)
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
            st.dataframe(pendientes_reg, use_container_width=True, hide_index=True)
    if registro.empty:
        st.info("Aún no hay revisiones registradas para los CE seleccionados.")
        return
    ad = antes_despues(ult)
    por_ce, por_ind, matriz = resumen_por_ce(ult, ad), resumen_por_indicador(ult, ad), matriz_ce_indicador(ad)

    # Indicadores clave ---------------------------------------------------------------------------
    ini, cor = ult[ult["tipo_revision"] == "Inicial"], ult[ult["tipo_revision"] == "Corregida"]
    pct = lambda t: f"{100 * (t['estado'] == 'Correcto').mean():.0f} %" if len(t) else "—"
    r = ad["resultado"].value_counts()
    k = st.columns(6)
    k[0].metric("Indicadores correctos (inicial)", pct(ini))
    k[1].metric("Indicadores correctos (corregida)", pct(cor))
    k[2].metric("✅ Resueltas", int(r.get("Resuelta", 0)))
    k[3].metric("❌ Persisten", int(r.get("Persiste", 0)))
    k[4].metric("⚠️ Nuevas", int(r.get("Nueva inconsistencia", 0)))
    k[5].metric("⏳ Sin corregida", int(r.get("Sin revisión corregida", 0)))

    orden = sorted(ult["indicador"].unique(), key=orden_indicador)
    revision = alt.Scale(domain=["Inicial", "Corregida"], range=["#F1A9A0", "#1F4E79"])

    # % de CE con inconsistencia por indicador ------------------------------------------------------
    st.markdown("<div class='interes-titulo'>% de CE con inconsistencia por indicador: antes y después</div>",
                unsafe_allow_html=True)
    d = pd.concat([x for x in [por_ind[["Indicador", f"% CE con inconsistencia ({t.lower()})", f"CE con inconsistencia ({t.lower()})",
                            f"CE con revisión {t.lower()}"]].set_axis(["Indicador", "pct", "CE", "Evaluados"], axis=1)
                   .assign(Revisión=t).dropna(subset=["pct"]) for t in TIPOS_REVISION] if len(x)])
    st.altair_chart(alt.Chart(d).mark_bar().encode(
        x=alt.X("Indicador:N", sort=orden, title=None), xOffset=alt.XOffset("Revisión:N", sort=["Inicial", "Corregida"]),
        y=alt.Y("pct:Q", title="% de CE con inconsistencia", scale=alt.Scale(domain=[0, 100])),
        color=alt.Color("Revisión:N", scale=revision),
        tooltip=["Indicador", "Revisión", alt.Tooltip("pct:Q", title="% de CE"), alt.Tooltip("CE:Q", title="CE con inconsistencia"),
                 alt.Tooltip("Evaluados:Q", title="CE con esta revisión")]).properties(height=320),
        use_container_width=True)
    st.caption("El % se calcula sobre los CE que ya registraron cada revisión.")

    c1, c2 = st.columns(2)
    with c1:                                         # 100 %: qué pasó con las inconsistencias de cada indicador
        st.markdown("<div class='interes-titulo'>¿Qué pasó con las inconsistencias?</div>", unsafe_allow_html=True)
        d = ad[ad["resultado"].isin(COLORES_RESULTADO)].groupby(["indicador", "resultado"]).size().reset_index(name="Casos")
        if d.empty:
            st.caption("No hay inconsistencias registradas.")
        else:
            d["orden"] = d["resultado"].map(list(COLORES_RESULTADO).index)
            st.altair_chart(alt.Chart(d).mark_bar().encode(
                x=alt.X("indicador:N", sort=orden, title=None),
                y=alt.Y("Casos:Q", stack="normalize", axis=alt.Axis(format="%", title="% de las inconsistencias")),
                color=alt.Color("resultado:N", title="Resultado", legend=alt.Legend(orient="bottom", columns=2),
                                scale=alt.Scale(domain=list(COLORES_RESULTADO), range=list(COLORES_RESULTADO.values()))),
                order=alt.Order("orden:Q"),
                tooltip=["indicador", "resultado", "Casos"]).properties(height=320),
                use_container_width=True)
    with c2:                                         # top 15 CE con más inconsistencias pendientes
        st.markdown("<div class='interes-titulo'>15 CE con más inconsistencias pendientes</div>", unsafe_allow_html=True)
        p = ad[ad["resultado"].isin(PENDIENTES)]
        if p.empty:
            st.caption("Ningún CE tiene inconsistencias pendientes.")
        else:
            total = p.groupby("codigo_ce").size().sort_values(ascending=False, kind="stable").head(15)
            p = p[p["codigo_ce"].isin(total.index)]
            d = p.groupby(["codigo_ce", "resultado"]).size().reset_index(name="Indicadores")
            nombre = p.groupby("codigo_ce")["nombre_ce"].first()
            d["CE"] = [etiqueta_ce(c, nombre.get(c)) for c in d["codigo_ce"]]
            orden_top = [etiqueta_ce(c, nombre.get(c)) for c in total.index]
            st.altair_chart(alt.Chart(d).mark_bar().encode(
                y=alt.Y("CE:N", sort=orden_top, title=None, axis=alt.Axis(labelLimit=260)),
                x=alt.X("Indicadores:Q", title="Indicadores pendientes", axis=alt.Axis(tickMinStep=1)),
                color=alt.Color("resultado:N", title="Pendiente", legend=alt.Legend(orient="bottom", columns=2),
                                scale=alt.Scale(domain=list(PENDIENTES), range=list(PENDIENTES.values()))),
                tooltip=["CE", "resultado", "Indicadores"]).properties(height=max(160, 22 * len(orden_top))),
                use_container_width=True)
            st.caption("Pendiente = persiste, nueva o aún sin revisión corregida.")

    c1, c2 = st.columns(2)
    col_i, col_c = "% correctos (inicial)", "% correctos (corregida)"
    with c1:                                         # dispersión: cada punto es un CE (o varios con el mismo valor)
        st.markdown("<div class='interes-titulo'>Antes vs después por CE</div>", unsafe_allow_html=True)
        d = por_ce.dropna(subset=[col_i, col_c]) if len(por_ce) else por_ce
        if d.empty:
            st.caption("Aún no hay CE con revisión inicial y corregida.")
        else:
            d = d.assign(x=d[col_i], y=d[col_c], Cambio=[("Mejoró" if b > a else "Empeoró" if b < a else "Sin cambio")
                                                         for a, b in zip(d[col_i], d[col_c])])
            d = d.groupby(["x", "y", "Cambio"]).agg(
                CE=("Código CE", "size"),
                Centros=("Código CE", lambda s: ", ".join(s.head(6)) + (f" y {len(s) - 6} más" if len(s) > 6 else ""))
            ).reset_index()
            diagonal = alt.Chart(pd.DataFrame({"x": [0, 100], "y": [0, 100]})).mark_line(
                strokeDash=[5, 4], color="#8497B0").encode(x="x:Q", y="y:Q")
            puntos = alt.Chart(d).mark_circle(opacity=0.75, stroke="white", strokeWidth=1).encode(
                x=alt.X("x:Q", title="% de indicadores correctos (inicial)", scale=alt.Scale(domain=[0, 100])),
                y=alt.Y("y:Q", title="% de indicadores correctos (corregida)", scale=alt.Scale(domain=[0, 100])),
                size=alt.Size("CE:Q", title="CE", scale=alt.Scale(range=[60, 900]), legend=alt.Legend(orient="bottom")),
                color=alt.Color("Cambio:N", title=None, legend=alt.Legend(orient="bottom"),
                                scale=alt.Scale(domain=list(COLORES_CAMBIO), range=list(COLORES_CAMBIO.values()))),
                tooltip=[alt.Tooltip("x:Q", title="% inicial"), alt.Tooltip("y:Q", title="% corregida"),
                         alt.Tooltip("CE:Q", title="N.° de CE"), alt.Tooltip("Centros:N", title="Códigos")])
            st.altair_chart((diagonal + puntos).properties(height=340), use_container_width=True)
            st.caption("Sobre la línea punteada: el CE mejoró; en la línea: sin cambio; debajo: empeoró. "
                       "Un punto más grande reúne varios CE con los mismos valores.")
    with c2:                                         # histograma: cómo se distribuyen los CE antes y después
        st.markdown("<div class='interes-titulo'>CE según su % de indicadores correctos</div>", unsafe_allow_html=True)
        filas = [(t, rango_correctos(v)) for t in TIPOS_REVISION for v in
                 (por_ce[f"% correctos ({t.lower()})"].dropna() if len(por_ce) else [])]
        if not filas:
            st.caption("Sin datos.")
        else:
            d = pd.DataFrame(filas, columns=["Revisión", "Rango"]).value_counts().reset_index(name="CE")
            st.altair_chart(alt.Chart(d).mark_bar().encode(
                x=alt.X("Rango:N", sort=RANGOS_CORRECTOS, title="% de indicadores correctos", axis=alt.Axis(labelAngle=0)),
                xOffset=alt.XOffset("Revisión:N", sort=["Inicial", "Corregida"]),
                y=alt.Y("CE:Q", title="N.° de CE", axis=alt.Axis(tickMinStep=1)),
                color=alt.Color("Revisión:N", scale=revision, legend=alt.Legend(orient="bottom")),
                tooltip=["Revisión", "Rango", "CE"]).properties(height=340), use_container_width=True)
            st.caption("Si la corrección funciona, las barras azules se concentran a la derecha.")

    # Mapa de calor CE × indicador -------------------------------------------------------------------
    st.markdown("<div class='interes-titulo'>Mapa por CE e indicador</div>", unsafe_allow_html=True)
    n_pend = ad[ad["resultado"].isin(PENDIENTES)].groupby("codigo_ce").size()
    t = ad.assign(CE=[etiqueta_ce(c, n) for c, n in zip(ad["codigo_ce"], ad["nombre_ce"])],
                  pend=ad["codigo_ce"].map(n_pend).fillna(0).astype(int))
    n_ce = t["codigo_ce"].nunique()
    solo = st.toggle("Mostrar solo los CE con inconsistencias pendientes", value=n_ce > 30, key="sup_solo_pend")
    if solo:
        t = t[t["pend"] > 0]
    if t.empty:
        st.caption("Ningún CE tiene inconsistencias pendientes.")
    else:
        orden_ce = (t.drop_duplicates("codigo_ce").assign(_l=lambda x: x["codigo_ce"].str.len())
                    .sort_values(["pend", "_l", "codigo_ce"], ascending=[False, True, True])["CE"].tolist())
        t = t.assign(Inicial=t["estado_ini"].fillna("—"), Corregida=t["estado_cor"].fillna("—"))
        st.altair_chart(alt.Chart(t).mark_rect(stroke="white", strokeWidth=1).encode(
            x=alt.X("indicador:N", sort=orden, title=None, axis=alt.Axis(orient="top", labelAngle=-90)),
            y=alt.Y("CE:N", sort=orden_ce, title=None, axis=alt.Axis(labelLimit=260)),
            color=alt.Color("resultado:N", title="Resultado", legend=alt.Legend(orient="bottom", columns=4),
                            scale=alt.Scale(domain=list(COLORES_MAPA), range=list(COLORES_MAPA.values()))),
            tooltip=["CE", alt.Tooltip("indicador:N", title="Indicador"), "Inicial", "Corregida",
                     alt.Tooltip("resultado:N", title="Resultado"), alt.Tooltip("pend:Q", title="Pendientes del CE")]
        ).properties(height=max(120, 17 * len(orden_ce))), use_container_width=True)
        st.caption("Ordenado de más a menos pendientes. Las columnas con mucho rojo señalan indicadores que a los CE les "
                   "cuesta reportar bien.")
    with st.expander("Matriz en tabla (símbolos)"):
        st.caption("✅ correcto en ambas · ❌→✅ resuelta · ❌→❌ persiste · ✅→❌ nueva inconsistencia · "
                   "«falta corregida» = aún no se registró la autoevaluación corregida.")
        st.dataframe(matriz, use_container_width=True)
    with st.expander("Resumen por CE"):
        st.dataframe(por_ce, use_container_width=True, hide_index=True)
    with st.expander("Resumen por indicador"):
        st.dataframe(por_ind, use_container_width=True, hide_index=True)
    with st.expander("Detalle de cada indicador (antes y después)"):
        st.dataframe(ad[["codigo_ce", "nombre_ce", "indicador", "estado_ini", "estado_cor", "resultado", "detalle_ini",
                         "detalle_cor"]].rename(columns={"codigo_ce": "Código CE", "nombre_ce": "Centro escolar",
                                                         "indicador": "Indicador", "estado_ini": "Inicial",
                                                         "estado_cor": "Corregida", "resultado": "Resultado",
                                                         "detalle_ini": "Detalle inicial", "detalle_cor": "Detalle corregida"}),
                     use_container_width=True, hide_index=True)
    st.download_button("Exportar a Excel", excel_supervision(registro, ult, ad, por_ce, por_ind, matriz, avance),
                       f"supervision_autoevaluacion_{dt.datetime.now(ZONA_HORARIA):%Y%m%d_%H%M}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       icon=":material/download:", type="primary")


# =====================================================================
# PARTE C · EJECUCIÓN
# =====================================================================
def main():
    st.set_page_config(page_title="Ejercitación modelada y autónoma: Autoevaluación", page_icon="📊",
                       layout="wide", initial_sidebar_state="auto")   # en celular la barra lateral empieza cerrada
    aplicar_estilos()
    st.markdown("<div class='cabecera'>Ejercitación modelada y autónoma: Autoevaluación"
                "<span>Diagnóstico de directores · Visualizador de datos</span></div>", unsafe_allow_html=True)
    if not pedir_inicio_sesion():           # paso 1: cuenta de Google
        return
    if not verificar_correo():              # paso 1b: la cuenta debe estar en correos_autorizados
        return
    if not pedir_contrasena():              # paso 2: contraseña de acceso
        return
    if es_supervisor():                     # pestaña extra solo para los correos de supervisión
        seccion = st.sidebar.radio("Sección", ["📄 Revisión del CE", "📊 Supervisión"], key="seccion")
        if seccion == "📊 Supervisión":
            mostrar_supervision()
            return
    libro, auto, nombre_auto = elegir_archivo()   # paso 3: indicadores (1) y autoevaluación (2)
    if not libro:
        return
    if libro["centro"]:
        st.markdown(f"<div class='centro'>{esc(libro['centro'])}</div>", unsafe_allow_html=True)
    consolidado = obtener_consolidado()     # verificación de datos de interés (opcional)
    verif = verificar_con_consolidado(libro, consolidado) if consolidado else None
    codigo_ok = False
    if auto:
        codigo_ok, nombre_ok = concordancia_autoevaluacion(libro, auto)
        mostrar_concordancia(libro, auto, nombre_auto, codigo_ok, nombre_ok)
    def comparar():                         # None = no hay autoevaluación del mismo CE
        return (comparar_autoevaluacion(libro, auto, consolidado, st.session_state.get("_resultado_horarios"))
                if auto and codigo_ok else None)
    comparacion = comparar()
    estado = concordancia_por_hoja(libro, verif, comparacion) if (verif or (auto and codigo_ok)) else {}
    if estado:                              # resumen: se abre solo al obtener los resultados y con un botón
        if st.sidebar.button("📋 Resumen de concordancia", use_container_width=True):
            ventana_resumen(libro, estado, verif, comparacion, consolidado, auto if codigo_ok else None)
        elif not st.session_state.get("_resumen_visto"):
            st.session_state["_resumen_visto"] = True
            ventana_resumen(libro, estado, verif, comparacion, consolidado, auto if codigo_ok else None)
    panel_registro(libro, auto, estado, codigo_ok)   # guarda el resultado para la pestaña de supervisión
    nombre = elegir_hoja(libro, estado)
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
