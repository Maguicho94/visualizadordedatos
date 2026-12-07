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
import os, re, io, html, unicodedata, datetime as dt
import openpyxl
import pandas as pd
import requests
import streamlit as st
from openpyxl.utils import get_column_letter, range_boundaries

CARPETA = os.path.dirname(os.path.abspath(__file__))
ARCHIVO_EJEMPLO = os.path.join(CARPETA, "12345-CENTRO ESCOLAR CIPOTES- INDICADORES.xlsx")

HOJA_DESCRIPCION = "Descripción Completa"       # hoja de indicadores (si no existe, se busca sola; p. ej. «Descripción Rúbrica»)
ETIQUETAS_IGNORAR = {"mes2", "subject", "valores"}  # restos de tablas dinámicas que no aportan
FILAS_BUSQUEDA_ENCABEZADO = 10                  # filas iniciales donde se busca el encabezado
ALTO_TEXTO_METRICA = 150                        # alto (px) de "Métrica disponible" y "Cálculo"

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

def leer_datos_interes(hoja):
    """Lista de (título, valor en texto, dirección de la celda, descripción) según DATOS_INTERES."""
    conf = DATOS_INTERES.get(hoja["nombre"])
    if not conf:
        return []
    grid, datos = hoja["grid"], []
    def valor(f, c):
        return grid[f - 1][c - 1] if f <= len(grid) and c <= len(grid[0]) else None
    def texto_valor(v, formato, sufijo):
        if es_numero(v) and formato == "fraccion":
            return formatear(round(v * 100, 2)) + "%"
        t = formatear(v)
        return t + sufijo if t and es_numero(v) else t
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
@st.cache_data(show_spinner="Leyendo el Excel…")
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
        if r.ok and r.content[:2] == b"PK":            # un .xlsx es un ZIP: empieza con "PK"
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

def pedir_inicio_sesion():
    """Paso 1: exige entrar con una cuenta de Google. Devuelve True si el usuario ya inició sesión."""
    if not login_configurado():
        st.error("El inicio de sesión con Google aún no está configurado. Agregue la sección [auth] "
                 "en los *Secrets* de la app (vea el archivo `secrets_ejemplo.toml`).")
        return False
    if st.user.get("is_logged_in", False):
        st.sidebar.markdown(f"<div class='usuario'>👤 {esc(st.user.get('name', ''))}<br>"
                            f"<span>{esc(st.user.get('email', ''))}</span></div>", unsafe_allow_html=True)
        st.sidebar.button("Cerrar sesión", on_click=st.logout, use_container_width=True)
        return True
    st.markdown("<div class='paso'><b>Paso 1 · Iniciar sesión</b>"
                "Ingrese con su cuenta de Gmail (Google) para continuar.</div>", unsafe_allow_html=True)
    st.button("Iniciar sesión con Google", on_click=st.login, type="primary", icon=":material/login:")
    return False

def elegir_archivo():
    """Paso 2: subir el .xlsx o pegar el link de Drive. El libro cargado queda guardado en la sesión;
    en la barra lateral aparece el botón «Cambiar archivo» para elegir otro."""
    if st.session_state.get("libro"):
        libro = st.session_state["libro"]
        st.sidebar.header("Archivo de datos")
        st.sidebar.caption(libro["ruta"])
        if st.sidebar.button("Cambiar archivo", use_container_width=True):
            del st.session_state["libro"]
            st.rerun()
        return libro
    st.markdown("<div class='paso'><b>Paso 2 · Archivo de datos</b>"
                "Suba el archivo Excel (.xlsx) o escriba el link del archivo en Google Drive.</div>",
                unsafe_allow_html=True)
    opciones = ["Subir archivo", "Link de Google Drive"]
    if os.path.exists(ARCHIVO_EJEMPLO):
        opciones.append("Archivo de ejemplo")
    origen = st.radio("Origen del Excel", opciones, horizontal=True, label_visibility="collapsed")
    libro = None
    try:
        if origen == "Subir archivo":
            subido = st.file_uploader("Excel (.xlsx)", type=["xlsx", "xlsm"])
            if subido:
                libro = cargar_libro(subido.getvalue(), subido.name)
        elif origen == "Link de Google Drive":
            link = st.text_input("Link del archivo en Google Drive",
                                 placeholder="https://drive.google.com/file/d/…")
            st.caption("El archivo debe estar compartido como «Cualquier persona con el enlace».")
            if link.strip():
                libro = cargar_libro(descargar_de_drive(link.strip()), "Google Drive")
        elif st.button("Abrir archivo de ejemplo"):
            with open(ARCHIVO_EJEMPLO, "rb") as f:
                libro = cargar_libro(f.read(), os.path.basename(ARCHIVO_EJEMPLO))
    except Exception as e:
        st.error(str(e))
    if libro:
        st.session_state["libro"] = libro
        st.rerun()
    return None

def _sincronizar(origen, destino):
    st.session_state[destino] = st.session_state[origen]

def elegir_hoja(libro):
    """Lista de hojas en la barra lateral y, en celulares, un selector arriba de la ficha.
    Ambos controles están sincronizados."""
    nombres = list(libro["hojas"])
    if st.session_state.get("hoja_lateral") not in nombres:
        st.session_state["hoja_lateral"] = st.session_state["hoja_movil"] = nombres[0]
    etiqueta = lambda n: f"{n}  ({len(libro['hojas'][n]['filas'])})"
    st.sidebar.header("Hojas del archivo")
    st.sidebar.radio("Hoja", nombres, key="hoja_lateral", label_visibility="collapsed", format_func=etiqueta,
                     on_change=_sincronizar, args=("hoja_lateral", "hoja_movil"))
    with st.container(key="nav_movil"):
        st.selectbox("Hoja", nombres, key="hoja_movil", format_func=etiqueta,
                     on_change=_sincronizar, args=("hoja_movil", "hoja_lateral"))
    return st.session_state["hoja_lateral"]

# B.3 Ficha del indicador ----------------------------------------------------
def mostrar_ficha(libro, hoja):
    cod = codigo_de_hoja(hoja["nombre"])
    ind = libro["indicadores"].get(cod) if cod else None
    if not ind:
        st.markdown(f"<p class='ind-titulo'>{esc(hoja['nombre'])}</p>"
                    f"<p class='ind-info'>{esc(' · '.join(hoja['notas'][:2]) or 'Hoja de datos')}</p>",
                    unsafe_allow_html=True)
        if hoja["nombre"] in DATOS_INTERES:
            mostrar_datos_interes(hoja)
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

    mostrar_datos_interes(hoja)

def mostrar_datos_interes(hoja):
    st.markdown("<div class='interes-titulo'>Datos de interés para autoevaluación</div>", unsafe_allow_html=True)
    datos = leer_datos_interes(hoja)
    if not datos:
        st.markdown("<div class='pendiente'>Pendiente: aún no se han definido los datos de interés "
                    "para esta hoja.</div>", unsafe_allow_html=True)
        return
    tarjetas = "".join(
        f"<div class='tarjeta'><div class='t'>{esc(t)}</div>"
        + (f"<div class='d'>{esc(d)}</div>" if d else "")
        + f"<div class='v{' largo' if len(v) > 14 else ''}'>{esc(v)}</div><div class='c'>{'celda ' + esc(c) if c else 'dato por completar'}</div></div>"
        for t, v, c, d in datos)
    st.markdown(f"<div class='tarjetas'>{tarjetas}</div>", unsafe_allow_html=True)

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
    libro = elegir_archivo()                # paso 2: archivo .xlsx o link de Drive
    if not libro:
        return
    if libro["centro"]:
        st.markdown(f"<div class='centro'>{esc(libro['centro'])}</div>", unsafe_allow_html=True)
    nombre = elegir_hoja(libro)
    hoja = libro["hojas"][nombre]
    mostrar_ficha(libro, hoja)
    mostrar_tabla(hoja)

main()
