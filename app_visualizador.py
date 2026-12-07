# =====================================================================
# VISUALIZADOR DE DATOS – DIAGNÓSTICO DE DIRECTORES (prototipo v1)
# Lee un libro de Excel y muestra cada hoja en una ventana amigable.
# =====================================================================

# =====================================================================
# PARTE 0 · CONFIGURACIÓN
# =====================================================================
import os, re, unicodedata, datetime as dt
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

CARPETA = r"C:\Users\mauri\OneDrive\Documents\Auditor Educativo\Programas\Visualizador de datos diagnostico directores"
ARCHIVO_EXCEL = os.path.join(CARPETA, "12345-CENTRO ESCOLAR CIPOTES- INDICADORES.xlsx")

HOJA_DESCRIPCION = "Descripción Completa"       # hoja de indicadores (si no existe, se busca sola; p. ej. «Descripción Rúbrica»)
ETIQUETAS_IGNORAR = {"mes2", "subject", "valores"}  # restos de tablas dinámicas que no aportan
FILAS_BUSQUEDA_ENCABEZADO = 10                  # filas iniciales donde se busca el encabezado
ANCHO_MIN_COL, ANCHO_MAX_COL = 70, 260          # ancho de columnas (px)
TEXTO_METRICA_LINEAS = 5                        # alto (líneas) de "Métrica disponible" y "Cálculo"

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

# Cerrar la ventana automáticamente (solo para pruebas; 0 = no cerrar)
CERRAR_AUTOMATICO_MS = int(os.environ.get("VISOR_AUTOCERRAR_MS", "0"))

COLORES = {
    "fondo": "#F4F6F9", "panel": "#FFFFFF", "primario": "#1F4E79",
    "primario_claro": "#DCE6F2", "texto": "#1E2A38", "texto_suave": "#5B6B7C",
    "fila_par": "#FFFFFF", "fila_impar": "#F2F6FB", "seleccion": "#FFE699",
    "nivel1": "#F8CBAD", "nivel2": "#FFE699", "nivel3": "#C6E0B4", "nivel4": "#A9D08E",
}
FUENTE = "Segoe UI"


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

# A.6 Carga completa del libro --------------------------------------------
def cargar_libro(ruta):
    wb_val = openpyxl.load_workbook(ruta, data_only=True)
    wb_form = openpyxl.load_workbook(ruta, data_only=False)
    hojas = {}
    for ws in wb_val.worksheets:
        hoja = construir_hoja(ws.title, ws, wb_form[ws.title])
        if hoja:
            hojas[ws.title] = hoja
    desc = buscar_hoja_descripcion(hojas)
    return {"ruta": ruta, "hojas": hojas, "centro": nombre_centro(hojas, desc),
            "indicadores": leer_indicadores(desc)}


# =====================================================================
# PARTE B · INTERFAZ (ventana principal)
# =====================================================================
class VisorExcel(tk.Tk):

    # B.1 Construcción de la ventana ------------------------------------
    def __init__(self, libro):
        super().__init__()
        self.libro, self.hoja, self.filas_visibles, self.cols_vis = libro, None, [], []
        self.col_sel, self.orden_desc = None, False
        self.title("Visualizador de datos – Diagnóstico de directores")
        self.geometry("1400x820")
        try:
            self.state("zoomed")                       # abrir maximizada (Windows)
        except tk.TclError:
            pass
        self.configure(bg=COLORES["fondo"])
        self._estilos()
        self._cabecera()
        cuerpo = tk.PanedWindow(self, orient="horizontal", bg=COLORES["fondo"], sashwidth=6, bd=0)
        cuerpo.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        cuerpo.add(self._panel_hojas(cuerpo), minsize=230)
        cuerpo.add(self._panel_central(cuerpo), minsize=600, stretch="always")
        self.estado = tk.Label(self, anchor="w", bg=COLORES["primario_claro"], fg=COLORES["texto"],
                               font=(FUENTE, 9), padx=10)
        self.estado.pack(fill="x", side="bottom")
        self._llenar_lista_hojas()

    def _estilos(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure("Treeview", font=(FUENTE, 10), rowheight=26, background=COLORES["panel"],
                     fieldbackground=COLORES["panel"], foreground=COLORES["texto"])
        st.configure("Treeview.Heading", font=(FUENTE, 9, "bold"), background=COLORES["primario"],
                     foreground="white", relief="flat", padding=(4, 6))
        st.map("Treeview.Heading", background=[("active", "#2E6DA4")])
        st.map("Treeview", background=[("selected", COLORES["seleccion"])],
               foreground=[("selected", COLORES["texto"])])
        st.configure("Hojas.Treeview", font=(FUENTE, 10), rowheight=28)
        st.configure("TButton", font=(FUENTE, 9), padding=(8, 4))

    def _cabecera(self):
        barra = tk.Frame(self, bg=COLORES["primario"])
        barra.pack(fill="x")
        tk.Label(barra, text="Diagnóstico de directores · Visualizador de datos", bg=COLORES["primario"],
                 fg="white", font=(FUENTE, 15, "bold"), padx=14, pady=8).pack(side="left")
        ttk.Button(barra, text="Abrir otro Excel…", command=self._abrir_otro).pack(side="right", padx=12)
        self.lbl_centro = tk.Label(self, text=self.libro["centro"], bg=COLORES["fondo"],
                                   fg=COLORES["primario"], font=(FUENTE, 11, "bold"), anchor="w", padx=14, pady=6)
        self.lbl_centro.pack(fill="x")

    # B.2 Panel izquierdo: lista de hojas -------------------------------
    def _panel_hojas(self, padre):
        marco = tk.Frame(padre, bg=COLORES["panel"])
        tk.Label(marco, text="Hojas del archivo", bg=COLORES["panel"], fg=COLORES["texto"],
                 font=(FUENTE, 11, "bold"), anchor="w", padx=8, pady=6).pack(fill="x")
        self.lista = ttk.Treeview(marco, columns=("filas",), show="tree headings", style="Hojas.Treeview",
                                  selectmode="browse")
        self.lista.heading("#0", text="Hoja")
        self.lista.heading("filas", text="Filas")
        self.lista.column("#0", width=190)
        self.lista.column("filas", width=48, anchor="center")
        sb = ttk.Scrollbar(marco, orient="vertical", command=self.lista.yview)
        self.lista.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.lista.pack(fill="both", expand=True)
        self.lista.bind("<<TreeviewSelect>>", lambda e: self._mostrar_hoja(self.lista.selection()[0]))
        return marco

    def _llenar_lista_hojas(self):
        self.lista.delete(*self.lista.get_children())
        for nombre, hoja in self.libro["hojas"].items():
            self.lista.insert("", "end", iid=nombre, text=nombre, values=(len(hoja["filas"]),))
        if self.libro["hojas"]:
            primera = next(iter(self.libro["hojas"]))
            self.lista.selection_set(primera)

    # B.3 Panel central: ficha del indicador + tabla --------------------
    def _panel_central(self, padre):
        marco = tk.Frame(padre, bg=COLORES["fondo"])
        self.ficha = tk.Frame(marco, bg=COLORES["panel"], highlightbackground=COLORES["primario_claro"],
                              highlightthickness=1)
        self.ficha.pack(fill="x", pady=(0, 6))
        self.lbl_titulo = tk.Label(self.ficha, bg=COLORES["panel"], fg=COLORES["primario"],
                                   font=(FUENTE, 13, "bold"), anchor="w", padx=10, pady=4)
        self.lbl_titulo.pack(fill="x")
        self.lbl_info = tk.Label(self.ficha, bg=COLORES["panel"], fg=COLORES["texto_suave"], font=(FUENTE, 9),
                                 anchor="w", justify="left", padx=10, wraplength=760)
        self.lbl_info.pack(fill="x")
        self.metricas = tk.Frame(self.ficha, bg=COLORES["panel"])
        self.metricas.pack(fill="x", padx=10, pady=(4, 2))
        self.txt_disponible = self._recuadro_texto(self.metricas, "Métrica disponible", 0)
        self.txt_calculo = self._recuadro_texto(self.metricas, "Cálculo de la métrica para la autoevaluación", 1)
        self.metricas.columnconfigure(0, weight=1, uniform="met")
        self.metricas.columnconfigure(1, weight=1, uniform="met")
        self.rubrica = tk.Frame(self.ficha, bg=COLORES["panel"])
        self.rubrica.pack(fill="x", padx=10, pady=(2, 8))
        self.interes = tk.Frame(self.ficha, bg=COLORES["panel"])
        tk.Label(self.interes, text="Datos de interés para autoevaluación", bg=COLORES["panel"],
                 fg=COLORES["primario"], font=(FUENTE, 11, "bold"), anchor="w").pack(fill="x")
        self.interes_datos = tk.Frame(self.interes, bg=COLORES["panel"])
        self.interes_datos.pack(fill="x", pady=(2, 0))

        herr = tk.Frame(marco, bg=COLORES["fondo"])
        herr.pack(fill="x", pady=(0, 4))
        tk.Label(herr, text="Buscar:", bg=COLORES["fondo"], font=(FUENTE, 10)).pack(side="left")
        self.var_buscar = tk.StringVar()
        self.var_buscar.trace_add("write", lambda *a: self._filtrar())
        ttk.Entry(herr, textvariable=self.var_buscar, width=32).pack(side="left", padx=6)
        ttk.Button(herr, text="Limpiar", command=lambda: self.var_buscar.set("")).pack(side="left")
        ttk.Button(herr, text="Ordenar columna ↓↑", command=self._ordenar).pack(side="left", padx=6)
        self.var_ocultar_vacias = tk.BooleanVar(value=True)
        ttk.Checkbutton(herr, text="Ocultar columnas vacías", variable=self.var_ocultar_vacias,
                        command=self._redibujar).pack(side="left", padx=6)

        tabla = tk.Frame(marco, bg=COLORES["panel"])
        tabla.pack(fill="both", expand=True)
        self.tabla = ttk.Treeview(tabla, show="headings", selectmode="browse")
        sy = ttk.Scrollbar(tabla, orient="vertical", command=self.tabla.yview)
        sx = ttk.Scrollbar(tabla, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")
        self.tabla.pack(fill="both", expand=True)
        self.tabla.tag_configure("par", background=COLORES["fila_par"])
        self.tabla.tag_configure("impar", background=COLORES["fila_impar"])
        self.tabla.bind("<ButtonRelease-1>", self._clic_tabla)
        return marco

    def _recuadro_texto(self, padre, titulo, columna):
        """Recuadro con título y texto de solo lectura (con barra si el texto es largo)."""
        caja = tk.Frame(padre, bg=COLORES["primario_claro"], padx=1, pady=1)
        caja.grid(row=0, column=columna, sticky="nsew", padx=(0 if columna == 0 else 3, 3 if columna == 0 else 0))
        tk.Label(caja, text=titulo, bg=COLORES["primario_claro"], fg=COLORES["primario"],
                 font=(FUENTE, 9, "bold"), anchor="w", padx=6, pady=2).pack(fill="x")
        interior = tk.Frame(caja, bg=COLORES["panel"])
        interior.pack(fill="both", expand=True)
        txt = tk.Text(interior, wrap="word", height=TEXTO_METRICA_LINEAS, font=(FUENTE, 9), bg=COLORES["panel"],
                      fg=COLORES["texto"], relief="flat", padx=6, pady=4, width=10)
        sb = ttk.Scrollbar(interior, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set, state="disabled")
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        return txt

    def _mostrar_datos_interes(self):
        """Tarjetas con los datos clave de la hoja (debajo de los niveles 1–4)."""
        for w in self.interes_datos.winfo_children():
            w.destroy()
        self.interes_datos.configure(height=1)
        datos = leer_datos_interes(self.hoja)
        if not datos:
            tk.Label(self.interes_datos, text="Pendiente: aún no se han definido los datos de interés para esta hoja.",
                     bg=COLORES["panel"], fg=COLORES["texto_suave"], font=(FUENTE, 9, "italic"),
                     anchor="w").pack(fill="x")
            return
        for titulo, valor, celda, descripcion in datos:
            t = tk.Frame(self.interes_datos, bg=COLORES["primario_claro"], padx=8, pady=4)
            t.pack(side="left", fill="both", expand=True, padx=2)
            tk.Label(t, text=titulo, bg=COLORES["primario_claro"], fg=COLORES["texto_suave"],
                     font=(FUENTE, 9, "bold"), wraplength=230, justify="center").pack()
            if descripcion:
                tk.Label(t, text=descripcion, bg=COLORES["primario_claro"], fg=COLORES["texto_suave"],
                         font=(FUENTE, 8, "italic"), wraplength=260, justify="center").pack()
            tk.Label(t, text=valor, bg=COLORES["primario_claro"], fg=COLORES["primario"],
                     font=(FUENTE, 15 if len(valor) <= 14 else 10, "bold"), wraplength=230,
                     justify="center").pack()
            tk.Label(t, text=f"celda {celda}" if celda else "dato por completar", bg=COLORES["primario_claro"], fg=COLORES["texto_suave"],
                     font=(FUENTE, 7)).pack()

    def _poner_texto(self, widget, texto):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", texto or "—")
        widget.configure(state="disabled")

    # B.4 Mostrar una hoja ----------------------------------------------
    def _mostrar_hoja(self, nombre):
        self.hoja = None                                # evita refrescos a medio cambiar
        self.var_buscar.set("")
        self.hoja = self.libro["hojas"][nombre]
        self.col_sel, self.orden_desc = None, False
        self._ficha_indicador()
        self._redibujar()
    def _ficha_indicador(self):
        for w in self.rubrica.winfo_children():
            w.destroy()
        self.rubrica.configure(height=1)                # que no quede espacio vacío si no hay rúbrica
        h = self.hoja
        cod = codigo_de_hoja(h["nombre"])
        ind = self.libro["indicadores"].get(cod) if cod else None
        if ind:
            claves = list(ind.keys())
            sub = next((ind[k] for k in claves if "subcategoria" in quitar_acentos(k)), "")
            met = next((ind[k] for k in claves if quitar_acentos(k) == "metrica"), "")
            comp = next((ind[k] for k in claves if "componente" in quitar_acentos(k)), "")
            disp = next((ind[k] for k in claves if "metrica disponible" in quitar_acentos(k)), "")
            calc = next((ind[k] for k in claves if "calculo de la metrica" in quitar_acentos(k)), "")
            self.lbl_titulo.config(text=f"{cod} · {formatear(sub)}")
            self.lbl_info.config(text=f"Componente del PME: {formatear(comp)}    |    Código: {cod}    |    "
                                      f"Métrica: {formatear(met)}")
            self._poner_texto(self.txt_disponible, formatear(disp))
            self._poner_texto(self.txt_calculo, formatear(calc))
            self.metricas.pack(fill="x", padx=10, pady=(4, 2), before=self.rubrica)
            self.interes.pack(fill="x", padx=10, pady=(0, 8), after=self.rubrica)
            self._mostrar_datos_interes()
            for n in ("1", "2", "3", "4"):
                if n in ind and not vacio(ind[n]):
                    tk.Label(self.rubrica, text=f"Nivel {n}\n{formatear(ind[n])}", bg=COLORES[f"nivel{n}"],
                             fg=COLORES["texto"], font=(FUENTE, 8), justify="left", anchor="nw",
                             wraplength=185, padx=6, pady=4).pack(side="left", fill="both", expand=True, padx=2)
        else:
            self.metricas.pack_forget()
            self.interes.pack_forget()
            self.lbl_titulo.config(text=h["nombre"])
            notas = " · ".join(h["notas"][:2])
            self.lbl_info.config(text=notas if notas else "Hoja de datos")

    def _columnas_visibles(self):
        h = self.hoja
        if not self.var_ocultar_vacias.get():
            return list(range(len(h["columnas"])))
        return [j for j in range(len(h["columnas"]))
                if any(not vacio(f["valores"][j]) for f in h["filas"]) or not h["filas"]]

    def _redibujar(self):
        if not self.hoja:
            return
        h = self.hoja
        self.cols_vis = self._columnas_visibles()
        ids = ["fila"] + [f"c{j}" for j in self.cols_vis]
        self.tabla.delete(*self.tabla.get_children())
        self.tabla.configure(columns=ids)
        self.tabla.heading("fila", text="Fila", command=lambda: None)
        self.tabla.column("fila", width=46, minwidth=40, anchor="center", stretch=False)
        for j in self.cols_vis:
            col = h["columnas"][j]
            titulo = col["nombre"] if len(col["nombre"]) <= 38 else col["nombre"][:36] + "…"
            self.tabla.heading(f"c{j}", text=f"{col['letra']} · {titulo}",
                               command=lambda j=j: self._clic_encabezado(j))
            largo = max([len(titulo) + 4] + [len(formatear(f["valores"][j])) for f in h["filas"][:200]])
            numerica = all(es_numero(f["valores"][j]) or vacio(f["valores"][j]) for f in h["filas"])
            self.tabla.column(f"c{j}", width=max(ANCHO_MIN_COL, min(ANCHO_MAX_COL, largo * 7)),
                              minwidth=50, anchor="center" if numerica else "w", stretch=False)
        self._filtrar()

    def _filtrar(self):
        if not self.hoja:
            return
        h, q = self.hoja, quitar_acentos(self.var_buscar.get().strip())
        self.filas_visibles = [f for f in h["filas"]
                               if not q or any(q in quitar_acentos(formatear(v)) for v in f["valores"])]
        self._pintar_filas()

    def _pintar_filas(self):
        self.tabla.delete(*self.tabla.get_children())
        for k, f in enumerate(self.filas_visibles):
            vals = [f["excel"]] + [formatear(f["valores"][j]) .replace("\n", " ") for j in self.cols_vis]
            self.tabla.insert("", "end", iid=str(k), values=vals, tags=("par" if k % 2 == 0 else "impar",))
        self._actualizar_estado()

    def _actualizar_estado(self):
        total = len(self.hoja["filas"])
        texto = (f"  Hoja: {self.hoja['nombre']}   |   Filas mostradas: {len(self.filas_visibles)} de {total}"
                 f"   |   Columnas: {len(self.cols_vis)}")
        if self.col_sel is not None:
            col = self.hoja["columnas"][self.col_sel]
            texto += f"   |   Columna seleccionada: {col['letra']} · {col['nombre']}"
        self.estado.config(text=texto + f"   |   Archivo: {os.path.basename(self.libro['ruta'])}")

    # B.5 Interacción: seleccionar columna y ordenar ------------------------------
    def _clic_tabla(self, evento):
        if self.tabla.identify_region(evento.x, evento.y) != "cell":
            return
        iid, col_id = self.tabla.identify_row(evento.y), self.tabla.identify_column(evento.x)
        if not iid:
            return
        n = int(col_id.replace("#", "")) - 1           # 0 = columna "Fila"
        if n >= 1:
            self.col_sel = self.cols_vis[n - 1]
            self._actualizar_estado()

    def _clic_encabezado(self, j):
        self.col_sel = j
        self._actualizar_estado()

    def _ordenar(self):
        if self.col_sel is None:
            messagebox.showinfo("Ordenar", "Primero haga clic en el encabezado (o en una celda) de una columna.")
            return
        j = self.col_sel
        clave = lambda f: (0, f["valores"][j]) if es_numero(f["valores"][j]) else \
                          (1, quitar_acentos(formatear(f["valores"][j])) or "~")
        self.filas_visibles.sort(key=clave, reverse=self.orden_desc)
        self.orden_desc = not self.orden_desc
        self._pintar_filas()

    # B.6 Abrir otro archivo --------------------------------------------
    def _abrir_otro(self):
        ruta = filedialog.askopenfilename(title="Seleccionar Excel", initialdir=CARPETA,
                                          filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not ruta:
            return
        try:
            self.libro = cargar_libro(ruta)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n{e}")
            return
        self.lbl_centro.config(text=self.libro["centro"])
        self._llenar_lista_hojas()


# =====================================================================
# PARTE C · EJECUCIÓN
# =====================================================================
libro = cargar_libro(ARCHIVO_EXCEL)
print(libro["centro"])
print(f"Archivo: {os.path.basename(ARCHIVO_EXCEL)}  |  Hojas leídas: {len(libro['hojas'])}  |  "
      f"Indicadores descritos: {len(libro['indicadores'])}\n")
print(f"{'Hoja':<42}{'Encabezado':>11}{'Filas':>7}{'Columnas':>10}")
print("-" * 70)
for nombre, h in libro["hojas"].items():
    print(f"{nombre:<42}{'fila ' + str(h['fila_encabezado']):>11}{len(h['filas']):>7}{len(h['columnas']):>10}")

app = VisorExcel(libro)
if CERRAR_AUTOMATICO_MS:
    app.after(CERRAR_AUTOMATICO_MS, app.destroy)
app.mainloop()
