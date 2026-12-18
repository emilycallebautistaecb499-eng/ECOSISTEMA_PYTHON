"""
CivilLab: 15 librerías de Python, 15 calculadoras de Ingeniería Civil.

Cómo ejecutarlo:
    1) pip install -r requirements.txt
    2) python civillab.py            (o bien:  streamlit run civillab.py)

Cómo está organizado:
    PARTE 1  Importaciones, colores y ayudantes de la interfaz
    PARTE 2  Cálculos: una o más funciones por librería (sin interfaz)
    PARTE 3  Guía: explicación de cada función, para qué sirve y sus pasos
    PARTE 4  Estaciones: las pantallas que usan esos cálculos
    PARTE 5  Portada y menú
"""

# =====================================================================
# PARTE 1. IMPORTACIONES, COLORES Y AYUDANTES
# =====================================================================
import ast
import base64
import inspect
import io
import math                                   # 1
import random
import re
import sqlite3                                # 9
import subprocess
import sys
import time
import unicodedata
from contextlib import closing
from datetime import date, datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")                         # dibuja sin abrir ventanas
import matplotlib.pyplot as plt               # 4
import numpy as np                            # 2
import pandas as pd                           # 3
import plotly.graph_objects as go             # 5
import streamlit as st                        # 15
from streamlit import config
import sympy as sp                            # 7
import ezdxf                                  # 11
from anastruct import SystemElements          # 13
from ezdxf.addons.drawing import Frontend, RenderContext
from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
from fpdf import FPDF                         # 10 (se instala como fpdf2)
from openpyxl import Workbook                 # 8
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from scipy.interpolate import griddata        # 6
from scipy.optimize import minimize
from shapely.geometry import Polygon          # 12
from sklearn.ensemble import RandomForestRegressor   # 14
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_absolute_error, r2_score
from sklearn.model_selection import train_test_split
from sympy.parsing.sympy_parser import (
    convert_xor, implicit_multiplication_application,
    parse_expr, standard_transformations)

AZUL, NARANJA, VERDE = "#1f63c4", "#d9730d", "#0b8f74"
PLANO, AMARILLO = "#0a3a82", "#ffc91f"        # papel de plano y señal vial
TINTA, GRIS, REJILLA = "#14233b", "#5a6b85", "#dfe6f0"
TERRENO = [[0, "#d5e4f7"], [0.5, "#6f9fdd"], [1, "#0a3a82"]]

DB = Path(__file__).with_name("libro_de_obra.db")

LIBRERIAS = ["math", "numpy", "pandas", "matplotlib", "plotly", "scipy",
             "sympy", "openpyxl", "sqlite3", "fpdf2", "ezdxf", "shapely",
             "anastruct", "scikit-learn", "streamlit"]

plt.rcParams.update({
    "font.size": 10, "axes.edgecolor": REJILLA, "axes.labelcolor": GRIS,
    "xtick.color": GRIS, "ytick.color": GRIS, "text.color": TINTA,
    "axes.grid": True, "grid.color": REJILLA, "axes.spines.top": False,
    "axes.spines.right": False, "axes.axisbelow": True})


def desliza(texto, clave, inicial, minimo, maximo, paso, ayuda=None):
    """Slider que recuerda su rango para poder lanzarle los dados."""
    st.session_state.setdefault("_rangos", {})[clave] = (minimo, maximo, paso)
    st.session_state.setdefault(clave, inicial)
    return st.slider(texto, minimo, maximo, step=paso, key=clave, help=ayuda)


def _valores_al_azar(claves):
    for clave in claves:
        minimo, maximo, paso = st.session_state["_rangos"][clave]
        pasos = int(round((maximo - minimo) / paso))
        valor = minimo + random.randint(0, pasos) * paso
        st.session_state[clave] = (valor if isinstance(paso, int)
                                   else round(valor, 4))


def dados(*claves):
    """Botón que mueve todos los sliders indicados a valores aleatorios."""
    st.button("Lanzar los dados", icon=":material/casino:",
              key="dados_" + claves[0], on_click=_valores_al_azar,
              args=(claves,), help="Cambia los datos por valores al azar")


def encabezado(libreria, titulo, texto):
    st.title(titulo)
    st.markdown(f"`{libreria}` &nbsp; {texto}")
    calcula, como, leer = ESTACIONES[libreria]
    with st.expander("Para qué sirve y cómo se usa", icon=":material/help:"):
        for col, titulo_col, detalle in zip(
                st.columns(3), ("Qué calculas", "Cómo usarla",
                                "Cómo leer el resultado"),
                (calcula, como, leer)):
            col.markdown(f"**{titulo_col}**\n\n{detalle}")


def ver_codigo(*funciones):
    """Explica cada función usada en la estación y muestra su código."""
    with st.expander("Qué hace el código de este cálculo",
                     icon=":material/code:"):
        for funcion in funciones:
            nombre = funcion.__name__
            f = GUIA[nombre]
            st.markdown(f"**{f['titulo']}** (`{nombre}`)\n\n{f['para']} "
                        f"Te devuelve: {f['devuelve']}")
            if st.button("Ver paso a paso en la guía", key="ir_" + nombre,
                         icon=":material/school:"):
                st.session_state.guia_ir = nombre
                st.switch_page(PAGINAS["guia"])
            st.code(inspect.getsource(funcion), language="python")


def boton_anotar(libreria, calculo, datos, resultado):
    """Guarda el resultado que está en pantalla en el libro de obra."""
    if st.button("Anotar en el libro de obra", type="primary",
                 icon=":material/edit_note:", key=f"anotar_{calculo}"):
        anotar(libreria, calculo, datos, resultado)
        st.toast(f"Anotado: {resultado}", icon=":material/check_circle:")


def estilo_plotly(fig, alto=380, **extra):
    fig.update_layout(height=alto, margin=dict(l=10, r=10, t=30, b=10),
                      font=dict(color=TINTA), paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)",
                      legend=dict(orientation="h", y=1.1), **extra)
    fig.update_xaxes(gridcolor=REJILLA, zerolinecolor=REJILLA)
    fig.update_yaxes(gridcolor=REJILLA, zerolinecolor=REJILLA)
    return fig


def mostrar_figura(fig):
    """Muestra una figura de matplotlib y la cierra para liberar memoria."""
    st.pyplot(fig)
    plt.close(fig)


# =====================================================================
# PARTE 2. CÁLCULOS (una sección por librería)
# =====================================================================

# ---------- 1. math ---------------------------------------------------
def calculadora(expresion, en_grados=True):
    """Evalúa una expresión aceptando solo números y funciones de math."""
    funciones = {n: getattr(math, n) for n in dir(math) if n[0] != "_"}
    funciones.update(abs=abs, round=round, min=min, max=max, float=float,
                     factorial=lambda n: math.factorial(min(n, 171)))
    if en_grados:
        for n in ("sin", "cos", "tan"):
            funciones[n] = lambda x, f=getattr(math, n): f(math.radians(x))
        for n in ("asin", "acos", "atan"):
            funciones[n] = lambda x, f=getattr(math, n): math.degrees(f(x))

    expresion = expresion.replace("^", "**").replace("sen(", "sin(")
    permitido = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Call, ast.Name,
                 ast.Constant, ast.Load, ast.operator, ast.unaryop)
    arbol = ast.parse(expresion.strip(), mode="eval")
    for nodo in ast.walk(arbol):
        if not isinstance(nodo, permitido):
            raise ValueError("solo se permiten números, operaciones y "
                             "funciones de math")
        if isinstance(nodo, ast.Name) and nodo.id not in funciones:
            raise ValueError(f"no existe «{nodo.id}» en math")
        if isinstance(nodo, ast.BinOp) and isinstance(nodo.op, ast.Pow):
            nodo.left = ast.Call(ast.Name("float", ast.Load()),
                                 [nodo.left], [])   # evita números infinitos
    ast.fix_missing_locations(arbol)
    return eval(compile(arbol, "calculadora", "eval"),
                {"__builtins__": {}}, funciones)


def altura_por_angulo(distancia, angulo, altura_instrumento):
    """Altura de un edificio medida desde lejos con un teodolito."""
    return distancia * math.tan(math.radians(angulo)) + altura_instrumento


def curva_horizontal(radio, deflexion):
    """Elementos de una curva circular simple de carretera (en metros)."""
    mitad = math.radians(deflexion) / 2
    return {
        "Tangente": radio * math.tan(mitad),
        "Longitud de curva": radio * math.radians(deflexion),
        "Cuerda larga": 2 * radio * math.sin(mitad),
        "Externa": radio * (1 / math.cos(mitad) - 1),
        "Flecha": radio * (1 - math.cos(mitad)),
    }


# ---------- 2. numpy --------------------------------------------------
def resolver_sistema(A, b):
    """Resuelve A·x = b y comprueba cuánto error queda."""
    if np.linalg.matrix_rank(A) < len(A):
        return None                           # no hay solución única
    x = np.linalg.solve(A, b)
    return {"x": x, "determinante": np.linalg.det(A),
            "inversa": np.linalg.inv(A),
            "error": np.max(np.abs(A @ x - b))}


# ---------- 3. pandas -------------------------------------------------
def calcular_presupuesto(tabla, indirectos):
    """Calcula subtotales, resumen por capítulo y total de la obra."""
    tabla = tabla.dropna(subset=["Rubro"]).copy()
    tabla["Capítulo"] = tabla["Capítulo"].fillna("Sin capítulo")
    tabla["Subtotal"] = (tabla["Cantidad"].fillna(0)
                         * tabla["Precio unitario"].fillna(0))
    resumen = tabla.groupby("Capítulo")["Subtotal"].sum().sort_values()
    directo = tabla["Subtotal"].sum()
    return tabla, resumen, directo, directo * (1 + indirectos / 100)


# ---------- 4. matplotlib ---------------------------------------------
def viga_simple(L, w, P, a):
    """Viga simplemente apoyada: carga w (kN/m) y puntual P (kN) en x = a."""
    R1 = w * L / 2 + P * (L - a) / L
    R2 = w * L / 2 + P * a / L
    x = np.unique(np.append(np.linspace(0, L, 600), [a, a + 1e-9]))
    x = x[x <= L]
    V = R1 - w * x - np.where(x > a, P, 0)
    M = R1 * x - w * x**2 / 2 - P * np.maximum(x - a, 0)
    return x, V, M, R1, R2


def dibujar_diagramas(x, V, M, L, w, P, a):
    """Dibuja la viga con sus diagramas de cortante y momento."""
    fig, (viga, cortante, momento) = plt.subplots(
        3, 1, figsize=(9, 7), sharex=True, height_ratios=[1, 1.4, 1.4])

    viga.plot([0, L], [0, 0], color=TINTA, lw=6, solid_capstyle="butt")
    viga.plot([0, L], [-0.22, -0.22], "^", color=GRIS, ms=14)
    if w > 0:
        for xi in np.linspace(0, L, 17):
            viga.annotate("", (xi, 0.08), (xi, 0.5),
                          arrowprops=dict(arrowstyle="->", color=AZUL))
        viga.plot([0, L], [0.5, 0.5], color=AZUL, lw=1.5)
        viga.text(L, 0.56, f"w = {w:g} kN/m", ha="right", color=TINTA)
    if P > 0:
        viga.annotate("", (a, 0.08), (a, 1.05),
                      arrowprops=dict(arrowstyle="-|>", lw=2.5, color=NARANJA))
        viga.text(a, 1.1, f"P = {P:g} kN", ha="center", color=TINTA)
    viga.set_ylim(-0.5, 1.4)
    viga.axis("off")

    for eje, y, color, nombre in ((cortante, V, AZUL, "Cortante V (kN)"),
                                  (momento, M, NARANJA, "Momento M (kN·m)")):
        eje.fill_between(x, y, color=color, alpha=0.12)
        eje.plot(x, y, color=color, lw=2)
        eje.axhline(0, color=GRIS, lw=0.8)
        eje.set_title(nombre, loc="left", fontsize=11)
        eje.margins(y=0.2)
        i = int(np.argmax(np.abs(y)))
        eje.plot(x[i], y[i], "o", color=color, ms=8, mec="white", mew=2)
        lado = "left" if x[i] < L * 0.8 else "right"
        eje.annotate(f"{y[i]:.2f}", (x[i], y[i]), (8 if lado == "left" else -8,
                     6 if y[i] >= 0 else -14), textcoords="offset points",
                     ha=lado, weight="bold")
    momento.set_xlabel("Distancia x (m)")
    fig.tight_layout()
    return fig


# ---------- 5. plotly -------------------------------------------------
def crear_terreno(relieve, semilla, lado=60, n=61):
    """Inventa un terreno ondulado de lado x lado metros."""
    azar = np.random.default_rng(semilla)
    eje = np.linspace(0, lado, n)
    X, Y = np.meshgrid(eje, eje)
    Z = np.zeros_like(X)
    for _ in range(5):
        fx, fy = azar.uniform(0.02, 0.1, 2)
        Z += np.sin(fx * X + azar.uniform(0, 6)) * np.cos(
            fy * Y + azar.uniform(0, 6))
    Z = (Z - Z.min()) / (Z.max() - Z.min())
    return X, Y, 100 + relieve * Z


def corte_y_relleno(Z, plataforma, lado=60):
    """Volúmenes (m³) para dejar el terreno plano a una cota dada."""
    # cota media de cada celda = promedio de sus 4 esquinas
    celdas = (Z[:-1, :-1] + Z[1:, :-1] + Z[:-1, 1:] + Z[1:, 1:]) / 4
    area = (lado / (Z.shape[0] - 1)) ** 2
    diferencia = celdas - plataforma
    corte = diferencia[diferencia > 0].sum() * area
    relleno = -diferencia[diferencia < 0].sum() * area
    return corte, relleno


# ---------- 6. scipy --------------------------------------------------
def interpolar_cota(puntos, x, y):
    """Estima la cota en (x, y) a partir de los puntos levantados."""
    return float(griddata(puntos[:, :2], puntos[:, 2], (x, y),
                          method="linear"))


def canal_optimo(Q, n, S, z):
    """Canal trapezoidal con la menor área que transporta Q (Manning)."""
    def area(v):
        b, y = v
        return (b + z * y) * y

    def caudal(v):
        b, y = v
        perimetro = b + 2 * y * math.sqrt(1 + z**2)
        return area(v) ** (5 / 3) / perimetro ** (2 / 3) * math.sqrt(S) / n

    inicio = (Q * n / math.sqrt(S)) ** (3 / 8)      # tamaño aproximado
    solucion = minimize(
        area, [inicio, inicio], method="SLSQP",
        bounds=[(1e-3, None), (1e-3, None)],
        constraints={"type": "eq", "fun": lambda v: caudal(v) / Q - 1},
        options={"ftol": 1e-10, "maxiter": 300})
    if not solucion.success:
        raise ValueError("no se encontró una sección óptima")
    b, y = solucion.x
    return b, y, area((b, y)), Q / area((b, y))


# ---------- 7. sympy --------------------------------------------------
def analizar_funcion(texto):
    """Deriva, integra y busca las raíces de f(x) de forma exacta."""
    permitidas = {n: getattr(sp, n) for n in
                  ("sin", "cos", "tan", "exp", "log", "sqrt", "pi", "E",
                   "asin", "acos", "atan", "sinh", "cosh", "tanh")}
    x = sp.Symbol("x", real=True)
    permitidas.update(x=x, ln=sp.log, sen=sp.sin)
    if len(texto) > 80 or "_" in texto or any(c in texto for c in "[]{}'\";="):
        raise ValueError("escribe solo una expresión en x")
    if re.search(r"\^\s*\(?\s*(\d{3,}|[\d.]+\s*\^)", texto.replace("**", "^")):
        raise ValueError("ese exponente es demasiado grande")
    # se revisa cada palabra antes de evaluar el texto
    for palabra in re.findall(r"[^\W\d]+", texto):
        if palabra not in permitidas:
            raise ValueError(f"no reconozco «{palabra}»")
    f = parse_expr(texto, local_dict=permitidas, transformations=(
        standard_transformations
        + (convert_xor, implicit_multiplication_application)))
    derivada = sp.simplify(sp.diff(f, x))
    integral = sp.integrate(f, x)
    raices = sp.solveset(f, x, sp.S.Reals)
    criticos = sp.solveset(derivada, x, sp.S.Reals)
    return x, f, derivada, integral, raices, criticos


def integral_definida(f, x, a, b):
    """Integral entre a y b, o None si f se hace infinita en el tramo."""
    cortes = sp.singularities(f, x, sp.Interval(a, b))
    if cortes != sp.S.EmptySet:
        return None
    valor = sp.Integral(f, (x, a, b)).evalf(8)
    return float(valor) if valor.is_real and valor.is_finite else None


# ---------- 8. openpyxl -----------------------------------------------
def planilla_de_acero(filas, proyecto):
    """Crea un Excel con formato y fórmulas vivas. Devuelve sus bytes."""
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Planilla de acero"
    hoja["A1"] = f"Planilla de acero: {proyecto}"
    hoja["A1"].font = Font(bold=True, size=16, color="0A3A82")
    hoja["A2"] = "Peso de la varilla (kg/m) = 0,00617 x diámetro² (mm)"

    borde = Border(*[Side(style="thin", color="B8C4D6")] * 4)
    titulos = ["Marca", "Diámetro (mm)", "Cantidad", "Longitud (m)",
               "Peso (kg/m)", "Peso total (kg)"]
    for col, titulo in enumerate(titulos, 1):
        celda = hoja.cell(4, col, titulo)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="0A3A82")
        celda.alignment = Alignment(horizontal="center")

    for f, (marca, diametro, cantidad, longitud) in enumerate(filas, 5):
        valores = [marca, diametro, cantidad, longitud,
                   f"=0.00617*B{f}^2", f"=C{f}*D{f}*E{f}"]
        for col, valor in enumerate(valores, 1):
            celda = hoja.cell(f, col, valor)
            if col == 1 and isinstance(valor, str):
                celda.data_type = "s"         # el texto nunca es fórmula
            celda.border = borde
            if col > 3:
                celda.number_format = "#,##0.00"

    ultima = 4 + len(filas)
    for extra, (texto, formula) in enumerate([
            ("Total (kg)", f"=SUM(F5:F{ultima})"),
            ("Total (quintales de 45,36 kg)", f"=F{ultima + 1}/45.36")], 1):
        hoja.cell(ultima + extra, 5, texto).font = Font(bold=True)
        celda = hoja.cell(ultima + extra, 6, formula)
        celda.font = Font(bold=True)
        celda.fill = PatternFill("solid", fgColor="FFC91F")
        celda.number_format = "#,##0.00"

    for columna, ancho in zip("ABCDEF", (12, 16, 12, 14, 32, 18)):
        hoja.column_dimensions[columna].width = ancho
    hoja.freeze_panes = "A5"
    memoria = io.BytesIO()
    libro.save(memoria)
    return memoria.getvalue()


# ---------- 9. sqlite3 ------------------------------------------------
def crear_base():
    with closing(sqlite3.connect(DB)) as con, con:
        con.execute("""CREATE TABLE IF NOT EXISTS registros (
                           id        INTEGER PRIMARY KEY AUTOINCREMENT,
                           fecha     TEXT,
                           libreria  TEXT,
                           calculo   TEXT,
                           datos     TEXT,
                           resultado TEXT)""")


def anotar(libreria, calculo, datos, resultado):
    """Inserta un registro. Los «?» evitan errores e inyección de SQL."""
    with closing(sqlite3.connect(DB)) as con, con:
        con.execute("INSERT INTO registros "
                    "(fecha, libreria, calculo, datos, resultado) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (datetime.now().strftime("%Y-%m-%d %H:%M"),
                     libreria, calculo, datos, resultado))


def consultar(sql="SELECT * FROM registros ORDER BY id DESC"):
    """Ejecuta una consulta en modo de solo lectura."""
    with closing(sqlite3.connect(f"{DB.as_uri()}?mode=ro", uri=True)) as con:
        return pd.read_sql_query(sql, con)


def borrar_registros(ids):
    with closing(sqlite3.connect(DB)) as con, con:
        con.executemany("DELETE FROM registros WHERE id = ?",
                        [(int(i),) for i in ids])


def separar_valores(resultado):
    """«Corte = 6,945 m³, relleno = 895 m³» -> [(nombre, número, unidad)]."""
    numero = r"(\$ )?(-?\d[\d,]*\.?\d*(?:e[+-]?\d+)?)\s*(.*)"
    valores = []
    for parte in resultado.split(", "):
        nombre = ""
        for trozo in re.split(r" = |: ", parte):
            hallado = re.fullmatch(numero, trozo.strip())
            if hallado:
                dolar, cifra, unidad = hallado.groups()
                valores.append((nombre or "Resultado",
                                float(cifra.replace(",", "")),
                                "$" if dolar else unidad))
            else:
                nombre = trozo.strip()
    return valores


def libro_excel(tabla):
    """Pasa el libro de obra a Excel: una hoja de registros y otra de números."""
    libro = Workbook()
    registros = libro.active
    registros.title = "Registros"
    numeros = libro.create_sheet("Valores")
    registros.append(["N.º", "Fecha", "Librería", "Cálculo", "Datos",
                      "Resultado"])
    numeros.append(["N.º", "Fecha", "Cálculo", "Datos", "Magnitud", "Valor",
                    "Unidad"])

    for fila in tabla.sort_values("id").itertuples():
        fecha = datetime.strptime(fila.fecha, "%Y-%m-%d %H:%M")
        registros.append([fila.id, fecha, fila.libreria, fila.calculo,
                          fila.datos, fila.resultado])
        if fila.calculo in ("Nota de obra", "Análisis de función",
                            "Memoria en PDF"):
            continue                          # son textos, no números
        for nombre, valor, unidad in separar_valores(fila.resultado):
            numeros.append([fila.id, fecha, fila.calculo, fila.datos, nombre,
                            valor, unidad])

    for hoja, anchos in ((registros, (7, 18, 14, 30, 55, 55)),
                         (numeros, (7, 18, 30, 55, 24, 16, 18))):
        for celda in hoja[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="0A3A82")
        for fila in hoja.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(vertical="top", wrap_text=True)
                if celda.data_type == "f":
                    celda.data_type = "s"     # una nota nunca es fórmula
            fila[1].number_format = "dd/mm/yyyy hh:mm"
        for columna, ancho in zip("ABCDEFG", anchos):
            hoja.column_dimensions[columna].width = ancho
        hoja.freeze_panes = "A2"              # encabezado siempre visible
        hoja.auto_filter.ref = hoja.dimensions
    for celda in numeros["F"][1:]:
        celda.number_format = "#,##0.00##"
    memoria = io.BytesIO()
    libro.save(memoria)
    return memoria.getvalue()


# ---------- 10. fpdf2 -------------------------------------------------
def memoria_pdf(proyecto, autor, registros, notas=""):
    """Arma una memoria de cálculo en PDF. Devuelve sus bytes."""
    def limpio(texto):                        # Helvetica no tiene griego
        for malo, bueno in {"Δ": "Delta", "σ": "sigma", "·": ".", "≈": "=", "−": "-",
                            "√": "raíz ", "«": '"', "»": '"'}.items():
            texto = str(texto).replace(malo, bueno)
        return texto.encode("latin-1", "replace").decode("latin-1")

    class Memoria(FPDF):
        def header(self):
            self.set_fill_color(10, 58, 130)
            self.rect(0, 0, 210, 18, "F")
            self.set_fill_color(255, 201, 31)
            self.rect(0, 18, 210, 2, "F")
            self.set_xy(15, 5)
            self.set_font("helvetica", "B", 13)
            self.set_text_color(255)
            self.cell(0, 8, "Memoria de cálculo")
            self.set_y(28)

        def footer(self):
            self.set_y(-14)
            self.set_font("helvetica", size=9)
            self.set_text_color(90, 107, 133)
            self.cell(0, 8, f"Página {self.page_no()} de {{nb}}", align="C")

    pdf = Memoria()
    pdf.set_margins(15, 28)
    pdf.set_auto_page_break(True, 20)
    pdf.add_page()
    pdf.set_text_color(20, 35, 59)
    pdf.set_font("helvetica", "B", 18)
    pdf.multi_cell(0, 9, limpio(proyecto), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("helvetica", size=11)
    pdf.multi_cell(0, 7, limpio(f"Elaborado por: {autor}\n"
                                f"Fecha: {date.today():%d/%m/%Y}"),
                   new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    for numero, fila in enumerate(registros, 1):
        if pdf.will_page_break(32):
            pdf.add_page()
        pdf.set_font("helvetica", "B", 12)
        pdf.set_text_color(10, 58, 130)
        pdf.multi_cell(0, 7, limpio(f"{numero}. {fila['calculo']}"),
                       new_x="LMARGIN", new_y="NEXT")
        pdf.set_text_color(20, 35, 59)
        pdf.set_font("helvetica", size=11)
        pdf.multi_cell(0, 6, limpio(f"Datos: {fila['datos']}"),
                       new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("helvetica", "B", 11)
        pdf.multi_cell(0, 6, limpio(f"Resultado: {fila['resultado']}"),
                       new_x="LMARGIN", new_y="NEXT")
        pdf.ln(4)

    if notas:
        pdf.set_font("helvetica", size=11)
        pdf.multi_cell(0, 6, limpio(f"Observaciones: {notas}"),
                       new_x="LMARGIN", new_y="NEXT")
    if pdf.will_page_break(35):
        pdf.add_page()
    pdf.ln(22)
    pdf.line(15, pdf.get_y(), 85, pdf.get_y())
    pdf.cell(0, 7, limpio(autor))
    return bytes(pdf.output())


# ---------- 11. ezdxf -------------------------------------------------
def plano_zapatas(nx, ny, sx, sy, B, columna):
    """Dibuja en CAD una malla de zapatas con capas, ejes y cotas."""
    doc = ezdxf.new("R2010", setup=True)
    doc.units = ezdxf.units.M
    for nombre, color in (("EJES", 8), ("ZAPATAS", 4), ("COLUMNAS", 2),
                          ("TEXTOS", 7), ("COTAS", 3)):
        doc.layers.add(nombre, color=color)
    doc.layers.get("EJES").dxf.linetype = "CENTER"
    dibujo = doc.modelspace()

    def cuadrado(cx, cy, lado, capa):
        m = lado / 2
        dibujo.add_lwpolyline([(cx - m, cy - m), (cx + m, cy - m),
                               (cx + m, cy + m), (cx - m, cy + m)],
                              close=True, dxfattribs={"layer": capa})

    def texto(contenido, x, y, alto):
        dibujo.add_text(contenido, height=alto, dxfattribs={
            "layer": "TEXTOS"}).set_placement(
            (x, y), align=ezdxf.enums.TextEntityAlignment.MIDDLE_CENTER)

    ancho, fondo, vuelo = (nx - 1) * sx, (ny - 1) * sy, B / 2 + 1.0
    for i in range(nx):                       # ejes A, B, C...
        dibujo.add_line((i * sx, -vuelo), (i * sx, fondo + vuelo),
                        dxfattribs={"layer": "EJES"})
        texto(chr(65 + i), i * sx, fondo + vuelo + 0.4, 0.4)
    for j in range(ny):                       # ejes 1, 2, 3...
        dibujo.add_line((-vuelo, j * sy), (ancho + vuelo, j * sy),
                        dxfattribs={"layer": "EJES"})
        texto(str(j + 1), -vuelo - 0.4, j * sy, 0.4)
    for i in range(nx):
        for j in range(ny):
            cuadrado(i * sx, j * sy, B, "ZAPATAS")
            cuadrado(i * sx, j * sy, columna, "COLUMNAS")
            texto(f"Z{i * ny + j + 1}", i * sx + B * 0.32,
                  j * sy + B * 0.36, min(0.2, B * 0.12))
    cotas = {"dimtxt": 0.3, "dimasz": 0.2, "dimdec": 2, "dimlfac": 1,
             "dimzin": 0, "dimexo": 0.1}
    for i in range(nx - 1):
        dibujo.add_linear_dim(
            base=(0, -vuelo - 0.7), p1=(i * sx, -vuelo),
            p2=((i + 1) * sx, -vuelo), dimstyle="EZDXF", override=cotas,
            dxfattribs={"layer": "COTAS"}).render()
    for j in range(ny - 1):
        derecha = ancho + vuelo
        dibujo.add_linear_dim(
            base=(derecha + 0.7, 0), p1=(derecha, j * sy),
            p2=(derecha, (j + 1) * sy), angle=90, dimstyle="EZDXF",
            override=cotas, dxfattribs={"layer": "COTAS"}).render()
    return doc


def vista_previa_cad(doc):
    """Convierte el plano en una imagen para verlo sin AutoCAD."""
    fig = plt.figure(figsize=(9, 6))
    eje = fig.add_axes([0, 0, 1, 1])
    Frontend(RenderContext(doc), MatplotlibBackend(eje)).draw_layout(
        doc.modelspace(), finalize=True)
    return fig


# ---------- 12. shapely -----------------------------------------------
def analizar_lote(vertices, retiro):
    """Área, perímetro y zona edificable de un lote según su retiro."""
    lote = Polygon(vertices)
    if not lote.is_valid or lote.area == 0:
        return None                           # los lados se cruzan
    edificable = lote.buffer(-retiro, join_style="mitre")
    return lote, edificable


# ---------- 13. anastruct ---------------------------------------------
def portico(luz, altura, w, F, lado_col, peralte, fc=210):
    """Pórtico de hormigón con bases empotradas. Cargas en kN y metros."""
    E = 15100 * math.sqrt(fc) * 98.0665       # de kg/cm² a kN/m²
    def rigidez(b, h):
        return {"EA": E * b * h, "EI": E * b * h**3 / 12}

    ss = SystemElements()
    ss.add_element([[0, 0], [0, altura]], **rigidez(lado_col, lado_col))
    ss.add_element([[0, altura], [luz, altura]], **rigidez(0.30, peralte))
    ss.add_element([[luz, altura], [luz, 0]], **rigidez(lado_col, lado_col))
    ss.add_support_fixed(node_id=1)
    ss.add_support_fixed(node_id=4)
    if w:
        ss.q_load(q=-w, element_id=2)
    if F:
        ss.point_load(node_id=2, Fx=F)
    ss.solve()
    return ss


def cercha(luz, altura, paneles, P):
    """Cercha Pratt: carga P (kN) en cada nudo inferior intermedio."""
    a = luz / paneles
    abajo = [[i * a, 0] for i in range(paneles + 1)]
    arriba = {i: [i * a, altura] for i in range(1, paneles)}
    barras = [(abajo[i], abajo[i + 1]) for i in range(paneles)]
    barras += [(arriba[i], arriba[i + 1]) for i in range(1, paneles - 1)]
    barras += [(abajo[0], arriba[1]), (arriba[paneles - 1], abajo[paneles])]
    barras += [(abajo[i], arriba[i]) for i in range(1, paneles)]
    for i in range(1, paneles):               # diagonales hacia el centro
        if i < paneles / 2:
            barras.append((arriba[i], abajo[i + 1]))
        elif i > paneles / 2:
            barras.append((arriba[i], abajo[i - 1]))

    ss = SystemElements(EA=2.0e8 * 0.002)     # acero, sección de 20 cm²
    for barra in barras:
        ss.add_truss_element(location=list(barra))
    ss.add_support_hinged(node_id=ss.find_node_id(abajo[0]))
    ss.add_support_roll(node_id=ss.find_node_id(abajo[-1]))
    for nudo in abajo[1:-1]:
        ss.point_load(node_id=ss.find_node_id(nudo), Fy=-P)
    ss.solve()
    fuerzas = [ss.get_element_results(i + 1)["Nmax"]
               for i in range(len(barras))]
    return barras, fuerzas


# ---------- 14. scikit-learn ------------------------------------------
@st.cache_resource
def entrenar_modelos(n=600):
    """Entrena dos modelos con obras SIMULADAS y los compara."""
    azar = np.random.default_rng(7)
    obras = pd.DataFrame({
        "Área (m²)": azar.uniform(60, 600, n),
        "Pisos": azar.integers(1, 6, n),
        "Acabado (1-3)": azar.integers(1, 4, n),
        "Distancia (km)": azar.uniform(0, 80, n)})
    costo = (obras["Área (m²)"] * (260 + 110 * obras["Acabado (1-3)"])
             * (1 + 0.04 * (obras["Pisos"] - 1))
             * (1 + 0.002 * obras["Distancia (km)"])
             * azar.normal(1, 0.07, n))       # 7 % de «sorpresas» de obra
    X1, X2, y1, y2 = train_test_split(obras, costo, random_state=1)
    modelos = {}
    for nombre, modelo in (
            ("Regresión lineal", LinearRegression()),
            ("Bosque aleatorio", RandomForestRegressor(200, random_state=1))):
        modelo.fit(X1, y1)                    # aprende con el 75 %
        predicho = modelo.predict(X2)         # y se examina con el 25 %
        modelos[nombre] = {"modelo": modelo, "predicho": predicho,
                           "r2": r2_score(y2, predicho),
                           "error": mean_absolute_error(y2, predicho)}
    return modelos, y2


# ---------- 15. streamlit ---------------------------------------------
def crear_reto():
    """Inventa un problema de obra y calcula su respuesta."""
    tipo = random.choice(["momento", "volumen", "manning", "esfuerzo",
                          "pendiente", "acero"])
    if tipo == "momento":
        w, L = random.randint(5, 40), random.randint(3, 10)
        return (f"Viga simplemente apoyada de {L} m con carga uniforme de "
                f"{w} kN/m. ¿Cuál es el momento máximo?", w * L**2 / 8,
                "kN·m", "M = w·L² / 8")
    if tipo == "volumen":
        n, B, h = random.randint(4, 20), random.choice([1.0, 1.2, 1.5, 2.0]), \
            random.choice([0.3, 0.4, 0.5])
        return (f"Vas a fundir {n} zapatas cuadradas de {B} m de lado y {h} m "
                "de alto. ¿Cuánto hormigón necesitas?", n * B**2 * h, "m³",
                "V = n·B²·h")
    if tipo == "manning":
        R, S = random.choice([0.2, 0.3, 0.5]), random.choice([0.001, 0.004])
        return (f"Canal de hormigón con n = 0.013, radio hidráulico {R} m y "
                f"pendiente {S}. ¿A qué velocidad va el agua?",
                R ** (2 / 3) * S**0.5 / 0.013, "m/s", "V = R^(2/3)·S^(1/2) / n")
    if tipo == "esfuerzo":
        P, b = random.randint(200, 1500), random.choice([25, 30, 40, 50])
        return (f"Columna cuadrada de {b} cm que carga {P} kN. ¿Cuál es el "
                "esfuerzo de compresión?", P * 1000 / (b * 10) ** 2, "MPa",
                "σ = P / A, con P en N y A en mm²")
    if tipo == "pendiente":
        d, h = random.randint(50, 400), random.randint(2, 30)
        return (f"Una vía sube {h} m en {d} m horizontales. ¿Qué pendiente "
                "tiene?", 100 * h / d, "%", "S = 100·h / d")
    d, n = random.choice([10, 12, 16, 20]), random.randint(10, 80)
    return (f"Llegan {n} varillas de {d} mm y 12 m de largo. ¿Cuánto pesan en "
            "total?", 0.00617 * d**2 * 12 * n, "kg", "W = 0.00617·d²·L·n")


# =====================================================================
# PARTE 3. GUÍA: qué hace cada función, explicado paso a paso
# =====================================================================
# Cada ficha tiene: librería, título, para qué sirve, fórmula, qué recibe,
# qué devuelve, cuándo usarla, con qué tener cuidado, un caso para el
# juego y los pasos. Cada paso es (texto con que empieza, explicación).
def ficha(lib, titulo, para, recibe, devuelve, usar, cuidado, caso, pasos,
          formula=None, estacion=None):
    return dict(estacion=estacion or lib, lib=lib, titulo=titulo, para=para, recibe=recibe,
                devuelve=devuelve, usar=usar, cuidado=cuidado, caso=caso,
                pasos=pasos, formula=formula)


GUIA = {
"calculadora": ficha(
    "math", "Calculadora libre",
    "Resuelve cualquier operación que escribas como texto, con raíces, "
    "potencias, logaritmos y trigonometría.",
    {"expresion": "la operación, por ejemplo sqrt(16) + sin(30)",
     "en_grados": "True si los ángulos van en grados, False en radianes"},
    "Un número.",
    "Para revisar una cuenta suelta de un deber sin sacar la calculadora.",
    "El módulo math trabaja en radianes. Esta función convierte los grados "
    "por ti; si usas math directamente, debes hacerlo tú.",
    "Quieres evaluar 3·√20 + sen(45°) en una sola línea.",
    [("def calculadora", "Recibe el texto que escribiste."),
     ("funciones = {", "Junta en un diccionario todas las funciones de math: "
      "sqrt, log10, pi y las demás. Así sabe qué significa cada nombre."),
     ("if en_grados", "Reemplaza sin, cos y tan por versiones que primero "
      "pasan los grados a radianes. Las inversas hacen lo contrario."),
     ("expresion = expresion", "Acepta lo que uno escribe en el cuaderno: "
      "cambia ^ por ** y sen por sin."),
     ("permitido = (", "Lista lo único que se acepta: números, operaciones y "
      "funciones. Es una medida de seguridad."),
     ("arbol = ast.parse", "Separa la operación en piezas y revisa cada una. "
      "Si aparece algo raro, se detiene y avisa."),
     ("ast.fix_missing", "Como todo pasó la revisión, calcula y devuelve el "
      "resultado.")]),
"altura_por_angulo": ficha(
    "math", "Altura de un edificio",
    "Calcula qué tan alto es algo sin subirte: solo mides la distancia y el "
    "ángulo con el que miras la punta.",
    {"distancia": "metros desde el equipo hasta el edificio",
     "angulo": "grados entre la horizontal y la punta",
     "altura_instrumento": "metros desde el suelo hasta el teodolito"},
    "La altura total en metros.",
    "En prácticas de topografía, para medir edificios, postes o árboles.",
    "Supone terreno plano entre tú y el edificio.",
    "Estás a 40 m de una torre, ves la punta a 35° y quieres su altura.",
    [("def altura_por_angulo", "Recibe las tres medidas de campo."),
     ("return", "La tangente del ángulo es altura entre distancia, así que "
      "distancia por tangente da la altura sobre el equipo. Luego suma la "
      "altura del instrumento.")],
    r"H = d\,\tan\alpha + h_i"),
"curva_horizontal": ficha(
    "math", "Curva de carretera",
    "Calcula las medidas que necesitas para trazar una curva circular en una "
    "vía.",
    {"radio": "radio de la curva en metros",
     "deflexion": "ángulo Δ, en grados, que gira la carretera"},
    "Un diccionario con tangente, longitud de curva, cuerda larga, externa y "
    "flecha, todo en metros.",
    "En la materia de vías, para replantear una curva en el terreno.",
    "Es una curva circular simple: no incluye espirales, peralte ni "
    "velocidad de diseño.",
    "Una vía gira 60° con radio de 200 m y debes replantear la curva.",
    [("def curva_horizontal", "Recibe el radio y el giro total."),
     ("mitad =", "Casi todas las fórmulas usan medio ángulo, así que lo "
      "calcula una sola vez, en radianes."),
     ("return {", "Devuelve cada elemento con su nombre. La tangente va del "
      "inicio de la curva al cruce de las rectas; la longitud es lo que "
      "recorre el auto.")],
    r"T = R\tan\frac{\Delta}{2} \qquad L = R\,\Delta_{rad}"),
"puente": ficha(
    "math", "Cable de un puente colgante",
    "Calcula cuánta fuerza soporta el cable de la portada.",
    {"L": "luz entre torres, en metros",
     "f": "flecha: cuánto baja el cable en el centro, en metros",
     "w": "carga que sostiene el cable, en kN por metro"},
    "Dos fuerzas en kN: la horizontal H y la tensión máxima T.",
    "En estática, para ver por qué un cable más tenso (menos flecha) sufre "
    "más fuerza.",
    "Supone carga uniforme a lo largo del tablero y torres de igual altura.",
    "Un cable de 240 m entre torres baja 30 m y quieres saber su tensión.",
    [("def puente", "Recibe la geometría y la carga."),
     ("H = ", "Fuerza horizontal: es igual en todo el cable. Si la flecha baja "
      "a la mitad, H se duplica."),
     ("T = ", "La tensión máxima está en las torres, donde el cable está más "
      "inclinado."),
     ("return", "Devuelve las dos fuerzas juntas.")],
    r"H = \frac{wL^2}{8f} \qquad T = H\sqrt{1+\left(\frac{4f}{L}\right)^2}"),
"resolver_sistema": ficha(
    "numpy", "Sistema de ecuaciones",
    "Encuentra todas las incógnitas de un sistema lineal y comprueba que la "
    "respuesta esté bien.",
    {"A": "matriz con los coeficientes",
     "b": "lista con los números a la derecha del igual"},
    "Un diccionario con la solución x, el determinante, la inversa y el "
    "error. Devuelve None si no hay solución única.",
    "En álgebra lineal, estática (reacciones) o circuitos. El análisis de "
    "estructuras por computadora se basa en esto.",
    "Cada fila es una ecuación y el orden de las incógnitas debe ser el mismo "
    "en todas.",
    "Tienes 4 ecuaciones con 4 fuerzas desconocidas.",
    [("def resolver_sistema", "Recibe la matriz y los resultados."),
     ("if np.linalg.matrix_rank", "Cuenta cuántas ecuaciones son realmente "
      "distintas. Si faltan, no hay solución única y se detiene."),
     ("x = np.linalg.solve", "Aquí numpy resuelve todo el sistema en una "
      "línea."),
     ("return {", "Entrega la solución. El error multiplica A por x y lo "
      "compara con b: debe dar casi cero.")],
    r"A\,x = b"),
"calcular_presupuesto": ficha(
    "pandas", "Presupuesto de obra",
    "Multiplica cantidades por precios, suma por capítulo y agrega los costos "
    "indirectos.",
    {"tabla": "tabla con capítulo, rubro, unidad, cantidad y precio",
     "indirectos": "porcentaje extra por administración, imprevistos y "
                   "utilidad"},
    "La tabla con subtotales, el resumen por capítulo, el costo directo y el "
    "total.",
    "Para armar un presupuesto y saber qué parte de la obra cuesta más.",
    "El total no incluye IVA, y los precios iniciales son de ejemplo.",
    "Tienes 50 rubros y quieres saber en qué capítulo se va más dinero.",
    [("def calcular_presupuesto", "Recibe la tabla que editaste."),
     ("tabla = tabla.dropna", "Limpia: quita filas sin nombre y pone «Sin "
      "capítulo» donde falte."),
     ('tabla["Subtotal"]', "Multiplica dos columnas completas a la vez, sin "
      "usar un for. Esa es la ventaja de pandas."),
     ("resumen = ", "groupby junta las filas del mismo capítulo y suma sus "
      "subtotales, igual que una tabla dinámica de Excel."),
     ("directo = ", "Suma todo y aplica el porcentaje de indirectos.")],
    r"Total = \left(\sum cantidad \cdot precio\right)"
    r"\left(1+\frac{\%}{100}\right)"),
"viga_simple": ficha(
    "matplotlib", "Cortante y momento de una viga",
    "Calcula las reacciones, el cortante y el momento en cada punto de una "
    "viga con dos apoyos.",
    {"L": "luz de la viga en metros", "w": "carga repartida en kN/m",
     "P": "carga puntual en kN", "a": "distancia del apoyo izquierdo a P"},
    "Las posiciones x, el cortante V, el momento M y las reacciones R1 y R2.",
    "En estática y resistencia de materiales, para revisar diagramas hechos a "
    "mano.",
    "Solo sirve para vigas simplemente apoyadas, no para voladizos ni "
    "empotradas. No diseña el acero.",
    "Una viga de 6 m carga una losa y una columna, y buscas el momento "
    "máximo.",
    [("def viga_simple", "Recibe la viga y sus cargas."),
     ("R1 = ", "Equilibrio: la carga repartida va mitad a cada apoyo, y P "
      "carga más el apoyo que tiene cerca."),
     ("x = np.unique", "Divide la viga en 600 puntos, más el punto justo "
      "donde está P, para que el salto salga bien dibujado."),
     ("V = ", "Cortante: empieza en R1, baja con la carga y da un salto de "
      "tamaño P al pasar por ella."),
     ("M = ", "Momento: es el área acumulada del cortante."),
     ("return", "Devuelve todo listo para graficar.")],
    r"V = R_1 - wx - P_{(x>a)} \qquad "
    r"M = R_1x - \frac{wx^2}{2} - P(x-a)_{(x>a)}"),
"dibujar_diagramas": ficha(
    "matplotlib", "Dibujo de los diagramas",
    "Convierte los números de viga_simple en una imagen lista para pegar en "
    "un informe.",
    {"x, V, M": "los resultados de viga_simple",
     "L, w, P, a": "los datos de la viga, para dibujar las cargas"},
    "Una figura de matplotlib con la viga, el cortante y el momento.",
    "Cuando el informe pide el diagrama y no solo el valor.",
    "Dibuja el momento positivo hacia arriba. Algunos profesores lo piden "
    "hacia abajo: consúltalo.",
    "Ya tienes los valores de V y M, y el informe te pide la lámina.",
    [("def dibujar_diagramas", "Recibe resultados y datos."),
     ("fig, (viga", "Crea tres gráficos, uno debajo de otro, que comparten el "
      "eje x."),
     ("viga.plot([0, L], [0, 0]", "Dibuja la viga como una línea gruesa y los "
      "apoyos como triángulos."),
     ("if w > 0", "Dibuja la carga repartida como una fila de flechas."),
     ("if P > 0", "Dibuja la carga puntual como una flecha grande."),
     ("for eje, y, color", "Repite lo mismo para el cortante y el momento: "
      "relleno, línea y el valor más grande marcado."),
     ("momento.set_xlabel", "Pone el nombre del eje y acomoda los espacios.")]),
"crear_terreno": ficha(
    "plotly", "Terreno de prueba",
    "Inventa un terreno ondulado de 60 x 60 m para practicar.",
    {"relieve": "diferencia de altura entre el punto más bajo y el más alto",
     "semilla": "número que define la forma; el mismo número da siempre el "
                "mismo terreno"},
    "Tres matrices: X, Y y la cota Z de cada punto.",
    "Para practicar movimiento de tierras cuando no tienes un levantamiento.",
    "Es inventado. Para un terreno real debes usar tus puntos medidos.",
    "Quieres practicar con terrenos distintos sin salir a medir.",
    [("def crear_terreno", "Recibe el desnivel y la forma."),
     ("azar = ", "Prepara los números al azar con esa semilla."),
     ("eje = ", "Crea una cuadrícula con un punto cada metro."),
     ("for _ in range(5)", "Suma 5 ondas de senos y cosenos; juntas parecen "
      "lomas."),
     ("Z = (Z - Z.min())", "Ajusta las alturas para que vayan exactamente de "
      "100 a 100 más el desnivel.")]),
"corte_y_relleno": ficha(
    "plotly", "Corte y relleno",
    "Calcula cuánta tierra debes quitar y cuánta poner para dejar un terreno "
    "plano.",
    {"Z": "matriz con las cotas del terreno",
     "plataforma": "cota a la que quieres dejarlo plano",
     "lado": "tamaño del terreno en metros"},
    "Dos volúmenes en m³: corte y relleno.",
    "Para estimar volquetas y buscar la cota que mueve menos tierra.",
    "No incluye esponjamiento: la tierra suelta ocupa más espacio, así que "
    "en la realidad salen más viajes.",
    "Debes aplanar un lote con lomas y saber cuántas volquetas pedir.",
    [("def corte_y_relleno", "Recibe el terreno y la cota deseada."),
     ("# cota media", "Divide el terreno en cuadros y promedia las 4 esquinas "
      "de cada uno."),
     ("area = ", "Área de un cuadro."),
     ("diferencia = ", "Si es positiva sobra tierra; si es negativa, falta."),
     ("corte = ", "Suma por separado lo que sobra y lo que falta, por el "
      "área de cada cuadro."),
     ("return", "Devuelve los dos volúmenes.")],
    r"Vol = \sum (Z_{celda} - Z_{plataforma}) \cdot A_{celda}"),
"dibujar_puente": ficha(
    "plotly", "Dibujo del puente",
    "Dibuja el puente de la portada con estilo de plano azul.",
    {"L": "luz entre torres", "f": "flecha del cable"},
    "Una figura interactiva de plotly.",
    "Como ejemplo de que con líneas simples se arma un dibujo técnico.",
    "Es un esquema: las escalas vertical y horizontal no son iguales.",
    "Quieres un esquema del puente que cambie cuando mueves la luz.",
    [("def dibujar_puente", "Recibe la geometría."),
     ("x = np.linspace", "Calcula la forma del cable, que es una parábola."),
     ("def linea", "Función pequeña para no repetir código en cada línea."),
     ("for xi in", "Dibuja las péndolas, los cables verticales que sostienen "
      "el tablero."),
     ("linea([-lado", "Dibuja el tablero, las torres y los cables."),
     ("cota = ", "Agrega las medidas L y f."),
     ("fig.update_layout", "Pone el fondo azul y la cuadrícula.")]),
"interpolar_cota": ficha(
    "scipy", "Cota de un punto no medido",
    "Estima la altura del terreno en un punto donde no pusiste la mira.",
    {"puntos": "tabla con x, y y cota de los puntos medidos",
     "x, y": "coordenadas del punto que te interesa"},
    "La cota en metros, o nan si el punto está fuera de lo medido.",
    "En topografía, para completar un levantamiento o trazar curvas de nivel.",
    "Es una estimación. Si hay una zanja entre tus puntos, no la verá.",
    "Mediste 11 puntos y te falta la cota de uno que queda en medio.",
    [("def interpolar_cota", "Recibe los puntos y dónde buscar."),
     ("return", "griddata une los puntos en triángulos y calcula la altura "
      "sobre el triángulo donde cae el tuyo.")]),
"canal_optimo": ficha(
    "scipy", "Canal más económico",
    "Busca la base y el calado que llevan el caudal que quieres con la menor "
    "sección posible.",
    {"Q": "caudal en m³/s", "n": "rugosidad de Manning del material",
     "S": "pendiente como decimal (0.002 es 0,2 %)",
     "z": "inclinación de las paredes: z horizontal por 1 vertical"},
    "Base b, calado y, área mojada y velocidad del agua.",
    "En hidráulica, para diseñar canales de riego o de drenaje.",
    "Falta agregar el borde libre y revisar que la velocidad no erosione el "
    "material.",
    "Debes llevar 5 m³/s de agua excavando lo menos posible.",
    [("def canal_optimo", "Recibe las condiciones del canal."),
     ("def area", "Área mojada de un trapecio."),
     ("def caudal", "Ecuación de Manning: cuánta agua pasa por esa sección."),
     ("inicio = ", "Da un tamaño aproximado para empezar a buscar."),
     ("solucion = minimize", "scipy prueba medidas hasta hallar la menor área, "
      "con la condición de que pase exactamente Q."),
     ("if not solucion.success", "Si no encontró respuesta, avisa."),
     ("b, y = solucion.x", "Devuelve las medidas, el área y la velocidad.")],
    r"Q = \frac{1}{n}\,A\,R^{2/3}\,S^{1/2}"),
"analizar_funcion": ficha(
    "sympy", "Derivada, integral y raíces",
    "Analiza una función completa con respuestas exactas, como en el "
    "cuaderno.",
    {"texto": "la función de x, por ejemplo x^3 - 6x^2 + 9x"},
    "La función, su derivada, su integral, dónde vale cero y dónde puede "
    "tener máximos o mínimos.",
    "En cálculo diferencial e integral, para comprobar tus deberes.",
    "Da la respuesta, no el procedimiento. Además, puede escribirla de otra "
    "forma que tu libro y ser la misma.",
    "Debes derivar e integrar x·e^(-x) y comprobar tu resultado.",
    [("def analizar_funcion", "Recibe el texto de la función."),
     ("permitidas = ", "Lista las funciones que reconoce: sin, exp, log..."),
     ('x = sp.Symbol("x"', "Crea la x como símbolo. No vale ningún número: "
      "es la x del cuaderno."),
     ("if len(texto) > 80", "Revisa que el texto sea solo una expresión en x "
      "y que los exponentes sean razonables."),
     ("f = parse_expr", "Convierte el texto en matemática. Entiende que 6x "
      "significa 6·x."),
     ("derivada = ", "diff deriva e integrate integra."),
     ("raices = ", "solveset busca dónde vale cero la función y dónde vale "
      "cero su derivada.")]),
"integral_definida": ficha(
    "sympy", "Integral entre dos límites",
    "Calcula la integral entre a y b, y te avisa si no existe.",
    {"f": "la función", "x": "su variable", "a, b": "los límites"},
    "Un número, o None si la función se corta o no es real en ese tramo.",
    "Para áreas bajo la curva, o la carga total de una carga variable.",
    "Donde la función es negativa, el área resta. No siempre es el área "
    "total.",
    "Quieres el valor de la integral de x² entre 0 y 3.",
    [("def integral_definida", "Recibe la función y los límites."),
     ("cortes = ", "Busca puntos donde la función se va al infinito, como "
      "1/x en x = 0. Si los hay, devuelve None."),
     ("valor = ", "Integra y convierte el resultado a decimal.")],
    r"\int_a^b f(x)\,dx"),
"planilla_de_acero": ficha(
    "openpyxl", "Planilla de acero en Excel",
    "Crea un archivo de Excel con los pesos de las varillas, con formato y "
    "fórmulas que siguen funcionando.",
    {"filas": "lista con marca, diámetro, cantidad y longitud",
     "proyecto": "nombre que va en el título"},
    "El archivo de Excel, listo para descargar.",
    "Para saber cuántos quintales de acero comprar.",
    "No incluye desperdicio, ganchos ni traslapes: agrégalos a la longitud.",
    "Tienes la lista de varillas y el maestro te pide los quintales.",
    [("def planilla_de_acero", "Recibe las varillas."),
     ("libro = Workbook()", "Crea un Excel vacío y escribe el título."),
     ("borde = ", "Escribe los encabezados con fondo azul."),
     ("for f, (marca", "Llena una fila por varilla. Las dos últimas columnas "
      "son fórmulas de Excel, no números fijos."),
     ("ultima = ", "Agrega el total en kilos y en quintales."),
     ("for columna, ancho", "Ajusta el ancho de las columnas y deja fijo el "
      "encabezado al bajar."),
     ("memoria = ", "Guarda el archivo en la memoria para que lo descargues.")],
    r"W = 0.00617\,d^2\,L\,n"),
"crear_base": ficha(
    "sqlite3", "Crear la base de datos",
    "Prepara el archivo donde se guardan tus cálculos.",
    {}, "Nada: deja listo el archivo libro_de_obra.db.",
    "Se ejecuta sola al abrir la app.",
    "Si borras el archivo .db, pierdes lo anotado.",
    "Necesitas un lugar donde guardar datos antes de empezar a anotarlos.",
    [("def crear_base", "No recibe nada."),
     ("with closing", "Abre el archivo y lo cierra solo al terminar."),
     ('con.execute("""', "Crea la tabla con sus columnas, solo si todavía no "
      "existe.")]),
"anotar": ficha(
    "sqlite3", "Guardar un cálculo",
    "Escribe un resultado en el libro de obra.",
    {"libreria": "qué librería lo calculó", "calculo": "nombre del cálculo",
     "datos": "los datos usados", "resultado": "lo que salió"},
    "Nada: agrega una fila a la base de datos.",
    "Se ejecuta cada vez que pulsas «Anotar en el libro de obra».",
    "Guarda el resultado de ese momento. Si cambias los datos, vuelve a "
    "anotar.",
    "Quieres que un resultado siga ahí mañana, aunque cierres el programa.",
    [("def anotar", "Recibe lo que va en la fila."),
     ("with closing", "Abre la base de datos."),
     ('con.execute("INSERT', "INSERT agrega la fila. Cada ? se reemplaza de "
      "forma segura por un dato, junto con la fecha y hora.")]),
"consultar": ficha(
    "sqlite3", "Leer el libro de obra",
    "Trae lo guardado en forma de tabla, usando una consulta SQL.",
    {"sql": "la consulta; si no pones nada, trae todo"},
    "Una tabla de pandas.",
    "Para buscar, filtrar o contar tus cálculos.",
    "Solo permite leer: no puede borrar ni cambiar datos por accidente.",
    "Quieres contar cuántos cálculos hiciste con cada librería.",
    [("def consultar", "Recibe la consulta."),
     ("with closing", "Abre la base en modo ro (solo lectura)."),
     ("return", "Ejecuta la consulta y la convierte en tabla.")]),
"borrar_registros": ficha(
    "sqlite3", "Borrar anotaciones",
    "Elimina las filas que marcaste en el libro de obra.",
    {"ids": "los números de las filas"}, "Nada: borra esas filas.",
    "Para quitar pruebas antes de sacar el informe.",
    "No se puede deshacer.",
    "Anotaste pruebas que no quieres en tu informe final.",
    [("def borrar_registros", "Recibe los números de fila."),
     ("with closing", "Abre la base de datos."),
     ("con.executemany", "Repite DELETE una vez por cada fila marcada.")]),
"libro_excel": ficha(
    "openpyxl", "Libro de obra en Excel",
    "Pasa tus cálculos guardados a un Excel con dos hojas: una con los "
    "registros y otra con cada número en su propia celda.",
    {"tabla": "los registros del libro de obra, ya filtrados"},
    "El archivo de Excel, listo para descargar.",
    "Para tabular, ordenar, promediar o graficar resultados sin copiarlos a "
    "mano.",
    "Son los valores redondeados que se guardaron. Si cambias uno en Excel, "
    "el libro de obra no cambia.",
    "Guardaste 20 resultados y quieres ordenarlos y promediarlos en una hoja "
    "de cálculo.",
    [("def libro_excel", "Recibe la tabla con los registros."),
     ("libro = Workbook()", "Crea el Excel con dos hojas y sus encabezados."),
     ("for fila in tabla", "Copia cada registro a la primera hoja. Si tiene "
      "números, los separa y pone cada uno en una fila de la segunda."),
     ("for hoja, anchos", "Da formato: encabezado azul, ancho de columnas, "
      "fechas y botones de filtro."),
     ('for celda in numeros["F"]', "Da formato de número a los valores."),
     ("memoria = ", "Guarda el archivo en la memoria para que lo "
      "descargues.")], estacion="sqlite3"),
"memoria_pdf": ficha(
    "fpdf2", "Informe en PDF",
    "Arma una memoria de cálculo con tus anotaciones.",
    {"proyecto": "nombre de la obra", "autor": "tu nombre",
     "registros": "los cálculos elegidos", "notas": "observaciones"},
    "El archivo PDF, listo para descargar.",
    "Para entregar resultados ordenados en lugar de capturas de pantalla.",
    "Pone datos y resultados, no el desarrollo. Agrega tú el procedimiento si "
    "te lo piden.",
    "Tienes 8 cálculos guardados y debes entregarlos en un documento.",
    [("def memoria_pdf", "Recibe los datos del informe."),
     ("def limpio", "Cambia símbolos que esta letra no tiene, como Δ por "
      "«Delta»."),
     ("class Memoria", "Define lo que se repite en todas las páginas: la "
      "franja azul arriba y el número de página abajo."),
     ("pdf = Memoria()", "Crea el documento y escribe proyecto, autor y "
      "fecha."),
     ("for numero, fila", "Escribe cada cálculo con sus datos y resultado. Si "
      "no cabe, pasa a otra página."),
     ("if notas", "Agrega las observaciones y la línea para la firma.")]),
"plano_zapatas": ficha(
    "ezdxf", "Plano de zapatas",
    "Dibuja un plano de cimentación que se abre en AutoCAD.",
    {"nx, ny": "cantidad de ejes en cada dirección",
     "sx, sy": "separación entre ejes en metros",
     "B": "lado de la zapata", "columna": "lado de la columna"},
    "Un documento DXF con capas, ejes y cotas.",
    "Para no dibujar a mano decenas de zapatas iguales.",
    "Solo dibuja las medidas que le das; no calcula si la zapata resiste.",
    "Debes dibujar 40 zapatas iguales en AutoCAD.",
    [("def plano_zapatas", "Recibe las medidas de la malla."),
     ("doc = ezdxf.new", "Crea un plano vacío, en metros."),
     ("for nombre, color", "Crea una capa por tipo de elemento, cada una con "
      "su color."),
     ("def cuadrado", "Herramienta para dibujar un cuadrado en cualquier "
      "lugar."),
     ("def texto", "Herramienta para escribir un texto."),
     ("ancho, fondo", "Dibuja los ejes: letras en una dirección y números en "
      "la otra."),
     ("    for i in range(nx):\n        for j",
      "Dos for, uno dentro del otro, recorren todos los cruces y ponen "
      "zapata, columna y nombre."),
     ("cotas = ", "Agrega las medidas entre ejes.")]),
"vista_previa_cad": ficha(
    "ezdxf", "Vista previa del plano",
    "Muestra el plano en pantalla sin abrir AutoCAD.",
    {"doc": "el plano que creó plano_zapatas"},
    "Una figura de matplotlib.",
    "Para revisar el plano antes de descargarlo.",
    "Es solo una imagen; el archivo editable es el DXF.",
    "Quieres ver un DXF en una computadora que no tiene AutoCAD.",
    [("def vista_previa_cad", "Recibe el plano."),
     ("fig = plt.figure", "Crea una hoja vacía."),
     ("Frontend(", "Traduce cada línea y texto del CAD a matplotlib.")]),
"analizar_lote": ficha(
    "shapely", "Área de un lote",
    "Calcula el área de un terreno de cualquier forma y cuánto queda para "
    "construir después de los retiros.",
    {"vertices": "lista de esquinas (x, y) en orden",
     "retiro": "metros libres que debes dejar en cada lado"},
    "Dos polígonos: el lote y la zona edificable. Devuelve None si los lados "
    "se cruzan.",
    "En topografía y catastro, para lotes irregulares.",
    "Usa el mismo retiro en todos los lados; tu municipio puede pedir uno "
    "distinto al frente.",
    "Un lote tiene 5 lados desiguales y quieres su área.",
    [("def analizar_lote", "Recibe las esquinas y el retiro."),
     ("lote = Polygon", "Une las esquinas y forma el polígono."),
     ("if not lote.is_valid", "Comprueba que los lados no se crucen."),
     ("edificable = ", "buffer con número negativo encoge el polígono hacia "
      "adentro. Eso es justo un retiro."),
     ("return lote", "Devuelve ambos. Con .area y .length sabes el área y el "
      "perímetro.")],
    r"A = \frac{1}{2}\left|\sum (x_i\,y_{i+1} - x_{i+1}\,y_i)\right|"),
"portico": ficha(
    "anastruct", "Pórtico de hormigón",
    "Calcula qué pasa dentro de dos columnas y una viga cuando reciben carga "
    "y un empuje lateral.",
    {"luz, altura": "medidas del pórtico en metros",
     "w": "carga en la viga en kN/m", "F": "empuje lateral en kN",
     "lado_col, peralte": "tamaño de columnas y viga en metros",
     "fc": "resistencia del hormigón en kg/cm²"},
    "La estructura resuelta, de donde salen momentos, cortantes y "
    "desplazamientos.",
    "En análisis estructural, para ver cómo un sismo mueve un edificio.",
    "Es un análisis elástico sencillo. No diseña ni revisa la norma NEC.",
    "Un pórtico recibe un empuje lateral y quieres saber cuánto se mueve.",
    [("def portico", "Recibe medidas y cargas."),
     ("E = ", "Rigidez del hormigón según su resistencia, pasada a kN/m²."),
     ("def rigidez", "Calcula la rigidez de cada pieza según su sección. El "
      "peralte va al cubo: por eso ayuda tanto."),
     ("ss = SystemElements()", "Arma las tres barras: columna, viga y "
      "columna."),
     ("ss.add_support_fixed(node_id=1)", "Empotra las dos bases en el suelo."),
     ("if w:", "Pone las cargas."),
     ("ss.solve()", "Resuelve la estructura.")],
    r"E = 15100\sqrt{f'_c} \qquad I = \frac{b\,h^3}{12}"),
"cercha": ficha(
    "anastruct", "Cercha Pratt",
    "Calcula si cada barra de una cercha se estira o se aplasta, y con cuánta "
    "fuerza.",
    {"luz, altura": "medidas en metros", "paneles": "número par de divisiones",
     "P": "carga en kN en cada nudo inferior intermedio"},
    "La lista de barras y la fuerza de cada una: positiva es tracción, "
    "negativa es compresión.",
    "En estática, para comprobar el método de los nudos o de las secciones.",
    "No revisa el pandeo, que suele decidir el tamaño de las barras "
    "comprimidas.",
    "Debes saber qué barras de un techo metálico trabajan a tracción.",
    [("def cercha", "Recibe la geometría y la carga."),
     ("a = ", "Calcula la posición de los nudos de abajo y de arriba."),
     ("barras = ", "Une los nudos: cordones, extremos y montantes."),
     ("for i in range(1, paneles):               # diag",
      "Agrega las diagonales, inclinadas hacia el centro."),
     ("ss = SystemElements", "Pasa todas las barras a anastruct."),
     ("ss.add_support_hinged", "Pone un apoyo fijo y uno que puede rodar."),
     ("for nudo in", "Cuelga la carga en cada nudo y resuelve."),
     ("fuerzas = ", "Lee la fuerza de cada barra.")]),
"entrenar_modelos": ficha(
    "scikit-learn", "Estimar costos con IA",
    "Enseña a dos modelos a adivinar el costo de una obra a partir de "
    "ejemplos, y compara cuál acierta más.",
    {"n": "cantidad de obras de ejemplo"},
    "Los dos modelos entrenados con sus notas, y los costos del examen.",
    "Para entender cómo aprende una máquina. Con datos reales de una "
    "constructora daría estimaciones útiles.",
    "Las obras son inventadas. El costo que sale no es real.",
    "Tienes datos de 600 obras anteriores y quieres estimar una nueva.",
    [("@st.cache_resource", "Guarda el resultado para entrenar una sola vez."),
     ("azar = ", "Inventa 600 obras con área, pisos, acabado y distancia."),
     ("costo = ", "Les pone un costo con una regla, más una variación al azar "
      "que imita las sorpresas de obra."),
     ("X1, X2", "Separa: 75 % para estudiar y 25 % para el examen."),
     ("modelos = {}", "Prepara los dos modelos que van a competir."),
     ("modelo.fit", "fit es estudiar y predict es responder el examen."),
     ("modelos[nombre] = ", "Guarda las notas: R² (1 es perfecto) y el error "
      "medio en dólares.")]),
"crear_reto": ficha(
    "streamlit", "Problemas al azar",
    "Inventa un ejercicio distinto cada vez, con su respuesta y su fórmula.",
    {}, "La pregunta, la respuesta, la unidad y la fórmula.",
    "Para practicar antes de un examen.",
    "Son problemas de fórmula directa, más sencillos que los de un examen.",
    "Quieres practicar ejercicios sin que se repitan los números.",
    [("def crear_reto", "No recibe nada."),
     ("tipo = ", "Elige uno de seis temas al azar."),
     ('if tipo == "momento"', "Momento máximo de una viga: w·L²/8."),
     ('if tipo == "volumen"', "Hormigón para zapatas."),
     ('if tipo == "manning"', "Velocidad del agua en un canal."),
     ('if tipo == "esfuerzo"', "Esfuerzo en una columna: P/A."),
     ('if tipo == "pendiente"', "Pendiente de una vía."),
     ("d, n = ", "Si no fue ninguno de los anteriores, peso de varillas.")]),
}

# Qué hacer en cada estación: (qué calculas, cómo usarla, cómo leerla)
ESTACIONES = {
"math": ("Operaciones sueltas, alturas con ángulos y curvas de carretera.",
         "Elige una pestaña y mueve los datos o escribe tu operación.",
         "En la altura, la línea naranja es tu visual hacia la punta."),
"numpy": ("Las incógnitas de un sistema de 2 a 6 ecuaciones.",
          "Escribe los coeficientes en la tabla. La última columna es el "
          "resultado de cada ecuación.",
          "Si el error es casi cero (por ejemplo 1e-15), la solución es "
          "correcta."),
"pandas": ("El costo de una obra, total y por capítulo.",
           "Cambia cantidades y precios, o agrega filas al final.",
           "La barra más larga es donde conviene buscar ahorro."),
"matplotlib": ("Reacciones, cortante y momento de una viga con dos apoyos.",
               "Mueve la luz, las cargas y la posición de P.",
               "Donde el cortante cruza el cero, el momento es máximo."),
"plotly": ("Metros cúbicos de tierra que sobran o faltan.",
           "Sube o baja la plataforma amarilla hasta que corte y relleno se "
           "parezcan.",
           "Lo azul que sobresale se corta; lo que queda debajo del amarillo "
           "se rellena."),
"scipy": ("La cota de un punto sin medir y las medidas del canal más "
          "económico.",
          "Edita los puntos del levantamiento o mueve los datos del canal.",
          "Las líneas blancas son curvas de nivel: si están juntas, el "
          "terreno es empinado."),
"sympy": ("Derivada, integral, raíces y puntos críticos de f(x).",
          "Escribe tu función. Puedes poner 6x en lugar de 6*x.",
          "Donde la curva naranja (derivada) cruza el cero, la azul puede "
          "tener un máximo o un mínimo."),
"openpyxl": ("Kilos y quintales de acero de refuerzo.",
             "Llena una fila por tipo de varilla y descarga el Excel.",
             "Si cambias un número en el Excel, los totales se actualizan."),
"sqlite3": ("Aquí no se calcula: se guarda y se busca lo que hiciste.",
            "Escribe una nota o anota cálculos desde otras estaciones.",
            "Cada fila es un registro. En el Excel, la hoja Valores trae "
            "los números listos para tabular."),
"fpdf2": ("Aquí no se calcula: se arma tu informe en PDF.",
          "Anota cálculos primero; luego elígelos aquí y descarga.",
          "El informe pone los cálculos en el orden en que los elegiste."),
"ezdxf": ("Un plano de zapatas y el volumen de hormigón que necesitan.",
          "Define cuántos ejes hay y cada cuánto, y descarga el DXF.",
          "Celeste son zapatas, amarillo columnas y verde las cotas."),
"shapely": ("Área, perímetro y zona edificable de un lote irregular.",
            "Escribe las esquinas en orden, recorriendo el lindero.",
            "Lo naranja es lo que puedes construir después del retiro."),
"anastruct": ("Fuerzas internas y movimientos de pórticos y cerchas.",
              "Mueve las medidas y cargas, y cambia lo que quieres ver.",
              "En la cercha, azul es tracción (se estira) y naranja es "
              "compresión (se aplasta)."),
"scikit-learn": ("Un costo aproximado a partir de obras de ejemplo.",
                 "Describe tu obra con los sliders.",
                 "Mientras más cerca de la línea punteada estén los puntos, "
                 "mejor adivina el modelo."),
"streamlit": ("Ejercicios al azar para practicar.",
              "Calcula a mano, escribe la respuesta y revisa.",
              "Se acepta un 2 % de diferencia por redondeo."),
}

# Funciones que no calculan: arman la pantalla
PIEZAS = {
"separar_valores": "Saca los números de un resultado escrito como texto, para "
                   "ponerlos en el Excel.",
"desliza": "Crea un slider y recuerda su mínimo y máximo.",
"_valores_al_azar": "Elige un valor al azar para cada slider.",
"dados": "Muestra el botón «Lanzar los dados».",
"encabezado": "Escribe el título de la estación y su ayuda.",
"ver_codigo": "Muestra la explicación y el código de las funciones usadas.",
"boton_anotar": "Muestra el botón que guarda el resultado.",
"estilo_plotly": "Da el mismo aspecto a todos los gráficos interactivos.",
"mostrar_figura": "Muestra un gráfico de matplotlib y libera memoria.",
"_usar_funcion": "Copia el ejemplo que elegiste a la casilla f(x).",
"ficha": "Guarda la explicación de una función para esta guía.",
"partir_en_pasos": "Divide el código de una función en pasos.",
"probar_funcion": "Muestra los controles de la pestaña «Pruébala».",
"mostrar_ficha": "Muestra la explicación completa de una función.",
"nuevo_caso": "Prepara una pregunta para el juego de la guía.",
"juego_funciones": "Muestra el juego «¿Cuál usarías?».",
"guia": "Arma esta página.",
"sin_tildes": "Quita tildes para que el buscador encuentre más fácil.",
"portada": "Arma la página de inicio.",
"pagina": "Registra una estación en el menú.",
"fecha_en_palabras": "Escribe la fecha en español, con día y mes en palabras.",
"mostrar_fecha": "Muestra la fecha de hoy y la revisa cada minuto.",
"mostrar_logo": "Pone el logo de la universidad arriba a la izquierda.",
"aplicar_colores": "Pone los colores azules de la app.",
"principal": "Arranca todo: colores, base de datos y menú.",
}


def partir_en_pasos(nombre):
    """Corta el código de una función según los pasos de su ficha."""
    codigo = inspect.getsource(globals()[nombre])
    pasos, cortes, desde = GUIA[nombre]["pasos"], [], 0
    for inicio, _ in pasos:
        lugar = codigo.index(inicio, desde)
        cortes.append(codigo.rfind("\n", 0, lugar) + 1)
        desde = lugar + 1
    cortes[0] = 0
    return [(codigo[a:b].rstrip("\n"), texto) for a, b, (_, texto) in
            zip(cortes, cortes[1:] + [len(codigo)], pasos)]


def probar_funcion(nombre):
    """Controles para ejecutar una función. Devuelve (llamada, resultados)."""
    g = "g_" + nombre + "_"
    if nombre == "calculadora":
        texto = st.text_input("Operación", "3*sqrt(20) + sin(45)", key=g + "t")
        return f'calculadora("{texto}")', {
            "Resultado": f"{calculadora(texto):,.6g}"}
    if nombre == "altura_por_angulo":
        d = desliza("Distancia (m)", g + "d", 40, 5, 120, 1)
        ang = desliza("Ángulo (°)", g + "a", 35, 1, 75, 1)
        return f"altura_por_angulo({d}, {ang}, 1.5)", {
            "Altura": f"{altura_por_angulo(d, ang, 1.5):.2f} m"}
    if nombre == "curva_horizontal":
        R = desliza("Radio (m)", g + "r", 200, 30, 800, 10)
        delta = desliza("Deflexión (°)", g + "d", 60, 5, 120, 1)
        return f"curva_horizontal({R}, {delta})", {
            k: f"{v:.2f} m" for k, v in curva_horizontal(R, delta).items()}
    if nombre == "puente":
        L = desliza("Luz (m)", g + "l", 240, 60, 600, 10)
        f = desliza("Flecha (m)", g + "f", 30, 10, 70, 1)
        w = desliza("Carga (kN/m)", g + "w", 60, 10, 200, 5)
        H, T = puente(L, f, w)
        return f"puente({L}, {f}, {w})", {"Horizontal H": f"{H:,.0f} kN",
                                         "Tensión T": f"{T:,.0f} kN"}
    if nombre == "resolver_sistema":
        st.caption("Ecuaciones: a·x + b·y = c, y la segunda igual.")
        c = st.columns(3)
        v = [c[i % 3].number_input(t, value=float(n), key=g + str(i))
             for i, (t, n) in enumerate(zip(
                 ["a", "b", "c", "a de la 2.ª", "b de la 2.ª", "c de la 2.ª"],
                 [2, 1, 8, 1, -3, -3]))]
        r = resolver_sistema(np.array([v[:2], v[3:5]]), np.array([v[2], v[5]]))
        llamada = (f"resolver_sistema([[{v[0]:g}, {v[1]:g}], "
                   f"[{v[3]:g}, {v[4]:g}]], [{v[2]:g}, {v[5]:g}])")
        return llamada, ({"Respuesta": "Sin solución única"} if r is None else
                         {"x": f"{r['x'][0]:.4g}", "y": f"{r['x'][1]:.4g}",
                          "Determinante": f"{r['determinante']:.4g}"})
    if nombre == "calcular_presupuesto":
        i = desliza("Indirectos (%)", g + "i", 20, 0, 40, 1)
        _, _, directo, total = calcular_presupuesto(RUBROS, i)
        return f"calcular_presupuesto(RUBROS, {i})", {
            "Costo directo": f"$ {directo:,.2f}", "Total": f"$ {total:,.2f}"}
    if nombre == "viga_simple":
        L = desliza("Luz (m)", g + "l", 6, 2, 15, 1)
        w = desliza("Carga w (kN/m)", g + "w", 15, 0, 60, 1)
        P = desliza("Carga P en el centro (kN)", g + "p", 30, 0, 150, 5)
        _, _, M, R1, R2 = viga_simple(L, w, P, L / 2)
        return f"viga_simple({L}, {w}, {P}, {L / 2:g})", {
            "R1": f"{R1:.2f} kN", "R2": f"{R2:.2f} kN",
            "Momento máximo": f"{M.max():.2f} kN·m"}
    if nombre == "corte_y_relleno":
        pct = desliza("Altura de la plataforma (%)", g + "p", 50, 0, 100, 1)
        Z = crear_terreno(8, 12)[2]
        c, r = corte_y_relleno(Z, 100 + 0.08 * pct)
        return f"corte_y_relleno(Z, {100 + 0.08 * pct:.2f})", {
            "Corte": f"{c:,.0f} m³", "Relleno": f"{r:,.0f} m³"}
    if nombre == "interpolar_cota":
        x = desliza("x (m)", g + "x", 60, 0, 100, 1)
        y = desliza("y (m)", g + "y", 35, 0, 100, 1)
        return f"interpolar_cota(puntos, {x}, {y})", {
            "Cota": f"{interpolar_cota(PUNTOS.to_numpy(), x, y):.2f} m"}
    if nombre == "canal_optimo":
        Q = desliza("Caudal (m³/s)", g + "q", 5, 1, 50, 1)
        z = desliza("Talud z", g + "z", 1.0, 0.0, 3.0, 0.25)
        b, y, area, vel = canal_optimo(Q, 0.013, 0.002, z)
        return f"canal_optimo({Q}, 0.013, 0.002, {z})", {
            "Base b": f"{b:.2f} m", "Calado y": f"{y:.2f} m",
            "Velocidad": f"{vel:.2f} m/s"}
    if nombre == "analizar_funcion":
        texto = st.text_input("f(x) =", "x*exp(-x)", key=g + "t")
        _, _, derivada, integral, _, _ = analizar_funcion(texto)
        st.latex("f'(x) = " + sp.latex(derivada))
        st.latex(r"\int f(x)\,dx = " + sp.latex(integral) + " + C")
        return f'analizar_funcion("{texto}")', {}
    if nombre == "integral_definida":
        texto = st.text_input("f(x) =", "x^2", key=g + "t")
        a, b = st.slider("Límites", -10, 10, (0, 3), key=g + "ab")
        x, f = analizar_funcion(texto)[:2]
        valor = integral_definida(f, x, a, b) if a < b else 0.0
        return f"integral_definida({f}, x, {a}, {b})", {
            "Integral": "No existe" if valor is None else f"{valor:.4f}"}
    if nombre == "analizar_lote":
        a = desliza("Frente (m)", g + "a", 12, 6, 40, 1)
        b = desliza("Fondo (m)", g + "b", 25, 6, 60, 1)
        r = desliza("Retiro (m)", g + "r", 2.0, 0.0, 8.0, 0.5)
        lote, edif = analizar_lote([(0, 0), (a, 0), (a, b), (0, b)], r)
        return (f"analizar_lote([(0, 0), ({a}, 0), ({a}, {b}), (0, {b})], {r})",
                {"Lote": f"{lote.area:.2f} m²",
                 "Edificable": f"{edif.area:.2f} m²"})
    if nombre == "portico":
        F = desliza("Empuje lateral (kN)", g + "f", 40, 0, 150, 5)
        col = desliza("Lado de las columnas (m)", g + "c", 0.3, 0.2, 0.6, 0.05)
        ss = portico(5, 3, 25, F, col, 0.4)
        mov = max(abs(n["ux"]) for n in ss.get_node_displacements()) * 1000
        return f"portico(5, 3, 25, {F}, {col}, 0.4)", {
            "Se desplaza": f"{mov:.2f} mm"}
    if nombre == "cercha":
        h = desliza("Altura (m)", g + "h", 3.0, 1.0, 8.0, 0.5)
        P = desliza("Carga por nudo (kN)", g + "p", 20, 1, 100, 1)
        _, fuerzas = cercha(18, h, 6, P)
        return f"cercha(18, {h}, 6, {P})", {
            "Mayor tracción": f"{max(fuerzas):.1f} kN",
            "Mayor compresión": f"{-min(fuerzas):.1f} kN"}
    if nombre == "entrenar_modelos":
        modelos, _ = entrenar_modelos()
        return "entrenar_modelos()", {
            f"R² {n.lower()}": f"{m['r2']:.3f}" for n, m in modelos.items()}
    if nombre == "crear_reto":
        st.button("Inventar otro", icon=":material/casino:", key=g + "b")
        pregunta, respuesta, unidad, _ = crear_reto()
        st.markdown(pregunta)
        return "crear_reto()", {"Respuesta": f"{respuesta:,.3f} {unidad}"}
    return None


def mostrar_ficha(nombre):
    """Explicación completa de una función, con prueba y pasos."""
    f = GUIA[nombre]
    st.subheader(f["titulo"])
    st.markdown(f"`{nombre}` usa la librería `{f['lib']}`")
    st.markdown(f["para"])
    if f["formula"]:
        st.latex(f["formula"])
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown("**Qué le das**")
        st.markdown("\n".join(f"- `{k}`: {v}" for k, v in f["recibe"].items())
                    or "Nada, funciona sola.")
        st.markdown("**Qué te devuelve**")
        st.markdown(f["devuelve"])
    with c2:
        st.markdown("**Cuándo te ayuda**")
        st.markdown(f["usar"])
        st.markdown("**Ten cuidado**")
        st.markdown(f["cuidado"])
    prueba, pasos, codigo = st.tabs(["Pruébala", "Paso a paso",
                                     "Código completo"])
    with prueba:
        try:
            resultado = probar_funcion(nombre)
        except Exception as error:
            st.warning(f"No pude calcularlo: {error}.")
        else:
            if resultado is None:
                st.markdown("Esta función trabaja con archivos o dibujos. "
                            "Mírala en acción en su estación.")
            else:
                llamada, valores = resultado
                st.code(llamada, language="python")
                if valores:
                    for col, (k, v) in zip(st.columns(min(3, len(valores)))
                                           * 2, valores.items()):
                        col.metric(k, v)
        st.page_link(PAGINAS[f["estacion"]], label="Abrir la estación completa",
                     icon=":material/open_in_new:")
    with pasos:
        partes, clave = partir_en_pasos(nombre), "paso_" + nombre
        n = st.segmented_control("Paso", range(1, len(partes) + 1), default=1,
                                 required=True, key=clave)
        trozo, texto = partes[n - 1]
        st.markdown(texto)
        st.code(trozo, language="python")
    with codigo:
        st.code(inspect.getsource(globals()[nombre]), language="python")


def nuevo_caso():
    s = st.session_state
    anterior = s.get("caso", (None,))[0]
    correcta = random.choice([n for n in GUIA if n != anterior])
    otras = random.sample([n for n in GUIA if n != correcta
                           and GUIA[n]["lib"] != GUIA[correcta]["lib"]], 3)
    s.caso = (correcta, random.sample([correcta] + otras, 4))
    s.caso_resp = None


def juego_funciones():
    """Un caso de obra y cuatro funciones: elige la que lo resuelve."""
    s = st.session_state
    if "caso" not in s:
        nuevo_caso()
        s.caso_bien = s.caso_total = 0
    correcta, opciones = s.caso
    st.markdown(f"Llevas **{s.caso_bien} de {s.caso_total}** correctas.")
    st.subheader(GUIA[correcta]["caso"])
    for col, n in zip([*st.columns(2), *st.columns(2)], opciones):
        if col.button(f"{GUIA[n]['titulo']} (`{n}`)", key="op_" + n,
                      width="stretch", disabled=s.caso_resp is not None):
            s.caso_resp = n
            s.caso_total += 1
            s.caso_bien += n == correcta
            st.rerun()
    if s.caso_resp is not None:
        f = GUIA[correcta]
        texto = f"**{f['titulo']}** (`{correcta}`). {f['para']}"
        if s.caso_resp == correcta:
            st.success("Correcto: " + texto)
        else:
            st.error("La indicada era " + texto)
        st.button("Siguiente caso", type="primary", on_click=nuevo_caso,
                  icon=":material/skip_next:")


def sin_tildes(texto):
    return "".join(c for c in unicodedata.normalize("NFD", texto.lower())
                   if not unicodedata.combining(c))


def guia():
    st.title("Guía del código")
    st.markdown("Busca lo que necesitas calcular y mira qué función lo hace, "
                "pruébala y recorre su código paso a paso.")
    explorar, jugar, resto = st.tabs(
        ["Explora las funciones", "¿Cuál usarías?", "El resto del código"])
    with explorar:
        s, (c1, c2) = st.session_state, st.columns([1, 2.3], gap="large")
        if "guia_ir" in s:                    # se llegó desde una estación
            s.guia_f, s.guia_busca, s.guia_lib = s.pop("guia_ir"), "", "Todas"
        with c1:
            busca = sin_tildes(st.text_input(
                "¿Qué necesitas?", key="guia_busca",
                placeholder="viga, área, acero, agua..."))
            lib = st.selectbox("Librería", ["Todas"] + LIBRERIAS,
                               key="guia_lib")
            lista = [n for n, f in GUIA.items()
                     if lib in ("Todas", f["lib"]) and busca.strip() in
                     sin_tildes(" ".join([n, f["titulo"], f["para"], f["usar"],
                                          f["caso"]]))]
            if lista:
                if s.get("guia_f") not in lista:
                    s.guia_f = lista[0]
                elegida = st.radio(f"Funciones ({len(lista)})", lista,
                                   key="guia_f", format_func=lambda n:
                                   GUIA[n]["titulo"])
        with c2:
            if lista:
                mostrar_ficha(elegida)
            else:
                st.info("No encontré nada con esa búsqueda. Prueba con otra "
                        "palabra o elige «Todas» en librería.")
    with jugar:
        juego_funciones()
    with resto:
        st.markdown("Estas funciones no calculan nada de ingeniería: arman "
                    "los botones, las pantallas y el menú.")
        filas = [(n, t) for n, t in PIEZAS.items()]
        filas += [(f, f"Pantalla de la estación {lib}.") for f, lib in zip(
            ["est_math", "est_numpy", "est_pandas", "est_matplotlib",
             "est_plotly", "est_scipy", "est_sympy", "est_openpyxl",
             "est_sqlite", "est_fpdf", "est_ezdxf", "est_shapely",
             "est_anastruct", "est_sklearn", "est_streamlit"], LIBRERIAS)]
        nombre = st.selectbox("Elige una para ver su código",
                              [n for n, _ in filas],
                              format_func=lambda n: f"{n}: {dict(filas)[n]}")
        st.code(inspect.getsource(globals()[nombre]), language="python")


# =====================================================================
# PARTE 4. ESTACIONES (pantallas)
# =====================================================================
def est_math():
    encabezado("math", "Calculadora de campo",
               "Trigonometría y raíces para resolver un número a la vez.")
    libre, altura, curva = st.tabs(
        ["Calcula lo que quieras", "Altura de un edificio", "Curva de carretera"])
    with libre:
        expresion = st.text_input(
            "Escribe tu operación", "sqrt(3^2 + 4^2) * sin(30)",
            help="Usa sin, cos, tan, sqrt, log10, exp, pi, factorial...")
        grados = st.toggle("Ángulos en grados", True)
        try:
            valor = calculadora(expresion, grados)
            st.metric("Resultado", f"{valor:,.6g}")
            boton_anotar("math", "Operación libre", expresion, f"{valor:,.6g}")
        except Exception as error:
            st.warning(f"No pude calcularlo: {error}. "
                       "Ejemplo válido: 2 * pi * sqrt(9.8)")
        ver_codigo(calculadora)
    with altura:
        c1, c2 = st.columns([1, 1.5], gap="large")
        with c1:
            d = desliza("Distancia al edificio (m)", "m_d", 40.0, 5.0, 120.0, 0.5)
            ang = desliza("Ángulo de elevación (°)", "m_a", 35.0, 1.0, 75.0, 0.5)
            hi = desliza("Altura del instrumento (m)", "m_h", 1.5, 1.0, 2.0, 0.05)
            dados("m_d", "m_a", "m_h")
        H = altura_por_angulo(d, ang, hi)
        with c2:
            st.metric("Altura del edificio", f"{H:.2f} m",
                      f"unos {max(1, round(H / 3))} pisos", delta_color="off",
                      delta_arrow="off")
            fig = go.Figure()
            fig.add_shape(type="rect", x0=d, x1=d + max(6, H * .35), y0=0, y1=H,
                          fillcolor=AZUL, opacity=0.15, line_width=0)
            fig.add_scatter(x=[0, d, d], y=[hi, H, hi], mode="lines",
                            line=dict(color=NARANJA, width=2), name="Visual")
            fig.add_scatter(x=[0, 0], y=[0, hi], mode="lines", name="Teodolito",
                            line=dict(color=TINTA, width=5))
            fig.update_yaxes(scaleanchor="x", title="m")
            st.plotly_chart(estilo_plotly(fig, 320, showlegend=False))
        boton_anotar("math", "Altura de edificio",
                     f"d = {d} m, ángulo = {ang}°, instrumento = {hi} m",
                     f"H = {H:.2f} m")
        ver_codigo(altura_por_angulo)
    with curva:
        c1, c2 = st.columns([1, 1.5], gap="large")
        with c1:
            R = desliza("Radio (m)", "c_r", 200, 30, 800, 5)
            delta = desliza("Deflexión Δ (°)", "c_d", 60, 5, 120, 1)
            dados("c_r", "c_d")
            elementos = curva_horizontal(R, delta)
            st.dataframe(pd.DataFrame(elementos.items(),
                                      columns=["Elemento", "Metros"]),
                         hide_index=True, column_config={
                "Metros": st.column_config.NumberColumn(format="%.2f")})
        with c2:
            T, g = elementos["Tangente"], math.radians(delta)
            t = np.linspace(0, g, 80)
            fig = go.Figure()
            fig.add_scatter(x=[0, T, T + T * math.cos(g)],
                            y=[0, 0, T * math.sin(g)], name="Tangentes",
                            mode="lines", line=dict(color=GRIS, width=1.5))
            fig.add_scatter(x=R * np.sin(t), y=R * (1 - np.cos(t)),
                            name="Curva", mode="lines",
                            line=dict(color=NARANJA, width=5))
            fig.update_yaxes(scaleanchor="x", title="m")
            st.plotly_chart(estilo_plotly(fig, 420))
        boton_anotar("math", "Curva horizontal", f"R = {R} m, Δ = {delta}°",
                     f"T = {T:.2f} m, L = {elementos['Longitud de curva']:.2f} m")
        ver_codigo(curva_horizontal)


def est_numpy():
    encabezado("numpy", "Sistemas de ecuaciones",
               "Escribe la matriz y obtén todas las incógnitas de un golpe.")
    n = st.segmented_control("Número de incógnitas", [2, 3, 4, 5, 6],
                             default=3, required=True)
    semilla = st.session_state.setdefault("np_semilla", 0)
    if semilla == 0 and n == 3:
        A0 = np.array([[4., -1., 0.], [-1., 4., -1.], [0., -1., 4.]])
        b0 = np.array([[100.], [100.], [100.]])
    else:
        azar = np.random.default_rng(semilla + n)
        A0 = azar.integers(-5, 6, (n, n)).astype(float)
        A0 += np.diag([12.0] * n)
        b0 = azar.integers(-50, 51, (n, 1)).astype(float)
    tabla0 = pd.DataFrame(np.hstack([A0, b0]),
                          columns=[f"x{i + 1}" for i in range(n)] + ["= b"])
    tabla = st.data_editor(tabla0, hide_index=True, key=f"np_{n}_{semilla}")
    if st.button("Otra matriz al azar", icon=":material/casino:"):
        st.session_state.np_semilla = random.randint(1, 9999)
        st.rerun()
    datos = tabla.fillna(0).to_numpy(float)
    A, b = datos[:, :-1], datos[:, -1]
    r = resolver_sistema(A, b)
    if r is None:
        st.warning("Este sistema no tiene solución única: una fila es "
                   "combinación de las otras. Cambia algún coeficiente.")
        return
    for columna, (i, valor) in zip(st.columns(n), enumerate(r["x"], 1)):
        columna.metric(f"x{i}", f"{valor:.4g}")
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown("**Matriz inversa**")
        st.dataframe(pd.DataFrame(r["inversa"]).round(4), hide_index=True)
    with c2:
        st.markdown("**Comprobación**")
        st.write(f"Determinante: {r['determinante']:,.4g}")
        st.write(f"Error máximo de A·x − b: {r['error']:.1e}")
    boton_anotar("numpy", "Sistema de ecuaciones", f"{n} incógnitas",
                 ", ".join(f"x{i} = {v:.4g}" for i, v in enumerate(r["x"], 1)))
    ver_codigo(resolver_sistema)


RUBROS = pd.DataFrame([
    ["Preliminares", "Replanteo y nivelación", "m²", 150.0, 1.80],
    ["Preliminares", "Excavación manual", "m³", 48.0, 11.50],
    ["Estructura", "Hormigón f'c 210 en zapatas", "m³", 14.0, 145.0],
    ["Estructura", "Hormigón f'c 210 en columnas", "m³", 8.5, 190.0],
    ["Estructura", "Acero de refuerzo", "kg", 2600.0, 1.95],
    ["Albañilería", "Mampostería de bloque", "m²", 320.0, 13.40],
    ["Albañilería", "Enlucido de paredes", "m²", 640.0, 7.60],
    ["Acabados", "Cerámica de piso", "m²", 140.0, 21.0],
    ["Acabados", "Pintura interior", "m²", 640.0, 3.90],
], columns=["Capítulo", "Rubro", "Unidad", "Cantidad", "Precio unitario"])


def est_pandas():
    encabezado("pandas", "Presupuesto de obra",
               "Edita la tabla o agrega filas; todo se recalcula al instante.")
    st.caption("Los precios son de ejemplo. Cámbialos por los de tu ciudad.")
    subido = st.file_uploader("¿Tienes tu propio presupuesto en CSV?", "csv",
                              help="Columnas: " + ", ".join(RUBROS.columns))
    base = RUBROS
    if subido:
        try:
            propio = pd.read_csv(subido)
            base = propio[list(RUBROS.columns)].astype(
                {"Cantidad": float, "Precio unitario": float})
        except (KeyError, ValueError, pd.errors.ParserError):
            st.warning("El CSV debe tener estas columnas, con números en las "
                       "dos últimas: " + ", ".join(RUBROS.columns))
    editada = st.data_editor(base, num_rows="dynamic", hide_index=True,
                             column_config={"Precio unitario": st.column_config
                                            .NumberColumn(format="$ %.2f")})
    indirectos = desliza("Costos indirectos (%)", "p_i", 20, 0, 40, 1)
    tabla, resumen, directo, total = calcular_presupuesto(editada, indirectos)
    if directo <= 0:
        st.info("Agrega cantidades y precios para ver el total.")
        return
    c1, c2, c3 = st.columns(3)
    c1.metric("Costo directo", f"$ {directo:,.2f}")
    c2.metric("Indirectos", f"$ {total - directo:,.2f}")
    c3.metric("Total de la obra", f"$ {total:,.2f}")
    fig = go.Figure(go.Bar(
        x=resumen.values, y=resumen.index, orientation="h", width=0.45,
        marker=dict(color=AZUL, cornerradius=4), cliponaxis=False,
        text=[f"$ {v:,.0f}" for v in resumen], textposition="outside",
        customdata=100 * resumen / directo,
        hovertemplate="%{y}: $ %{x:,.2f} (%{customdata:.1f} %)<extra></extra>"))
    fig.update_xaxes(range=[0, resumen.max() * 1.18], tickprefix="$ ")
    st.subheader("En qué se va el dinero")
    st.plotly_chart(estilo_plotly(fig, 90 + 55 * len(resumen)))
    caro = tabla.loc[tabla["Subtotal"].idxmax()]
    st.info(f"El rubro que más pesa es **{caro['Rubro']}**: "
            f"{100 * caro['Subtotal'] / directo:.1f} % del costo directo.")
    boton_anotar("pandas", "Presupuesto",
                 f"{len(tabla)} rubros, indirectos {indirectos} %",
                 f"Total = $ {total:,.2f}")
    ver_codigo(calcular_presupuesto)


def est_matplotlib():
    encabezado("matplotlib", "Diagramas de una viga",
               "Mueve las cargas y mira cómo cambian el cortante y el momento.")
    c1, c2 = st.columns([1, 2.2], gap="large")
    with c1:
        L = desliza("Luz L (m)", "v_l", 6.0, 2.0, 15.0, 0.5)
        w = desliza("Carga uniforme w (kN/m)", "v_w", 15.0, 0.0, 60.0, 1.0)
        P = desliza("Carga puntual P (kN)", "v_p", 30.0, 0.0, 150.0, 5.0)
        pos = desliza("Posición de P (% de la luz)", "v_a", 35, 5, 95, 5)
        dados("v_l", "v_w", "v_p", "v_a")
    a = L * pos / 100
    x, V, M, R1, R2 = viga_simple(L, w, P, a)
    with c2:
        k1, k2, k3 = st.columns(3)
        k1.metric("Reacción izquierda", f"{R1:.2f} kN")
        k2.metric("Reacción derecha", f"{R2:.2f} kN")
        k3.metric("Momento máximo", f"{M.max():.2f} kN·m")
        fig = dibujar_diagramas(x, V, M, L, w, P, a)
        imagen = io.BytesIO()
        fig.savefig(imagen, dpi=200)
        mostrar_figura(fig)
        st.download_button("Descargar imagen", imagen.getvalue(),
                           "diagramas_viga.png", icon=":material/download:")
    boton_anotar("matplotlib", "Viga simplemente apoyada",
                 f"L = {L} m, w = {w} kN/m, P = {P} kN en x = {a:.2f} m",
                 f"Mmax = {M.max():.2f} kN·m, R1 = {R1:.2f} kN, R2 = {R2:.2f} kN")
    ver_codigo(viga_simple, dibujar_diagramas)


def est_plotly():
    encabezado("plotly", "Movimiento de tierras en 3D",
               "Gira el terreno con el mouse y busca la cota que iguala "
               "corte y relleno.")
    c1, c2 = st.columns([1, 2.4], gap="large")
    with c1:
        relieve = desliza("Desnivel del terreno (m)", "t_r", 8.0, 1.0, 20.0, 0.5)
        semilla = desliza("Forma del terreno", "t_s", 12, 1, 200, 1)
        pct = desliza("Altura de la plataforma (%)", "t_p", 30, 0, 100, 1)
        dados("t_r", "t_s", "t_p")
        X, Y, Z = crear_terreno(relieve, semilla)
        cota = 100 + relieve * pct / 100
        corte, relleno = corte_y_relleno(Z, cota)
        st.metric("Cota de la plataforma", f"{cota:.2f} m")
        st.metric("Corte", f"{corte:,.0f} m³")
        st.metric("Relleno", f"{relleno:,.0f} m³")
    with c2:
        fig = go.Figure()
        fig.add_surface(x=X, y=Y, z=Z, colorscale=TERRENO, name="Terreno",
                        colorbar=dict(title="Cota (m)", thickness=12),
                        hovertemplate="Cota %{z:.2f} m<extra></extra>")
        fig.add_surface(x=X, y=Y, z=np.full_like(Z, cota), showscale=False,
                        colorscale=[[0, AMARILLO], [1, AMARILLO]], opacity=0.6,
                        hovertemplate="Plataforma %{z:.2f} m<extra></extra>")
        fig.update_layout(scene=dict(
            xaxis_title="x (m)", yaxis_title="y (m)", zaxis_title="Cota (m)",
            aspectratio=dict(x=1, y=1, z=0.4),
            camera=dict(eye=dict(x=1.1, y=-1.2, z=0.8))), uirevision="fijo")
        st.plotly_chart(estilo_plotly(fig, 560))
    balance = corte - relleno
    if abs(balance) < 0.02 * max(corte + relleno, 1):
        st.success("Terreno compensado: casi no compras ni botas material.")
    elif balance > 0:
        st.info(f"Sobran {balance:,.0f} m³, unas {math.ceil(balance / 8):,} "
                "volquetas de 8 m³. Sube la plataforma para compensar.")
    else:
        st.info(f"Faltan {-balance:,.0f} m³, unas {math.ceil(-balance / 8):,} "
                "volquetas de 8 m³. Baja la plataforma para compensar.")
    st.caption("Volúmenes sin factor de esponjamiento ni compactación.")
    boton_anotar("plotly", "Corte y relleno",
                 f"Lote de 60 x 60 m, desnivel {relieve} m, cota {cota:.2f} m",
                 f"Corte = {corte:,.0f} m³, relleno = {relleno:,.0f} m³")
    ver_codigo(crear_terreno, corte_y_relleno)


PUNTOS = pd.DataFrame(
    [[0, 0, 100.0], [50, 0, 102.5], [100, 0, 101.2], [0, 50, 103.8],
     [45, 55, 107.4], [100, 50, 104.1], [0, 100, 102.0], [55, 100, 105.6],
     [100, 100, 103.3], [25, 25, 103.0], [75, 70, 106.2]],
    columns=["x (m)", "y (m)", "Cota (m)"]).astype(float)


def est_scipy():
    encabezado("scipy", "Interpolar y optimizar",
               "Estima lo que no mediste y encuentra el diseño más económico.")
    topo, canal = st.tabs(["Cota de un punto", "Canal más económico"])
    with topo:
        c1, c2 = st.columns([1, 1.6], gap="large")
        with c1:
            st.markdown("**Puntos del levantamiento**")
            puntos = st.data_editor(PUNTOS, num_rows="dynamic", hide_index=True,
                                    height=280).dropna().to_numpy(float)
            px = desliza("x del punto buscado (m)", "s_x", 60.0, 0.0, 100.0, 1.0)
            py = desliza("y del punto buscado (m)", "s_y", 35.0, 0.0, 100.0, 1.0)
            dados("s_x", "s_y")
        try:
            cota = interpolar_cota(puntos, px, py)
            eje_x = np.linspace(puntos[:, 0].min(), puntos[:, 0].max(), 70)
            eje_y = np.linspace(puntos[:, 1].min(), puntos[:, 1].max(), 70)
            malla = griddata(puntos[:, :2], puntos[:, 2],
                             tuple(np.meshgrid(eje_x, eje_y)), method="linear")
        except Exception:
            st.warning("Necesito al menos 3 puntos que no estén en línea recta.")
            cota = None
        if cota is not None:
            with c2:
                if math.isnan(cota):
                    st.warning("Ese punto queda fuera de lo levantado. "
                               "Elige uno dentro del área de los puntos.")
                else:
                    st.metric(f"Cota en ({px:g}, {py:g})", f"{cota:.2f} m")
                fig = go.Figure(go.Contour(
                    x=eje_x, y=eje_y, z=malla, colorscale=TERRENO,
                    line=dict(color="white", width=1),
                    colorbar=dict(title="Cota (m)", thickness=12)))
                fig.add_scatter(x=puntos[:, 0], y=puntos[:, 1], mode="markers",
                                name="Medidos", marker=dict(
                                    color=TINTA, size=9,
                                    line=dict(color="white", width=2)))
                fig.add_scatter(x=[px], y=[py], mode="markers", name="Buscado",
                                marker=dict(color=AMARILLO, size=17,
                                            symbol="star",
                                            line=dict(color=TINTA, width=1.5)))
                fig.update_yaxes(scaleanchor="x")
                st.plotly_chart(estilo_plotly(fig, 470))
            if not math.isnan(cota):
                boton_anotar("scipy", "Interpolación de cota",
                             f"{len(puntos)} puntos, x = {px:g}, y = {py:g}",
                             f"Cota = {cota:.2f} m")
        ver_codigo(interpolar_cota)
    with canal:
        c1, c2 = st.columns([1, 1.6], gap="large")
        with c1:
            Q = desliza("Caudal Q (m³/s)", "q_q", 5.0, 0.5, 50.0, 0.5)
            S = desliza("Pendiente S (%)", "q_s", 0.2, 0.05, 2.0, 0.05)
            z = desliza("Talud z (horizontal por 1 vertical)", "q_z",
                        1.0, 0.0, 3.0, 0.25)
            material = st.selectbox("Revestimiento", [
                "Hormigón (n = 0.013)", "Mampostería (n = 0.025)",
                "Tierra (n = 0.030)"])
            dados("q_q", "q_s", "q_z")
        n = float(material.split("= ")[1].rstrip(")"))
        try:
            b, y, area, vel = canal_optimo(Q, n, S / 100, z)
        except ValueError as error:
            st.warning(f"{str(error).capitalize()}. Prueba otros datos.")
        else:
            with c2:
                k = [*st.columns(2), *st.columns(2)]
                k[0].metric("Base b", f"{b:.2f} m")
                k[1].metric("Calado y", f"{y:.2f} m")
                k[2].metric("Área", f"{area:.2f} m²")
                k[3].metric("Velocidad", f"{vel:.2f} m/s")
                T = b / 2 + z * y
                fig = go.Figure(go.Scatter(
                    x=[-T, -b / 2, b / 2, T, -T], y=[y, 0, 0, y, y],
                    fill="toself", mode="lines", name="Agua",
                    fillcolor="rgba(31,99,196,.25)",
                    line=dict(color=AZUL, width=1)))
                m = 1.2
                fig.add_scatter(x=[-b / 2 - z * y * m, -b / 2, b / 2,
                                   b / 2 + z * y * m], y=[y * m, 0, 0, y * m],
                                mode="lines", name="Canal",
                                line=dict(color=TINTA, width=4))
                fig.update_yaxes(scaleanchor="x", title="m")
                st.plotly_chart(estilo_plotly(fig, 360))
            boton_anotar("scipy", "Canal trapezoidal óptimo",
                         f"Q = {Q} m³/s, n = {n}, S = {S} %, z = {z}",
                         f"b = {b:.2f} m, y = {y:.2f} m, V = {vel:.2f} m/s")
        ver_codigo(canal_optimo)


def _usar_funcion(clave):
    st.session_state.sy_f = st.session_state[clave] or st.session_state.sy_f
    st.session_state[clave] = None


def est_sympy():
    encabezado("sympy", "Derivadas e integrales exactas",
               "Escribe cualquier f(x) y mira el desarrollo con fracciones y "
               "raíces, sin decimales.")
    st.session_state.setdefault("sy_f", "x^3 - 6x^2 + 9x")
    texto = st.text_input("f(x) =", key="sy_f")
    st.pills("O prueba una de estas",
             ["x^2 - 5x + 6", "x*exp(-x)", "sin(x)/2 + x/4", "1/(x^2 + 1)",
              "20x - 5x^2/2"], key="sy_p", on_change=_usar_funcion,
             args=("sy_p",))
    try:
        x, f, derivada, integral, raices, criticos = analizar_funcion(texto)
    except Exception as error:
        st.warning(f"No pude leer la función: {error}. "
                   "Ejemplo válido: x^2 - 5x + 6")
        return
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.latex("f(x) = " + sp.latex(f))
        st.latex("f'(x) = " + sp.latex(derivada))
        st.latex(r"\int f(x)\,dx = " + sp.latex(integral) + " + C")
        st.markdown("**Donde f(x) = 0**")
        st.latex("x \\in " + sp.latex(raices))
        st.markdown("**Posibles máximos y mínimos, donde f'(x) = 0**")
        st.latex("x \\in " + sp.latex(criticos))
    with c2:
        a, b = st.slider("Intervalo", -10.0, 10.0, (-1.0, 5.0), 0.5)
        xs = np.linspace(a, b, 500)
        fig = go.Figure()
        for expr, nombre, color in ((f, "f(x)", AZUL),
                                    (derivada, "f'(x)", NARANJA)):
            with np.errstate(all="ignore"):
                ys = np.asarray(sp.lambdify(x, expr, "numpy")(xs))
            ys = np.broadcast_to(ys, xs.shape)
            ys = np.where(np.isreal(ys), ys.real, np.nan).astype(float)
            ys = np.where(np.abs(ys) < 1e6, ys, np.nan)
            fig.add_scatter(x=xs, y=ys, name=nombre, mode="lines",
                            line=dict(color=color, width=2),
                            fill="tozeroy" if nombre == "f(x)" else None,
                            fillcolor="rgba(31,99,196,.1)")
        fig.update_xaxes(title="x")
        st.plotly_chart(estilo_plotly(fig, 380, hovermode="x unified"))
        if a < b:
            try:
                area = integral_definida(f, x, a, b)
            except Exception:                 # sympy no pudo decidirlo
                area = None
            if area is not None:
                st.metric(f"Integral de {a:g} a {b:g}", f"{area:.4f}")
            else:
                st.info("No hay integral definida en ese intervalo: la función "
                        "se corta o deja de ser real. Prueba otro.")
    boton_anotar("sympy", "Análisis de función", f"f(x) = {f}",
                 f"f'(x) = {derivada}")
    ver_codigo(analizar_funcion, integral_definida)


def est_openpyxl():
    encabezado("openpyxl", "Planilla de acero en Excel",
               "Llena la tabla y descarga un archivo con formato y fórmulas "
               "que siguen funcionando.")
    proyecto = st.text_input("Proyecto", "Vivienda de dos pisos")
    ejemplo = pd.DataFrame(
        [["Mc101", 12, 48, 3.6], ["Mc102", 10, 160, 1.4],
         ["Mv201", 16, 24, 6.2], ["Mz301", 14, 72, 1.5]],
        columns=["Marca", "Diámetro (mm)", "Cantidad", "Longitud (m)"])
    tabla = st.data_editor(
        ejemplo, num_rows="dynamic", hide_index=True, column_config={
            "Diámetro (mm)": st.column_config.SelectboxColumn(
                options=[8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32]),
            "Cantidad": st.column_config.NumberColumn(min_value=0, step=1),
            "Longitud (m)": st.column_config.NumberColumn(min_value=0.0)})
    tabla = tabla.dropna()
    if tabla.empty:
        st.info("Agrega al menos una fila completa para crear la planilla.")
        return
    peso = (0.00617 * tabla["Diámetro (mm)"].astype(float)**2
            * tabla["Cantidad"] * tabla["Longitud (m)"]).sum()
    c1, c2, c3 = st.columns(3)
    c1.metric("Acero total", f"{peso:,.1f} kg")
    c2.metric("En quintales", f"{peso / 45.36:,.2f} qq")
    c3.metric("Fórmulas en el Excel", 2 * len(tabla) + 2)
    filas = [(str(m), float(d), int(c), float(l))
             for m, d, c, l in tabla.itertuples(index=False)]
    st.download_button("Descargar Excel", planilla_de_acero(filas, proyecto),
                       "planilla_acero.xlsx", icon=":material/table_view:")
    boton_anotar("openpyxl", "Planilla de acero",
                 f"{proyecto}, {len(filas)} marcas",
                 f"{peso:,.1f} kg = {peso / 45.36:,.2f} qq")
    ver_codigo(planilla_de_acero)


def est_sqlite():
    encabezado("sqlite3", "Libro de obra",
               "Aquí queda guardado todo lo que anotas, aunque cierres el "
               "programa.")
    with st.form("nota", clear_on_submit=True, border=False):
        c1, c2 = st.columns([4, 1], vertical_alignment="bottom")
        nota = c1.text_input("Nota del día",
                             placeholder="Hoy se fundieron 4 zapatas")
        if c2.form_submit_button("Guardar nota", type="primary") and nota:
            anotar("sqlite3", "Nota de obra", "Escrita a mano", nota)
    tabla = consultar()
    if tabla.empty:
        st.info("El libro está vacío. Escribe una nota o anota un cálculo "
                "desde cualquier estación.")
    else:
        filtro = st.pills("Ver solo", sorted(tabla["libreria"].unique()),
                          selection_mode="multi")
        if filtro:
            tabla = tabla[tabla["libreria"].isin(filtro)]
        elegidas = st.dataframe(
            tabla, hide_index=True, on_select="rerun", key="libro",
            selection_mode="multi-row").selection.rows
        elegidas = [i for i in elegidas if i < len(tabla)]
        if elegidas and st.button(f"Borrar {len(elegidas)} seleccionados",
                                  icon=":material/delete:"):
            borrar_registros(tabla.iloc[elegidas]["id"])
            del st.session_state["libro"]
            st.rerun()
        if not elegidas:
            st.caption("Marca filas si quieres borrarlas.")
        st.download_button(
            f"Descargar en Excel ({len(tabla)} registros)", libro_excel(tabla),
            "libro_de_obra.xlsx", type="primary", icon=":material/table_view:",
            help="Incluye una hoja con cada número en su propia celda. Si "
                 "filtraste por librería, descarga solo esas filas.")
    with st.expander("Pregúntale a la base con SQL", icon=":material/terminal:"):
        sql = st.text_area("Consulta", "SELECT libreria, COUNT(*) AS veces\n"
                           "FROM registros\nGROUP BY libreria\n"
                           "ORDER BY veces DESC")
        try:
            st.dataframe(consultar(sql), hide_index=True)
        except Exception as error:
            st.warning(f"SQLite respondió: {error}. Solo se permiten "
                       "consultas de lectura (SELECT).")
    ver_codigo(crear_base, anotar, consultar, libro_excel)


def est_fpdf():
    encabezado("fpdf2", "Memoria de cálculo en PDF",
               "Convierte tus anotaciones del libro de obra en un informe.")
    tabla = consultar()
    c1, c2 = st.columns(2)
    proyecto = c1.text_input("Proyecto", "Vivienda de dos pisos")
    autor = c2.text_input("Tu nombre", "Estudiante de Ingeniería Civil")
    notas = st.text_area("Observaciones", placeholder="Opcional")
    if tabla.empty:
        st.info("Todavía no hay cálculos. Ve a cualquier estación, pulsa "
                "«Anotar en el libro de obra» y vuelve aquí.")
        return
    etiquetas = {int(f.id): f"{f.id}. {f.calculo}: {f.resultado}"
                 for f in tabla.itertuples()}
    elegidos = st.multiselect("Cálculos que van en el informe",
                              list(etiquetas), list(etiquetas)[:5],
                              format_func=etiquetas.get)
    if not elegidos:
        st.info("Elige al menos un cálculo.")
        return
    registros = tabla.set_index("id").loc[elegidos].to_dict("records")
    st.download_button(
        "Descargar PDF", memoria_pdf(proyecto, autor, registros, notas),
        "memoria_de_calculo.pdf", type="primary",
        icon=":material/picture_as_pdf:", on_click=anotar,
        args=("fpdf2", "Memoria en PDF", proyecto,
              f"{len(registros)} cálculos incluidos"))
    ver_codigo(memoria_pdf)


def est_ezdxf():
    encabezado("ezdxf", "Plano de cimentación para AutoCAD",
               "Define la malla y el plano se dibuja solo, con capas, ejes y "
               "cotas.")
    c1, c2 = st.columns([1, 2], gap="large")
    with c1:
        nx = desliza("Ejes con letra", "z_nx", 4, 2, 10, 1)
        ny = desliza("Ejes con número", "z_ny", 3, 2, 10, 1)
        sx = desliza("Separación en x (m)", "z_sx", 4.0, 2.5, 8.0, 0.25)
        sy = desliza("Separación en y (m)", "z_sy", 3.5, 2.5, 8.0, 0.25)
        B = desliza("Lado de la zapata (m)", "z_b", 1.5, 0.8, 2.4, 0.1)
        col = desliza("Lado de la columna (m)", "z_c", 0.3, 0.2, 0.6, 0.05)
        h = desliza("Altura de la zapata (m)", "z_h", 0.4, 0.2, 0.8, 0.05)
        dados("z_nx", "z_ny", "z_sx", "z_sy", "z_b", "z_c", "z_h")
    inicio = time.perf_counter()
    doc = plano_zapatas(nx, ny, sx, sy, B, col)
    segundos = time.perf_counter() - inicio
    hormigon = nx * ny * B**2 * h
    with c2:
        k1, k2, k3 = st.columns(3)
        k1.metric("Zapatas dibujadas", nx * ny)
        k2.metric("Tiempo de dibujo", f"{segundos * 1000:.0f} ms")
        k3.metric("Hormigón", f"{hormigon:.2f} m³")
        mostrar_figura(vista_previa_cad(doc))
        texto = io.StringIO()
        doc.write(texto)
        st.download_button("Descargar DXF", texto.getvalue().encode("utf-8"),
                           "plano_zapatas.dxf", icon=":material/architecture:")
    boton_anotar("ezdxf", "Plano de zapatas",
                 f"Malla {nx} x {ny}, B = {B} m, h = {h} m",
                 f"{nx * ny} zapatas, {hormigon:.2f} m³ de hormigón")
    ver_codigo(plano_zapatas)


def est_shapely():
    encabezado("shapely", "Área de un lote",
               "Ingresa los linderos, aplica el retiro y descubre cuánto "
               "puedes construir.")
    lote0 = pd.DataFrame([[0, 0], [24, -2], [30, 14], [16, 25], [-2, 18]],
                         columns=["x (m)", "y (m)"], dtype=float)
    c1, c2 = st.columns([1, 1.8], gap="large")
    with c1:
        st.markdown("**Vértices en orden**")
        v = st.data_editor(lote0, num_rows="dynamic", hide_index=True
                           ).dropna().to_numpy(float)
        retiro = desliza("Retiro por todos los lados (m)", "l_r",
                         3.0, 0.0, 8.0, 0.25)
    if len(v) < 3:
        st.info("Un lote necesita al menos 3 vértices.")
        return
    r = analizar_lote(v, retiro)
    if r is None:
        st.warning("Los lados del lote se cruzan o no encierran área. Escribe "
                   "los vértices en orden, recorriendo el lindero.")
        return
    lote, edificable = r
    partes = [p for p in getattr(edificable, "geoms", [edificable])
              if not p.is_empty]
    with c2:
        k1, k2, k3 = st.columns(3)
        k1.metric("Área del lote", f"{lote.area:,.2f} m²")
        k2.metric("Perímetro", f"{lote.length:,.2f} m")
        k3.metric("Área edificable", f"{edificable.area:,.2f} m²",
                  f"{100 * edificable.area / lote.area:.0f} % del lote",
                  delta_color="off", delta_arrow="off")
        fig = go.Figure()
        x, y = lote.exterior.xy
        fig.add_scatter(x=list(x), y=list(y), fill="toself", name="Lote",
                        fillcolor="rgba(31,99,196,.12)", mode="lines",
                        line=dict(color=AZUL, width=2))
        for i, parte in enumerate(partes):
            x, y = parte.exterior.xy
            fig.add_scatter(x=list(x), y=list(y), fill="toself", mode="lines",
                            name="Edificable", showlegend=i == 0,
                            fillcolor="rgba(217,115,13,.25)",
                            line=dict(color=NARANJA, width=2))
        c = lote.centroid
        fig.add_scatter(x=[c.x], y=[c.y], mode="markers", name="Centroide",
                        marker=dict(color=TINTA, size=12, symbol="cross"))
        fig.update_yaxes(scaleanchor="x")
        st.plotly_chart(estilo_plotly(fig, 440))
    if not partes:
        st.warning("Con ese retiro no queda espacio para construir.")
    boton_anotar("shapely", "Área de lote",
                 f"{len(v)} vértices, retiro = {retiro} m",
                 f"Lote = {lote.area:,.2f} m², "
                 f"edificable = {edificable.area:,.2f} m²")
    ver_codigo(analizar_lote)


def est_anastruct():
    encabezado("anastruct", "Laboratorio de estructuras",
               "Carga un pórtico o una cercha y mira qué pasa por dentro.")
    tab_portico, tab_cercha = st.tabs(["Pórtico", "Cercha"])
    with tab_portico:
        c1, c2 = st.columns([1, 2], gap="large")
        with c1:
            luz = desliza("Luz (m)", "e_l", 5.0, 3.0, 10.0, 0.5)
            alt = desliza("Altura (m)", "e_h", 3.0, 2.5, 6.0, 0.25)
            w = desliza("Carga en la viga (kN/m)", "e_w", 25.0, 1.0, 80.0, 1.0)
            F = desliza("Empuje lateral (kN)", "e_f", 40.0, 0.0, 150.0, 5.0,
                        "Simula de forma simple el empuje de un sismo")
            lc = desliza("Lado de las columnas (m)", "e_c", 0.3, 0.2, 0.6, 0.05)
            hv = desliza("Peralte de la viga (m)", "e_v", 0.4, 0.25, 0.8, 0.05)
            dados("e_l", "e_h", "e_w", "e_f", "e_c", "e_v")
        ss = portico(luz, alt, w, F, lc, hv)
        barras = ss.get_element_results()
        Mmax = max(max(abs(b["Mmax"]), abs(b["Mmin"])) for b in barras)
        desp = max(abs(n["ux"]) for n in ss.get_node_displacements()) * 1000
        with c2:
            k1, k2, k3 = st.columns(3)
            k1.metric("Momento máximo", f"{Mmax:.1f} kN·m")
            k2.metric("Desplazamiento lateral", f"{desp:.2f} mm")
            k3.metric("Deriva", f"{desp / (alt * 1000) * 100:.3f} %")
            vista = st.segmented_control(
                "Qué quieres ver", ["Momento", "Cortante", "Axial", "Deformada",
                                    "Modelo"], default="Momento", required=True)
            dibujar = {"Momento": ss.show_bending_moment,
                       "Cortante": ss.show_shear_force,
                       "Axial": ss.show_axial_force,
                       "Deformada": ss.show_displacement,
                       "Modelo": ss.show_structure}[vista]
            mostrar_figura(dibujar(show=False, figsize=(9, 6)))
        st.caption("Análisis elástico con f'c = 210 kg/cm², secciones sin "
                   "agrietar y vigas de 30 cm de ancho. Sirve para aprender, "
                   "no para diseñar una obra real.")
        boton_anotar("anastruct", "Pórtico",
                     f"Luz {luz} m, altura {alt} m, w = {w} kN/m, F = {F} kN",
                     f"Mmax = {Mmax:.1f} kN·m, desplazamiento = {desp:.2f} mm")
        ver_codigo(portico)
    with tab_cercha:
        c1, c2 = st.columns([1, 2], gap="large")
        with c1:
            luz = desliza("Luz de la cercha (m)", "r_l", 18.0, 6.0, 40.0, 1.0)
            alt = desliza("Altura de la cercha (m)", "r_h", 3.0, 1.0, 8.0, 0.25)
            pan = desliza("Paneles", "r_n", 6, 4, 12, 2)
            P = desliza("Carga por nudo (kN)", "r_p", 20.0, 1.0, 100.0, 1.0)
            dados("r_l", "r_h", "r_n", "r_p")
        barras, fuerzas = cercha(luz, alt, pan, P)
        mayor = max(abs(f) for f in fuerzas)
        with c2:
            k1, k2 = st.columns(2)
            k1.metric("Mayor tracción", f"{max(fuerzas):.1f} kN")
            k2.metric("Mayor compresión", f"{abs(min(fuerzas)):.1f} kN")
            fig, vistos = go.Figure(), set()
            for (p, q), N in zip(barras, fuerzas):
                tipo, color, trazo = (
                    ("Sin carga", GRIS, "dot") if abs(N) < 1e-3 * mayor else
                    ("Tracción", AZUL, "solid") if N > 0 else
                    ("Compresión", NARANJA, "solid"))
                # el punto del medio sirve para leer la fuerza con el mouse
                fig.add_scatter(
                    x=[p[0], (p[0] + q[0]) / 2, q[0]],
                    y=[p[1], (p[1] + q[1]) / 2, q[1]], mode="lines",
                    name=tipo, legendgroup=tipo, showlegend=tipo not in vistos,
                    line=dict(color=color, dash=trazo,
                              width=2 + 8 * abs(N) / mayor),
                    hovertemplate=f"{tipo}: {abs(N):.1f} kN<extra></extra>")
                vistos.add(tipo)
            fig.update_yaxes(scaleanchor="x", title="m")
            st.plotly_chart(estilo_plotly(fig, 360))
            st.caption("El grosor indica cuánta fuerza lleva cada barra. Pasa "
                       "el mouse para leerla.")
        boton_anotar("anastruct", "Cercha Pratt",
                     f"Luz {luz} m, altura {alt} m, {pan} paneles, P = {P} kN",
                     f"Tracción = {max(fuerzas):.1f} kN, "
                     f"compresión = {abs(min(fuerzas)):.1f} kN")
        ver_codigo(cercha)


def est_sklearn():
    encabezado("scikit-learn", "¿Cuánto costará la obra?",
               "Dos modelos estudiaron 450 obras y ahora estiman la tuya.")
    st.warning("Las obras de entrenamiento son simuladas, para que veas cómo "
               "funciona. No uses este costo en un presupuesto real.",
               icon=":material/science:")
    modelos, real = entrenar_modelos()
    c1, c2 = st.columns([1, 1.8], gap="large")
    with c1:
        area = desliza("Área de construcción (m²)", "k_a", 180, 60, 600, 5)
        pisos = desliza("Pisos", "k_p", 2, 1, 5, 1)
        acabado = desliza("Acabado", "k_c", 2, 1, 3, 1,
                          "1 = económico, 2 = medio, 3 = de lujo")
        dist = desliza("Distancia a la ciudad (km)", "k_d", 10, 0, 80, 1)
        dados("k_a", "k_p", "k_c", "k_d")
    columnas = ["Área (m²)", "Pisos", "Acabado (1-3)", "Distancia (km)"]
    obra = pd.DataFrame([[area, pisos, acabado, dist]], columns=columnas)
    estimado = {n: float(m["modelo"].predict(obra)[0])
                for n, m in modelos.items()}
    with c2:
        for col, (nombre, m) in zip(st.columns(2), modelos.items()):
            col.metric(nombre, f"$ {estimado[nombre]:,.0f}",
                       f"± $ {m['error']:,.0f} de error medio",
                       delta_color="off", delta_arrow="off")
        fig = go.Figure()
        for (nombre, m), color, forma in zip(
                modelos.items(), (AZUL, NARANJA), ("circle", "diamond")):
            fig.add_scatter(x=real, y=m["predicho"], mode="markers",
                            name=f"{nombre} (R² = {m['r2']:.3f})",
                            marker=dict(color=color, size=8, symbol=forma,
                                        line=dict(color="white", width=1)))
        tope = float(real.max())
        fig.add_scatter(x=[0, tope], y=[0, tope], mode="lines",
                        name="Acierto perfecto",
                        line=dict(color=GRIS, dash="dash", width=1.5))
        fig.update_xaxes(title="Costo real simulado ($)")
        fig.update_yaxes(title="Costo estimado ($)")
        st.plotly_chart(estilo_plotly(fig, 420))
    mejor = min(modelos, key=lambda n: modelos[n]["error"])
    st.info(f"En el examen con 150 obras que no conocía, ganó: **{mejor}**.")
    boton_anotar("scikit-learn", "Costo estimado (datos simulados)",
                 f"{area} m², {pisos} pisos, acabado {acabado}, {dist} km",
                 f"{mejor}: $ {estimado[mejor]:,.0f}")
    ver_codigo(entrenar_modelos)


def est_streamlit():
    encabezado("streamlit", "Reto del ingeniero",
               "Problemas de obra al azar. Tienes un 2 % de tolerancia, "
               "¿cuántos seguidos aciertas?")
    s = st.session_state
    s.setdefault("racha", 0)
    s.setdefault("record", 0)
    if "reto" not in s:
        s.reto, s.inicio, s.veredicto = crear_reto(), time.time(), None
        s.numero = s.get("numero", 0) + 1
    pregunta, respuesta, unidad, formula = s.reto

    c1, c2 = st.columns(2)
    c1.metric("Racha", s.racha)
    c2.metric("Récord de hoy", s.record)
    st.subheader(pregunta)
    with st.form("reto_form", border=False):
        valor = st.number_input(f"Tu respuesta ({unidad})", value=None,
                                format="%.3f", key=f"resp_{s.numero}",
                                disabled=s.veredicto is not None)
        enviado = st.form_submit_button("Revisar respuesta", type="primary",
                                        disabled=s.veredicto is not None)
    if enviado and valor is None:
        st.info("Escribe un número antes de revisar.")
    elif enviado and s.veredicto is None:
        bien = abs(valor - respuesta) <= 0.02 * abs(respuesta)
        s.veredicto = (bien, time.time() - s.inicio)
        s.racha = s.racha + 1 if bien else 0
        s.record = max(s.record, s.racha)
        if bien:
            anotar("streamlit", "Reto superado", pregunta,
                   f"{respuesta:,.3f} {unidad}")
        s.fiesta = bien
        st.rerun()
    if s.veredicto is not None:
        bien, segundos = s.veredicto
        if bien:
            if s.pop("fiesta", False):
                st.balloons()
            st.success(f"Correcto, en {segundos:.0f} segundos. "
                       f"{formula} = {respuesta:,.3f} {unidad}")
        else:
            st.error(f"Esta vez no. {formula} = {respuesta:,.3f} {unidad}")
    else:
        with st.expander("Necesito una pista", icon=":material/lightbulb:"):
            st.markdown(f"Usa **{formula.replace('*', '·')}**")
    if st.button("Siguiente reto" if s.veredicto else "Saltar este reto",
                 icon=":material/skip_next:"):
        del s["reto"]
        st.rerun()
    ver_codigo(crear_reto)


# =====================================================================
# PARTE 5. PORTADA Y MENÚ
# =====================================================================
def puente(L, f, w):
    """Cable parabólico de un puente colgante: H = w·L² / (8·f)."""
    H = w * L**2 / (8 * f)
    T = H * math.sqrt(1 + (4 * f / L) ** 2)
    return H, T


def dibujar_puente(L, f):
    """Dibuja el puente como si fuera un plano azul."""
    blanco, suave = "#ffffff", "rgba(255,255,255,.55)"
    x = np.linspace(0, L, 80)
    base = 0.12 * f + 2                       # holgura sobre el tablero
    cable = base + 4 * f * (x / L - 0.5) ** 2
    torre, lado, fig = base + f, L * 0.28, go.Figure()

    def linea(xs, ys, color=blanco, ancho=2.0, trazo="solid"):
        fig.add_scatter(x=xs, y=ys, mode="lines", hoverinfo="skip",
                        line=dict(color=color, width=ancho, dash=trazo))
    for xi in np.linspace(0, L, 25)[1:-1]:    # péndolas
        linea([xi, xi], [0, base + 4 * f * (xi / L - 0.5) ** 2], suave, 1)
    linea([-lado, L + lado], [0, 0], blanco, 5)            # tablero
    for xt in (0, L):                                      # torres
        linea([xt, xt], [-0.35 * f - 4, torre], blanco, 7)
    linea([-lado, 0], [0, torre], AMARILLO, 3)
    linea([L, L + lado], [torre, 0], AMARILLO, 3)
    linea(x, cable, AMARILLO, 4)
    cota = -0.35 * f - 8
    linea([0, L], [cota, cota], suave, 1.5)
    fig.add_annotation(x=L / 2, y=cota, text=f"L = {L} m", showarrow=False,
                       font=dict(color=blanco, size=16), bgcolor=PLANO)
    fig.add_annotation(x=L / 2, y=base + f * .62, text=f"f = {f} m",
                       showarrow=False, font=dict(color=blanco, size=16))
    fig.update_layout(height=330, showlegend=False, paper_bgcolor=PLANO,
                      plot_bgcolor=PLANO, margin=dict(l=0, r=0, t=12, b=0))
    for actualizar in (fig.update_xaxes, fig.update_yaxes):
        actualizar(showgrid=True, gridcolor="rgba(255,255,255,.10)",
                   zeroline=False, showticklabels=False, fixedrange=True)
    fig.update_xaxes(range=[-lado, L + lado])
    fig.update_yaxes(range=[cota - 8, torre + 8])
    return fig


def portada():
    st.title("Quince librerías, una obra")
    st.markdown("Mueve el puente para empezar. Cada estación del menú resuelve "
                "un problema distinto con una librería de Python.")
    c1, c2, c3 = st.columns(3, gap="medium")
    with c1:
        L = desliza("Luz entre torres (m)", "h_l", 240, 60, 600, 10)
    with c2:
        f = desliza("Flecha del cable (m)", "h_f", 30, 10, 70, 1)
    with c3:
        w = desliza("Carga por cable (kN/m)", "h_w", 60, 10, 200, 5)
    H, T = puente(L, f, w)
    st.plotly_chart(dibujar_puente(L, f), config={"displayModeBar": False})
    k1, k2, k3 = st.columns(3)
    k1.metric("Fuerza horizontal", f"{H:,.0f} kN")
    k2.metric("Tensión máxima del cable", f"{T:,.0f} kN")
    k3.metric("Equivale a colgar", f"{T / 9.81 / 1.2:,.0f} autos",
              help="Autos de 1,2 toneladas")

    usadas = set(consultar("SELECT DISTINCT libreria FROM registros")
                 ["libreria"]) & set(LIBRERIAS)
    b1, b2 = st.columns([1, 2])
    if b2.button("Explícame cada función", icon=":material/school:"):
        st.switch_page(PAGINAS["guia"])
    if b1.button("Llévame a una estación al azar", type="primary",
                 icon=":material/casino:"):
        pendientes = [n for n in LIBRERIAS if n not in usadas] or LIBRERIAS
        st.switch_page(PAGINAS[random.choice(pendientes)])
    for grupo in range(0, 15, 3):
        for col, nombre in zip(st.columns(3), LIBRERIAS[grupo:grupo + 3]):
            pagina = PAGINAS[nombre]
            marca = " :material/check_circle:" if nombre in usadas else ""
            col.page_link(pagina, icon=pagina.icon,
                          label=f"**{nombre}**: {pagina.title}{marca}")


def pagina(funcion, titulo, icono, ruta):
    return st.Page(funcion, title=titulo, icon=f":material/{icono}:",
                   url_path=ruta)


PAGINAS = {}


def fecha_en_palabras(dia):
    """date(2026, 12, 16) -> «Miércoles, 16 de diciembre de 2026»."""
    dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado",
            "Domingo"]
    meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
             "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    return (f"{dias[dia.weekday()]}, {dia.day} de {meses[dia.month - 1]} "
            f"de {dia.year}")


@st.fragment(run_every=60)
def mostrar_fecha():
    """Se revisa sola cada minuto, así cambia al pasar la medianoche."""
    st.markdown(f":material/calendar_today: **{fecha_en_palabras(date.today())}**",
                text_alignment="right")


def mostrar_logo():
    """Logo de la universidad arriba a la izquierda, en todas las pantallas."""
    st.logo(base64.b64decode(LOGO), size="large")


def aplicar_colores():
    """Colores de la app, también si se abre con «streamlit run»."""
    faltan = config.get_option("theme.primaryColor") is None
    if faltan:
        for opcion, valor in (("base", "light"), ("primaryColor", AZUL),
                              ("textColor", TINTA),
                              ("secondaryBackgroundColor", "#edf2f9")):
            config.set_option("theme." + opcion, valor)
    return faltan


def principal():
    st.set_page_config("CivilLab", ":material/engineering:", layout="wide")
    recargar = aplicar_colores()
    st.html("""<style>
        .block-container {max-width: 1240px; padding-top: 4.6rem}
        [data-testid="stSidebarHeader"] {height: auto; padding-top: 1.2rem;
                                         padding-bottom: 1rem}
        [data-testid="stSidebarLogo"] {height: auto; width: 220px;
                                       max-width: 100%}
        h1 {letter-spacing: -.02em}
        [data-testid="stMetricValue"] {font-size: 1.6rem; font-weight: 600}
        [data-testid="stMetricValue"] * {white-space: normal;
                                         overflow: visible}
        [data-testid="stMetric"] {border-left: 4px solid #ffc91f;
                                  padding-left: .8rem}
    </style>""")
    crear_base()
    PAGINAS.update({
        "guia": pagina(guia, "Guía del código", "school", "guia"),
        "math": pagina(est_math, "Calculadora de campo", "calculate", "math"),
        "numpy": pagina(est_numpy, "Sistemas de ecuaciones", "grid_on",
                        "numpy"),
        "sympy": pagina(est_sympy, "Derivadas e integrales", "function",
                        "sympy"),
        "scipy": pagina(est_scipy, "Interpolar y optimizar", "water", "scipy"),
        "matplotlib": pagina(est_matplotlib, "Diagramas de viga", "show_chart",
                             "matplotlib"),
        "plotly": pagina(est_plotly, "Terreno en 3D", "landscape", "plotly"),
        "ezdxf": pagina(est_ezdxf, "Plano de zapatas", "architecture", "ezdxf"),
        "shapely": pagina(est_shapely, "Área de un lote", "crop_free",
                          "shapely"),
        "pandas": pagina(est_pandas, "Presupuesto", "payments", "pandas"),
        "openpyxl": pagina(est_openpyxl, "Planilla en Excel", "table_view",
                           "openpyxl"),
        "sqlite3": pagina(est_sqlite, "Libro de obra", "menu_book", "sqlite3"),
        "fpdf2": pagina(est_fpdf, "Memoria en PDF", "picture_as_pdf", "fpdf2"),
        "anastruct": pagina(est_anastruct, "Pórticos y cerchas", "foundation",
                            "anastruct"),
        "scikit-learn": pagina(est_sklearn, "Estimar costos", "psychology",
                               "scikit-learn"),
        "streamlit": pagina(est_streamlit, "Reto del ingeniero",
                            "emoji_events", "streamlit"),
    })
    grupos = {"Calcular": ["math", "numpy", "sympy", "scipy"],
              "Dibujar": ["matplotlib", "plotly", "ezdxf", "shapely"],
              "Guardar y entregar": ["pandas", "openpyxl", "sqlite3", "fpdf2"],
              "Analizar y jugar": ["anastruct", "scikit-learn", "streamlit"]}
    menu = {"": [st.Page(portada, title="Inicio", icon=":material/home:",
                         default=True), PAGINAS["guia"]]}
    menu.update({g: [PAGINAS[n] for n in nombres]
                 for g, nombres in grupos.items()})
    estacion = st.navigation(menu, expanded=True)
    if recargar:                              # solo la primera vez
        st.rerun()
    mostrar_logo()
    mostrar_fecha()
    estacion.run()


# Imagen del logo guardada como texto (base64), para no depender de otro
# archivo. No hace falta leer esto: es solo el dibujo.
LOGO = """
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
"""


if __name__ == "__main__":
    if st.runtime.exists():
        principal()                           # ya estamos dentro de Streamlit
    else:                                     # se ejecutó con «python»
        subprocess.run([
            sys.executable, "-m", "streamlit", "run", __file__,
            "--theme.base=light", f"--theme.primaryColor={AZUL}",
            f"--theme.textColor={TINTA}",
            "--theme.secondaryBackgroundColor=#edf2f9",
            "--theme.font=Barlow:https://fonts.googleapis.com/css2"
            "?family=Barlow:wght@400;500;600;700&display=swap, sans-serif",
            "--browser.gatherUsageStats=false"])