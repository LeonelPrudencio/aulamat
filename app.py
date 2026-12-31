import hashlib
import io
import json
import re
import unicodedata
from datetime import date
from pathlib import Path
from urllib.parse import urlencode

import pandas as pd
import streamlit as st

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT as VERT
from docx.enum.text import WD_ALIGN_PARAGRAPH as ALIN
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from streamlit_js_eval import streamlit_js_eval

st.set_page_config(page_title="Generador de Cartas Didácticas", page_icon="📘", layout="wide")

# ================= CONFIGURACIÓN =================
BASE_DIR = Path(__file__).resolve().parent
DATA = BASE_DIR / "data"
ASSETS = BASE_DIR / "assets"
PLANTILLA_WORD = ASSETS / "carta_limpia.docx"  # plantilla maestra: solo se lee
ARCHIVOS = {
    "Primer año de bachillerato": DATA / "primero_bachillerato.xlsx",
    "Segundo año de bachillerato": DATA / "segundo_bachillerato.xlsx",
}
DOCENTE_INICIAL = "Leonel Antonio Prudencio Castro"
ASIGNATURA = "Precálculo"
SECCIONES = "A, B y Técnico"
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]
EJES = ["Educación en derechos humanos", "Educación ambiental", "Educación en población",
        "Educación preventiva integral", "Educación para la igualdad de oportunidades",
        "Educación para la salud", "Educación del consumidor", "Educación en valores"]
CRITERIOS = ["- Reconocimiento y cálculo básico.", "- Orden de operaciones.",
             "- Resolución de problemas complejos.", "- Precisión y razonamiento lógico.",
             "- Entrega puntual de actividades."]
TAREA = ("Realizar los ejercicios desde          hasta          "
         "de la página          del libro de texto.")
RECURSOS = ("Pizarra, borrador, presentaciones didácticas, libros, "
            "televisor y computadora de escritorio del aula.")
ESTRATEGIAS = {
    "Analiza": "- Explorar los conocimientos previos del alumnado.\n- Lee y analiza el problema planteado.\n- Comprende y extrae la información necesaria.\n- Elabora un plan de solución.",
    "Soluciona": "- Resuelve el problema de manera individual.\n- Compara su solución con otro compañero.\n- Comparte la solución en plenaria o en grupo.",
    "Comprende": "- Lee y subraya la información relevante.\n- Identifica nuevos conceptos.\n- Asocia con lo trabajado en clase.",
    "Resuelve": "- Realiza los ejercicios aplicando lo trabajado.\n- Verifica su respuesta con la solución compartida.",
}
ANCHO = 25.94  # ancho de referencia (cm); en Word se usa el ancho útil de la plantilla
COLUMNAS = ["N_UNIDAD", "NOMBRE_UNIDAD", "OBJETIVO", "COMPETENCIA", "CONTENIDOS_CONCEPTUALES",
            "CONTENIDO_CONCEPTUAL_PRINCIPAL", "CONTENIDO_CONCEPTUAL_SECUNDARIO",
            "CONTENIDOS_PROCEDIMENTALES", "INDICADORES", "ACTITUDINALES",
            "ACTITUDINALES_ESPECIFICOS", "CONCEPTOS_CLAVES", "NOTACIONES"]

# ================= DATOS CURRICULARES =================
def normalizar(t):
    t = unicodedata.normalize("NFKD", str(t).strip().upper())
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"[^A-Z0-9]+", "_", t).strip("_")

def texto(v):
    return "" if pd.isna(v) else str(v).strip()

def unicos(serie):
    return list(dict.fromkeys(t for t in map(texto, serie) if t))

def lista(elementos):
    return "\n".join("- " + e for e in unicos(elementos))

def separar(valor, patron):
    partes = (re.sub(r"^[-–—•]\s*", "", p.strip()) for p in re.split(patron, texto(valor)))
    return [p for p in partes if p]

def actitudes(serie):
    resultado = {}
    for valor in serie:
        for parte in separar(valor, r"\n|(?<=\.)\s+"):
            resultado.setdefault(normalizar(parte), parte)
    return list(resultado.values())

@st.cache_data
def cargar_excel(ruta, version):
    df = pd.read_excel(ruta)
    df.columns = [normalizar(c) for c in df.columns]
    faltan = [c for c in COLUMNAS if c not in df.columns]
    if faltan:
        raise ValueError("Faltan las columnas: " + ", ".join(faltan))
    return df

def filtrar(datos, indicadores):
    return datos[datos["INDICADORES"].map(texto).isin(indicadores)]

def curriculo_de(datos, indicadores, actitudinales):
    seleccion = filtrar(datos, indicadores)
    conceptos = []
    for _, f in seleccion.iterrows():
        principal = texto(f["CONTENIDO_CONCEPTUAL_PRINCIPAL"])
        nuevos = [(principal, True)] if principal else []
        nuevos += [("- " + s, False) for s in separar(f["CONTENIDO_CONCEPTUAL_SECUNDARIO"], r"\n|;|•")]
        conceptos += [n for n in nuevos if n not in conceptos]
    return {
        "conceptuales": conceptos,
        "procedimentales": lista(seleccion["CONTENIDOS_PROCEDIMENTALES"]),
        "indicadores": "\n".join(indicadores),
        "actitudinales": lista(actitudinales),
        "competencia": "\n".join(unicos(datos["COMPETENCIA"])),
        "objetivo": "\n".join(unicos(datos["OBJETIVO"])),
    }

def bibliografia(grado):
    primero = grado.startswith("Primer")
    nivel = "Primer" if primero else "Segundo"
    segundo_libro = (
        "Morán Mendoza, J. D. (2024). Precálculo 1° bachillerato. " if primero else
        "Morán Mendoza, J. D., & Ormachea, L. M. (2024). Precálculo 2° bachillerato. ")
    return ("- Argueta Aranda, A. E., Gómez Juárez, C. O., Herrera Polanco, D. M., & Mejía Ramos, F. A. "
            f"(2019). Matemática: {nivel} año de bachillerato. Libro de texto (2.ª ed., Serie ESMATE). "
            "Ministerio de Educación, Ciencia y Tecnología (MINEDUCYT).\n"
            f"- {segundo_libro}Ediciones Servicios Educativos.")

# ================= BÚSQUEDAS EN GOOGLE =================
# Solo se construyen enlaces: la aplicación no consulta Google ni extrae resultados.
# Google considera como máximo unas 32 palabras por consulta, de ahí los límites.
MAX_TEMAS = 3              # temas combinados con OR
MAX_PALABRAS = 10          # palabras por tema
MAX_PALABRAS_CONSULTA = 14  # palabras de todos los temas juntos
MAX_PALABRAS_COMILLAS = 4  # solo las frases cortas van entre comillas

# Verbos y frases con que suelen empezar los textos curriculares (no aportan a la búsqueda)
VERBOS = (
    r"analiza|analizar|analizando|aplica|aplicar|aplicando|calcula|calcular|calculando|"
    r"comprende|comprender|comprendiendo|construye|construir|construyendo|deduce|deducir|deduciendo|"
    r"demuestra|demostrar|demostrando|describe|describir|describiendo|determina|determinar|determinando|"
    r"encuentra|encontrar|encontrando|explica|explicar|explicando|expresa|expresar|expresando|"
    r"factoriza|factorizar|factorizando|grafica|graficar|graficando|identifica|identificar|identificando|"
    r"interpreta|interpretar|interpretando|modela|modelar|modelando|plantea|plantear|planteando|"
    r"reconoce|reconocer|reconociendo|representa|representar|representando|resuelve|resolver|resolviendo|"
    r"simplifica|simplificar|simplificando|traza|trazar|trazando|utiliza|utilizar|utilizando|"
    r"usa|usar|usando|verifica|verificar|verificando")
SUSTANTIVOS = (r"análisis|aplicación|cálculo|comprensión|concepto|construcción|deducción|definición|"
               r"demostración|descripción|determinación|estudio|identificación|interpretación|"
               r"introducción|noción|obtención|planteamiento|reconocimiento|representación|"
               r"resolución|solución|simplificación|trazo|uso|utilización")
NEXO = r"(?:(?:de|del|a|al|la|las|el|los|lo|un|una|unos|unas|sobre|con|en)\s+)"
MULETILLAS = [
    r"^(?:contenidos?|temas?|indicador(?: de logro)?|unidad \d+)\s*[:.\-]\s*",
    r"^(?:definición|concepto) y\s+",
    rf"^(?:{VERBOS})(?:\s*(?:,|y|e)\s*(?:{VERBOS}))*\s+{NEXO}*",
    rf"^(?:{SUSTANTIVOS})(?:\s+y\s+(?:{SUSTANTIVOS}))?\s+(?=(?:de|del|a|al|sobre)\s){NEXO}+",
]
# Adverbios de cierre y conectores que no deben quedar al final de un término recortado
CIERRE = r"[\s,]+(?:correctamente|adecuadamente|apropiadamente|con (?:seguridad|precisión|certeza|orden))$"
CONECTORES = {"a", "al", "con", "de", "del", "e", "el", "en", "la", "las", "los", "o",
              "para", "por", "que", "su", "sus", "u", "un", "una", "y"}

# (patrón en el texto curricular, término en español, término en inglés)
OPERACIONES = [
    (r"factoriz|factoreo", "factorización", "factoring"),
    (r"formula (general|cuadratica)", "fórmula general", "quadratic formula"),
    (r"complet\w* (el )?cuadrado", "completar cuadrados", "completing the square"),
    (r"grafic", "gráficas", "graphing"),
    (r"resuelv|resolucion|resolver|solucion", "resolución", "solving"),
    (r"calcul|determin(?!ante)", "cálculo", "calculating"),
    (r"simplific", "simplificación", "simplifying"),
    (r"demuestr|demostr|verific", "demostración", "proofs"),
]

# Glosario para las búsquedas en inglés: (patrón sin acentos, término en inglés).
# Gana la coincidencia más larga; a igual longitud, la que aparece primero en la lista.
# Si la aplicación avisa de un tema sin traducción, agrégalo aquí.
ECU = r"(?:ecuacion\w*)"
DES = r"(?:desigualdad\w*|inecuacion\w*)"
FUN = r"(?:funcion\w*)"
TRIG = r"(?:trigonometric\w*)"
SUC = r"(?:progresion\w*|sucesion\w*)"
LEY = r"(?:ley(?:es)?|teoremas?) (?:de |de los |del )?"
GLOSARIO = [
    # Ecuaciones e inecuaciones
    (rf"{ECU} (cuadratic\w*|de segundo grado)", "quadratic equations"),
    (rf"{ECU} (lineal\w*|de primer grado)", "linear equations"),
    (rf"{ECU} {TRIG}", "trigonometric equations"),
    (rf"{ECU} exponencial\w*", "exponential equations"),
    (rf"{ECU} logaritmic\w*", "logarithmic equations"),
    (rf"{ECU} exponenciales y logaritmicas", "exponential and logarithmic equations"),
    (rf"{ECU} racional\w*", "rational equations"),
    (rf"{ECU} (con radicales|radical\w*|irracional\w*)", "radical equations"),
    (rf"{ECU} polinom\w*", "polynomial equations"),
    (rf"sistemas? de {ECU}( lineales)?", "systems of equations"),
    (rf"{DES} (cuadratic\w*|de segundo grado)", "quadratic inequalities"),
    (rf"{DES} (lineal\w*|de primer grado)", "linear inequalities"),
    (rf"{DES} racional\w*", "rational inequalities"),
    (rf"{DES} polinom\w*", "polynomial inequalities"),
    (rf"{DES} (con |de )?valor absoluto", "absolute value inequalities"),
    (rf"{ECU} (con |de )?valor absoluto", "absolute value equations"),
    (DES, "inequalities"),
    (r"intervalos?", "interval notation"),
    # Funciones
    (r"dominio y (el )?(rango|recorrido|contradominio)", "domain and range"),
    (rf"dominio de (una |la |las )?{FUN}", "domain of a function"),
    (rf"{FUN} (definidas? )?(por|a) (partes|trozos|tramos|secciones)", "piecewise functions"),
    (rf"{FUN} {TRIG} inversas?", "inverse trigonometric functions"),
    (rf"{FUN} {TRIG}", "trigonometric functions"),
    (rf"{FUN} exponenciales y logaritmicas", "exponential and logarithmic functions"),
    (rf"{FUN} exponencial\w*", "exponential functions"),
    (rf"{FUN} logaritmic\w*", "logarithmic functions"),
    (rf"{FUN} cuadratic\w*", "quadratic functions"),
    (rf"{FUN} lineal\w*", "linear functions"),
    (rf"{FUN} cubic\w*", "cubic functions"),
    (rf"{FUN} polinom\w*", "polynomial functions"),
    (rf"{FUN} inversa\w*", "inverse functions"),
    (rf"{FUN} compuesta\w*|composicion de {FUN}", "composite functions"),
    (rf"{FUN} racional\w*", "rational functions"),
    (rf"{FUN} (irracional\w*|radical\w*|raiz cuadrada)", "radical functions"),
    (rf"{FUN} (de )?valor absoluto", "absolute value functions"),
    (rf"{FUN} (pares|impares|par|impar)( e impares| y pares)?", "even and odd functions"),
    (r"(transformacion|traslacion|desplazamiento)\w*( y \w+)? de (la |las |una )?(graficas? de (la |las )?)?" + FUN,
     "function transformations"),
    (r"(funcion\w* )?(creciente\w*|decreciente\w*)", "increasing and decreasing functions"),
    (r"asintota\w*", "asymptotes"),
    (rf"operaciones (con|de) {FUN}", "operations with functions"),
    (FUN, "functions"),
    (r"(ceros|raices) (reales )?(de )?(un |una |los |las )?(polinomi\w*|funcion\w*)", "zeros of polynomials"),
    (r"teorema del (residuo|factor)", "remainder and factor theorem"),
    (r"division sintetica", "synthetic division"),
    (r"fracciones parciales", "partial fractions"),
    (r"logaritm\w*", "logarithms"),
    # Álgebra y números
    (r"valor absoluto", "absolute value"),
    (r"numeros? reales?", "real numbers"),
    (r"numeros? complejos?|numeros? imaginarios?", "complex numbers"),
    (r"recta numerica", "number line"),
    (r"radicales|raices|racionalizacion", "radicals"),
    (r"potencia\w*|exponentes?", "exponents"),
    (r"productos? notables?", "special products"),
    (r"expresion\w* algebraic\w*", "algebraic expressions"),
    (r"polinomi\w*", "polynomials"),
    # Geometría analítica y cónicas
    (rf"({ECU} (de la |de una )?)?(linea )?recta\w*|linea\w* recta\w*", "equation of a line"),
    (r"pendiente\w*", "slope of a line"),
    (r"distancia entre (dos )?puntos|punto medio", "distance and midpoint formulas"),
    (r"(traslacion|desplazamiento)\w* de (las |la )?(secciones )?(conicas?|parabolas?|elipses?|hiperbolas?|circunferencias?)",
     "translation of conic sections"),
    (r"circunferencia unitaria|circulo (unitario|trigonometrico)", "unit circle"),
    (r"circunferencia\w*", "circle equations"),
    (r"parabola\w*", "parabolas"),
    (r"elipse\w*", "ellipses"),
    (r"hiperbola\w*", "hyperbolas"),
    (r"(secciones )?conicas?", "conic sections"),
    # Trigonometría
    (rf"identidad\w* {TRIG}|identidades (pitagoricas|fundamentales)", "trigonometric identities"),
    (r"angulo (doble|medio)|angulos (dobles|medios)", "double and half angle formulas"),
    (r"suma y (resta|diferencia) de angulos", "angle sum and difference formulas"),
    (rf"razon\w* {TRIG}", "trigonometric ratios"),
    (LEY + r"senos? y (de |de los |del )?cosenos?", "law of sines and cosines"),
    (LEY + r"senos?", "law of sines"),
    (LEY + r"cosenos?", "law of cosines"),
    (r"radian\w*|medidas? de angulos?", "radians and degrees"),
    (r"angulos? de referencia", "reference angles"),
    (r"pitagoras", "Pythagorean theorem"),
    (r"triangulos? oblicuangulos?", "oblique triangles"),
    (r"triangulos? rectangulos?", "right triangles"),
    (r"area\w* de (un |los )?triangulos?", "area of a triangle"),
    (r"trigonometri\w*", "trigonometry"),
    # Vectores y matrices
    (r"producto (punto|escalar)", "dot product"),
    (r"vector\w*", "vectors"),
    (r"regla de cramer", "Cramer's rule"),
    (r"determinantes?", "determinants"),
    (r"matrices|matriz", "matrices"),
    # Sucesiones, combinatoria y probabilidad
    (rf"{SUC} aritmeticas? y geometricas?", "arithmetic and geometric sequences"),
    (rf"{SUC} aritmetic\w*", "arithmetic sequences"),
    (rf"{SUC} geometric\w*", "geometric sequences"),
    (SUC, "sequences"),
    (r"series?|sumatorias?|notacion sigma", "series and summation"),
    (r"induccion matematica", "mathematical induction"),
    (r"(teorema|binomio) (del |de )?(binomio|newton)", "binomial theorem"),
    (r"triangulo de pascal", "Pascal's triangle"),
    (r"factorial\w*", "factorials"),
    (r"permutacion\w* y combinacion\w*", "permutations and combinations"),
    (r"permutacion\w*", "permutations"),
    (r"combinacion\w*|combinatoria", "combinations"),
    (r"principios? (de |del )?(conteo|multiplicacion|suma)|tecnicas de conteo", "counting principles"),
    (r"probabilidad\w* condicional\w*", "conditional probability"),
    (r"espacio muestral", "sample space"),
    (r"probabilidad\w*", "probability"),
    (r"variables? aleatorias?", "random variables"),
    (r"distribucion\w* binomial\w*", "binomial distribution"),
    (r"distribucion\w* normal\w*", "normal distribution"),
    # Estadística
    (r"(distribucion|tabla)\w* de frecuencias?", "frequency distribution"),
    (r"limites de clase", "class limits"),
    (r"medidas de tendencia central|media aritmetica|mediana|moda", "measures of central tendency"),
    (r"medidas de (dispersion|variabilidad)|desviacion (tipica|estandar)|varianza", "measures of dispersion"),
    (r"medidas de posicion|cuartil\w*|decil\w*|percentil\w*", "percentiles and quartiles"),
    (r"estadistic\w*", "statistics"),
    # Introducción al cálculo
    (r"limites?", "limits"),
    (r"derivada\w*", "derivatives"),
]
# Término genérico -> se descarta si ya hay uno más específico que contiene esta raíz
GENERICOS = {"functions": "function", "trigonometry": "trigonometric",
             "polynomials": "polynomial", "inequalities": "inequalities"}

# Contexto que acompaña a la consulta en inglés (por defecto: precalculus)
CONTEXTOS = [
    (r"limits|derivatives", "calculus"),
    (r"statistic|probability|distribution|central tendency|dispersion|percentile|frequency|"
     r"permutation|combination|counting|sample space|random variable", "statistics"),
    (r"equation|inequalit|polynomial|radical|exponent|real number|complex number|"
     r"algebraic|special product|interval|number line|absolute value", "algebra"),
]

def sin_acentos(t):
    return normalizar(t).lower().replace("_", " ")

def limpiar_termino(t):
    """Quita viñetas, numeración y muletillas curriculares; después recorta."""
    t = " ".join(unicodedata.normalize("NFC", t.replace('"', "")).split())
    t = re.sub(r"^(?:[-–—•*]\s*|\d+(?:\.\d+)*[.)]?\s+)+", "", t).strip(" .,;:")
    limpio = t
    anterior = None
    while limpio != anterior:  # pueden venir encadenadas: "Introducción a la noción de..."
        anterior = limpio
        for patron in MULETILLAS:
            limpio = re.sub(patron, "", limpio, flags=re.IGNORECASE)
    limpio = re.sub(CIERRE, "", limpio, flags=re.IGNORECASE)
    palabras = (limpio or t).split()[:MAX_PALABRAS]
    while palabras and palabras[-1].lower().strip(",;:") in CONECTORES:
        palabras.pop()
    return " ".join(palabras).strip(" .,;:")

def temas_de(cur):
    """Temas por prioridad: principales, secundarios, procedimentales e indicadores."""
    conceptos = cur.get("conceptuales", [])
    grupos = [[t for t, principal in conceptos if principal],
              [t for t, principal in conceptos if not principal],
              cur.get("procedimentales", "").split("\n"),
              cur.get("indicadores", "").split("\n")]
    resultado = []
    for grupo in grupos:
        limpios = {sin_acentos(t): t for t in map(limpiar_termino, grupo) if t}
        resultado.append(list(limpios.values()))
    return resultado

def temas_clave(cur):
    """Términos que forman la consulta. Los usan por igual el español y el inglés."""
    principales, secundarios, procedimentales, indicadores = temas_de(cur)
    temas = principales or secundarios or procedimentales or indicadores
    elegidos, total = [], 0
    for tema in temas[:MAX_TEMAS]:
        total += len(tema.split())
        if elegidos and total > MAX_PALABRAS_CONSULTA:
            break
        elegidos.append(tema)
    # Con un solo tema principal, el primer secundario precisa la búsqueda
    if len(principales) == 1 and secundarios:
        principal, sec = principales[0], secundarios[0]
        if sin_acentos(principal) in sin_acentos(sec):
            return [sec], None
        if len((principal + " " + sec).split()) <= MAX_PALABRAS_CONSULTA:
            return [principal], sec
    return elegidos, None

def entrecomillar(t):
    return f'"{t}"' if 2 <= len(t.split()) <= MAX_PALABRAS_COMILLAS else t

def unir_or(terminos):
    if not terminos:
        return ""
    if len(terminos) == 1:
        return entrecomillar(terminos[0])
    partes = (f"({t})" if len(t.split()) > MAX_PALABRAS_COMILLAS else entrecomillar(t)
              for t in terminos)
    return "(" + " OR ".join(partes) + ")"

def tema_espanol(cur):
    terminos, precision = temas_clave(cur)
    return " ".join(filter(None, [unir_or(terminos), precision]))

def traducir(termino):
    """Términos en inglés reconocidos, priorizando las coincidencias más largas."""
    base = sin_acentos(termino)
    hallazgos = [(m.start(), m.end(), orden, ingles)
                 for orden, (patron, ingles) in enumerate(GLOSARIO)
                 for m in re.finditer(rf"\b(?:{patron})\b", base)]
    aceptados = []
    for h in sorted(hallazgos, key=lambda h: (h[0] - h[1], h[2])):
        if all(h[1] <= a[0] or h[0] >= a[1] for a in aceptados):
            aceptados.append(h)
    return sin_ruido([h[3] for h in sorted(aceptados)])

def sin_ruido(ingles):
    """Elimina repetidos y términos genéricos cubiertos por otro más específico."""
    unicos_en = list(dict.fromkeys(ingles))
    return [t for t in unicos_en
            if not (t in GENERICOS and any(o != t and GENERICOS[t] in o for o in unicos_en))]

def temas_ingles(cur):
    """Devuelve (temas en inglés, temas de la consulta que el glosario no reconoce).

    Si la primera lista está vacía, los enlaces en inglés mantienen el término en español.
    """
    terminos, precision = temas_clave(cur)
    encontrados, sin_traduccion = [], []
    for t in terminos + ([precision] if precision else []):
        ingles = traducir(t)
        encontrados += ingles
        if not ingles:
            sin_traduccion.append(t)
    return sin_ruido(encontrados)[:MAX_TEMAS], sin_traduccion

def contexto_ingles(temas):
    for patron, contexto in CONTEXTOS:
        if any(re.search(patron, t) for t in temas):
            # No repetir una palabra que ya está en el tema
            return "" if any(contexto in t for t in temas) else contexto
    return "precalculus"

def operaciones(cur, idioma):
    base = sin_acentos(cur.get("procedimentales", ""))
    return " ".join([(es if idioma == "es" else en)
                     for patron, es, en in OPERACIONES if re.search(patron, base)][:2])

def url_google(consulta, videos=False):
    parametros = {"tbm": "vid"} if videos else {}
    parametros["q"] = " ".join(consulta.split())  # sin espacios dobles
    return "https://www.google.com/search?" + urlencode(parametros)

def generar_enlaces(cur):
    """Devuelve exactamente siete tuplas: (etiqueta, texto del enlace, URL)."""
    es = tema_espanol(cur)
    # No repetir en las operaciones lo que ya dice el tema
    ops = " ".join(p for p in operaciones(cur, "es").split()
                   if sin_acentos(p) not in sin_acentos(es).split())
    ingles = temas_ingles(cur)[0]
    if ingles:
        en = f"{unir_or(ingles)} {contexto_ingles(ingles)}"
    else:  # sin coincidencias: se conserva el tema en español (no se inventa otro)
        en = f"{es} math"
    return [
        ("Videos educativos", "Buscar videos educativos",
         url_google(f"{es} {ops} explicación paso a paso precálculo bachillerato", videos=True)),
        ("Guías de ejercicios mecánicos (DOC/DOCX)", "Buscar guías DOC/DOCX",
         url_google(f"{es} {ops} guía de ejercicios bachillerato (filetype:doc OR filetype:docx)")),
        ("Ejercicios mecánicos y prácticas", "Buscar ejercicios y prácticas",
         url_google(f"{es} {ops} ejercicios propuestos con respuestas bachillerato")),
        ("Problemas de aplicación contextualizada (español)",
         "Buscar aplicaciones contextualizadas en español",
         url_google(f'{es} ("problemas de aplicación" OR "vida cotidiana" OR '
                    '"modelación matemática") bachillerato')),
        ("Problemas de aplicación contextualizada (inglés)",
         "Buscar aplicaciones contextualizadas en inglés",
         url_google(f'{en} ("word problems" OR "real world applications" OR '
                    '"mathematical modeling")')),
        ("Recursos interactivos y gamificados (español)",
         "Buscar recursos interactivos en español",
         url_google(f'{es} (GeoGebra OR simulador OR "actividades interactivas" OR quiz) '
                    'bachillerato')),
        ("Recursos interactivos y gamificados (inglés)",
         "Buscar recursos interactivos en inglés",
         url_google(f'{en} (Desmos OR GeoGebra OR "interactive activities" OR "math games")')),
    ]

# ================= DOCUMENTO WORD =================
def sombrear(celda, color):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:fill"), color)
    # Se inserta en el orden que exige el formato de Word
    celda._tc.get_or_add_tcPr().insert_element_before(
        s, "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")

def fuente(run, negrita=False, tamano=12):
    run.bold = negrita
    run.font.name = "Segoe UI"
    run.font.size = Pt(tamano)
    fonts = run._element.get_or_add_rPr().rFonts
    for a in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn("w:" + a), "Segoe UI")

def rica(celda, items, alin=ALIN.LEFT, vert=VERT.CENTER):
    celda.text = ""
    p = celda.paragraphs[0]
    p.alignment = alin
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    celda.vertical_alignment = vert
    for i, (linea, negrita) in enumerate(items):
        if i:
            p.add_run().add_break()
        fuente(p.add_run(linea), negrita)

def escribir(celda, contenido, negrita=False, **kw):
    rica(celda, [(l, negrita) for l in str(contenido or "").split("\n")], **kw)

def campo(celda, etiqueta, valor):
    lineas = valor.split("\n") if valor and valor.strip() else []
    rica(celda, [(etiqueta, True)] + [(l, False) for l in lineas], vert=VERT.TOP)

def compacto(p, despues=0):
    """Evita heredar el interlineado y los espacios del estilo Normal de la plantilla."""
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(despues)
    p.paragraph_format.line_spacing = 1.0

def titulo(doc, contenido, tamano, despues, p=None):
    p = doc.add_paragraph() if p is None else p
    p.alignment = ALIN.CENTER
    compacto(p, despues)
    fuente(p.add_run(contenido), True, tamano)

def crear_tabla(doc, anchos):
    t = doc.add_table(rows=0, cols=len(anchos))
    # La plantilla puede no incluir este estilo; los bordes se definen abajo de todos modos
    if any(e.name == "Table Grid" for e in t.part.document.styles):
        t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for columna, a in zip(t.columns, anchos):
        columna.width = Cm(a)
    bordes = OxmlElement("w:tblBorders")
    for nombre in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + nombre)
        for k, v in (("val", "single"), ("sz", "6"), ("color", "808080")):
            e.set(qn("w:" + k), v)
        bordes.append(e)
    t._tbl.tblPr.insert_element_before(
        bordes, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    return t

def fila(t, anchos):
    celdas = t.add_row().cells
    for c, a in zip(celdas, anchos):
        c.width = Cm(a)
    return celdas

def unida(t, anchos):
    c = fila(t, anchos)
    return c[0].merge(c[-1])

def encabezados(celdas, nombres):
    for c, n in zip(celdas, nombres):
        escribir(c, n, True, alin=ALIN.CENTER)
        sombrear(c, "D9D9D9")

def hipervinculo(parrafo, visible, url):
    enlace = OxmlElement("w:hyperlink")
    enlace.set(qn("r:id"), parrafo.part.relate_to(url, RT.HYPERLINK, is_external=True))
    run = parrafo.add_run(visible)
    fuente(run, False, 12)
    run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
    run.underline = True
    enlace.append(run._r)  # mueve el texto dentro del hipervínculo
    parrafo._p.append(enlace)

def agregar_recursos(t, anchos, cur):
    celdas = fila(t, anchos)
    escribir(celdas[0], "Búsquedas en línea:", True)
    celda = celdas[1].merge(celdas[3])
    rica(celda, [])
    p = celda.paragraphs[0]
    enlaces = generar_enlaces(cur)
    grupos = [("- Videos:", enlaces[0:1]), ("- Ejercicios:", enlaces[1:3]),
              ("- Aplicaciones:", enlaces[3:5]), ("- Interactivo:", enlaces[5:7])]
    for i, (categoria, grupo) in enumerate(grupos):
        if i:
            p.add_run().add_break()
        fuente(p.add_run(categoria + " "), False, 12)
        for j, (_, visible, url) in enumerate(grupo):
            if j:
                fuente(p.add_run(", "), False, 12)
            hipervinculo(p, visible, url)

def ancho_util(doc):
    """Ancho disponible en cm según el papel y los márgenes de la plantilla (solo se leen)."""
    s = doc.sections[-1]  # sección donde se agrega el contenido
    medidas = (s.page_width, s.left_margin, s.right_margin)
    if any(m is None for m in medidas):
        return ANCHO
    return (medidas[0] - medidas[1] - medidas[2] - (s.gutter or 0)) / Cm(1)

def agregar_carta(doc, c, numero):
    if numero > 1:
        doc.add_page_break()
    titulo(doc, f"Carta didáctica de Precálculo #{numero} (Unidad {c['numero_unidad']})".upper(), 14, 8)
    cur = c["curriculo"]
    ancho = ancho_util(doc)

    # Tabla principal
    a = [ancho / 4] * 4
    t = crear_tabla(doc, a)
    for celda, (e, v) in zip(fila(t, a), [("Docente:", c["docente"]), ("Asignatura:", ASIGNATURA),
                                          ("Nivel:", c["grado"]), ("Secciones:", SECCIONES)]):
        campo(celda, e, v)
    valores = ["Fecha probable:",
               f"Desde {c['inicio']:%d/%m/%Y} hasta {c['fin']:%d/%m/%Y}",
               "Número de sesiones:", f"{c['sesiones']} sesión(es) de 45 minutos"]
    for i, (celda, v) in enumerate(zip(fila(t, a), valores)):
        escribir(celda, v, i % 2 == 0, vert=VERT.TOP)
    u = unida(t, a)
    escribir(u, f"\n{c['unidad'].upper()}\n", True)
    sombrear(u, "EDEDED")
    encabezados(fila(t, a), ["Contenido conceptual", "Contenido procedimental",
                             "Indicador de logro", "Criterios de evaluación"])
    celdas = fila(t, a)
    rica(celdas[0], cur["conceptuales"])
    escribir(celdas[1], cur["procedimentales"])
    escribir(celdas[2], cur["indicadores"])
    escribir(celdas[3], "\n".join(CRITERIOS))
    campo(unida(t, a), "Contenido actitudinal:", cur["actitudinales"])
    campo(unida(t, a), "Competencia de unidad:", cur["competencia"])
    campo(unida(t, a), "Eje(s) transversal(es):", c["eje"])
    compacto(doc.add_paragraph())

    # Proceso metodológico
    a = [ancho * .12, ancho * .25, ancho * .63]
    t = crear_tabla(doc, a)
    u = unida(t, a)
    escribir(u, "PROCESO METODOLÓGICO", True, alin=ALIN.CENTER)
    sombrear(u, "EDEDED")
    encabezados(fila(t, a), ["Pasos", "Estrategias", "Actividades, técnicas y dinámicas"])
    pasos = [("Inicio", "Introducción de la clase", c["actividad"])]
    pasos += [(etapa, estrategia, "") for etapa, estrategia in ESTRATEGIAS.items()]
    for paso in pasos:
        for i, (celda, v) in enumerate(zip(fila(t, a), paso)):
            escribir(celda, v, i == 0)
    compacto(doc.add_paragraph())

    # Recursos y otros elementos
    a = [ancho * .12, ancho * .29, ancho * .29, ancho * .30]
    t = crear_tabla(doc, a)
    for e, v in [("Recursos:", RECURSOS), ("Tarea:", TAREA),
                 ("Bibliografía:", bibliografia(c["grado"]))]:
        celdas = fila(t, a)
        escribir(celdas[0], e, True)
        escribir(celdas[1].merge(celdas[3]), v)
    agregar_recursos(t, a, cur)
    campo(unida(t, a), "Observaciones:", c["observaciones"])

def abrir_plantilla():
    """Carga la plantilla en memoria. El archivo original nunca se escribe."""
    return Document(io.BytesIO(PLANTILLA_WORD.read_bytes()))

def validar_plantilla():
    """Detiene la aplicación con un mensaje claro si la plantilla no se puede usar."""
    if not PLANTILLA_WORD.is_file():
        st.error("No se encontró la plantilla institucional. Coloca el archivo "
                 "**carta_limpia.docx** en la carpeta **assets/**, junto a app.py.")
        st.stop()
    try:
        _ = abrir_plantilla().sections[-1]
    except Exception as e:
        st.error("No se pudo abrir **assets/carta_limpia.docx**. Puede estar dañado, protegido "
                 "con contraseña o no ser un documento .docx válido. Ábrelo en Word, guárdalo "
                 f"de nuevo como «Documento de Word (.docx)» y reemplázalo. Detalle: {e}")
        st.stop()

def parrafo_inicial(doc):
    """Devuelve el único párrafo vacío de una plantilla sin cuerpo, para no dejar una línea en blanco."""
    bloques = [e for e in doc.element.body.iterchildren() if e.tag != qn("w:sectPr")]
    if len(bloques) != 1 or bloques[0].tag != qn("w:p"):
        return None
    ocupado = bloques[0].xpath(".//w:t | .//w:drawing | .//w:pict | .//w:object | .//w:br | "
                               ".//w:fldSimple | .//w:instrText | ./w:pPr/w:sectPr")
    return None if ocupado else doc.paragraphs[0]

def generar_word(cartas, mes):
    # Membrete, pie, numeración, papel y márgenes ya vienen definidos en la plantilla
    doc = abrir_plantilla()
    titulo(doc, f"CARTAS DIDÁCTICAS: {mes.upper()} 2027", 18, 12, p=parrafo_inicial(doc))
    for i, carta in enumerate(cartas, 1):
        agregar_carta(doc, carta, i)
    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()

# ================= ESTADO DE SESIÓN =================
estado = st.session_state
estado.setdefault("cartas", [1])
estado.setdefault("siguiente_id", 2)
estado.setdefault("docente", DOCENTE_INICIAL)
estado.setdefault("docente_leido", False)
CLAVE_NAVEGADOR = "aulamat_docente"

def nueva_carta():
    estado.cartas.append(estado.siguiente_id)
    estado.siguiente_id += 1

def reiniciar():
    for clave in list(estado):
        if clave.startswith("c_"):
            del estado[clave]
    estado.cartas = []
    nueva_carta()

def eliminar(i):
    estado.cartas.remove(i)

def primer_dia():
    return date(2027, MESES.index(estado.mes) + 1, 1)

def cambiar_mes():
    for i in estado.cartas:
        estado[f"c_inicio_{i}"] = estado[f"c_fin_{i}"] = primer_dia()

# ================= INTERFAZ =================
st.title("📘 Generador de Cartas Didácticas")
st.caption("Planificación de Matemática — Educación Media")
st.write("Configura los datos curriculares y genera un documento Word con una o varias cartas didácticas.")
validar_plantilla()

# Nombre del docente: se recuerda en el navegador (localStorage)
guardado = streamlit_js_eval(
    js_expressions=f"localStorage.getItem('{CLAVE_NAVEGADOR}') || ''", key="leer_docente")
if not estado.docente_leido and isinstance(guardado, str):
    if guardado:
        estado.docente = guardado
    estado.docente_leido = True
st.subheader("Datos del docente")
st.text_input("Nombre del docente", key="docente",
              help="Aparecerá en las cartas. Se recordará en este navegador.")
docente = estado.docente.strip()
if estado.docente_leido and docente != guardado:
    streamlit_js_eval(
        js_expressions=f"localStorage.setItem('{CLAVE_NAVEGADOR}', {json.dumps(docente)})",
        key="guardar_" + hashlib.md5(docente.encode()).hexdigest())

st.subheader("2. Configuración general")
col1, col2 = st.columns(2)
grado = col1.selectbox("Nivel educativo", list(ARCHIVOS), key="grado", on_change=reiniciar)
mes = col2.selectbox("Mes de planificación", MESES, key="mes", on_change=cambiar_mes)

st.sidebar.header("1. Base curricular")
ruta = ARCHIVOS[grado]
try:
    df = cargar_excel(str(ruta), ruta.stat().st_mtime)
except FileNotFoundError:
    st.error(f"No se encontró el archivo data/{ruta.name} en el repositorio.")
    st.stop()
except Exception as e:
    st.error(f"No se pudo leer data/{ruta.name}: {e}")
    st.stop()
st.sidebar.success(f"Base cargada: data/{ruta.name}")
st.sidebar.write(f"Registros curriculares: {len(df)}")

unidades = {f"Unidad {texto(n)} — {texto(nom)}": (texto(n), texto(nom)) for n, nom in
            df[["N_UNIDAD", "NOMBRE_UNIDAD"]].drop_duplicates().itertuples(index=False)}
if not unidades:
    st.error("No se encontraron unidades curriculares en el archivo Excel.")
    st.stop()

st.button("🔄 Nueva planificación / Reiniciar cartas", on_click=reiniciar, width="stretch")
col1, col2 = st.columns([3, 1])
col1.subheader("3. Configuración de cartas")
col2.button("➕ Añadir carta", on_click=nueva_carta, width="stretch")

finales = []
for posicion, i in enumerate(estado.cartas, 1):
    with st.expander(f"Carta didáctica {posicion}", expanded=True):
        st.markdown("#### Fechas de desarrollo")
        f1, f2 = st.columns(2)
        k_ini, k_fin = f"c_inicio_{i}", f"c_fin_{i}"
        estado[k_ini] = estado.get(k_ini, primer_dia())
        inicio = f1.date_input("Fecha de inicio", min_value=date(2027, 1, 1),
                               key=k_ini, format="DD/MM/YYYY")
        estado[k_fin] = max(estado.get(k_fin, inicio), inicio)
        fin = f2.date_input("Fecha de cierre", min_value=inicio, key=k_fin, format="DD/MM/YYYY")
        sesiones = (fin - inicio).days + 1
        st.caption(f"Sesiones calculadas automáticamente: {sesiones} sesión(es) de 45 minutos.")

        unidad = st.selectbox("Unidad curricular", list(unidades), key=f"c_unidad_{i}")
        numero, nombre = unidades[unidad]
        datos = df[df["N_UNIDAD"].map(texto) == numero]
        indicadores = unicos(datos["INDICADORES"])
        elegidos = st.multiselect("Indicadores de logro", indicadores, key=f"c_ind_{i}_{numero}")
        elegidos = [x for x in indicadores if x in elegidos]  # orden real del Excel

        # Actitudinales: sugeridos por indicador, editables por el docente
        st.markdown("#### Contenidos actitudinales")
        opciones = actitudes(pd.concat([datos["ACTITUDINALES_ESPECIFICOS"], datos["ACTITUDINALES"]]))
        claves = {normalizar(a) for a in actitudes(filtrar(datos, elegidos)["ACTITUDINALES_ESPECIFICOS"])}
        sugeridos = [o for o in opciones if normalizar(o) in claves]
        k_act = f"c_act_{i}_{numero}"
        k_prev = k_act + "_prev"
        previos = estado.get(k_prev, []) if k_act in estado else []
        actuales = [a for a in estado.get(k_act, []) if a not in previos or a in sugeridos]
        estado[k_act] = actuales + [a for a in sugeridos if a not in previos and a not in actuales]
        estado[k_prev] = sugeridos
        actitudinales = st.multiselect("Selecciona, quita o agrega contenidos de esta unidad",
                                       opciones, key=k_act)
        actitudinales = [o for o in opciones if o in actitudinales]  # orden real del Excel

        st.markdown("#### Ejes transversales")
        ejes = st.multiselect("Selecciona uno o varios ejes", EJES, key=f"c_ejes_{i}")
        if not ejes:
            st.info("No seleccionaste ningún eje. Se incorporarán los ocho ejes al documento.")
        cur = curriculo_de(datos, elegidos, actitudinales) if elegidos else {}

        with st.expander("Vista previa de información curricular"):
            for etiqueta, clave in [("Objetivo de unidad", "objetivo"),
                                    ("Competencia de unidad", "competencia"),
                                    ("Contenidos conceptuales", "conceptuales"),
                                    ("Contenidos procedimentales", "procedimentales"),
                                    ("Indicadores seleccionados", "indicadores"),
                                    ("Actitudinales específicos", "actitudinales")]:
                st.write(f"**{etiqueta}**")
                if clave == "conceptuales":
                    for linea, negrita in cur.get(clave, []):
                        st.write(f"**{linea}**" if negrita else linea)
                else:
                    st.write(cur.get(clave, ""))

        actividad = "Saludo:\nPresentación del tema y del indicador de logro."
        if indicadores and indicadores[0] in elegidos:
            actividad = ("Elaborar el desarrollo de la unidad y objetivos correspondientes en una hoja:\n"
                         f"Unidad {numero}: {nombre}\nObjetivo: {cur['objetivo']}\n\n{actividad}\n")
        st.caption("El proceso metodológico se genera automáticamente y se completa "
                   "directamente en el documento Word.")
        observaciones = st.text_area("Observaciones", key=f"c_obs_{i}")
        st.button("🗑️ Eliminar esta carta", key=f"c_del_{i}", on_click=eliminar, args=(i,))

        if elegidos:
            pendientes = temas_ingles(cur)[1]
            if pendientes:
                respaldo = ("usan los demás temas traducidos" if temas_ingles(cur)[0]
                            else "mantienen el término original en español")
                st.warning(f"Sin traducción al inglés en el glosario (los enlaces 5 y 7 {respaldo}): "
                           + "; ".join(pendientes))
            finales.append(dict(docente=docente, grado=grado, inicio=inicio, fin=fin, sesiones=sesiones,
                                unidad=unidad, numero_unidad=numero, curriculo=cur,
                                eje=lista(ejes or EJES), actividad=actividad,
                                observaciones=observaciones))
        else:
            st.warning("Selecciona al menos un indicador de logro para incorporar esta carta al documento.")

st.divider()
st.subheader("4. Generación del documento")
st.write(f"Cartas configuradas correctamente: {len(finales)}")
if st.button("📄 Generar documento Word", type="primary", width="stretch"):
    if not finales:
        st.error("Debes configurar al menos una carta y seleccionar sus indicadores de logro.")
    else:
        try:
            archivo = generar_word(finales, mes)
            st.success(f"Documento generado correctamente con {len(finales)} carta(s).")
            # Identificar el nivel educativo
            nivel = "1" if grado == "Primer año de bachillerato" else "2"

            st.download_button(
                "⬇️ Descargar cartas didácticas (.docx)", archivo,
                file_name=f"MATE_{nivel}_BACH_cartas_didacticas_{mes.lower()}_2027.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch")
        except Exception as e:
            st.error(f"Se produjo un error al generar el documento: {e}")

# ================= PIE DE PÁGINA =================
st.divider()
st.markdown(
    "<div style='text-align:center; font-size:0.9em; opacity:0.8;'>"
    "AulaMat · Código del proyecto: "
    "<a href='https://github.com/LeonelPrudencio/aulamat' target='_blank'>github.com/LeonelPrudencio/aulamat</a>"
    " · Contacto y otros proyectos: "
    "<a href='https://github.com/LeonelPrudencio' target='_blank'>github.com/LeonelPrudencio</a>"
    "</div>",
    unsafe_allow_html=True)
