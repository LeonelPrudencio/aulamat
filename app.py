import hashlib
import io
import json
import re
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT as VERT
from docx.enum.text import WD_ALIGN_PARAGRAPH as ALIN
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from streamlit_js_eval import streamlit_js_eval

st.set_page_config(page_title="Generador de Cartas Didácticas", page_icon="📘", layout="wide")

# ================= CONFIGURACIÓN =================
BASE_DIR = Path(__file__).resolve().parent
DATA = BASE_DIR / "data"
PLANTILLA = BASE_DIR / "assets" / "carta_limpia.docx"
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
ANCHO = 25.94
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

# ================= DOCUMENTO WORD =================
def sombrear(celda, color):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:fill"), color)
    celda._tc.get_or_add_tcPr().append(s)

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

def titulo(doc, contenido, tamano, despues):
    p = doc.add_paragraph()
    p.alignment = ALIN.CENTER
    p.paragraph_format.space_after = Pt(despues)
    fuente(p.add_run(contenido), True, tamano)

def crear_tabla(doc, anchos):
    t = doc.add_table(rows=0, cols=len(anchos))
    try:
        t.style = "Table Grid"
    except KeyError:  # la plantilla puede no incluir ese estilo; los bordes se fijan abajo
        pass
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
    t._tbl.tblPr.append(bordes)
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

def agregar_carta(doc, c, numero):
    if numero > 1:
        doc.add_page_break()
    titulo(doc, f"Carta didáctica de Precálculo #{numero} (Unidad {c['numero_unidad']})".upper(), 14, 8)
    cur = c["curriculo"]

    # Tabla principal
    a = [ANCHO / 4] * 4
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
    escribir(u, c["unidad"], True)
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
    doc.add_paragraph()

    # Proceso metodológico
    a = [ANCHO * .12, ANCHO * .25, ANCHO * .63]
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
    doc.add_paragraph()

    # Recursos y otros elementos
    a = [ANCHO * .12, ANCHO * .29, ANCHO * .29, ANCHO * .30]
    t = crear_tabla(doc, a)
    for e, v in [("Recursos:", RECURSOS), ("Tarea:", TAREA),
                 ("Bibliografía:", bibliografia(c["grado"]))]:
        celdas = fila(t, a)
        escribir(celdas[0], e, True)
        escribir(celdas[1].merge(celdas[3]), v)
    campo(unida(t, a), "Observaciones:", c["observaciones"])

def generar_word(cartas, mes):
    if not PLANTILLA.is_file():
        raise FileNotFoundError("No se encontró la plantilla assets/carta_limpia.docx en el repositorio.")
    doc = Document(str(PLANTILLA))  # conserva el membrete institucional (encabezado y pie)
    for p in list(doc.paragraphs):  # quita párrafos vacíos para no generar páginas en blanco
        xml = p._p.xml
        if not p.text.strip() and "<w:drawing" not in xml and "<w:pict" not in xml:
            p._p.getparent().remove(p._p)
    s = doc.sections[0]
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = Cm(27.94), Cm(21.59)
    s.top_margin = Cm(2.55)
    s.bottom_margin = s.left_margin = s.right_margin = Cm(1.0)
    doc.styles["Normal"].font.name = "Segoe UI"
    doc.styles["Normal"].font.size = Pt(12)
    titulo(doc, f"CARTAS DIDÁCTICAS: {mes.upper()} 2027", 18, 12)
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
            st.download_button(
                "⬇️ Descargar cartas didácticas (.docx)", archivo,
                file_name=f"MATE__BACHILLERATO_cartas_didacticas_{mes.lower()}_2027.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch")
        except Exception as e:
            st.error(f"Se produjo un error al generar el documento: {e}")
