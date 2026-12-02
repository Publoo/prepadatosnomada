"""Genera Reporte Técnico y Reporte Sociotécnico (.docx) a partir de salida/resultados.json"""
import json, os, re, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = sys.argv[1]
OUT = os.path.join(BASE, "salida"); FIG = os.path.join(OUT, "figuras")
R = json.load(open(os.path.join(OUT, "resultados.json"), encoding="utf-8"))
m = lambda x: f"${x:,.2f}"
AZUL = RGBColor(0x1F, 0x4E, 0x79)

def nuevo_doc():
    d = Document()
    st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for s in ["Heading 1", "Heading 2", "Heading 3"]:
        h = d.styles[s]; h.font.name = "Arial"; h.font.color.rgb = AZUL
        h.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    d.styles["Heading 1"].font.size = Pt(15); d.styles["Heading 2"].font.size = Pt(13); d.styles["Heading 3"].font.size = Pt(11.5)
    for s in d.sections:
        s.top_margin = s.bottom_margin = Cm(2.5); s.left_margin = s.right_margin = Cm(2.5)
    # número de página en pie
    p = d.sections[0].footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    campo(p, "PAGE")
    return d

def campo(p, instr):
    r = p.add_run(); f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin"); r._r.append(f1)
    r2 = p.add_run(); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr; r2._r.append(it)
    r3 = p.add_run(); f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate"); r3._r.append(f2)
    r4 = p.add_run("Clic derecho → «Actualizar campo» para generar el índice." if "TOC" in instr else "1")
    r5 = p.add_run(); f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end"); r5._r.append(f3)

def runs(p, texto, size=None, bold_all=False):
    """**negrita** y [[pendiente]] (resaltado amarillo = dato que el equipo debe completar)"""
    for tok in re.split(r"(\*\*.+?\*\*|\[\[.+?\]\])", texto):
        if not tok: continue
        if tok.startswith("**"):
            r = p.add_run(tok[2:-2]); r.bold = True
        elif tok.startswith("[["):
            r = p.add_run("[" + tok[2:-2] + "]"); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            r = p.add_run(tok)
        if bold_all: r.bold = True
        if size: r.font.size = Pt(size)
    return p

def P(d, texto, just=True, size=None, align=None):
    p = d.add_paragraph(); runs(p, texto, size)
    p.alignment = align if align is not None else (WD_ALIGN_PARAGRAPH.JUSTIFY if just else WD_ALIGN_PARAGRAPH.LEFT)
    p.paragraph_format.space_after = Pt(6); p.paragraph_format.line_spacing = 1.15
    return p

def B(d, texto, estilo="List Bullet"):
    p = d.add_paragraph(style=estilo); runs(p, texto); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(3); return p

def H(d, t, n=1): return d.add_heading(t, level=n)

def salto(d): d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

def T(d, encabezado, filas, titulo=None, anchos=None):
    if titulo:
        c = d.add_paragraph(); r = c.add_run(titulo); r.bold = True; r.font.size = Pt(9.5)
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t = d.add_table(rows=1, cols=len(encabezado)); t.style = "Light Grid Accent 1"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(encabezado):
        cel = t.rows[0].cells[i]; cel.text = ""; r = cel.paragraphs[0].add_run(str(h)); r.bold = True; r.font.size = Pt(9)
    for f in filas:
        cs = t.add_row().cells
        for i, v in enumerate(f):
            cs[i].text = ""; runs(cs[i].paragraphs[0], str(v), size=9)
    if anchos:
        for row in t.rows:
            for i, w in enumerate(anchos): row.cells[i].width = Cm(w)
    d.add_paragraph()
    return t

FIGN = [0]
def F(d, archivo, pie, ancho=15.5):
    FIGN[0] += 1
    d.add_picture(os.path.join(FIG, archivo), width=Cm(ancho))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = d.add_paragraph(); r = c.add_run(f"Figura {FIGN[0]}. {pie}"); r.italic = True; r.font.size = Pt(9)
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER

def portada(d, titulo_reporte):
    for linea, tam, b in [("[[Insertar logotipo del Instituto Tecnológico de Hermosillo]]", 10, False),
                          ("INSTITUTO TECNOLÓGICO DE HERMOSILLO", 16, True),
                          ("Ingeniería en Sistemas Computacionales", 13, False),
                          ("Materia: Preparación de Datos", 12, False),
                          ("Docente: Mtra. María Teresa Chew Lee", 12, False), ("", 12, False),
                          (titulo_reporte, 18, True), ("", 10, False),
                          ("Proyecto: Preparación y análisis de datos comerciales de Cervecería Nómada a partir del POS Soft Restaurant 12", 13, True),
                          ("", 10, False),
                          ("Equipo: [[Nombre del equipo]]", 12, False),
                          ("Integrantes:", 12, True),
                          ("[[Nombre completo – No. de control]]", 12, False),
                          ("[[Nombre completo – No. de control]]", 12, False),
                          ("[[Nombre completo – No. de control]]", 12, False), ("", 10, False),
                          ("Lema del equipo: “[[Lema del equipo]]”", 12, False), ("", 30, False),
                          ("Hermosillo, Sonora, a [[día]] de diciembre de 2026", 12, False)]:
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        runs(p, linea, size=tam, bold_all=b); p.paragraph_format.space_after = Pt(4)
    salto(d)

def indice(d):
    H(d, "Índice", 1)
    p = d.add_paragraph(); campo(p, 'TOC \\o "1-3" \\h \\z \\u')
    salto(d)

# =====================================================================
#                          REPORTE TÉCNICO
# =====================================================================
d = nuevo_doc()
portada(d, "REPORTE TÉCNICO")

H(d, "Abstract", 1)
P(d, f"El presente proyecto aplica el proceso completo de preparación de datos a la información operativa de Cervecería Nómada, "
     f"una cervecería artesanal con cocina que registra sus ventas en el punto de venta Soft Restaurant 12. Se trabajó con dos fuentes reales: "
     f"el reporte de ventas por día (ventasxdia.xls, {R['ventas_shape'][0]} registros diarios del {R['fecha_min']} al {R['fecha_max']} y 14 atributos) "
     f"y el reporte de productos más vendidos ({R['prod_n']} productos en {R['prod_grupos']} grupos, del 21 de junio al 21 de octubre de 2026). "
     f"Utilizando Python con las bibliotecas pandas, NumPy y Matplotlib se desarrollaron las cinco etapas de preprocesamiento. En la limpieza se verificó "
     f"la ausencia de nulos y duplicados, se validaron reglas contables, se identificaron {R['dias_cerrados']} días sin operación ({R['dias_cerrados_domingo']} domingos "
     f"de cierre habitual) y se detectaron valores atípicos mediante IQR, puntuación Z, MAD y percentiles. En la transformación se generaron variables temporales, "
     f"razones de negocio, normalizaciones y una discretización del nivel de venta; la raíz cuadrada redujo la asimetría del total diario de {R['skew_total']} a {R['skew_sqrt']}. "
     f"La reducción eliminó atributos redundantes detectados por correlación, aplicó Análisis de Componentes Principales ({R['pca_acum2']}% de la varianza en dos componentes) "
     f"y un análisis de Pareto que mostró que {R['pareto_n80']} productos ({R['pareto_pct_prod']}%) generan el 80% del ingreso. Finalmente, la integración unió ambas fuentes "
     f"en un conjunto de datos con dimensión calendario y una clasificación común de categorías, lo que permitió verificar que las bebidas representan cerca de dos terceras "
     f"partes de la venta en ambas fuentes. El resultado es un conjunto de datos limpio, documentado y listo para análisis de negocio o modelos predictivos de demanda.")
P(d, "**Palabras clave:** preparación de datos, limpieza, valores atípicos, PCA, integración de datos, Python, Soft Restaurant.")
salto(d)
indice(d)

H(d, "Introducción", 1)
P(d, "Las pequeñas y medianas empresas del sector de alimentos y bebidas generan diariamente una gran cantidad de información a través de sus sistemas "
     "de punto de venta; sin embargo, esa información rara vez se aprovecha para tomar decisiones, porque se encuentra en reportes pensados para impresión, "
     "con encabezados, totales y formatos que dificultan su análisis. La preparación de datos es la fase que convierte esos registros crudos en conjuntos "
     "confiables y consistentes, y según la literatura puede consumir la mayor parte del esfuerzo de cualquier proyecto de análisis (Pyle, 1999; García et al., 2015).")
P(d, "Este reporte documenta el trabajo realizado durante el semestre con los datos reales de Cervecería Nómada. En el capítulo I se presentan los antecedentes "
     "del proyecto y de la empresa; en el II, el planteamiento del problema y la descripción de las fuentes de información; en el III, los objetivos; y en el IV, "
     "el marco teórico que sustenta las técnicas aplicadas. El capítulo V describe con detalle el desarrollo del proyecto en sus cinco etapas: obtención, limpieza, "
     "transformación, reducción e integración de los datos, incluyendo los métodos utilizados, el código desarrollado y los resultados obtenidos. Finalmente, el "
     "capítulo VI presenta las conclusiones, seguido de las referencias, apéndices y anexos.")

H(d, "I. Antecedentes del proyecto", 1)
P(d, "El proyecto surgió a partir de la necesidad de trabajar, en la materia de Preparación de Datos, con un conjunto de datos real y no con datos de ejemplo. "
     "Uno de los integrantes del equipo tiene relación directa con Cervecería Nómada, lo que permitió obtener acceso a los reportes que genera su sistema de "
     "punto de venta. Se eligió este caso porque representa un problema auténtico: la empresa cuenta con meses de información registrada, pero la consulta "
     "únicamente desde los reportes impresos del sistema, sin un análisis que relacione días, horarios, productos y clientes.")
P(d, "Cervecería Nómada es una empresa sonorense dedicada a la elaboración y venta de cerveza artesanal, que opera un establecimiento (taproom) donde se sirven "
     "sus cervezas de línea y de temporada acompañadas de un menú de cocina con parrilladas, cecina, tacos, entradas y botanas, además de la venta de artículos "
     "promocionales (merch). Su razón social es [[razón social]], cuenta con [[número]] sucursal(es) y [[número]] empleados, y tiene una antigüedad de "
     "[[número]] años en el mercado. La información de ventas se encuentra digitalizada desde [[año/fecha de inicio de uso de Soft Restaurant]] mediante el "
     "sistema Soft Restaurant 12 y su módulo de análisis en la nube. El proyecto se realizó con el apoyo de [[nombre]], [[puesto]] de la empresa.")
P(d, "El objetivo general de la empresa es [[ej. posicionarse como una cervecería artesanal referente en Hermosillo ofreciendo producto local de calidad y una "
     "experiencia gastronómica completa]]. Dentro de este proyecto, el objetivo de la empresa es contar con información confiable sobre el comportamiento "
     "de sus ventas —qué días y meses son más rentables, qué productos sostienen el ingreso y cómo se comportan los clientes— para apoyar decisiones de "
     "personal, inventario, promociones y horarios de operación.")

H(d, "II. Planteamiento general del proyecto", 1)
H(d, "1. Problema a resolver", 2)
P(d, "Los reportes de Soft Restaurant están diseñados para consulta visual y no para análisis: incluyen filas de títulos, subtotales, encabezados repetidos, "
     "celdas combinadas y registros de días sin operación que, si se analizan sin tratamiento, distorsionan los promedios y los indicadores. Además, la información "
     "de ventas diarias y la de productos están en reportes separados, con periodos y niveles de detalle distintos, por lo que no es posible relacionarlas "
     "directamente. El problema consiste en transformar estas fuentes en un conjunto de datos limpio, consistente, enriquecido e integrado que permita "
     "responder preguntas de negocio con evidencia.")
H(d, "2. Información utilizada", 2)
T(d, ["Archivo", "Formato", "Instancias", "Atributos", "Categorías", "Periodo"],
  [["ventasxdia.xls (hoja «ventasxdia»)", "Excel 97-2003 (.xls)", f"{R['ventas_shape'][0]} días", "14", "No aplica (serie numérica diaria)", "01/06/2026 – 14/11/2026"],
   ["Productosmásvendidos_20261021123506.xlsx (hoja «Info»)", "Excel (.xlsx)", f"{R['prod_raw_shape'][0]} filas crudas / {R['prod_n']} productos", "8",
    f"{R['prod_grupos']} grupos de producto", "21/06/2026 – 21/10/2026"]],
  "Tabla 1. Fuentes de información del proyecto", [4.2, 2.4, 2.6, 1.6, 3, 2.8])
H(d, "3. Consentimiento de la organización", 2)
P(d, "La empresa autorizó el uso de los reportes exportados de su sistema de punto de venta exclusivamente con fines académicos. [[Adjuntar en Anexos la carta o "
     "mensaje de autorización firmado por el responsable, o indicar que el consentimiento fue verbal y por quién]]. Los datos utilizados son agregados diarios y "
     "por producto; no contienen información personal de clientes ni de empleados.")

H(d, "III. Objetivos del proyecto", 1)
H(d, "Objetivo general", 2)
P(d, "Aplicar el proceso de preparación de datos (obtención, limpieza, transformación, reducción e integración) a los reportes de ventas de Cervecería Nómada "
     "generados por Soft Restaurant 12, utilizando Python, para obtener un conjunto de datos confiable e integrado que apoye el análisis comercial y operativo de la empresa.")
H(d, "Objetivos específicos", 2)
for o in ["Obtener y describir las fuentes de datos (instancias, atributos, tipos y formato) y realizar un análisis exploratorio inicial.",
          "Detectar y tratar problemas de calidad: metadatos del reporte, días sin operación, inconsistencias contables y valores atípicos.",
          "Generar variables derivadas (temporales y de negocio), normalizar y discretizar atributos para facilitar el análisis.",
          "Reducir la dimensionalidad del conjunto eliminando atributos redundantes y aplicando PCA y análisis de Pareto.",
          "Integrar la serie de ventas diarias con el catálogo de productos mediante una dimensión calendario y una clasificación común de categorías.",
          "Presentar hallazgos de negocio útiles para la empresa a partir de los datos preparados."]:
    B(d, o, "List Number")

H(d, "IV. Marco teórico", 1)
P(d, "La **preparación de datos** (data preprocessing) es el conjunto de tareas que transforman datos crudos en datos aptos para el análisis o la minería de datos. "
     "Han, Kamber y Pei (2012) señalan que los datos del mundo real suelen ser incompletos, ruidosos e inconsistentes, y que la calidad de cualquier análisis depende "
     "directamente de la calidad de los datos de entrada. Estos autores organizan el preprocesamiento en cuatro grandes tareas —limpieza, integración, reducción y "
     "transformación—, mientras que García, Luengo y Herrera (2015) agregan que dichas tareas no son lineales sino iterativas, pues un hallazgo en una etapa obliga con "
     "frecuencia a regresar a otra.")
P(d, "La **limpieza de datos** busca identificar y corregir valores faltantes, duplicados, errores de formato y valores atípicos. Para detectar atípicos se utilizan "
     "métodos estadísticos univariados. El método del **rango intercuartílico (IQR)**, propuesto por Tukey (1977), considera atípico todo valor fuera del intervalo "
     "[Q1 − 1.5·IQR, Q3 + 1.5·IQR] y es robusto porque no supone normalidad. La **puntuación Z** mide cuántas desviaciones estándar se aleja un valor de la media, "
     "pero es sensible a los propios atípicos. Por ello Iglewicz y Hoaglin (1993) proponen la **puntuación Z modificada** basada en la mediana y la **desviación absoluta "
     "mediana (MAD)**, marcando como atípicos los valores con |Zm| > 3.5. Un atípico no siempre es un error: en datos de ventas puede representar un evento real, por lo que "
     "la decisión de eliminarlo, corregirlo o conservarlo debe basarse en el conocimiento del negocio.")
P(d, "La **transformación de datos** modifica la escala o la forma de los atributos. La **normalización min-max** lleva los valores al intervalo [0, 1], mientras que la "
     "**estandarización Z** los centra en media 0 y desviación 1, lo cual es necesario para técnicas basadas en distancias o en varianza (Han et al., 2012). Las "
     "transformaciones de potencia, como la **raíz cuadrada** o el **logaritmo**, reducen la asimetría de distribuciones sesgadas. La **discretización** convierte "
     "variables continuas en categorías (por ejemplo, por cuantiles), y la **ingeniería de características** crea atributos nuevos con significado de negocio, como el "
     "día de la semana o el ticket promedio.")
P(d, "La **reducción de datos** obtiene una representación más pequeña que conserva la información relevante. Puede ser de atributos —eliminando variables redundantes "
     "mediante el análisis de **correlación de Pearson** o transformándolas con el **Análisis de Componentes Principales (PCA)**, que proyecta los datos sobre direcciones "
     "ortogonales de máxima varianza (Jolliffe y Cadima, 2016)— o de instancias, mediante agregación o muestreo. En el ámbito comercial, el **principio de Pareto** permite "
     "concentrar el análisis en el pequeño grupo de productos que genera la mayor parte del ingreso.")
P(d, "La **integración de datos** combina información de varias fuentes en un almacén coherente. Sus principales problemas son la identificación de entidades equivalentes, "
     "la redundancia y los conflictos de valores entre fuentes (Han et al., 2012). Kimball y Ross (2013) proponen el **modelado dimensional**, en el que una tabla de hechos "
     "se relaciona con dimensiones como el calendario o el producto, enfoque que se adoptó en este proyecto.")
P(d, "Como herramientas se utilizó **Python 3** con **pandas** para la manipulación de datos tabulares (McKinney, 2010), **NumPy** para el cálculo numérico y el álgebra "
     "lineal del PCA (Harris et al., 2020) y **Matplotlib** para la visualización (Hunter, 2007). Los datos provienen de **Soft Restaurant 12**, sistema de punto de venta "
     "para restaurantes desarrollado por National Soft (National Soft de México, s.f.).")

H(d, "V. Desarrollo del proyecto. Preprocesamiento de los datos", 1)
H(d, "1) Obtención de datos", 2)
H(d, "a) Fuente consultada y forma de obtención", 3)
P(d, "Ambos archivos se obtuvieron directamente del sistema de la empresa. El archivo **ventasxdia.xls** se exportó desde el módulo de reportes de Soft Restaurant 12 "
     "(reporte de ventas por día) en formato Excel 97-2003, y el archivo **Productosmásvendidos_20261021123506.xlsx** se descargó desde Soft Restaurant Analytics "
     "(reporte «Productos más vendidos») el 21 de octubre de 2026, como lo indica la marca de tiempo del nombre del archivo. Los archivos se cargaron en Python con "
     "pandas.read_excel (motores xlrd y openpyxl).")
H(d, "b) Detalle de la información", 3)
P(d, f"**Dataset principal – ventasxdia.xls:** {R['ventas_shape'][0]} instancias (una por día, del {R['fecha_min']} al {R['fecha_max']}) y 14 características, sin valores nulos ni duplicados.")
desc_attr = {"fecha": ("Fecha", "Día de operación"), "alimentos": ("Real", "Venta de alimentos sin IVA"), "bebidas": ("Real", "Venta de bebidas sin IVA"),
             "otros": ("Real", "Venta de otros conceptos (merch, eventos)"), "cortesias": ("Real", "Importe de productos regalados"),
             "descuentos": ("Real", "Importe de descuentos aplicados"), "venta_neta": ("Real", "Alimentos + bebidas + otros − cortesías − descuentos"),
             "iva": ("Real", "Impuesto al valor agregado"), "total": ("Real", "Venta neta + IVA"), "propina": ("Real", "Propinas registradas"),
             "nopersonas": ("Entero", "Número de comensales"), "cuentas": ("Entero", "Número de cuentas (tickets)"),
             "promedio_por_personas": ("Real", "Venta neta / personas"), "promedio_por_cuentas": ("Real", "Venta neta / cuentas")}
T(d, ["Atributo", "Tipo", "Descripción"], [[k, *v] for k, v in desc_attr.items()], "Tabla 2. Características de ventasxdia.xls", [4.2, 2, 9.5])
P(d, f"**Dataset secundario – Productos más vendidos:** {R['prod_raw_shape'][0]} filas en bruto, de las cuales {R['prod_n']} corresponden a productos únicos, con 8 características: "
     f"Empresa, Clave, Descripción, Grupo ({R['prod_grupos']} categorías), Cantidad, Precio promedio, Importe sin impuesto y Total. En conjunto suman "
     f"{R['prod_cant']:,.1f} unidades y {m(R['prod_total'])} MXN.")
H(d, "c) Análisis previo de los datos", 3)
P(d, f"El análisis exploratorio inicial mostró una venta total acumulada de {m(R['venta_total'])} MXN ({m(R['venta_neta'])} de venta neta), {R['personas_total']:,} personas "
     f"atendidas y {R['cuentas_total']:,} cuentas. El promedio diario global fue de {m(R['prom_global'])}, pero se observó que {R['dias_cerrados']} días tienen todas sus "
     f"variables en cero, lo que reduce artificialmente este promedio. Las distribuciones de los importes presentan asimetría positiva (la media supera a la mediana) "
     f"y alta dispersión. En el reporte de productos se detectó que las primeras filas contienen el título y el rango de fechas del reporte, y que al final existen "
     f"filas de totales y un encabezado repetido, lo que impide leerlo directamente como tabla.")
filas = [[r["atributo"], f"{r['mean']:,.2f}", f"{r['std']:,.2f}", f"{r['min']:,.2f}", f"{r['50%']:,.2f}", f"{r['max']:,.2f}"] for r in R["desc_original"]]
T(d, ["Atributo", "Media", "Desv. est.", "Mín.", "Mediana", "Máx."], filas, "Tabla 3. Estadística descriptiva de los datos originales (167 días)")

H(d, "2) Proceso de limpieza de los datos", 2)
H(d, "a) Objetivos de la limpieza", 3)
for o in ["Garantizar la completitud y unicidad de los registros (nulos, duplicados y continuidad de fechas).",
          "Validar la consistencia contable entre atributos.",
          "Identificar y separar los días sin operación para que no sesguen los indicadores.",
          "Detectar valores atípicos y decidir su tratamiento.",
          "Convertir el reporte de productos en una tabla rectangular limpia."]:
    B(d, o)
H(d, "b) Métodos, herramientas y técnicas utilizados", 3)
P(d, "Se utilizaron funciones de pandas como isna(), duplicated(), drop_duplicates(), date_range() y to_numeric(), además de reglas de validación programadas. "
     "Para los atípicos se aplicaron cuatro métodos: IQR, puntuación Z (|z| > 3), puntuación Z modificada con MAD (|Zm| > 3.5) y percentiles 1–99. El fragmento "
     "principal del código es el siguiente:")
code = ('v["abierto"] = (v["total"] > 0).astype(int)\n'
        'v["chk_neta"] = v.alimentos + v.bebidas + v.otros - v.cortesias - v.descuentos - v.venta_neta\n'
        'q1, q3 = x.quantile([.25, .75]); iqr = q3 - q1\n'
        'mz = 0.6745 * (x - x.median()) / (x - x.median()).abs().median()\n'
        'p = p[pd.to_numeric(p["Clave"], errors="coerce").notna()]   # quita títulos y totales\n'
        'p["Empresa"] = p["Empresa"].ffill()')
cp = d.add_paragraph(); r = cp.add_run(code); r.font.name = "Consolas"; r.font.size = Pt(8.5)
H(d, "c) Resultados obtenidos", 3)
B(d, f"**Completitud:** {R['ventas_nulos']} valores nulos, {R['ventas_duplicados']} duplicados y {R['fechas_faltantes']} fechas faltantes; la serie es continua.")
B(d, f"**Consistencia:** se verificó que total = venta_neta + IVA y que venta_neta = alimentos + bebidas + otros − cortesías − descuentos; ambas reglas se cumplen "
     f"en el 100% de los días (diferencias máximas de centavos por redondeo). No existen valores negativos. La tasa efectiva de IVA es {R['iva_efectivo']}%, "
     f"consistente con el 16% aplicado sobre la parte gravada.")
B(d, f"**Días sin operación:** {R['dias_cerrados']} días con todos sus valores en cero: {R['dias_cerrados_domingo']} domingos (día de descanso habitual) y "
     f"{len(R['dias_cerrados_otros'])} días entre semana ({', '.join(R['dias_cerrados_otros'])}). También se identificó que hubo "
     f"{len(R['domingos_abiertos'])} domingos con operación ({', '.join(R['domingos_abiertos'])}). Se creó la bandera «abierto» y se separaron los "
     f"{R['dias_abiertos']} días abiertos como conjunto de análisis; con ello el promedio diario sube de {m(R['prom_global'])} a {m(R['prom_abiertos'])}.")
o = R["outliers"]
B(d, f"**Valores atípicos (total diario, días abiertos):** Q1 = {m(o['Q1'])}, Q3 = {m(o['Q3'])}, IQR = {m(o['IQR'])}, límite superior = {m(o['lim_sup'])}. "
     f"IQR detectó {o['n_iqr']} días, Z-score {o['n_z']}, MAD {o['n_mad']} y percentiles {o['n_pct']}.")
T(d, ["Fecha", "Día", "Total (MXN)", "Personas", "Cuentas"],
  [[r["fecha"], r["dia"], m(r["total"]), r["nopersonas"], r["cuentas"]] for r in R["outlier_dias"]], "Tabla 4. Días atípicos detectados por IQR")
P(d, f"Todos los días atípicos corresponden a ventas reales (eventos, quincenas o fines de semana con alta afluencia) y son coherentes con el número de personas "
     f"y cuentas, por lo que **no se eliminaron**: se conservaron marcados con la bandera «out_iqr» y se generó la variable «total_winsor», recortada al límite "
     f"superior, para usarse en modelos sensibles a extremos. El día de mayor venta fue el {R['pico']['dia'].lower()} {R['pico']['fecha']} con {m(R['pico']['total'])} "
     f"({R['pico']['personas']} personas y {R['pico']['cuentas']} cuentas), y el día de mayor afluencia fue el {R['max_personas']['fecha']} con {R['max_personas']['personas']} personas.")
F(d, "fig2_outliers.png", "Detección de atípicos en el total diario: boxplot e histograma con el límite superior IQR.")
B(d, f"**Reporte de productos:** se localizaron automáticamente los encabezados, se eliminaron {R['prod_filas_meta_eliminadas']} filas de metadatos (título, rango de fechas, "
     f"filas vacías, totales y encabezado repetido), se rellenó la columna «Empresa» (sólo venía en la primera fila), se convirtieron los importes a numérico, la clave a texto "
     f"y se estandarizaron descripciones y grupos en mayúsculas sin espacios sobrantes. Resultado: {R['prod_n']} productos, {R['prod_nulos']} nulos.")

H(d, "3) Proceso de transformación de los datos", 2)
H(d, "a) Objetivos de la transformación", 3)
P(d, "Enriquecer el conjunto de datos con variables que expliquen el comportamiento de la venta, llevar los atributos a escalas comparables, reducir la asimetría "
     "de la variable principal y crear categorías interpretables para el negocio.")
H(d, "b) Métodos, herramientas y técnicas utilizados", 3)
T(d, ["Técnica", "Variables generadas"],
  [["Ingeniería de características temporales (pandas .dt)", "dia_semana, dia_semana_num, mes, semana_iso, quincena, fin_de_semana"],
   ["Razones de negocio", "pct_bebidas, pct_alimentos, pct_propina, personas_por_cuenta, ticket_persona, ticket_cuenta"],
   ["Normalización min-max", "total_minmax, nopersonas_minmax, cuentas_minmax"],
   ["Estandarización Z", "total_z, nopersonas_z, cuentas_z"],
   ["Transformación de potencia", "sqrt_total, log_total"],
   ["Discretización por cuantiles (qcut)", f"nivel_venta: Baja (< {m(R['cortes_nivel'][1])}), Media (hasta {m(R['cortes_nivel'][2])}), Alta"],
   ["Codificación one-hot", "dia_Lunes … dia_Domingo"]],
  "Tabla 5. Transformaciones aplicadas", [6, 9.5])
H(d, "c) Resultados obtenidos", 3)
P(d, f"El conjunto de días abiertos pasó de 14 a {R['n_cols_transformado']} columnas. La raíz cuadrada redujo la asimetría del total diario de {R['skew_total']} a "
     f"{R['skew_sqrt']} (prácticamente simétrica), mientras que el logaritmo la sobrecorrigió a {R['skew_log']} debido a algunos días con ventas muy bajas; por ello "
     f"se eligió la raíz cuadrada como transformación recomendada (Figura {FIGN[0]+1}).")
F(d, "fig4_transformacion_log.png", "Efecto de las transformaciones de potencia sobre la distribución del total diario.")
P(d, "Las nuevas variables temporales permitieron obtener los siguientes indicadores por día de la semana y por mes:")
T(d, ["Día", "Días abiertos", "Venta prom.", "Personas prom.", "Ticket/persona", "% bebidas"],
  [[r["dia_semana"], r["dias"], m(r["total_prom"]), r["personas_prom"], m(r["ticket_persona"]), f"{r['pct_bebidas']*100:.0f}%"] for r in R["por_dia"]],
  "Tabla 6. Comportamiento por día de la semana")
T(d, ["Mes", "Días abiertos", "Venta total", "Venta prom. diaria", "Personas", "Ticket/persona"],
  [[r["mes"], r["dias_abiertos"], m(r["venta_total"]), m(r["total_prom"]), r["personas"], m(r["ticket_persona"])] for r in R["por_mes"]],
  "Tabla 7. Comportamiento mensual (noviembre parcial, hasta el día 14)")
F(d, "fig3_dia_mes.png", "Venta promedio por día de la semana y por mes.")
F(d, "fig1_serie.png", "Serie diaria de ventas con media móvil de 7 días y días atípicos.")
dmax = max([r for r in R["por_dia"] if r["dias"] > 5], key=lambda r: r["total_prom"])
dmin = min(R["por_dia"], key=lambda r: r["total_prom"])
P(d, f"Se observa que el {dmax['dia_semana'].lower()} es el día más fuerte ({m(dmax['total_prom'])} en promedio) y el {dmin['dia_semana'].lower()} el más débil "
     f"({m(dmin['total_prom'])}); el miércoles destaca por la mayor afluencia de personas pero con menor ticket, lo que sugiere el efecto de promociones. Julio fue el mes "
     f"más bajo, y las bebidas representan el {R['pct_bebidas_global']}% de la venta bruta, frente a {R['pct_alimentos_global']}% de alimentos y {R['pct_otros_global']}% de otros. "
     f"Los domingos sólo tienen 2 registros, por lo que su promedio no es representativo.")

H(d, "4) Proceso de reducción de los datos", 2)
H(d, "a) Objetivos de la reducción", 3)
P(d, "Eliminar información redundante o poco informativa, obtener una representación compacta de los días de operación y concentrar el análisis de productos "
     "en los artículos de mayor impacto, sin perder la información relevante para el negocio.")
H(d, "b) Métodos, herramientas y técnicas utilizados", 3)
for t in ["**Matriz de correlación de Pearson** (pandas .corr()) para detectar atributos redundantes (|r| ≥ 0.95) y atributos derivados por fórmula.",
          "**Análisis de baja frecuencia**: proporción de días en que cada atributo tiene un valor distinto de cero.",
          "**Análisis de Componentes Principales (PCA)** implementado con NumPy (eigendescomposición de la matriz de covarianza de variables estandarizadas).",
          "**Agregación** de instancias de diarias a semanales (resample).",
          "**Análisis de Pareto (80/20)** sobre el catálogo de productos."]:
    B(d, t)
H(d, "c) Resultados obtenidos", 3)
P(d, "Pares de atributos con correlación muy alta (|r| ≥ 0.95): " +
     "; ".join(f"{a}–{b} (r = {c})" for a, b, c in R["pares_correlacion_alta"]) + ".")
F(d, "fig5_correlacion.png", "Matriz de correlación de Pearson de los atributos numéricos (días abiertos).", 12.5)
pdv = R["pct_dias_con_valor"]
P(d, f"Con base en este análisis se eliminaron del conjunto reducido los atributos **iva** y **total** (derivados de venta_neta: total = 1.16 × parte gravada, r = 1.0), "
     f"**promedio_por_personas** y **promedio_por_cuentas** (calculables a partir de venta_neta, personas y cuentas, y sustituidos por ticket_persona), y **otros** y "
     f"**descuentos** por su baja frecuencia (sólo tienen valor en el {pdv['otros']*100:.0f}% y {pdv['descuentos']*100:.0f}% de los días, respectivamente). "
     f"Estos atributos siguen disponibles en el conjunto limpio completo.")
P(d, f"El PCA sobre siete variables estandarizadas mostró que el primer componente explica el {R['pca_varianza'][0]}% de la varianza y los dos primeros el "
     f"{R['pca_acum2']}%. Las cargas del PC1 son muy similares entre todas las variables (≈0.36 a 0.43 en valor absoluto), por lo que representa el «volumen de operación» del día; "
     f"esto confirma que la mayor parte de la información puede resumirse en una o dos dimensiones.")
F(d, "fig6_pca.png", "Varianza explicada por componente y proyección de los días en PC1–PC2.")
P(d, f"La agregación semanal redujo las {R['dias_abiertos']} instancias diarias a {R['n_semanas']} semanas, útiles para el análisis de tendencia. En productos, el análisis de "
     f"Pareto mostró que sólo **{R['pareto_n80']} de {R['prod_n']} productos ({R['pareto_pct_prod']}%) generan el 80% del ingreso**, encabezados por las cervezas en vaso de 12 oz.")
F(d, "fig7_pareto.png", "Diagrama de Pareto del ingreso por producto.")
T(d, ["#", "Producto", "Grupo", "Unidades", "Ingreso"],
  [[i + 1, r["Descripcion"], r["Grupo"], f"{r['Cantidad']:,.0f}", m(r["Total"])] for i, r in enumerate(R["top10"])], "Tabla 8. Top 10 productos por ingreso")
P(d, f"El conjunto reducido final quedó con {R['reducido_shape'][0]} instancias y {R['reducido_shape'][1]} atributos (archivo ventasxdia_reducido.csv).")

H(d, "5) Proceso de integración de los datos", 2)
H(d, "a) Objetivos de la integración", 3)
P(d, "Unir las dos fuentes de información en una estructura coherente que permita relacionar el comportamiento diario de la venta con la composición del catálogo de "
     "productos, y validar la consistencia entre ambas fuentes.")
H(d, "b) Métodos, herramientas y técnicas utilizados", 3)
P(d, "Las fuentes tienen distinta granularidad (una fila por día contra una fila por producto en todo el periodo), por lo que no comparten una llave directa. Se "
     "aplicaron las siguientes técnicas:")
for t in ["**Resolución de esquema**: se construyó una tabla de correspondencia entre los 23 grupos del catálogo y las tres categorías contables del reporte diario "
          "(alimentos, bebidas y otros). Los grupos de cerveza, bebidas y cocteles se asignaron a bebidas; merch y la promoción de entrada con cerveza a otros; el resto a alimentos.",
          "**Alineación temporal**: se recortó la serie diaria a la ventana común del 21 de junio al 21 de octubre de 2026.",
          "**Modelo dimensional**: se creó una dimensión calendario con todas las fechas y se unió (merge, left join) con los hechos diarios y las variables transformadas.",
          "**Detección de conflictos de valores**: se compararon los importes y la mezcla de venta por categoría entre ambas fuentes."]:
    B(d, t)
H(d, "c) Resultados obtenidos", 3)
T(d, ["Categoría", "ventasxdia (MXN)", "% ventasxdia", "Productos (MXN)", "% productos"],
  [[r["categoria"].capitalize(), m(r["ventasxdia_MXN"]), f"{r['pct_ventasxdia']:.1f}%", m(r["productos_MXN"]), f"{r['pct_productos']:.1f}%"] for r in R["integ_comp"]],
  "Tabla 9. Comparativo de la mezcla de venta en la ventana común")
dif_total = (R["prod_total"] - R["integ_total_ventasxdia"]) / R["integ_total_ventasxdia"] * 100
P(d, f"En la ventana común ({R['integ_dias_ventana']} días, {R['integ_dias_abiertos_ventana']} abiertos) el reporte diario suma {m(R['integ_neta_ventasxdia'])} de venta bruta sin IVA "
     f"y {m(R['integ_total_ventasxdia'])} con IVA, mientras que el reporte de productos suma {m(R['prod_total'])}, una diferencia de {dif_total:+.1f}% respecto al total con IVA. "
     f"La participación de las bebidas es muy similar en ambas fuentes (≈67–68%), lo que valida la integración. Las diferencias se atribuyen a que el reporte de "
     f"productos (Soft Restaurant Analytics) registra las cortesías como producto vendido, usa un corte de fechas distinto al corte de caja diario y clasifica la "
     f"promoción «Entrada y cerveza» y algunos paquetes de forma distinta; además, sus columnas «Importe sin impuesto» y «Total» son idénticas, por lo que "
     f"no es posible separar el impuesto en esa fuente. Este conflicto de valores se documentó en lugar de forzar una conciliación.")
F(d, "fig8_integracion.png", "Mezcla de venta por categoría en ambas fuentes.", 12)
F(d, "fig9_grupos.png", "Top 10 grupos de productos por ingreso.", 14)
P(d, f"El producto final es el archivo **dataset_integrado_nomada.csv** con {R['integrada_shape'][0]} filas (todas las fechas, incluidos días cerrados marcados) y "
     f"{R['integrada_shape'][1]} columnas: dimensión calendario, hechos de venta, variables transformadas, componentes principales, la bandera de pertenencia a la ventana del "
     f"catálogo y una estimación de unidades de bebida por día, que reparte las {R['u_beb']:,.0f} unidades de bebida del catálogo proporcionalmente a la venta diaria de bebidas.")

H(d, "VI. Conclusiones", 1)
P(d, "**a) Cumplimiento de objetivos.** Se cumplieron el objetivo general y los objetivos específicos: se obtuvieron y describieron ambas fuentes, se limpiaron "
     "(metadatos, días sin operación, validaciones contables y atípicos), se transformaron con variables temporales y de negocio, se redujeron mediante correlación, PCA, "
     "agregación y Pareto, y se integraron en un conjunto de datos dimensional. El proceso es reproducible mediante el script proyecto_nomada.py.")
P(d, f"Entre los hallazgos más relevantes destacan: el viernes y el sábado concentran las mayores ventas; el miércoles atrae más personas con menor ticket; julio fue el mes "
     f"más bajo; las bebidas generan cerca de dos terceras partes del ingreso; y un 25% de los productos genera el 80% de la venta.")
P(d, "**b) Opinión de la organización.** [[Describir la retroalimentación del responsable de Cervecería Nómada al presentarle los resultados, p. ej. utilidad de los "
     "indicadores por día de la semana para programar personal y promociones]].")
P(d, "**c) Ventajas y desventajas.** Como ventajas, se trabajó con datos reales y completos (sin nulos), exportados directamente del sistema, y Python permitió "
     "automatizar todo el proceso. Como desventajas, los reportes del POS no están pensados para análisis (metadatos y formatos de impresión), las dos fuentes tienen "
     "granularidad y periodos distintos, y no se contó con el detalle de ventas por ticket ni por hora, lo que limitó la integración a nivel agregado.")
P(d, "**d) Actividades pendientes.** Quedan como trabajo futuro: obtener el reporte de productos por día para una integración a nivel diario, incorporar variables "
     "externas (clima, quincenas, eventos y días festivos) y construir un modelo de pronóstico de demanda con el conjunto preparado. No se realizaron por limitaciones "
     "de tiempo del semestre y porque requieren nuevas exportaciones del sistema.")

H(d, "Referencias bibliográficas y fuentes de información", 1)
refs = ["García, S., Luengo, J., & Herrera, F. (2015). *Data preprocessing in data mining*. Springer. https://doi.org/10.1007/978-3-319-10247-4",
        "Han, J., Kamber, M., & Pei, J. (2012). *Data mining: Concepts and techniques* (3.ª ed.). Morgan Kaufmann.",
        "Harris, C. R., Millman, K. J., van der Walt, S. J., et al. (2020). Array programming with NumPy. *Nature, 585*(7825), 357–362. https://doi.org/10.1038/s41586-020-2649-2",
        "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. *Computing in Science & Engineering, 9*(3), 90–95. https://doi.org/10.1109/MCSE.2007.55",
        "Iglewicz, B., & Hoaglin, D. C. (1993). *How to detect and handle outliers*. ASQC Quality Press.",
        "Jolliffe, I. T., & Cadima, J. (2016). Principal component analysis: A review and recent developments. *Philosophical Transactions of the Royal Society A, 374*(2065), 20150202. https://doi.org/10.1098/rsta.2015.0202",
        "Kimball, R., & Ross, M. (2013). *The data warehouse toolkit: The definitive guide to dimensional modeling* (3.ª ed.). Wiley.",
        "McKinney, W. (2010). Data structures for statistical computing in Python. En *Proceedings of the 9th Python in Science Conference* (pp. 56–61). https://doi.org/10.25080/Majora-92bf1922-00a",
        "National Soft de México. (s.f.). *Soft Restaurant: Software para restaurantes*. https://www.softrestaurant.com.mx",
        "Pyle, D. (1999). *Data preparation for data mining*. Morgan Kaufmann.",
        "Tukey, J. W. (1977). *Exploratory data analysis*. Addison-Wesley."]
for ref in refs:
    p = d.add_paragraph(); p.paragraph_format.left_indent = Cm(1.25); p.paragraph_format.first_line_indent = Cm(-1.25)
    for tok in re.split(r"(\*.+?\*)", ref):
        r = p.add_run(tok.strip("*") if tok.startswith("*") else tok); r.italic = tok.startswith("*")
P(d, "**Fuentes de la información trabajada:** Cervecería Nómada. (2026). *Reporte de ventas por día (ventasxdia.xls)* [Conjunto de datos exportado de Soft Restaurant 12]. "
     "Cervecería Nómada. (2026). *Productos más vendidos del 21/06/2026 al 21/10/2026* [Conjunto de datos exportado de Soft Restaurant Analytics].".replace("*", ""))

H(d, "Apéndices y nomenclaturas", 1)
H(d, "Apéndice A. Archivos generados por el proyecto", 2)
T(d, ["Archivo", "Contenido"],
  [["proyecto_nomada.py", "Script con todo el pipeline de preparación"],
   ["ventasxdia_limpio_completo.csv", "167 días limpios con bandera «abierto» y variables temporales"],
   ["ventasxdia_transformado_dias_abiertos.csv", f"144 días abiertos con {R['n_cols_transformado']} columnas transformadas"],
   ["ventasxdia_reducido.csv", "Conjunto reducido (18 atributos)"],
   ["ventas_semanales.csv", "Agregación semanal"],
   ["productos_limpio.csv", "Catálogo limpio con categoría asignada"],
   ["resumen_por_grupo.csv / resumen_por_dia_semana.csv / resumen_por_mes.csv", "Tablas resumen"],
   ["dataset_integrado_nomada.csv", "Conjunto final integrado"],
   ["resultados.json", "Todas las métricas calculadas"]], None, [7, 8.5])
H(d, "Apéndice B. Nomenclatura", 2)
T(d, ["Término", "Definición"],
  [["POS", "Point of Sale; sistema de punto de venta (Soft Restaurant 12)."],
   ["Venta neta", "Venta de alimentos, bebidas y otros menos cortesías y descuentos, sin IVA."],
   ["IVA", "Impuesto al valor agregado (16%)."], ["Ticket promedio", "Venta neta dividida entre personas o entre cuentas."],
   ["Cortesía", "Producto entregado sin costo al cliente."], ["IQR", "Rango intercuartílico, Q3 − Q1."],
   ["MAD", "Desviación absoluta mediana."], ["Z-score", "Número de desviaciones estándar respecto a la media."],
   ["PCA", "Análisis de Componentes Principales."], ["Outlier", "Valor atípico."],
   ["Winsorización", "Recorte de valores extremos a un límite."], ["One-hot", "Codificación de una categoría en columnas binarias."],
   ["ETL", "Extracción, transformación y carga de datos."], ["Pareto 80/20", "Pocos elementos generan la mayor parte del efecto."],
   ["Taproom", "Establecimiento donde una cervecería sirve su propia cerveza."]], None, [4, 11.5])

H(d, "Anexos", 1)
P(d, "Anexo 1. Capturas del reporte de ventas por día y del reporte de productos más vendidos tal como se exportan de Soft Restaurant. [[Insertar capturas de pantalla]]")
P(d, "Anexo 2. Carta o evidencia de autorización de la empresa para el uso de los datos. [[Insertar]]")
P(d, "Anexo 3. Código fuente completo (proyecto_nomada.py). [[Pegar el código o indicar el enlace al repositorio]]")
H(d, "Notas y referencias", 1)
P(d, "[[Nombre y puesto del contacto en Cervecería Nómada], comunicación personal, [fecha]. Proporcionó los reportes exportados de Soft Restaurant y explicó el "
     "significado de los conceptos de cortesías, descuentos y el cierre habitual de los domingos.]]")

d.save(os.path.join(BASE, "Reporte_Tecnico_Cerveceria_Nomada.docx"))

# =====================================================================
#                     REPORTE SOCIOTÉCNICO
# =====================================================================
FIGN[0] = 0
s = nuevo_doc()
portada(s, "REPORTE DE ANÁLISIS DEL PROCESO SOCIOTÉCNICO")
H(s, "Abstract", 1)
P(s, "Este documento analiza el proceso sociotécnico que vivió el equipo [[nombre del equipo]] durante el desarrollo del proyecto final de la materia de "
     "Preparación de Datos, cuyo caso de estudio fueron los datos reales de ventas de Cervecería Nómada exportados del sistema Soft Restaurant 12. Más allá de "
     "los resultados técnicos, aquí se describe cómo se formó el equipo, cuáles eran las expectativas de cada integrante al inicio del semestre, qué rol desempeñó "
     "cada uno, cómo se planeó y se dio seguimiento al trabajo, cómo fue la colaboración con la empresa y con la institución, y de qué manera se ajustó el plan de "
     "trabajo ante cambios como la ampliación del conjunto de datos solicitada por la docente. El proyecto se organizó en un cronograma de siete semanas que avanzó "
     "desde la definición del proyecto, la descripción de la base de datos y la detección de valores atípicos, hasta la limpieza, transformación, reducción e "
     "integración en Python y la redacción de los reportes finales. Se concluye que el trabajo en equipo, la comunicación con la empresa y la flexibilidad para "
     "replantear el alcance fueron determinantes para cumplir los objetivos, y que las expectativas iniciales del equipo [[se cumplieron / se cumplieron parcialmente]].")
salto(s)
indice(s)
H(s, "Introducción", 1)
P(s, "El desarrollo de un proyecto de datos no es sólo un reto técnico: implica coordinar personas, tiempos, herramientas y la relación con una organización externa. "
     "Este reporte complementa al Reporte Técnico y tiene como propósito reflexionar sobre el componente humano y organizacional del proyecto «Preparación y análisis de "
     "datos comerciales de Cervecería Nómada». En las siguientes secciones se presentan las expectativas del equipo y de sus integrantes, los roles desempeñados, el "
     "proceso de planeación, la participación y cooperación, la colaboración con los enlaces de la empresa y de la institución, el desahogo del plan de trabajo y, "
     "finalmente, las conclusiones individuales y grupales.")
H(s, "1. Expectativas del grupo y de cada uno de sus integrantes", 1)
P(s, "**Expectativas del equipo:** [[Copiar las expectativas que se enviaron a la maestra al inicio del semestre. Ejemplo: aprender a preparar datos reales con Python, "
     "trabajar con una empresa local y obtener resultados que le sean útiles, y aprobar la materia con un proyecto del que nos sintamos orgullosos.]]")
for i in range(1, 4):
    P(s, f"**[[Integrante {i}]]:** [[Expectativas individuales enviadas al inicio del semestre]]")
H(s, "2. Descripción de roles desempeñados por los integrantes", 1)
T(s, ["Integrante", "Rol principal", "Actividades realizadas"],
  [["[[Integrante 1]]", "Coordinación y enlace con la empresa", "Contacto con Cervecería Nómada, obtención de los reportes de Soft Restaurant, organización de reuniones y seguimiento del cronograma. [[ajustar]]"],
   ["[[Integrante 2]]", "Programación y análisis", "Desarrollo del script en Python (limpieza, transformación, reducción e integración), detección de atípicos y generación de gráficas. [[ajustar]]"],
   ["[[Integrante 3]]", "Documentación", "Redacción del marco teórico, referencias APA, formato de reportes y revisión de redacción. [[ajustar]]"]],
  "Tabla 1. Roles del equipo", [3.5, 4, 8])
P(s, "Aunque cada integrante tuvo un rol principal, las decisiones técnicas importantes —como conservar los días atípicos en lugar de eliminarlos, separar los días "
     "cerrados y la forma de integrar dos reportes con granularidad distinta— se discutieron y tomaron en conjunto. [[ajustar]]")
H(s, "3. Proceso de planeación del proyecto", 1)
P(s, "[[Describir cómo se formó el equipo: por afinidad, por trabajos previos juntos, etc.]]. La elección del caso de estudio se facilitó porque [[integrante]] tiene "
     "relación con Cervecería Nómada y la empresa ya contaba con información digitalizada en Soft Restaurant 12, lo que garantizaba datos reales y suficientes.")
P(s, "En la Actividad 1 se definió el propósito, los objetivos, los atributos a utilizar, un mapa conceptual, las estadísticas descriptivas iniciales y un cronograma "
     "de siete semanas. Las reuniones se realizaron [[presenciales en el Tecnológico / por videollamada en Discord, Meet, WhatsApp]] [[frecuencia, p. ej. dos veces por "
     "semana]], y el trabajo se compartió mediante [[Google Drive / OneDrive / GitHub]].")
T(s, ["Semana", "Actividad planeada"],
  [["1", "Definición del proyecto y selección de la empresa (Actividad 1)"],
   ["2", "Obtención de datos y descripción de la base de datos (Actividad 2)"],
   ["3", "Diagnóstico de calidad: nulos y valores atípicos (Práctica 3)"],
   ["4", "Limpieza de datos en Python"], ["5", "Transformación e ingeniería de características"],
   ["6", "Reducción e integración de datos"], ["7", "Redacción de reportes finales y presentación"]],
  "Tabla 2. Cronograma de trabajo [[verificar contra el cronograma entregado]]", [2.5, 13])
H(s, "4. Participación y cooperación en el equipo", 1)
P(s, "[[Narrar con honestidad cómo fue trabajar juntos: si fue sencillo o complicado, si hubo que «corretear» a alguien, qué diferencias de opinión surgieron y cómo se "
     "resolvieron.]] Una de las discusiones técnicas más relevantes fue qué hacer con los días de venta excepcionalmente alta: una postura proponía eliminarlos como "
     "atípicos y otra conservarlos por tratarse de ventas reales; se resolvió revisando el número de personas y cuentas de esos días y acordando conservarlos con una "
     "bandera. [[ajustar o sustituir por la experiencia real]]")
H(s, "5. Proceso de colaboración de los enlaces de la institución", 1)
P(s, "**Organización cliente:** el enlace con Cervecería Nómada fue [[nombre y puesto]]. Se solicitaron los reportes de ventas por día y de productos más vendidos, "
     "que se exportaron desde Soft Restaurant 12 y Soft Restaurant Analytics. [[Describir si fue fácil o difícil obtenerlos, tiempos de respuesta y qué explicaciones "
     "dieron sobre conceptos como cortesías, descuentos y los domingos cerrados.]]")
P(s, "**Institución:** la Mtra. María Teresa Chew Lee dio seguimiento a los avances y solicitó ampliar la descripción de la base de datos incorporando el reporte "
     "de ventas por día (ventasxdia.xls), ya que inicialmente sólo se había trabajado con el catálogo de productos. Esta retroalimentación fue muy productiva: la serie "
     "diaria resultó ser la base principal del proyecto y permitió aplicar técnicas de limpieza, transformación temporal e integración que no hubieran sido posibles "
     "sólo con el catálogo. [[Agregar otras asesorías, préstamo de equipo o software si aplica]]")
P(s, "**Herramientas:** se utilizó software libre (Python, pandas, NumPy, Matplotlib [[y Jupyter / Google Colab / VS Code]]), por lo que no fue necesario solicitar licencias.")
H(s, "6. Desahogo del plan de trabajo", 1)
P(s, "El plan se cumplió en lo general, aunque con ajustes. El principal cambio ocurrió en la etapa de descripción de la base de datos, cuando se incorporó el archivo "
     "ventasxdia.xls a petición de la docente; esto obligó a rehacer parte del diagnóstico y a replantear la integración, que pasó de un solo archivo a dos fuentes "
     "con granularidad distinta. Para no retrasar el cronograma, [[describir cómo se reorganizaron: dividir tareas, reuniones extra, adelantar código]]. "
     "Otro ajuste fue [[p. ej. dedicar más tiempo a limpiar los metadatos del reporte de productos o a entender las reglas contables de Soft Restaurant]]. "
     "Las prácticas de clase sobre valores atípicos (IQR, Z-score, percentiles y MAD) se reutilizaron directamente en el proyecto, lo que ahorró tiempo en las etapas finales.")
H(s, "7. Conclusiones del proceso sociotécnico del equipo", 1)
for i in range(1, 4):
    P(s, f"**[[Integrante {i}]]:** [[Cómo se sintió al realizar el proyecto con este equipo y si se cumplieron o no sus expectativas del inicio del semestre.]]")
P(s, "**Conclusión del equipo:** trabajar con datos reales de una empresa local nos mostró que la preparación de datos ocupa la mayor parte del esfuerzo de un "
     "proyecto de análisis y que requiere tanto conocimiento técnico como comprensión del negocio. La comunicación con la empresa y con la docente, así como la "
     "disposición para ajustar el alcance, fueron claves para terminar a tiempo. [[Indicar si se cumplieron las expectativas como equipo y qué se haría diferente.]]")
s.save(os.path.join(BASE, "Reporte_Sociotecnico_Cerveceria_Nomada.docx"))
print("OK")
