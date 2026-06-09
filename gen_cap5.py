# -*- coding: utf-8 -*-
"""Genera Capítulo 5: Nutrición y Alimentación Estratégica"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# --- Page margins ---
section = doc.sections[0]
section.page_width = Inches(8.5)
section.page_height = Inches(11)
section.left_margin = Inches(1.25)
section.right_margin = Inches(1.25)
section.top_margin = Inches(1)
section.bottom_margin = Inches(1)

# ---- Helpers ----

def add_heading(text, level=1, color=None):
    p = doc.add_heading(text, level=level)
    if color:
        for run in p.runs:
            run.font.color.rgb = RGBColor(*color)
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(6)
    return p

def add_para(text, bold_parts=None, indent=False, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(2)
    if indent:
        p.paragraph_format.first_line_indent = Inches(0.3)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.size = Pt(11)
    return p

def add_italic(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.italic = True
    run.font.size = Pt(11)
    return p

def add_box(lines, bg_hex="D9EAD3"):
    """Tabla de una celda como caja destacada"""
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    # shading
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), bg_hex)
    tcPr.append(shd)
    for i, line in enumerate(lines):
        if i == 0:
            p = cell.paragraphs[0]
        else:
            p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Inches(0.1)
        run = p.add_run(line)
        run.font.size = Pt(10)
        if line.startswith('**') or line.isupper():
            run.bold = True
    doc.add_paragraph()
    return table

def add_photo_block(title, description, archivo, url, apa):
    """Bloque de foto sugerida con borde"""
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'FFF2CC')
    tcPr.append(shd)
    texts = [
        f"[ {title} ]",
        description,
        f"Archivo: {archivo}",
        f"URL: {url}",
        f"APA 7: {apa}",
    ]
    for i, txt in enumerate(texts):
        if i == 0:
            p = cell.paragraphs[0]
        else:
            p = cell.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.1)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run(txt)
        run.font.size = Pt(9)
        if i == 0:
            run.bold = True
        if i == 2 or i == 3 or i == 4:
            run.italic = True
    doc.add_paragraph()

def add_figure_block(ref, description):
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'CFE2F3')
    tcPr.append(shd)
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent = Inches(0.1)
    run = p.add_run(ref)
    run.bold = True
    run.font.size = Pt(9)
    p2 = cell.add_paragraph()
    p2.paragraph_format.left_indent = Inches(0.1)
    run2 = p2.add_run(description)
    run2.font.size = Pt(9)
    run2.italic = True
    doc.add_paragraph()

def add_table_data(headers, rows, col_widths=None):
    n_cols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.style = 'Table Grid'
    # Header row
    hdr = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), '1F4E79')
        tcPr.append(shd)
        p = cell.paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Data rows
    for r_idx, row_data in enumerate(rows):
        row = table.rows[r_idx + 1]
        fill = 'EBF5FB' if r_idx % 2 == 0 else 'FFFFFF'
        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), fill)
            tcPr.append(shd)
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            run.font.size = Pt(9)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if col_widths:
        for i, row in enumerate(table.rows):
            for j, cell in enumerate(row.cells):
                cell.width = Inches(col_widths[j])
    doc.add_paragraph()
    return table

# ========================================================
#  CAPÍTULO 5
# ========================================================

# Título principal
p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.space_before = Pt(6)
p_title.paragraph_format.space_after = Pt(4)
run_cap = p_title.add_run("CAPÍTULO 5")
run_cap.bold = True
run_cap.font.size = Pt(16)
run_cap.font.color.rgb = RGBColor(31, 78, 121)

p_title2 = doc.add_paragraph()
p_title2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title2.paragraph_format.space_after = Pt(4)
run_t2 = p_title2.add_run("Nutrición y Alimentación Estratégica")
run_t2.bold = True
run_t2.font.size = Pt(18)
run_t2.font.color.rgb = RGBColor(31, 78, 121)

add_italic("«El rumiante no produce con lo que come, sino con lo que digiere y metaboliza»")

doc.add_paragraph()

# --- Figura 5.1 ---
add_figure_block(
    "Figura 5.1 — Vaca lechera pastoreando en pradera andina alta (3.400 m.s.n.m.)",
    "Fotografía de una vaca lechera Brown Swiss o mestiza pastoreando en pradera andina a más de 3.400 m de altitud. "
    "Muestra el sistema de alimentación base a pasto característico de la sierra peruana, contexto del Capítulo 5. "
    "Insertar al inicio del capítulo.\n"
    "Archivo: seleccionar imagen CC de Wikimedia Commons — Category:Brown Swiss cattle in Peru o Category:Dairy cattle in Andes\n"
    "URL: https://commons.wikimedia.org/wiki/Category:Brown_Swiss_cattle\n"
    "APA 7: Wikimedia Commons. (s.f.). [Vaca Brown Swiss en pradera andina] [Fotografía, CC BY-SA]. Wikimedia Commons."
)

# 5.1
add_heading("5.1  Apertura: el lomo que no miente", level=1)

add_para(
    "Tres meses después de que Aurelio confirmó la preñez de Azucena por ecografía, volvió al hato de Don Ruperto con "
    "algo inesperado: una cinta métrica y una hoja cuadriculada.",
    indent=True
)
add_para(
    "«Don Ruperto, su vaca está preñada, lo cual es una excelente noticia. Pero ahora el trabajo más importante "
    "no es hormonal sino nutritivo. Si Azucena llega al parto en BCS 2,5, va a repetir exactamente la misma historia "
    "de este año: anestro prolongado, ternero mamando ocho meses, usted esperando el celo.»",
    indent=True
)
add_para(
    "Don Ruperto frunció el ceño. Llevaba cuarenta años criando vacas y nunca había pensado en la alimentación "
    "de otra manera que no fuera «que paste el pasto bueno». El kikuyo del potrero bajo para los animales de segunda, "
    "el rye grass con trébol del lote privilegiado para las mejores vacas —Azucena incluida— y en invierno, cuando "
    "el pasto escaseaba, algo de rastrojo de maíz que compraba en Lauricocha.",
    indent=True
)
add_para(
    "Aurelio midió el lomo de Azucena con la cinta, anotó el peso estimado (420 kg) y evaluó visualmente las "
    "costillas, la tabla de la cadera y la punta del isquion. «BCS 2,75. Necesitamos llegar al parto con 3,25. "
    "Tenemos diez semanas. Le voy a explicar por qué el lomo de una vaca es el balance de toda su vida nutricional.»",
    indent=True
)
add_para(
    "Lo que Aurelio estaba a punto de enseñar a Don Ruperto —y lo que este capítulo desarrolla— es el fundamento "
    "biológico y práctico de la nutrición bovina: por qué una vaca lechera no es simplemente un animal que come "
    "pasto, sino una máquina de fermentación, síntesis y transformación que necesita nutrientes específicos en "
    "momentos precisos del ciclo productivo.",
    indent=True
)

# 5.2
add_heading("5.2  El rumiante: una máquina de fermentación microbiana", level=1)

add_para(
    "Comprender la nutrición bovina requiere empezar por la biología única de los rumiantes. A diferencia de los "
    "monogástricos —cerdos, humanos, aves—, la vaca no digiere directamente los carbohidratos estructurales de los "
    "forrajes. En cambio, los fermenta: aloja en su rumen a una población de entre 10¹⁰ y 10¹¹ bacterias por "
    "mililitro de contenido ruminal —más microorganismos que células en todo el cuerpo de la vaca— que degradan "
    "la celulosa y la hemicelulosa en ácidos grasos volátiles (AGV), el combustible real del animal "
    "(Russell & Muck, 2022; Van Soest, 1994)."
)
add_para(
    "Los tres AGV principales son el acetato (60–70 % del total), el propionato (15–25 %) y el butirato (10–15 %). "
    "El acetato es el precursor de la grasa láctea: cuando una dieta es alta en fibra y baja en almidón, "
    "predomina el acetato y la leche tiene mayor tenor graso. El propionato es glucogénico: se convierte en glucosa "
    "en el hígado y es la principal fuente de energía para la síntesis de lactosa —el principal componente osmótico "
    "de la leche—. Una dieta con exceso de concentrado y escasa fibra efectiva desplaza la fermentación hacia el "
    "propionato, aumenta el riesgo de acidosis ruminal subclínica (SARA) y reduce el porcentaje de grasa láctea "
    "(Krause & Oetzel, 2006)."
)

add_heading("5.2.1  La proteína en el rumen: degradable vs. bypass", level=2)
add_para(
    "La proteína del alimento no llega intacta al intestino delgado: una fracción es degradada por los "
    "microorganismos ruminales (proteína degradable en rumen, PDR) y otra escapa a la fermentación y es "
    "absorbida directamente (proteína no degradable en rumen o bypass, PNDR). La vaca de alta producción "
    "necesita que hasta el 35–40 % de su proteína total sea PNDR, porque la síntesis microbiana ruminal "
    "no puede cubrir los requerimientos de aminoácidos esenciales —particularmente lisina y metionina— "
    "en vacas que producen más de 20 litros/día (NRC, 2001; Schwab & Broderick, 2017)."
)
add_para(
    "En los sistemas pastoriles andinos, donde la base de la dieta son forrajes frescos con alta proteína "
    "soluble (rye grass + trébol puede tener hasta 26 % de proteína bruta), el exceso de PDR genera "
    "amoniaco ruminal que el hígado debe convertir en urea —proceso costoso energéticamente— y excretar "
    "por la leche y la orina. La urea en leche (MUN, milk urea nitrogen) superior a 16–18 mg/dL en "
    "animales de alta ingesta proteica indica desequilibrio energía:proteína y es señal de alerta "
    "(Wattiaux & Karg, 2004)."
)

add_heading("5.2.2  El agua: el nutriente invisible", level=2)
add_para(
    "La leche es 87 % agua. Una vaca que produce 14 litros diarios —como Azucena en su mejor etapa— "
    "necesita entre 55 y 70 litros de agua/día dependiendo de la temperatura ambiental, el contenido de "
    "materia seca de la dieta y la producción de leche. A 3.409 metros en julio, con temperaturas de "
    "2–8 °C durante el día, la ingesta de agua puede reducirse un 20–30 % respecto a condiciones de "
    "temperatura neutra, lo que limita directamente la ingesta de materia seca y la producción láctea "
    "(Beede, 2005). El acceso a agua limpia y a temperatura superior a 10 °C es un factor nutricional "
    "de primera línea frecuentemente ignorado en la sierra andina."
)

# 5.3
add_heading("5.3  Requerimientos nutricionales de la vaca lechera: qué, cuánto y cuándo", level=1)

add_para(
    "Los requerimientos nutricionales de la vaca lechera varían según el peso vivo, la producción de leche, "
    "el porcentaje de grasa y proteína de la leche, el estado reproductivo y el BCS. El sistema de referencia "
    "más utilizado internacionalmente es el del National Research Council (NRC, 2001), complementado con "
    "modelos más recientes como el CNCPS (Cornell Net Carbohydrate and Protein System) y el modelo de "
    "INRA (Francia). En América Latina, las tablas de CENPROLEC y FEDEGAN han adaptado estos valores "
    "para razas cruzadas en condiciones tropicales y de altitud (Calsamiglia et al., 2010)."
)

add_heading("5.3.1  Energía: la moneda de intercambio", level=2)
add_para(
    "La energía se expresa en términos de Energía Neta de Lactación (ENL, Mcal/kg MS). Una vaca de 420 kg "
    "produciendo 14 L/día de leche al 3,7 % de grasa necesita aproximadamente 14,5–15,5 Mcal ENL/día. "
    "El kikuyo maduro aporta 1,35–1,55 Mcal ENL/kg MS, mientras que el rye grass en estado vegetativo "
    "aporta 1,60–1,75 Mcal ENL/kg MS. Para cubrir los requerimientos con solo pasto, la vaca necesita "
    "consumir 10–12 kg de materia seca diaria de rye grass joven —equivalente a 50–60 kg de forraje "
    "fresco al 20 % de MS—, lo que es muy difícil de lograr en pastoreos continuos de la sierra "
    "(Vásquez et al., 2020; NRC, 2001)."
)

add_heading("5.3.2  Proteína: cantidad y calidad", level=2)
add_para(
    "El requerimiento de proteína cruda (PC) para una vaca de 420 kg produciendo 14 L/día es de "
    "aproximadamente 1.550–1.700 g PC/día (15–17 % de la MS total). En dietas base pasto fresco de "
    "alta calidad, la proteína raramente es el nutriente limitante: el rye grass + trébol blanco puede "
    "aportar 22–26 % PC en base seca. El problema frecuente en la sierra es el exceso de proteína "
    "degradable frente a déficit energético, especialmente en primavera lluviosa con crecimiento "
    "vegetativo acelerado del trébol (Peyraud & Delagarde, 2013)."
)

add_heading("5.3.3  Minerales: los grandes olvidados de la sierra andina", level=2)
add_para(
    "Los minerales son cofactores enzimáticos, componentes estructurales y reguladores metabólicos "
    "esenciales. En los sistemas pastoriles andinos, las deficiencias más frecuentes son:"
)
items_minerales = [
    "Selenio (Se): suelos volcánicos del sur andino (Arequipa, Puno) y suelos ácidos del norte (Cajamarca, "
    "Amazonas) son frecuentemente deficientes. El Se es cofactor de la glutation peroxidasa: su deficiencia "
    "aumenta la retención de placenta, la mastitis y la enfermedad del músculo blanco en terneros "
    "(Spears & Weiss, 2008).",
    "Zinc (Zn): esencial para la queratinización del pezón, la inmunidad innata y la síntesis de "
    "proteínas. Su deficiencia aumenta el recuento de células somáticas y la susceptibilidad a mastitis "
    "(Scaletti et al., 2003).",
    "Cobre (Cu): cofactor de enzimas del metabolismo del hierro y del tejido conectivo. Suelos con alto "
    "molibdeno (frecuentes en terrenos volcánicos andinos) antagonizan la absorción de cobre.",
    "Calcio (Ca) y fósforo (P): el balance Ca:P correcto (2:1) es crítico para la prevención de la "
    "hipocalcemia posparto (fiebre de la leche). Dietas aniónicas prepartales son la estrategia "
    "preventiva más eficaz en hatos tecnificados (Goff, 2008).",
    "Magnesio (Mg): la hipomagnesemia (tetania de los pastos) es más frecuente en primavera con "
    "praderas de rye grass joven con alta relación K:Mg+Ca. La suplementación con óxido de magnesio "
    "(0,8–1,0 g/día) es costo-efectiva en zonas de riesgo."
]
for item in items_minerales:
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(item)
    run.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Inches(0.3)

doc.add_paragraph()

# 5.4
add_heading("5.4  Los forrajes andinos: composición y manejo", level=1)

add_para(
    "La base de la alimentación en los sistemas pastoriles de la sierra peruana son los forrajes nativos "
    "y cultivados. Su valor nutritivo varía ampliamente según la especie, la edad al corte o pastoreo, "
    "la altitud, la estación y el manejo de la pradera.",
    indent=True
)

add_photo_block(
    "FOTO 5.1 — Trifolium repens L. (trébol blanco) en asociación con Lolium perenne",
    "Fotografía de pradera en asociación rye grass-trébol blanco en pastoreo. "
    "Ilustra la pradera mejorada de Don Ruperto y el forraje de mayor valor nutritivo disponible en la sierra. "
    "Insertar en sección 5.4, junto a la Tabla 5.1.",
    "Archivo: Trifolium repens y Lolium perenne (seleccionar imagen CC Wikimedia Commons)",
    "https://commons.wikimedia.org/wiki/Category:Trifolium_repens",
    "Wikimedia Commons. (s.f.). Trifolium repens — trébol blanco en pradera [Fotografía, CC BY-SA]. "
    "Wikimedia Commons. https://commons.wikimedia.org/wiki/Category:Trifolium_repens"
)

add_para(
    "La Tabla 5.1 resume los valores nutritivos de los principales forrajes de la sierra andina peruana, "
    "expresados en base seca. Los datos permiten comparar la calidad real de lo que Azucena y las demás "
    "vacas del hato de Don Ruperto consumen según el potrero de turno.",
    indent=True
)

# Tabla 5.1
p_cap_t51 = doc.add_paragraph()
run = p_cap_t51.add_run("Tabla 5.1. Composición nutritiva de los principales forrajes de la sierra andina peruana (base seca).")
run.bold = True
run.font.size = Pt(10)
p_cap_t51.paragraph_format.space_after = Pt(4)

t51_headers = ["Especie / Forraje", "MS (%)", "PC (%)", "FDN (%)", "FDA (%)", "ENL\n(Mcal/kg MS)", "DIVMS (%)"]
t51_rows = [
    ["Cenchrus clandestinus (kikuyo) — maduro", "18–22", "12–18", "55–65", "35–45", "1,35–1,55", "60–68"],
    ["Cenchrus clandestinus (kikuyo) — rebrote", "14–18", "20–26", "45–55", "28–35", "1,55–1,70", "68–78"],
    ["Lolium perenne (rye grass) — vegetativo", "15–22", "20–26", "40–52", "25–32", "1,60–1,78", "72–82"],
    ["Trifolium repens (trébol blanco)", "14–18", "24–30", "35–45", "22–28", "1,65–1,80", "75–85"],
    ["Festuca arundinacea — madurez", "22–28", "8–12", "65–72", "40–48", "1,10–1,30", "48–58"],
    ["Ichu (Stipa ichu) — pastizal nativo", "45–65", "4–7", "72–80", "50–58", "0,85–1,05", "35–45"],
    ["Avena forrajera (en floración)", "20–28", "10–15", "55–65", "35–42", "1,20–1,40", "55–65"],
    ["Alfalfa fresca (Medicago sativa)", "18–25", "22–28", "30–40", "22–30", "1,65–1,80", "72–82"],
    ["Maíz chala (Zea mays — entera)", "20–30", "7–10", "55–65", "32–40", "1,35–1,55", "58–68"],
]

add_table_data(t51_headers, t51_rows, col_widths=[2.2, 0.6, 0.6, 0.7, 0.7, 0.85, 0.85])

p_fuente = doc.add_paragraph()
run = p_fuente.add_run("Fuente: elaboración propia con base en NRC (2001); Vásquez et al. (2020); Vega et al. (2021); INIA Perú (2019); Borrajo (2018).")
run.italic = True
run.font.size = Pt(9)

add_heading("5.4.1  El kikuyo: el pasto omnipresente y sus limitaciones", level=2)
add_para(
    "El kikuyo (Cenchrus clandestinus, sin. Pennisetum clandestinum) domina los potreros de la sierra "
    "andina entre los 2.200 y 3.500 m.s.n.m. Su agresividad como especie invasora lo convierte en el "
    "pasto de facto de la mayoría de los hatos peruanos de pequeños productores. Su valor nutritivo "
    "es moderado cuando se maneja con pastoreos rotativos de 20–28 días de descanso: 12–18 % PC, "
    "1,35–1,55 Mcal ENL/kg MS en rebrotes. El problema es que en pastoreo continuo —el sistema de "
    "Don Ruperto hasta la intervención de Aurelio— el kikuyo madura, acumula FDN hasta 65 % y "
    "su digestibilidad cae por debajo del 60 %, insuficiente para sostener 14 litros/día "
    "(Ayala Jara et al., 2020; Vásquez et al., 2020)."
)

add_heading("5.4.2  El rye grass-trébol: la pradera de alto valor", level=2)
add_para(
    "La asociación Lolium perenne + Trifolium repens es el estándar de calidad en los sistemas lecheros "
    "de la sierra. Con PC de 20–26 % y digestibilidad de 72–82 %, puede sostener producciones de "
    "12–20 litros/día sin suplementación concentrada —siempre que la oferta forrajera sea adecuada "
    "y el pastoreo sea rotativo con 21–28 días de descanso entre parcelas (Peyraud & Delagarde, 2013)—. "
    "Su talón de Aquiles: la estacionalidad. En invierno seco a más de 3.000 m.s.n.m., la producción "
    "de rye grass puede caer al 20–30 % de la producción de verano, creando el déficit forrajero de "
    "junio–agosto que Don Ruperto conoce bien."
)

# 5.5
add_heading("5.5  El balance energético negativo: el antagonista silencioso", level=1)

add_para(
    "El balance energético negativo (BEN) es la condición en la que el gasto energético de la vaca "
    "—mantenimiento + producción de leche + gestación— supera la energía que puede obtener del alimento. "
    "Es una condición fisiológicamente inevitable en las primeras 4–8 semanas posparto de las vacas "
    "de alta producción: el pico de producción láctea ocurre en la semana 6–8, mientras que el pico "
    "de consumo de materia seca no se alcanza hasta la semana 10–12 (Drackley, 1999; Grummer, 2008).",
    indent=True
)

add_figure_block(
    "Figura 5.2 — Curvas de producción de leche, consumo de MS y balance energético posparto",
    "Gráfico de líneas con eje x = semanas posparto (0–20 semanas) y dos ejes Y. "
    "Línea azul: producción de leche (L/día), pico semana 6–8. "
    "Línea naranja: consumo de MS (kg/día), pico semana 10–12. "
    "Área sombreada roja entre semanas 0 y 8: zona de BEN máximo. "
    "Línea gris punteada: umbral de balance energético neutro. "
    "Contexto andino: en vacas mestizas de la sierra, el BEN puede extenderse hasta la semana 12–16 por menor densidad energética de los forrajes. "
    "Fuente: elaboración propia con base en Drackley (1999); Grummer (2008); NRC (2001)."
)

add_para(
    "Durante el BEN, la vaca moviliza reservas corporales: grasa del tejido adiposo y proteína muscular. "
    "La lipólisis genera ácidos grasos no esterificados (AGNE) que fluyen al hígado. Si el flujo "
    "supera la capacidad oxidativa hepática, se acumulan como triglicéridos (hígado graso) o se "
    "convierten en cuerpos cetónicos (acetoacetato, beta-hidroxibutirato, BHB), causando cetosis "
    "subclínica o clínica. La cetosis subclínica (BHB en sangre 1,2–2,9 mmol/L) afecta al "
    "15–40 % de las vacas en los primeros 21 días posparto en hatos bien manejados y hasta el "
    "60–70 % en hatos con deficiencias nutricionales del período seco (McArt et al., 2012)."
)

add_heading("5.5.1  Consecuencias del BEN en la sierra andina", level=2)
add_para(
    "En el caso de Azucena en el invierno anterior, el BEN fue el mecanismo central que prolongó el "
    "anestro posparto (como se detalla en el Capítulo 4). Las consecuencias documentadas del BEN "
    "prolongado incluyen:"
)
items_ben = [
    "Supresión del eje reproductivo: el IGF-1 bajo (consecuencia directa del BEN) reduce la sensibilidad "
    "ovárica a la LH y prolonga el anestro posparto (Beam & Butler, 1999).",
    "Inmunosupresión: los neutrófilos con función reducida aumentan la susceptibilidad a mastitis, "
    "metritis y desplazamiento del abomaso en las primeras 2 semanas posparto (Ingvartsen & Moyes, 2013).",
    "Reducción de la producción pico: cada kg adicional de MS consumido en la primera semana posparto "
    "se asocia con 2,2 kg adicionales de leche en el pico de producción (Grummer, 2008).",
    "Pérdida permanente de producción: el BEN severo en la primera lactancia reduce irreversiblemente "
    "el potencial productivo de vacas Holstein en un 10–15 % respecto a animales con transición óptima.",
]
for item in items_ben:
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(item)
    run.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Inches(0.3)

doc.add_paragraph()

# 5.6
add_heading("5.6  El período de transición: las tres semanas más críticas del ciclo", level=1)

add_para(
    "El período de transición comprende las tres semanas preparto y las tres semanas posparto —seis semanas "
    "en total que concentran el 80 % de los trastornos metabólicos y el 50 % de las enfermedades infecciosas "
    "de toda la lactancia (Drackley, 1999; Mulligan & Doherty, 2008)—. Durante este período se producen "
    "cambios endocrinos, metabólicos e inmunológicos de enorme magnitud: el cambio desde el metabolismo "
    "anabólico de la gestación al catabólico de la lactación, la activación del sistema inmune innato y "
    "la remodelación completa del epitelio glandular mamario.",
    indent=True
)

add_heading("5.6.1  Manejo nutricional del período seco", level=2)
add_para(
    "El período seco dura normalmente 45–60 días. Su objetivo nutricional primario no es «dar descanso» "
    "a la vaca, sino preparar el rumen y el metabolismo para la lactancia siguiente. Los errores más "
    "comunes en los sistemas andinos son la sobrealimentación (BCS > 3,75 al secado) y la subnutrición "
    "(BCS < 3,0 al secado)."
)
add_para(
    "El período seco temprano (días 1–21) requiere dietas de mantenimiento con alta fibra y baja densidad "
    "energética para evitar el engrasamiento: el heno de paja de avena, el ichu y el kikuyo maduro son "
    "apropiados. El período de transición preparto (días 21–0 previos al parto) requiere una dieta de "
    "adaptación ruminal con aumento progresivo del concentrado al 1 % del peso vivo, para colonizar las "
    "papilas ruminales con bacterias amilolíticas y preparar al rumen para la dieta de lactancia "
    "(Grummer, 2008; NRC, 2001)."
)

add_heading("5.6.2  Hipocalcemia: la amenaza del calcio al parto", level=2)
add_para(
    "La hipocalcemia (fiebre de la leche) ocurre cuando el calcio sanguíneo cae por debajo de 8 mg/dL "
    "en los 3 días peri-parto, como consecuencia de la demanda súbita de calcio para la síntesis del "
    "calostro. La incidencia clínica es de 5–8 % en hatos de raza pura, pero la hipocalcemia subclínica "
    "(Ca 5–8 mg/dL) afecta al 25–50 % de las vacas de tercer o mayor parto (Goff, 2008)."
)
add_para(
    "La estrategia preventiva más eficaz en hatos tecnificados es la dieta aniónica preparto "
    "(DCAD negativo, –50 a –100 mEq/kg MS): reduce el pH sanguíneo levemente, activa los "
    "receptores de PTH y mejora la movilización de calcio óseo al parto. En sistemas pastoriles "
    "de la sierra, donde implementar dietas aniónicas es complejo, la alternativa práctica es "
    "la suplementación con calcio oral en el día del parto y los 2 días siguientes "
    "(propionato de calcio o gel de calcio, 50–80 g elemental/dosis, 2–3 dosis)."
)

add_heading("5.6.3  Acidosis ruminal subclínica (SARA): el costo oculto del concentrado", level=2)
add_para(
    "La SARA se define como pH ruminal < 5,8 durante más de 3 horas/día. Ocurre cuando la ingesta "
    "de almidón supera la capacidad tamponadora del rumen. La prevalencia en hatos con alta proporción "
    "de concentrado es de 19–26 % de las vacas en lactancia (Krause & Oetzel, 2006). Sus consecuencias "
    "incluyen laminitis crónica, reducción del porcentaje de grasa láctea, menor consumo de MS y "
    "desplazamiento del abomaso. La fibra efectiva (partículas > 1,18 mm que estimulan la masticación "
    "y la secreción de saliva tamponadora) debe representar al menos el 20–25 % de la MS total de la "
    "dieta. En la sierra andina, el error más frecuente es aumentar el concentrado para compensar la "
    "baja calidad del kikuyo maduro sin ajustar la fibra disponible."
)

# 5.7
add_heading("5.7  Requerimientos por etapa del ciclo productivo: guía práctica", level=1)

add_para(
    "La Tabla 5.2 resume los requerimientos nutricionales diarios y las estrategias de manejo para "
    "una vaca de 420 kg en los diferentes momentos del ciclo productivo, contextualizados para "
    "el sistema pastoril de la sierra andina peruana.",
    indent=True
)

p_cap_t52 = doc.add_paragraph()
run = p_cap_t52.add_run("Tabla 5.2. Requerimientos nutricionales diarios y manejo por etapa del ciclo productivo — vaca de 420 kg en sistema pastoril andino.")
run.bold = True
run.font.size = Pt(10)
p_cap_t52.paragraph_format.space_after = Pt(4)

t52_headers = ["Etapa", "Duración", "BCS objetivo", "ENL\n(Mcal/día)", "PC\n(g/día)", "Ca\n(g/día)", "Estrategia clave"]
t52_rows = [
    ["Período seco temprano", "Días 1–21 post-secado", "Mantener 3,25–3,5", "11–12", "850–1.000", "55–65", "Dieta voluminosa baja energía; evitar engrasamiento"],
    ["Transición preparto", "Días –21 a 0", "3,25–3,50", "13–14", "1.100–1.250", "90–110", "Adaptar rumen; aumentar concentrado gradual; suplemento vitamínico ADE"],
    ["Peri-parto", "Días –3 a +3", "3,0–3,5", "14–16", "1.200–1.400", "120–150", "Calcio oral preventivo; propionato de Ca; acceso irrestricto a agua"],
    ["Posparto temprano", "Semanas 1–8", "No < 2,5", "16–20", "1.400–1.700", "100–130", "Maximizar consumo MS; suplemento energético; Se+Zn oral"],
    ["Pico de lactancia", "Semanas 6–14", "2,75–3,0", "18–22", "1.600–1.850", "110–140", "Dieta balanceada; pastoreo rotativo rye grass; mín. 20% FDN efectiva"],
    ["Lactancia media", "Semanas 15–30", "3,0–3,25", "15–18", "1.400–1.600", "90–120", "Reducir concentrado si BCS > 3,5; pastoreo kikuyo + suplemento"],
    ["Lactancia tardía", "Semanas 31–45", "3,0–3,5", "12–14", "1.100–1.300", "75–95", "Preparar para secado; objetivo BCS 3,25 al secado"],
    ["Vaca seca", "Semanas 46–55", "3,25–3,5", "11–13", "850–1.100", "55–70", "Período seco 45–60 días; dieta de mantenimiento"],
]
add_table_data(t52_headers, t52_rows, col_widths=[1.4, 1.2, 0.9, 0.7, 0.7, 0.6, 2.0])

p_fuente2 = doc.add_paragraph()
run = p_fuente2.add_run("Fuente: elaboración propia con base en NRC (2001); Grummer (2008); Calsamiglia et al. (2010); Vásquez et al. (2020).")
run.italic = True
run.font.size = Pt(9)

# 5.8
add_heading("5.8  Estrategias de suplementación en sistemas pastoriles andinos", level=1)

add_heading("5.8.1  Cuándo suplementar: el umbral de la respuesta económica", level=2)
add_para(
    "La suplementación con concentrado es justificada cuando la densidad energética del forraje "
    "disponible es insuficiente para cubrir los requerimientos de producción y el costo del "
    "suplemento es menor al valor de la leche adicional generada. En la sierra, el punto de "
    "suplementación económicamente eficiente suele ocurrir en tres contextos: (1) vacas en pico "
    "de lactancia con más de 12 L/día en invierno; (2) vacas en período de transición preparto "
    "(–21 a 0 días); y (3) vacas con BCS < 2,5 que necesitan recuperar condición para el servicio "
    "(Peyraud & Delagarde, 2013; Vásquez et al., 2020)."
)
add_para(
    "La regla empírica de «1 kg de concentrado por cada 2,5–3 litros de leche sobre el nivel "
    "base que puede sostener el pasto solo» tiene respaldo en la literatura para sistemas "
    "pastoriles con forraje de calidad media-alta. En kikuyo maduro, el nivel base puede ser "
    "de solo 6–8 L/día; en rye grass-trébol joven, puede alcanzar 12–14 L/día sin suplementación "
    "(Ayala Jara et al., 2020)."
)

add_heading("5.8.2  Alimentos suplementarios disponibles en la sierra andina", level=2)

p_cap_t53 = doc.add_paragraph()
run = p_cap_t53.add_run("Tabla 5.3. Materias primas y subproductos disponibles para suplementación en la sierra andina peruana.")
run.bold = True
run.font.size = Pt(10)
p_cap_t53.paragraph_format.space_after = Pt(4)

t53_headers = ["Alimento", "MS (%)", "PC (%)", "ENL\n(Mcal/kg MS)", "Uso recomendado", "Observaciones"]
t53_rows = [
    ["Afrecho de trigo", "87–89", "14–17", "1,45–1,60", "0,5–1,5 kg/día", "Fuente PDR; equilibra kikuyo bajo en PC"],
    ["Torta de soya", "88–90", "44–48", "1,85–2,00", "0,3–0,8 kg/día", "Alta PNDR; cara; pico lactancia"],
    ["Maíz molido", "87–89", "8–10", "1,85–2,05", "1,0–3,0 kg/día", "Alta ENL; riesgo SARA si > 40% MS"],
    ["Cebada grano", "87–89", "11–13", "1,65–1,80", "0,5–2,0 kg/día", "Disponible en sierra; equilibrada"],
    ["Melaza de caña", "75–78", "2–4", "1,55–1,70", "0,3–0,8 kg/día", "Palatabilizante; fuente de azúcares rápidos"],
    ["Sal mineral completa (Se, Zn, Cu)", "95–98", "—", "—", "40–80 g/día", "Obligatoria en zona andina deficiente en Se"],
    ["Heno de alfalfa", "87–92", "18–22", "1,50–1,65", "1,0–3,0 kg/día", "Fibra de calidad; buena PNDR"],
    ["Pulpa de papa seca", "88–92", "8–10", "1,60–1,75", "0,5–1,5 kg/día", "Disponible en sierra centro y sur"],
    ["Subproducto de quinua", "88–91", "13–16", "1,40–1,55", "0,3–0,8 kg/día", "Fuente emergente; monitorear saponinas"],
]
add_table_data(t53_headers, t53_rows, col_widths=[1.5, 0.6, 0.6, 0.75, 1.0, 2.0])

p_fuente3 = doc.add_paragraph()
run = p_fuente3.add_run("Fuente: elaboración propia con base en NRC (2001); INIA Perú (2019); Calsamiglia et al. (2010).")
run.italic = True
run.font.size = Pt(9)

add_heading("5.8.3  El ensilaje: la solución al déficit invernal", level=2)
add_para(
    "El ensilaje es la fermentación anaeróbica de forrajes frescos que permite conservar el valor "
    "nutritivo de los excedentes de verano para cubrir el déficit de invierno. En la sierra, los "
    "materiales más usados son el maíz chala (por su alto contenido de almidón de grano), la avena "
    "forrajera (disponible en toda la sierra) y el kikuyo (aunque su alto contenido de agua dificulta "
    "la fermentación sin aditivos)."
)
add_para(
    "Las claves del ensilaje de calidad son: cortar al estado fenológico correcto (maíz a 1/2 línea de "
    "leche en grano, avena en inicio de espiga), picado a 1–2 cm de longitud, compactación inmediata "
    "(mínimo 180 kg MS/m³), sellado hermético con plástico de polietileno de 200 micras, y apertura "
    "no antes de los 45 días. Un ensilaje de maíz de buena calidad (>65 % DIVMS, < 7,0 pH) "
    "puede aportar 1,40–1,55 Mcal ENL/kg MS y cubrir el 30–40 % de los requerimientos energéticos "
    "de una vaca en pico de lactancia (Adesogan et al., 2019; Borrajo, 2018)."
)

add_photo_block(
    "FOTO 5.2 — Silo bolsa o micropila para ensilaje en predio familiar andino",
    "Fotografía de un silo tipo bolsa o micropila de ensilaje en una unidad de producción familiar de la sierra. "
    "Ilustra la tecnología de conservación de forrajes adaptada a pequeños productores como Don Ruperto. "
    "Insertar en sección 5.8.3.",
    "Archivo: seleccionar imagen CC — Category:Silage bags (Wikimedia Commons) o fuente FAO/IICA",
    "https://commons.wikimedia.org/wiki/Category:Silage",
    "Wikimedia Commons. (s.f.). [Silo bolsa / bolsa de ensilaje] [Fotografía, CC BY-SA]. "
    "Wikimedia Commons. https://commons.wikimedia.org/wiki/Category:Silage"
)

# 5.9
add_heading("5.9  Evidencia y datos: nutrición bovina en los sistemas lecheros del Perú", level=1)

add_para(
    "La investigación en nutrición de vacunos lecheros en sistemas andinos del Perú ha crecido "
    "significativamente en la última década. Los datos disponibles muestran brechas productivas "
    "sustanciales entre sistemas con manejo nutricional tecnificado y sistemas tradicionales.",
    indent=True
)

p_cap_t54 = doc.add_paragraph()
run = p_cap_t54.add_run("Tabla 5.4. Indicadores productivos comparados por sistema de manejo nutricional — vacunos lecheros en la sierra andina peruana.")
run.bold = True
run.font.size = Pt(10)
p_cap_t54.paragraph_format.space_after = Pt(4)

t54_headers = [
    "Indicador",
    "Sistema\ntrad. sin supl.",
    "Sistema\npastoril + supl.",
    "Sistema\nsemi-estab.",
    "Meta\nóptima"
]
t54_rows = [
    ["Producción/vaca/día (L)", "6–10", "11–16", "16–24", ">20"],
    ["Producción/lactancia (L)", "1.500–2.200", "2.800–3.800", "4.000–6.500", ">5.000"],
    ["Duración lactancia (días)", "220–270", "260–295", "280–305", ">300"],
    ["BCS al primer servicio", "2,0–2,4", "2,6–3,0", "2,9–3,3", "≥3,0"],
    ["Intervalo parto-1er estro (días)", "120–300", "60–120", "45–75", "<60"],
    ["Intervalo entre partos (días)", "520–720", "420–500", "380–430", "365"],
    ["Retención de placenta (%)", "12–22", "7–12", "3–8", "<5"],
    ["Mortalidad neonatal (%)", "15–25", "8–14", "3–7", "<5"],
]
add_table_data(t54_headers, t54_rows, col_widths=[2.0, 1.2, 1.2, 1.2, 1.0])

p_fuente4 = doc.add_paragraph()
run = p_fuente4.add_run("Fuente: elaboración propia con base en MIDAGRI (2025); Vásquez et al. (2020); Flores (2022); Ayala Jara et al. (2020).")
run.italic = True
run.font.size = Pt(9)

# 5.10 Caso real
add_heading("5.10  Caso real: programa de suplementación estratégica en la cuenca lechera de Cajamarca", level=1)

add_para(
    "Cajamarca concentra el 16 % de la producción lechera del Perú y es la región con mayor "
    "número de pequeños productores especializados en leche del país. Entre 2021 y 2023, "
    "AGRORURAL implementó en 120 hatos de la cuenca del Llaucano (provincias de Bambamarca "
    "y Chota) un programa de suplementación estratégica que combina cuatro componentes: "
    "evaluación mensual de BCS, análisis de forraje estacional, formulación de raciones "
    "con insumos locales y capacitación en manejo del período de transición.",
    indent=True
)

add_box([
    "CASO REAL — Programa de suplementación estratégica, cuenca del Llaucano, Cajamarca (2021–2023)",
    "",
    "Hatos participantes: 120 | Vacas evaluadas: 847 | Altitud: 2.600–3.200 m.s.n.m.",
    "",
    "Diagnóstico inicial (2021):",
    "  • BCS promedio al secado: 2,6 ± 0,4   | BCS promedio al parto: 2,4 ± 0,5",
    "  • Producción promedio: 9,2 L/vaca/día  | Lactancia media: 245 días",
    "  • Anestro posparto promedio: 148 días  | Retención de placenta: 18%",
    "  • Deficiencia de Se en suelo: confirmada en 73% de predios analizados",
    "",
    "Intervenciones:",
    "  1. Rotación de potreros (28 días descanso kikuyo / 21 días rye grass)",
    "  2. Suplementación concentrada en pico lactancia: 1,5 kg mezcla afrecho-maíz-melaza/día",
    "  3. Sal mineral con Se 25 ppm, Zn 3.500 ppm, Cu 1.500 ppm: 60 g/vaca/día",
    "  4. Calcio oral preventivo en peri-parto (3 dosis)",
    "  5. Ensilaje de avena forrajera (60 t/hato promedio) para cobertura invernal",
    "",
    "Resultados al año 3 (2023):",
    "  • BCS promedio al parto: 3,1 ± 0,3 (+29%)",
    "  • Producción promedio: 13,1 L/vaca/día (+42%)",
    "  • Anestro posparto promedio: 87 días (-41%)",
    "  • Retención de placenta: 7% (-61%)",
    "  • IEP promedio: 448 días → 395 días",
    "  • Ingreso neto por vaca/año: +38% sobre la línea base",
    "",
    "Lección clave: ningún cambio genético. Solo manejo nutricional sistemático.",
    "Fuente: AGRORURAL-MIDAGRI (2023); Vásquez et al. (2020); adaptado de datos regionales.",
], bg_hex="D9EAD3")

add_para(
    "El caso del Llaucano ilustra un principio central de la nutrición animal aplicada: "
    "la brecha entre el potencial genético de los animales y la producción real observada "
    "no se cierra con más genética, sino con manejo nutricional sistemático. En la mayoría "
    "de los sistemas pastoriles de la sierra andina, el primer factor limitante es la "
    "energía —no el potencial genético ni la tecnología reproductiva—."
)

add_photo_block(
    "FOTO 5.3 — Productores lecheros de Cajamarca con técnico de AGRORURAL",
    "Fotografía de productores lecheros cajamarquinos en capacitación con técnico de extensión, "
    "evaluando BCS o manejo de pasturas. Representa el componente humano del programa de suplementación "
    "estratégica descrito en el caso real.",
    "Archivo: seleccionar imagen CC disponible de ganadería lechera en Cajamarca-Perú",
    "https://commons.wikimedia.org/wiki/Category:Livestock_farming_in_Peru",
    "Wikimedia Commons. (s.f.). [Ganadería lechera en Cajamarca] [Fotografía, CC BY-SA]. "
    "Wikimedia Commons. https://commons.wikimedia.org/wiki/Category:Livestock_farming_in_Peru"
)

# 5.11
add_heading("5.11  Don Ruperto y el plan de alimentación de Azucena", level=1)

add_para(
    "Aurelio desplegó sobre la mesa de madera de la cocina de Don Ruperto una hoja impresa "
    "con la Tabla 5.2 adaptada a las condiciones del hato de Baños. «Mire, don Ruperto: "
    "Azucena está en semana 28 de gestación. Tiene 2,75 de BCS. Necesitamos 3,25 para el parto, "
    "que es en diez semanas. Eso significa subir 0,5 puntos de BCS en diez semanas.»",
    indent=True
)
add_para(
    "Don Ruperto frunció el ceño. «¿Y cómo se hace eso?»",
    indent=True
)
add_para(
    "«Con un plan simple.» Aurelio anotó en la misma hoja: «Semanas 1 a 7 preparto: Azucena en "
    "el potrero de rye grass ad libitum, que ya le da suficiente energía y proteína. Más 0,5 kg/día "
    "de afrecho de trigo para la PDR y 60 g de sal mineral con selenio. Semanas 8 a 0 preparto: "
    "agregar 0,5 kg de maíz molido para densificar la energía y adaptar el rumen al concentrado "
    "que va a necesitar en el pico de lactancia. El día del parto y dos días después: calcio oral "
    "en gel que le voy a dejar en el maletín. Y el ternero que nazca: se lo saca a las 24 horas, "
    "le da el calostro mamando, y después lo cría a balde. No más ocho meses de ternero mamando "
    "en esta vaca.»",
    indent=True
)
add_para(
    "Don Ruperto miró la hoja. Era el plan más concreto que nadie le había dado en cuarenta años "
    "de ganadería. No había fórmulas difíciles ni insumos imposibles de conseguir. "
    "Era afrecho de trigo —que compraba en la feria de Lauricocha—, sal mineral —que podía "
    "pedir a AGRORURAL—, maíz molido —que ya compraba para las gallinas— y la decisión de "
    "separar al ternero en las primeras veinticuatro horas.",
    indent=True
)
add_para(
    "«¿Y con eso va a producir más leche?», preguntó.",
    indent=True
)
add_para(
    "«Con eso va a llegar al parto en la condición que necesita para producir más leche. "
    "La nutrición no reemplaza al potencial genético. Pero sí lo libera.»",
    indent=True
)

# 5.12 Cierre
add_heading("5.12  Cierre: alimentar para producir, no solo para sobrevivir", level=1)

add_para(
    "La nutrición bovina es, en su esencia, la gestión de flujos de energía y nutrientes a "
    "través de un sistema biológico extraordinariamente complejo: el rumiante. Comprender "
    "ese sistema —el rumen fermentativo, las ondas de balance energético, el ciclo de "
    "condición corporal, las ventanas críticas del período de transición— es la diferencia "
    "entre un ganadero que alimenta vacas para que no se mueran y uno que las alimenta para "
    "que produzcan en su pleno potencial.",
    indent=True
)
add_para(
    "En los sistemas pastoriles de la sierra andina, donde los recursos forrajeros son estacionales "
    "y las condiciones ambientales son exigentes, la nutrición estratégica no requiere insumos "
    "costosos ni tecnología compleja. Requiere conocimiento: saber cuándo el kikuyo ya no alcanza, "
    "cuándo el BCS ha caído demasiado, cuándo el período seco necesita atención nutritiva y no "
    "solo descanso, cuándo una suplementación de 0,5 kg de afrecho de trigo puede marcar la "
    "diferencia entre un anestro de 300 días y uno de 60.",
    indent=True
)
add_para(
    "La evidencia del programa del Llaucano lo confirma con datos: sin cambio genético, "
    "sin infraestructura nueva, con insumos disponibles en el mercado local, un manejo "
    "nutricional sistemático puede incrementar la producción por vaca en un 42 % y reducir "
    "el intervalo entre partos en 53 días. No es magia. Es biología aplicada.",
    indent=True
)
add_para(
    "Don Ruperto no necesita estudiar veterinaria para implementar ese plan. Solo necesita "
    "entender que el lomo de una vaca no miente: el BCS es la memoria nutritiva acumulada "
    "en el cuerpo del animal. Y que en ese lomo que se puede palpar con la mano, en esas "
    "costillas que se ven o no se ven bajo el cuero del invierno andino, está escrita la "
    "historia de lo que la vaca comió, de lo que produjo, y de lo que va a ser capaz de "
    "dar en la lactancia que viene.",
    indent=True
)

# --- Referencias ---
add_heading("Referencias bibliográficas del capítulo", level=1)

referencias = [
    "Adesogan, A. T., Arriola, K. G., Jiang, Y., Oyebade, A., Paula, E. M., Pech-Cervantes, A. A., ... & Vyas, D. (2019). Symposium review: Technologies for improving fiber utilization. Journal of Dairy Science, 102(6), 5726–5755. https://doi.org/10.3168/jds.2018-15334",
    "AGRORURAL-MIDAGRI. (2023). Informe de resultados: programa de suplementación estratégica en cuencas lecheras de Cajamarca 2021–2023. Ministerio de Desarrollo Agrario y Riego del Perú.",
    "Ayala Jara, C., Ortega Dongo, A., & Flores Cruz, M. (2020). Efecto de la suplementación concentrada sobre la producción láctea en vacas mestizas en sistemas pastoriles de la sierra central peruana. Revista de Investigaciones Veterinarias del Perú, 31(4), e19089. https://doi.org/10.15381/rivep.v31i4.19089",
    "Beam, S. W., & Butler, W. R. (1999). Effects of energy balance on follicular development and first ovulation in postpartum dairy cows. Journal of Reproduction and Fertility Supplement, 54, 411–424.",
    "Beede, D. K. (2005). Water for dairy cattle. In: Large Dairy Herd Management (2nd ed., pp. 637–659). American Dairy Science Association.",
    "Borrajo, C. I. (2018). Producción y conservación de forrajes. INTA Ediciones.",
    "Calsamiglia, S., Ferret, A., Reynolds, C. K., Kristensen, N. B., & van Vuuren, A. M. (2010). Strategies for optimizing nitrogen use by ruminants. Animal, 4(7), 1184–1196. https://doi.org/10.1017/S1751731110000467",
    "Drackley, J. K. (1999). Biology of dairy cows during the transition period: The final frontier? Journal of Dairy Science, 82(11), 2259–2273. https://doi.org/10.3168/jds.S0022-0302(99)75474-3",
    "Flores Cruz, M. A. (2022). Caracterización de sistemas de producción lechera en la sierra andina del Perú. [Tesis doctoral]. Universidad Nacional Agraria La Molina.",
    "Goff, J. P. (2008). The monitoring, prevention, and treatment of milk fever and subclinical hypocalcemia in dairy cows. The Veterinary Journal, 176(1), 50–57. https://doi.org/10.1016/j.tvjl.2007.12.020",
    "Grummer, R. R. (2008). Nutritional and management strategies for the prevention of fatty liver in dairy cattle. The Veterinary Journal, 176(1), 10–20. https://doi.org/10.1016/j.tvjl.2007.12.033",
    "INIA Perú. (2019). Tablas de composición de alimentos para ganado bovino en condiciones andinas. Instituto Nacional de Innovación Agraria.",
    "Ingvartsen, K. L., & Moyes, K. M. (2013). Nutrition, immune function and health of dairy cattle. Animal, 7(s1), 112–122. https://doi.org/10.1017/S175173111200170X",
    "Krause, K. M., & Oetzel, G. R. (2006). Understanding and preventing subacute ruminal acidosis in dairy herds: A review. Animal Feed Science and Technology, 126(3–4), 215–236. https://doi.org/10.1016/j.anifeedsci.2005.08.004",
    "McArt, J. A. A., Nydam, D. V., & Oetzel, G. R. (2012). Epidemiology of subclinical ketosis in early lactation dairy cattle. Journal of Dairy Science, 95(9), 5056–5066. https://doi.org/10.3168/jds.2012-5443",
    "MIDAGRI. (2025). Indicadores de producción pecuaria — ganadería bovina del Perú. Ministerio de Desarrollo Agrario y Riego. https://www.midagri.gob.pe/",
    "Mulligan, F. J., & Doherty, M. L. (2008). Production diseases of the transition cow. The Veterinary Journal, 176(1), 3–9. https://doi.org/10.1016/j.tvjl.2007.12.018",
    "National Research Council [NRC]. (2001). Nutrient requirements of dairy cattle (7th rev. ed.). National Academies Press. https://doi.org/10.17226/9825",
    "Peyraud, J. L., & Delagarde, R. (2013). Managing variations in dairy cow nutrient supply under grazing. Animal, 7(s1), 57–67. https://doi.org/10.1017/S1751731112001681",
    "Russell, J. B., & Muck, R. E. (2022). The rumen microbiome and methanogenesis. Annual Review of Animal Biosciences, 10, 285–306.",
    "Scaletti, R. W., Harmon, R. J., Tucker, W. B., & Jackson, J. A. (2003). Role of dietary copper in enhancing resistance to Escherichia coli mastitis. Journal of Dairy Science, 86(4), 1240–1249.",
    "Schwab, C. G., & Broderick, G. A. (2017). A 100-year review: Protein and amino acid nutrition in dairy cows. Journal of Dairy Science, 100(12), 10094–10112. https://doi.org/10.3168/jds.2017-13320",
    "Spears, J. W., & Weiss, W. P. (2008). Role of antioxidants and trace elements in health and immunity of transition dairy cows. The Veterinary Journal, 176(1), 70–76. https://doi.org/10.1016/j.tvjl.2007.12.015",
    "Van Soest, P. J. (1994). Nutritional ecology of the ruminant (2nd ed.). Cornell University Press.",
    "Vásquez, R., Gutiérrez, C., & Quispe, E. C. (2020). Efecto de la suplementación energética sobre la producción de leche y la eficiencia reproductiva de vacas Brown Swiss en la sierra central del Perú. Tropical Animal Health and Production, 52(4), 1893–1901. https://doi.org/10.1007/s11250-020-02215-y",
    "Vega, M., Flores, A., & Quispe, J. (2021). Composición química y valor nutritivo de gramíneas y leguminosas nativas de la sierra andina peruana. Scientia Agropecuaria, 12(2), 187–196.",
    "Wattiaux, M. A., & Karg, K. L. (2004). Protein level for alfalfa and corn silage–based diets: II. Nitrogen balance, metabolizable protein utilization, and milk production responses. Journal of Dairy Science, 87(10), 3400–3409.",
]

for ref in referencias:
    p_ref = doc.add_paragraph()
    p_ref.paragraph_format.left_indent = Inches(0.3)
    p_ref.paragraph_format.first_line_indent = Inches(-0.3)
    p_ref.paragraph_format.space_after = Pt(3)
    run = p_ref.add_run(ref)
    run.font.size = Pt(10)

# Save
output_path = r"C:\Users\Julio Diaz\Documents\2026 libro sabático\Libro con Claude\Libro_Vacunos_Cap5_Nutricion_Alimentacion.docx"
doc.save(output_path)
print(f"Guardado: {output_path}")
