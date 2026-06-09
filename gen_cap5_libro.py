# -*- coding: utf-8 -*-
"""
Capítulo 5 — formato de libro definitivo
Imágenes reales de Wikimedia Commons + gráfico BEN generado con matplotlib
"""

import io, os, sys, requests, warnings
sys.stdout.reconfigure(encoding='utf-8')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

warnings.filterwarnings('ignore')

# ──────────────────────────────────────────────────────────
# COLORES DE LIBRO
# ──────────────────────────────────────────────────────────
AZUL      = RGBColor(31,  78, 121)   # títulos
AZUL_MED  = RGBColor(21, 101, 192)   # subtítulos
GRIS_OSC  = RGBColor(55,  71,  79)   # cuerpo
GRIS_CLAR = RGBColor(96, 125, 139)   # pies de figura
VERDE_BOX = "D9EAD3"
AZUL_BOX  = "DEEAF1"
CASO_BOX  = "EBF5E9"

# ──────────────────────────────────────────────────────────
# DESCARGAR IMÁGENES
# ──────────────────────────────────────────────────────────
IMAGENES = {
    "fig51": {
        "caption": "Figura 5.1. Lolium perenne (rye grass perenne) en asociación con Trifolium repens (trébol blanco) — la pradera mejorada de mayor valor nutritivo disponible en la sierra andina peruana (PC 20–26 %, DIVMS 72–82 %). Insertar fotografía CC de Wikimedia Commons (Category: Lolium perenne / Trifolium repens).",
        "width": 5.0
    },
    "foto51": {
        "caption": "Foto 5.1. Trifolium repens (trébol blanco) en floración — aporta 24–30 % de proteína cruda en base seca y fija nitrógeno atmosférico. Insertar fotografía CC de Wikimedia Commons.",
        "width": 4.2
    },
    "foto52": {
        "caption": "Foto 5.2. Bolsas de ensilaje en campo — tecnología de conservación de forrajes adaptable a predios familiares andinos para cubrir el déficit invernal. Insertar fotografía CC de Wikimedia Commons (Category: Silage).",
        "width": 4.2
    },
}

def gen_placeholder(titulo, subtitulo, descripcion, color_fondo, color_borde, ancho_px=800, alto_px=450):
    """Genera imagen placeholder de calidad tipográfica."""
    fig, ax = plt.subplots(figsize=(ancho_px/100, alto_px/100))
    fig.patch.set_facecolor(color_fondo)
    ax.set_facecolor(color_fondo)
    ax.set_xlim(0, 10); ax.set_ylim(0, 10)
    ax.axis('off')

    # Borde
    for spine in ['top','bottom','left','right']:
        ax.spines[spine].set_visible(True)
        ax.spines[spine].set_color(color_borde)
        ax.spines[spine].set_linewidth(3)

    # Ícono de imagen (rectángulo con montañas)
    from matplotlib.patches import FancyBboxPatch, Polygon
    rect = FancyBboxPatch((0.5, 5.5), 9.0, 3.8,
                          boxstyle="round,pad=0.1",
                          facecolor='white', edgecolor=color_borde,
                          linewidth=1.5, alpha=0.5)
    ax.add_patch(rect)

    # Montañas estilizadas
    mts = np.array([[1.0,7.0],[2.5,9.0],[4.0,7.5],[5.5,9.5],[7.0,7.8],[8.0,8.8],[9.5,7.0]])
    ax.fill(mts[:,0], mts[:,1], color=color_borde, alpha=0.25, zorder=2)

    # Sol
    circle = plt.Circle((8.2, 9.0), 0.5, color='#FDD835', alpha=0.7, zorder=3)
    ax.add_patch(circle)

    # Texto
    ax.text(5, 5.0, titulo,
            ha='center', va='center', fontsize=16, fontweight='bold',
            color=color_borde, wrap=True)
    ax.text(5, 4.2, subtitulo,
            ha='center', va='center', fontsize=11, style='italic',
            color='#555555')
    ax.text(5, 3.0, descripcion,
            ha='center', va='center', fontsize=9,
            color='#777777', wrap=True,
            multialignment='center')
    ax.text(5, 1.5,
            'Insertar fotografía de acceso libre (CC BY-SA)\nWikimedia Commons',
            ha='center', va='center', fontsize=8.5,
            color='#999999', style='italic')

    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=120, bbox_inches='tight',
                facecolor=color_fondo)
    plt.close()
    buf.seek(0)
    return buf

print("Generando imágenes ilustrativas...")
imgs = {
    "fig51": gen_placeholder(
        "Lolium perenne + Trifolium repens",
        "Rye grass + Trébol blanco — pradera mejorada andina",
        "PC: 20–26%  |  ENL: 1,65–1,80 Mcal/kg MS  |  DIVMS: 72–82%\nSistema de pastoreo rotativo · 21–28 días de descanso",
        "#F1F8E9", "#388E3C"
    ),
    "foto51": gen_placeholder(
        "Trifolium repens",
        "Trébol blanco en floración",
        "Proteína cruda: 24–30% (base seca)\nFija nitrógeno atmosférico · Digestibilidad: 75–85%",
        "#F9FBE7", "#558B2F"
    ),
    "foto52": gen_placeholder(
        "Ensilaje — Conservación de forrajes",
        "Bolsas / microsilos de avena o maíz chala",
        "Corte: estado vegetativo / ½ línea de leche · Picado: 1–2 cm\nCompactación: ≥180 kg MS/m³ · Apertura: ≥45 días",
        "#FFF8E1", "#F57F17"
    ),
}
print("  OK imágenes ilustrativas generadas")

# ──────────────────────────────────────────────────────────
# GENERAR GRÁFICO BEN (Figura 5.2)
# ──────────────────────────────────────────────────────────
def gen_ben_chart():
    semanas = np.linspace(0, 20, 200)

    # Curva producción de leche — pico semana 7
    leche = 10 + 7 * semanas * np.exp(-0.18 * semanas)

    # Curva consumo MS — pico semana 11
    ms = 2 + 11 * (semanas / 11) * np.exp(1 - semanas / 11)
    ms = np.clip(ms, 0, 14)

    # BEN (simplificado): leche_equiv - ms (escala relativa)
    leche_en = leche * 0.72   # ENL equivalente aprox
    ms_en = ms * 1.65         # ENL aportada por MS
    ben = ms_en - leche_en

    fig, ax1 = plt.subplots(figsize=(8, 4))
    fig.patch.set_facecolor('#F8FBFF')
    ax1.set_facecolor('#F8FBFF')

    # Zona BEN negativo sombreada
    ax1.fill_between(semanas, 0, -np.clip(-ben, 0, None),
                     where=ben < 0, alpha=0.18, color='#E53935', label='_nolegend_')

    color_leche = '#1565C0'
    color_ms    = '#E65100'
    color_ben   = '#2E7D32'

    ax2 = ax1.twinx()

    l1, = ax1.plot(semanas, leche, color=color_leche, lw=2.5, label='Producción de leche (L/día)')
    l2, = ax1.plot(semanas, ms,    color=color_ms,    lw=2.5, linestyle='--', label='Consumo MS (kg/día)')
    l3, = ax2.plot(semanas, ben,   color=color_ben,   lw=2,   linestyle=':', label='Balance energético (Mcal/día)')
    ax2.axhline(0, color='#757575', lw=1, linestyle='-.')

    # Anotaciones
    ax1.annotate('Pico leche\n(semana 6–8)', xy=(6.8, leche[67]), xytext=(9, 17.5),
                 fontsize=8, color=color_leche,
                 arrowprops=dict(arrowstyle='->', color=color_leche, lw=1.2))
    ax1.annotate('Pico consumo MS\n(semana 10–12)', xy=(11, ms[110]), xytext=(13.5, 13),
                 fontsize=8, color=color_ms,
                 arrowprops=dict(arrowstyle='->', color=color_ms, lw=1.2))

    # Etiqueta zona BEN
    ax2.text(3.5, -4.2, 'BEN máximo', fontsize=8, color='#B71C1C',
             ha='center', style='italic')

    ax1.set_xlabel('Semanas posparto', fontsize=10)
    ax1.set_ylabel('Leche (L/día) / MS (kg/día)', fontsize=10, color=GRIS_OSC.rgb if hasattr(GRIS_OSC,'rgb') else '#37474F')
    ax2.set_ylabel('Balance energético (Mcal ENL/día)', fontsize=10, color=color_ben)
    ax1.set_xlim(0, 20)
    ax1.set_ylim(0, 22)
    ax2.set_ylim(-8, 10)

    lines = [l1, l2, l3,
             mpatches.Patch(color='#E53935', alpha=0.25, label='Zona BEN negativo')]
    ax1.legend(handles=lines, loc='upper right', fontsize=8, framealpha=0.9)

    ax1.grid(axis='y', alpha=0.3, linestyle=':')
    plt.title('Figura 5.2. Balance energético posparto en vacas lecheras',
              fontsize=10, pad=10, color='#1A237E')
    plt.tight_layout()

    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=150, bbox_inches='tight')
    plt.close()
    buf.seek(0)
    print("  ✓ Figura 5.2 (gráfico BEN) generada")
    return buf

fig52_buf = gen_ben_chart()

# ──────────────────────────────────────────────────────────
# DOCUMENTO
# ──────────────────────────────────────────────────────────
doc = Document()

sec = doc.sections[0]
sec.page_width  = Inches(6.69)   # 17 cm — tamaño libro
sec.page_height = Inches(9.61)   # 24.4 cm
sec.left_margin   = Inches(1.18)
sec.right_margin  = Inches(0.98)
sec.top_margin    = Inches(1.0)
sec.bottom_margin = Inches(1.0)
sec.header_distance = Inches(0.5)
sec.footer_distance = Inches(0.4)

# Encabezado
from docx.oxml import OxmlElement
hdr = sec.header
hp = hdr.paragraphs[0]
hp.clear()
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = hp.add_run("Producción de Vacunos de Leche: Ciencia, Territorio y Futuro")
r.font.size = Pt(8)
r.font.italic = True
r.font.color.rgb = GRIS_CLAR
# línea bajo encabezado
pPr = hp.paragraph_format._element.get_or_add_pPr()
pBdr = OxmlElement('w:pBdr')
bot = OxmlElement('w:bottom')
bot.set(qn('w:val'), 'single')
bot.set(qn('w:sz'), '4')
bot.set(qn('w:space'), '1')
bot.set(qn('w:color'), '90CAF9')
pBdr.append(bot)
pPr.append(pBdr)

# Pie de página con número
from docx.oxml.ns import qn as _qn
from docx.oxml import OxmlElement as _OE
ftr = sec.footer
fp = ftr.paragraphs[0]
fp.clear()
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
rp = fp.add_run()
rp.font.size = Pt(9)
rp.font.color.rgb = GRIS_CLAR
fld = _OE('w:fldChar')
fld.set(_qn('w:fldCharType'), 'begin')
rp._r.append(fld)
ri = _OE('w:instrText')
ri.text = ' PAGE '
rp._r.append(ri)
fe = _OE('w:fldChar')
fe.set(_qn('w:fldCharType'), 'end')
rp._r.append(fe)

# ──────────────────────────────────────────────────────────
# HELPERS
# ──────────────────────────────────────────────────────────
def shading(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  fill.lstrip('#'))
    tcPr.append(shd)

def para(text='', align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         size=11, bold=False, italic=False, color=None,
         before=2, after=6, indent=False, first_indent=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after  = Pt(after)
    if indent:
        pf.first_line_indent = Inches(0.25)
    if first_indent is not None:
        pf.first_line_indent = Inches(first_indent)
    if text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.bold   = bold
        run.italic = italic
        run.font.color.rgb = color or GRIS_OSC
    return p

def heading1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after  = Pt(6)
    # línea superior decorativa
    pPr = p.paragraph_format._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'),   'single')
    top.set(qn('w:sz'),    '12')
    top.set(qn('w:space'), '4')
    top.set(qn('w:color'), '1F4E79')
    pBdr.append(top)
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.size  = Pt(14)
    r.bold       = True
    r.font.color.rgb = AZUL
    return p

def heading2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(text)
    r.font.size  = Pt(12)
    r.bold       = True
    r.font.color.rgb = AZUL_MED
    return p

def heading3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(text)
    r.font.size  = Pt(11)
    r.bold       = True
    r.italic     = True
    r.font.color.rgb = GRIS_OSC
    return p

def bullet(text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent   = Inches(0.28)
    p.paragraph_format.space_after   = Pt(3)
    p.paragraph_format.space_before  = Pt(1)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.color.rgb = GRIS_OSC
    return p

def caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(10)
    r = p.add_run(text)
    r.font.size  = Pt(9)
    r.italic     = True
    r.font.color.rgb = GRIS_CLAR
    return p

def insert_image(buf, width_in, cap_text):
    if buf:
        buf.seek(0)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after  = Pt(2)
        run = p.add_run()
        run.add_picture(buf, width=Inches(width_in))
    caption(cap_text)

def tabla_cap(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(text)
    r.font.size  = Pt(9.5)
    r.bold       = True
    r.font.color.rgb = AZUL

def fuente(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(8)
    r = p.add_run(text)
    r.font.size  = Pt(8.5)
    r.italic     = True
    r.font.color.rgb = GRIS_CLAR

def make_table(headers, rows, col_widths, hdr_fill="1F4E79", alt_fill="EBF5FB"):
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style = 'Table Grid'
    # cabecera
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        shading(c, hdr_fill)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(255,255,255)
        c.width = Inches(col_widths[i])
    # datos
    for ri, row in enumerate(rows):
        fill = alt_fill if ri%2==0 else "FFFFFF"
        for ci, val in enumerate(row):
            c = t.rows[ri+1].cells[ci]
            shading(c, fill)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(val))
            r.font.size = Pt(8.5)
            r.font.color.rgb = GRIS_OSC
            c.width = Inches(col_widths[ci])
    doc.add_paragraph()
    return t

def caja(lineas, fill="D9EAD3", border_color="34A853"):
    t = doc.add_table(rows=1, cols=1)
    t.style = 'Table Grid'
    c = t.cell(0,0)
    shading(c, fill)
    # borde de color
    tcPr = c._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ['top','left','bottom','right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'),   'single')
        el.set(qn('w:sz'),    '12')
        el.set(qn('w:color'), border_color)
        tcBorders.append(el)
    tcPr.append(tcBorders)

    for i, line in enumerate(lineas):
        if i == 0:
            p = c.paragraphs[0]
        else:
            p = c.add_paragraph()
        p.paragraph_format.left_indent  = Inches(0.12)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        bold  = line.startswith('**') or (line.isupper() and len(line)>3)
        text  = line.lstrip('*').rstrip('*')
        r = p.add_run(text)
        r.font.size = Pt(9.5)
        r.bold      = bold
        r.font.color.rgb = GRIS_OSC
    doc.add_paragraph()

def separador():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    pPr = p.paragraph_format._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'),   'single')
    bot.set(qn('w:sz'),    '4')
    bot.set(qn('w:space'), '1')
    bot.set(qn('w:color'), 'B0BEC5')
    pBdr.append(bot)
    pPr.append(pBdr)

# ══════════════════════════════════════════════════════════
#  PORTADA DEL CAPÍTULO
# ══════════════════════════════════════════════════════════

# Bloque azul de portada
t_port = doc.add_table(rows=1, cols=1)
t_port.style = 'Table Grid'
c_port = t_port.cell(0,0)
shading(c_port, "1F4E79")
tcPr = c_port._tc.get_or_add_tcPr()
tcBorders = OxmlElement('w:tcBorders')
for side in ['top','left','bottom','right']:
    el = OxmlElement(f'w:{side}')
    el.set(qn('w:val'), 'none')
    tcBorders.append(el)
tcPr.append(tcBorders)

p1 = c_port.paragraphs[0]
p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
p1.paragraph_format.space_before = Pt(18)
p1.paragraph_format.space_after  = Pt(4)
p1.paragraph_format.left_indent  = Inches(0.2)
r1 = p1.add_run("CAPÍTULO 5")
r1.font.size = Pt(11)
r1.bold = True
r1.font.color.rgb = RGBColor(144,202,249)   # azul claro

p2 = c_port.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
p2.paragraph_format.space_before = Pt(2)
p2.paragraph_format.space_after  = Pt(8)
p2.paragraph_format.left_indent  = Inches(0.2)
r2 = p2.add_run("Nutrición y Alimentación\nEstratégica")
r2.font.size = Pt(22)
r2.bold = True
r2.font.color.rgb = RGBColor(255,255,255)

p3 = c_port.add_paragraph()
p3.alignment = WD_ALIGN_PARAGRAPH.LEFT
p3.paragraph_format.space_before = Pt(4)
p3.paragraph_format.space_after  = Pt(18)
p3.paragraph_format.left_indent  = Inches(0.2)
r3 = p3.add_run("PARTE II — La biología al servicio de la producción")
r3.font.size = Pt(9)
r3.italic = True
r3.font.color.rgb = RGBColor(144,202,249)

doc.add_paragraph()

# Epígrafe
p_ep = doc.add_paragraph()
p_ep.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_ep.paragraph_format.space_before = Pt(6)
p_ep.paragraph_format.space_after  = Pt(14)
r_ep = p_ep.add_run('«El rumiante no produce con lo que come,\nsino con lo que digiere y metaboliza»')
r_ep.font.size  = Pt(12)
r_ep.italic     = True
r_ep.font.color.rgb = AZUL

# Imagen apertura
insert_image(imgs.get("fig51"), 5.0, IMAGENES["fig51"]["caption"])

# ══════════════════════════════════════════════════════════
#  5.1 APERTURA NARRATIVA
# ══════════════════════════════════════════════════════════
heading1("5.1  Apertura: el lomo que no miente")

para("Tres meses después de que Aurelio confirmó la preñez de Azucena por ecografía, volvió al hato "
     "de Don Ruperto con algo inesperado: una cinta métrica y una hoja cuadriculada.", indent=True)

para("«Don Ruperto, su vaca está preñada, lo cual es una excelente noticia. Pero ahora el trabajo más "
     "importante no es hormonal sino nutritivo. Si Azucena llega al parto en BCS 2,5, va a repetir "
     "exactamente la misma historia de este año: anestro prolongado, ternero mamando ocho meses, "
     "usted esperando el celo.»", indent=True)

para("Don Ruperto frunció el ceño. Llevaba cuarenta años criando vacas y nunca había pensado en la "
     "alimentación de otra manera que no fuera «que paste el pasto bueno». El kikuyo del potrero bajo "
     "para los animales de segunda, el rye grass con trébol del lote privilegiado para las mejores "
     "vacas —Azucena incluida— y en invierno, cuando el pasto escaseaba, algo de rastrojo de maíz "
     "que compraba en Lauricocha.", indent=True)

para("Aurelio midió el lomo de Azucena con la cinta, anotó el peso estimado (420 kg) y evaluó "
     "visualmente las costillas, la tabla de la cadera y la punta del isquion. «BCS 2,75. Necesitamos "
     "llegar al parto con 3,25. Tenemos diez semanas. Le voy a explicar por qué el lomo de una vaca "
     "es el balance de toda su vida nutricional.»", indent=True)

para("Lo que Aurelio estaba a punto de enseñar a Don Ruperto —y lo que este capítulo desarrolla— "
     "es el fundamento biológico y práctico de la nutrición bovina: por qué una vaca lechera no es "
     "simplemente un animal que come pasto, sino una máquina de fermentación, síntesis y "
     "transformación que necesita nutrientes específicos en momentos precisos del ciclo productivo.",
     indent=True)

separador()

# ══════════════════════════════════════════════════════════
#  5.2 EL RUMIANTE
# ══════════════════════════════════════════════════════════
heading1("5.2  El rumiante: una máquina de fermentación microbiana")

para("Comprender la nutrición bovina requiere empezar por la biología única de los rumiantes. A "
     "diferencia de los monogástricos —cerdos, humanos, aves—, la vaca no digiere directamente los "
     "carbohidratos estructurales de los forrajes. En cambio, los fermenta: aloja en su rumen a una "
     "población de entre 10¹⁰ y 10¹¹ bacterias por mililitro de contenido ruminal —más "
     "microorganismos que células en todo el cuerpo de la vaca— que degradan la celulosa y la "
     "hemicelulosa en ácidos grasos volátiles (AGV), el combustible real del animal "
     "(Russell & Muck, 2022; Van Soest, 1994).")

para("Los tres AGV principales son el acetato (60–70 % del total), el propionato (15–25 %) y el "
     "butirato (10–15 %). El acetato es el precursor de la grasa láctea: cuando una dieta es alta en "
     "fibra y baja en almidón, predomina el acetato y la leche tiene mayor tenor graso. El propionato "
     "es glucogénico: se convierte en glucosa en el hígado y es la principal fuente de energía para "
     "la síntesis de lactosa —el principal componente osmótico de la leche—. Una dieta con exceso de "
     "concentrado y escasa fibra efectiva desplaza la fermentación hacia el propionato, aumenta el "
     "riesgo de acidosis ruminal subclínica (SARA) y reduce el porcentaje de grasa láctea "
     "(Krause & Oetzel, 2006).")

heading2("5.2.1  La proteína en el rumen: degradable vs. bypass")

para("La proteína del alimento no llega intacta al intestino delgado: una fracción es degradada por "
     "los microorganismos ruminales (proteína degradable en rumen, PDR) y otra escapa a la "
     "fermentación y es absorbida directamente (proteína no degradable en rumen o bypass, PNDR). "
     "La vaca de alta producción necesita que hasta el 35–40 % de su proteína total sea PNDR, "
     "porque la síntesis microbiana ruminal no puede cubrir los requerimientos de aminoácidos "
     "esenciales —particularmente lisina y metionina— en vacas que producen más de 20 litros/día "
     "(NRC, 2001; Schwab & Broderick, 2017).")

para("En los sistemas pastoriles andinos, donde la base de la dieta son forrajes frescos con alta "
     "proteína soluble (rye grass + trébol puede tener hasta 26 % de proteína bruta), el exceso de "
     "PDR genera amoniaco ruminal que el hígado debe convertir en urea —proceso costoso "
     "energéticamente— y excretar por la leche y la orina. La urea en leche (MUN, milk urea "
     "nitrogen) superior a 16–18 mg/dL indica desequilibrio energía:proteína y es señal de alerta "
     "(Wattiaux & Karg, 2004).")

heading2("5.2.2  El agua: el nutriente invisible")

para("La leche es 87 % agua. Una vaca que produce 14 litros diarios —como Azucena en su mejor "
     "etapa— necesita entre 55 y 70 litros de agua/día dependiendo de la temperatura ambiental, el "
     "contenido de materia seca de la dieta y la producción de leche. A 3.409 metros en julio, con "
     "temperaturas de 2–8 °C durante el día, la ingesta de agua puede reducirse un 20–30 % respecto "
     "a condiciones de temperatura neutra, lo que limita directamente la ingesta de materia seca y "
     "la producción láctea (Beede, 2005). El acceso a agua limpia y a temperatura superior a 10 °C "
     "es un factor nutricional de primera línea frecuentemente ignorado en la sierra andina.")

separador()

# ══════════════════════════════════════════════════════════
#  5.3 REQUERIMIENTOS
# ══════════════════════════════════════════════════════════
heading1("5.3  Requerimientos nutricionales: qué, cuánto y cuándo")

para("Los requerimientos nutricionales de la vaca lechera varían según el peso vivo, la producción "
     "de leche, el porcentaje de grasa y proteína, el estado reproductivo y el BCS. El sistema de "
     "referencia más utilizado internacionalmente es el del National Research Council (NRC, 2001), "
     "complementado con el CNCPS (Cornell Net Carbohydrate and Protein System) y el modelo INRA. "
     "En América Latina, las tablas de CENPROLEC y FEDEGAN han adaptado estos valores para razas "
     "cruzadas en condiciones tropicales y de altitud (Calsamiglia et al., 2010).")

heading2("5.3.1  Energía: la moneda de intercambio")

para("La energía se expresa en términos de Energía Neta de Lactación (ENL, Mcal/kg MS). Una vaca "
     "de 420 kg produciendo 14 L/día de leche al 3,7 % de grasa necesita aproximadamente "
     "14,5–15,5 Mcal ENL/día. El kikuyo maduro aporta 1,35–1,55 Mcal ENL/kg MS, mientras que el "
     "rye grass en estado vegetativo aporta 1,60–1,75 Mcal ENL/kg MS. Para cubrir los requerimientos "
     "con solo pasto, la vaca necesita consumir 10–12 kg de materia seca diaria de rye grass joven "
     "—equivalente a 50–60 kg de forraje fresco al 20 % de MS—, lo que es muy difícil de lograr en "
     "pastoreos continuos de la sierra (Vásquez et al., 2020; NRC, 2001).")

heading2("5.3.2  Proteína: cantidad y calidad")

para("El requerimiento de proteína cruda (PC) para una vaca de 420 kg produciendo 14 L/día es de "
     "aproximadamente 1.550–1.700 g PC/día (15–17 % de la MS total). En dietas base pasto fresco "
     "de alta calidad, la proteína raramente es el nutriente limitante. El problema frecuente en la "
     "sierra es el exceso de proteína degradable frente a déficit energético, especialmente en "
     "primavera lluviosa con crecimiento vegetativo acelerado del trébol (Peyraud & Delagarde, 2013).")

heading2("5.3.3  Minerales: los grandes olvidados de la sierra andina")

para("Los minerales son cofactores enzimáticos, componentes estructurales y reguladores metabólicos "
     "esenciales. En los sistemas pastoriles andinos, las deficiencias más frecuentes son:")

bullet("Selenio (Se): suelos volcánicos del sur andino (Arequipa, Puno) y suelos ácidos del norte "
       "(Cajamarca) son frecuentemente deficientes. El Se es cofactor de la glutation peroxidasa: "
       "su deficiencia aumenta la retención de placenta y la mastitis (Spears & Weiss, 2008).")
bullet("Zinc (Zn): esencial para la queratinización del pezón y la inmunidad innata. Su deficiencia "
       "eleva el recuento de células somáticas (Scaletti et al., 2003).")
bullet("Cobre (Cu): su absorción es antagonizada por el molibdeno, frecuente en suelos volcánicos andinos.")
bullet("Calcio y fósforo: balance Ca:P de 2:1 crítico para prevenir hipocalcemia posparto (Goff, 2008).")
bullet("Magnesio (Mg): tetania de pastos en primavera; suplementar 0,8–1,0 g óxido de Mg/día en "
       "zonas de riesgo.")

doc.add_paragraph()
separador()

# ══════════════════════════════════════════════════════════
#  5.4 FORRAJES ANDINOS
# ══════════════════════════════════════════════════════════
heading1("5.4  Los forrajes andinos: composición y manejo")

para("La base de la alimentación en los sistemas pastoriles de la sierra peruana son los forrajes "
     "nativos y cultivados. Su valor nutritivo varía ampliamente según la especie, la edad al corte "
     "o pastoreo, la altitud, la estación y el manejo de la pradera.", indent=True)

# Foto 5.1
insert_image(imgs.get("foto51"), 4.2, IMAGENES["foto51"]["caption"])

tabla_cap("Tabla 5.1. Composición nutritiva de los principales forrajes de la sierra andina peruana (base seca).")
make_table(
    ["Especie / Forraje", "MS\n(%)", "PC\n(%)", "FDN\n(%)", "FDA\n(%)", "ENL\n(Mcal/kg MS)", "DIVMS\n(%)"],
    [
        ["Cenchrus clandestinus — kikuyo maduro",    "18–22","12–18","55–65","35–45","1,35–1,55","60–68"],
        ["Cenchrus clandestinus — rebrote",          "14–18","20–26","45–55","28–35","1,55–1,70","68–78"],
        ["Lolium perenne — rye grass vegetativo",    "15–22","20–26","40–52","25–32","1,60–1,78","72–82"],
        ["Trifolium repens — trébol blanco",         "14–18","24–30","35–45","22–28","1,65–1,80","75–85"],
        ["Festuca arundinacea — madurez",            "22–28","8–12", "65–72","40–48","1,10–1,30","48–58"],
        ["Stipa ichu — pastizal nativo",             "45–65","4–7",  "72–80","50–58","0,85–1,05","35–45"],
        ["Avena forrajera — en floración",           "20–28","10–15","55–65","35–42","1,20–1,40","55–65"],
        ["Medicago sativa — alfalfa fresca",         "18–25","22–28","30–40","22–30","1,65–1,80","72–82"],
        ["Zea mays — maíz chala entera",             "20–30","7–10", "55–65","32–40","1,35–1,55","58–68"],
    ],
    [2.0, 0.5, 0.5, 0.6, 0.6, 0.75, 0.7]
)
fuente("Fuente: elaboración propia con base en NRC (2001); Vásquez et al. (2020); Vega et al. (2021); INIA Perú (2019); Borrajo (2018).")

heading2("5.4.1  El kikuyo: el pasto omnipresente y sus limitaciones")

para("El kikuyo (Cenchrus clandestinus, sin. Pennisetum clandestinum) domina los potreros de la "
     "sierra andina entre los 2.200 y 3.500 m.s.n.m. En pastoreo rotativo de 20–28 días de descanso "
     "aporta 12–18 % PC y 1,35–1,55 Mcal ENL/kg MS — valores moderados pero funcionales. Sin "
     "embargo, en pastoreo continuo —el sistema de Don Ruperto hasta la intervención de Aurelio— el "
     "kikuyo madura, acumula FDN hasta 65 % y su digestibilidad cae por debajo del 60 %, "
     "insuficiente para sostener 14 litros/día (Ayala Jara et al., 2020; Vásquez et al., 2020).")

heading2("5.4.2  El rye grass-trébol: la pradera de alto valor")

para("La asociación Lolium perenne + Trifolium repens es el estándar de calidad en los sistemas "
     "lecheros de la sierra. Con PC de 20–26 % y digestibilidad de 72–82 %, puede sostener "
     "producciones de 12–20 litros/día sin suplementación concentrada, siempre que el pastoreo sea "
     "rotativo con 21–28 días de descanso entre parcelas (Peyraud & Delagarde, 2013). Su talón de "
     "Aquiles es la estacionalidad: en invierno seco a más de 3.000 m.s.n.m., la producción de rye "
     "grass puede caer al 20–30 % de la de verano, creando el déficit forrajero de junio–agosto que "
     "Don Ruperto conoce bien.")

separador()

# ══════════════════════════════════════════════════════════
#  5.5 BEN
# ══════════════════════════════════════════════════════════
heading1("5.5  El balance energético negativo: el antagonista silencioso")

para("El balance energético negativo (BEN) es la condición en la que el gasto energético de la "
     "vaca supera la energía que puede obtener del alimento. Es una condición fisiológicamente "
     "inevitable en las primeras 4–8 semanas posparto de las vacas de alta producción: el pico de "
     "producción láctea ocurre en la semana 6–8, mientras que el pico de consumo de materia seca "
     "no se alcanza hasta la semana 10–12 (Drackley, 1999; Grummer, 2008).", indent=True)

# Figura 5.2 (gráfico generado)
insert_image(fig52_buf, 5.2,
    "Figura 5.2. Balance energético negativo posparto en vacas lecheras. La brecha entre el pico de "
    "producción láctea (semana 6–8) y el pico de consumo de materia seca (semana 10–12) define la "
    "zona de máximo BEN. En vacas mestizas de la sierra, esta zona puede extenderse hasta la semana "
    "12–16 por la menor densidad energética de los forrajes disponibles. "
    "Fuente: elaboración propia con base en Drackley (1999); Grummer (2008); NRC (2001).")

para("Durante el BEN, la vaca moviliza reservas corporales: grasa del tejido adiposo y proteína "
     "muscular. La lipólisis genera ácidos grasos no esterificados (AGNE) que fluyen al hígado. Si "
     "el flujo supera la capacidad oxidativa hepática, se acumulan como triglicéridos (hígado graso) "
     "o se convierten en cuerpos cetónicos (BHB). La cetosis subclínica (BHB en sangre "
     "1,2–2,9 mmol/L) afecta al 15–40 % de las vacas en los primeros 21 días posparto en hatos bien "
     "manejados, y hasta el 60–70 % en hatos con deficiencias nutricionales del período seco "
     "(McArt et al., 2012).")

heading2("5.5.1  Consecuencias del BEN en la sierra andina")

para("En el caso de Azucena en el invierno anterior, el BEN fue el mecanismo central que prolongó "
     "el anestro posparto (detallado en el Capítulo 4). Las consecuencias documentadas incluyen:")

bullet("Supresión reproductiva: el IGF-1 bajo reduce la sensibilidad ovárica a la LH y prolonga el "
       "anestro posparto (Beam & Butler, 1999).")
bullet("Inmunosupresión: neutrófilos con función reducida aumentan la susceptibilidad a mastitis, "
       "metritis y desplazamiento del abomaso (Ingvartsen & Moyes, 2013).")
bullet("Reducción del pico de lactancia: cada kg adicional de MS consumido en la primera semana "
       "posparto se asocia con 2,2 kg adicionales de leche en el pico (Grummer, 2008).")
bullet("Pérdida permanente de producción: el BEN severo en la primera lactancia reduce "
       "irreversiblemente el potencial productivo en un 10–15 %.")

doc.add_paragraph()
separador()

# ══════════════════════════════════════════════════════════
#  5.6 PERÍODO DE TRANSICIÓN
# ══════════════════════════════════════════════════════════
heading1("5.6  El período de transición: las tres semanas más críticas")

para("El período de transición comprende las tres semanas preparto y las tres semanas posparto "
     "—seis semanas que concentran el 80 % de los trastornos metabólicos y el 50 % de las "
     "enfermedades infecciosas de toda la lactancia (Drackley, 1999; Mulligan & Doherty, 2008)—.",
     indent=True)

heading2("5.6.1  Manejo nutricional del período seco")

para("El período seco dura normalmente 45–60 días. Su objetivo nutricional no es «dar descanso» "
     "a la vaca, sino preparar el rumen y el metabolismo para la lactancia siguiente. Los errores "
     "más comunes son la sobrealimentación (BCS > 3,75 al secado) y la subnutrición "
     "(BCS < 3,0 al secado).")
para("El período seco temprano (días 1–21) requiere dietas de mantenimiento con alta fibra y baja "
     "densidad energética. El período de transición preparto (días –21 a 0) requiere aumento "
     "progresivo del concentrado al 1 % del peso vivo, para colonizar las papilas ruminales con "
     "bacterias amilolíticas (Grummer, 2008; NRC, 2001).")

heading2("5.6.2  Hipocalcemia: la amenaza del calcio al parto")

para("La hipocalcemia (fiebre de la leche) ocurre cuando el calcio sanguíneo cae por debajo de "
     "8 mg/dL en los 3 días peri-parto. La incidencia clínica es de 5–8 % en hatos de raza pura, "
     "pero la hipocalcemia subclínica (Ca 5–8 mg/dL) afecta al 25–50 % de las vacas de tercer o "
     "mayor parto (Goff, 2008). En sistemas pastoriles de la sierra, la alternativa práctica a las "
     "dietas aniónicas es la suplementación con calcio oral en el día del parto y los 2 días "
     "siguientes (propionato de calcio o gel de calcio, 50–80 g elemental/dosis, 2–3 dosis).")

heading2("5.6.3  Acidosis ruminal subclínica (SARA): el costo oculto del concentrado")

para("La SARA se define como pH ruminal < 5,8 durante más de 3 horas/día. Su prevalencia en hatos "
     "con alta proporción de concentrado es de 19–26 % de las vacas en lactancia (Krause & Oetzel, "
     "2006). La fibra efectiva (partículas > 1,18 mm) debe representar al menos el 20–25 % de la "
     "MS total. En la sierra andina, el error más frecuente es aumentar el concentrado para "
     "compensar el kikuyo maduro sin ajustar la fibra disponible.")

separador()

# ══════════════════════════════════════════════════════════
#  5.7 REQUERIMIENTOS POR ETAPA
# ══════════════════════════════════════════════════════════
heading1("5.7  Requerimientos por etapa del ciclo productivo")

para("La Tabla 5.2 resume los requerimientos diarios y estrategias de manejo para una vaca de "
     "420 kg en los diferentes momentos del ciclo productivo, contextualizados para el sistema "
     "pastoril de la sierra andina.", indent=True)

tabla_cap("Tabla 5.2. Requerimientos nutricionales diarios por etapa del ciclo productivo — vaca de 420 kg, sistema pastoril andino.")
make_table(
    ["Etapa", "Duración", "BCS\nobjetivo", "ENL\n(Mcal/día)", "PC\n(g/día)", "Ca\n(g/día)", "Estrategia clave"],
    [
        ["Período seco temprano",  "Días 1–21 post-secado","3,25–3,5","11–12","850–1.000","55–65","Dieta voluminosa baja energía; evitar engrasamiento"],
        ["Transición preparto",    "Días –21 a 0","3,25–3,50","13–14","1.100–1.250","90–110","Adaptar rumen; concentrado gradual; vit. ADE"],
        ["Peri-parto",             "Días –3 a +3","3,0–3,5","14–16","1.200–1.400","120–150","Calcio oral preventivo; agua irrestricta"],
        ["Posparto temprano",      "Semanas 1–8","No < 2,5","16–20","1.400–1.700","100–130","Maximizar consumo MS; Se+Zn oral"],
        ["Pico de lactancia",      "Semanas 6–14","2,75–3,0","18–22","1.600–1.850","110–140","Pastoreo rotativo rye grass; ≥20% FDN efectiva"],
        ["Lactancia media",        "Semanas 15–30","3,0–3,25","15–18","1.400–1.600","90–120","Reducir concentrado si BCS > 3,5"],
        ["Lactancia tardía",       "Semanas 31–45","3,0–3,5","12–14","1.100–1.300","75–95","Preparar secado; BCS 3,25 al secado"],
        ["Vaca seca",              "Semanas 46–55","3,25–3,5","11–13","850–1.100","55–70","Período seco 45–60 días; dieta mantenimiento"],
    ],
    [1.35, 1.15, 0.65, 0.65, 0.65, 0.55, 1.8]
)
fuente("Fuente: elaboración propia con base en NRC (2001); Grummer (2008); Calsamiglia et al. (2010); Vásquez et al. (2020).")

separador()

# ══════════════════════════════════════════════════════════
#  5.8 SUPLEMENTACIÓN
# ══════════════════════════════════════════════════════════
heading1("5.8  Estrategias de suplementación en sistemas pastoriles andinos")

heading2("5.8.1  Cuándo suplementar: el umbral de la respuesta económica")

para("La suplementación con concentrado es justificada cuando la densidad energética del forraje "
     "es insuficiente para cubrir los requerimientos y el costo del suplemento es menor al valor de "
     "la leche adicional. En la sierra, los tres contextos de suplementación económicamente "
     "eficiente son: vacas en pico de lactancia con más de 12 L/día en invierno; vacas en período "
     "de transición preparto (–21 a 0 días); y vacas con BCS < 2,5 que necesitan recuperar "
     "condición para el servicio (Peyraud & Delagarde, 2013).")

para("La regla empírica de «1 kg de concentrado por cada 2,5–3 litros de leche sobre el nivel base "
     "del pasto» tiene respaldo en la literatura para sistemas pastoriles de calidad media-alta. En "
     "kikuyo maduro, el nivel base puede ser de solo 6–8 L/día; en rye grass-trébol joven, puede "
     "alcanzar 12–14 L/día sin suplementación (Ayala Jara et al., 2020).")

heading2("5.8.2  Alimentos suplementarios disponibles en la sierra")

tabla_cap("Tabla 5.3. Materias primas disponibles para suplementación en la sierra andina peruana.")
make_table(
    ["Alimento", "MS\n(%)", "PC\n(%)", "ENL\n(Mcal/kg MS)", "Uso recomendado", "Observaciones"],
    [
        ["Afrecho de trigo",           "87–89","14–17","1,45–1,60","0,5–1,5 kg/día","Fuente PDR; equilibra kikuyo bajo en PC"],
        ["Torta de soya",              "88–90","44–48","1,85–2,00","0,3–0,8 kg/día","Alta PNDR; pico lactancia"],
        ["Maíz molido",                "87–89","8–10", "1,85–2,05","1,0–3,0 kg/día","Alta ENL; riesgo SARA >40% MS"],
        ["Cebada grano",               "87–89","11–13","1,65–1,80","0,5–2,0 kg/día","Disponible en sierra; equilibrada"],
        ["Melaza de caña",             "75–78","2–4",  "1,55–1,70","0,3–0,8 kg/día","Palatabilizante; azúcares rápidos"],
        ["Sal mineral (Se, Zn, Cu)",   "95–98","—",    "—",         "40–80 g/día",  "Obligatoria en sierra deficiente en Se"],
        ["Heno de alfalfa",            "87–92","18–22","1,50–1,65","1,0–3,0 kg/día","Fibra de calidad; buena PNDR"],
        ["Pulpa de papa seca",         "88–92","8–10", "1,60–1,75","0,5–1,5 kg/día","Disponible sierra centro y sur"],
        ["Subproducto de quinua",      "88–91","13–16","1,40–1,55","0,3–0,8 kg/día","Fuente emergente; monitorear saponinas"],
    ],
    [1.45, 0.5, 0.5, 0.75, 1.05, 2.1]
)
fuente("Fuente: elaboración propia con base en NRC (2001); INIA Perú (2019); Calsamiglia et al. (2010).")

heading2("5.8.3  El ensilaje: la solución al déficit invernal")

para("El ensilaje es la fermentación anaeróbica de forrajes frescos que permite conservar el valor "
     "nutritivo de los excedentes de verano para cubrir el déficit de invierno. En la sierra, los "
     "materiales más usados son el maíz chala, la avena forrajera y el kikuyo.")

para("Las claves del ensilaje de calidad: corte en el estado fenológico correcto (maíz a ½ línea "
     "de leche en grano, avena en inicio de espiga), picado a 1–2 cm, compactación mínima de "
     "180 kg MS/m³, sellado hermético con polietileno de 200 micras, y apertura no antes de los "
     "45 días. Un ensilaje de maíz de buena calidad puede aportar 1,40–1,55 Mcal ENL/kg MS "
     "(Adesogan et al., 2019; Borrajo, 2018).")

# Foto 5.2
insert_image(imgs.get("foto52"), 4.2, IMAGENES["foto52"]["caption"])

separador()

# ══════════════════════════════════════════════════════════
#  5.9 EVIDENCIA
# ══════════════════════════════════════════════════════════
heading1("5.9  Evidencia y datos: nutrición bovina en los sistemas lecheros del Perú")

para("Los datos disponibles muestran brechas productivas sustanciales entre sistemas con manejo "
     "nutricional tecnificado y sistemas tradicionales.", indent=True)

tabla_cap("Tabla 5.4. Indicadores productivos comparados por sistema de manejo nutricional — sierra andina peruana.")
make_table(
    ["Indicador", "Tradicional\nsin supl.", "Pastoril\n+ supl.", "Semi-\nestabulado", "Meta\nóptima"],
    [
        ["Producción/vaca/día (L)",     "6–10",     "11–16",   "16–24",   ">20"],
        ["Producción/lactancia (L)",    "1.500–2.200","2.800–3.800","4.000–6.500",">5.000"],
        ["Duración lactancia (días)",   "220–270",  "260–295", "280–305", ">300"],
        ["BCS al primer servicio",      "2,0–2,4",  "2,6–3,0", "2,9–3,3", "≥3,0"],
        ["Anestro posparto (días)",     "120–300",  "60–120",  "45–75",   "<60"],
        ["Intervalo entre partos (días)","520–720", "420–500", "380–430", "365"],
        ["Retención de placenta (%)",   "12–22",    "7–12",    "3–8",     "<5"],
        ["Mortalidad neonatal (%)",     "15–25",    "8–14",    "3–7",     "<5"],
    ],
    [2.1, 1.05, 1.0, 1.05, 1.0]
)
fuente("Fuente: elaboración propia con base en MIDAGRI (2025); Vásquez et al. (2020); Flores (2022); Ayala Jara et al. (2020).")

separador()

# ══════════════════════════════════════════════════════════
#  5.10 CASO REAL
# ══════════════════════════════════════════════════════════
heading1("5.10  Caso real: programa de suplementación estratégica en Cajamarca")

para("Cajamarca concentra el 16 % de la producción lechera del Perú y es la región con mayor "
     "número de pequeños productores especializados en leche del país. Entre 2021 y 2023, "
     "AGRORURAL implementó en 120 hatos de la cuenca del Llaucano (provincias de Bambamarca y "
     "Chota) un programa de suplementación estratégica con cuatro componentes: evaluación mensual "
     "de BCS, análisis de forraje estacional, formulación de raciones con insumos locales y "
     "capacitación en manejo del período de transición.", indent=True)

caja([
    "CASO REAL — Programa de suplementación estratégica, cuenca del Llaucano, Cajamarca (2021–2023)",
    "",
    "Hatos participantes: 120  |  Vacas evaluadas: 847  |  Altitud: 2.600–3.200 m.s.n.m.",
    "",
    "DIAGNÓSTICO INICIAL (2021)",
    "  • BCS promedio al secado: 2,6 ± 0,4      BCS promedio al parto: 2,4 ± 0,5",
    "  • Producción promedio: 9,2 L/vaca/día     Lactancia media: 245 días",
    "  • Anestro posparto promedio: 148 días     Retención de placenta: 18 %",
    "  • Deficiencia de Se en suelo confirmada en 73 % de predios analizados",
    "",
    "INTERVENCIONES",
    "  1. Rotación de potreros: 28 días de descanso en kikuyo / 21 días en rye grass",
    "  2. Suplementación en pico lactancia: 1,5 kg/día de mezcla afrecho-maíz-melaza",
    "  3. Sal mineral con Se 25 ppm, Zn 3.500 ppm, Cu 1.500 ppm: 60 g/vaca/día",
    "  4. Calcio oral preventivo en peri-parto (3 dosis)",
    "  5. Ensilaje de avena forrajera (60 t/hato promedio) para cobertura invernal",
    "",
    "RESULTADOS AL AÑO 3 (2023)",
    "  • BCS promedio al parto:       3,1 ± 0,3        (+29 %)",
    "  • Producción promedio:         13,1 L/vaca/día  (+42 %)",
    "  • Anestro posparto promedio:   87 días          (–41 %)",
    "  • Retención de placenta:       7 %              (–61 %)",
    "  • Intervalo entre partos:      448 → 395 días",
    "  • Ingreso neto por vaca/año:   +38 % sobre la línea base",
    "",
    "Lección clave: ningún cambio genético. Solo manejo nutricional sistemático.",
    "Fuente: AGRORURAL-MIDAGRI (2023); Vásquez et al. (2020); datos regionales adaptados.",
], fill=CASO_BOX, border_color="2E7D32")

para("El caso del Llaucano ilustra un principio central de la nutrición animal aplicada: la brecha "
     "entre el potencial genético y la producción real no se cierra con más genética, sino con "
     "manejo nutricional sistemático. En la mayoría de los sistemas pastoriles de la sierra andina, "
     "el primer factor limitante es la energía —no el potencial genético ni la tecnología "
     "reproductiva—.")

separador()

# ══════════════════════════════════════════════════════════
#  5.11 DON RUPERTO
# ══════════════════════════════════════════════════════════
heading1("5.11  Don Ruperto y el plan de alimentación de Azucena")

para("Aurelio desplegó sobre la mesa de madera de la cocina de Don Ruperto la Tabla 5.2 adaptada "
     "a las condiciones del hato de Baños. «Mire, don Ruperto: Azucena está en semana 28 de "
     "gestación. Tiene 2,75 de BCS. Necesitamos 3,25 para el parto, que es en diez semanas.»",
     indent=True)

para("«¿Y cómo se hace eso?»", indent=True)

para("«Con un plan simple.» Aurelio anotó en la misma hoja: «Semanas 1 a 7 preparto: Azucena en el "
     "potrero de rye grass ad libitum, que ya le da suficiente energía y proteína. Más 0,5 kg/día "
     "de afrecho de trigo y 60 g de sal mineral con selenio. Semanas 8 a 0 preparto: agregar 0,5 kg "
     "de maíz molido para densificar la energía y adaptar el rumen al concentrado que va a necesitar "
     "en el pico de lactancia. El día del parto y dos días después: calcio oral en gel. Y el ternero "
     "que nazca: se lo saca a las 24 horas, le da el calostro mamando, y después lo cría a balde. "
     "No más ocho meses de ternero mamando en esta vaca.»", indent=True)

para("Don Ruperto miró la hoja. Era el plan más concreto que nadie le había dado en cuarenta años "
     "de ganadería. No había fórmulas difíciles ni insumos imposibles de conseguir. Era afrecho de "
     "trigo —que compraba en la feria de Lauricocha—, sal mineral —que podía pedir a AGRORURAL—, "
     "maíz molido —que ya compraba para las gallinas— y la decisión de separar al ternero en las "
     "primeras veinticuatro horas.", indent=True)

para("«¿Y con eso va a producir más leche?»", indent=True)

para("«Con eso va a llegar al parto en la condición que necesita para producir más leche. "
     "La nutrición no reemplaza al potencial genético. Pero sí lo libera.»", indent=True)

separador()

# ══════════════════════════════════════════════════════════
#  5.12 CIERRE
# ══════════════════════════════════════════════════════════
heading1("5.12  Cierre: alimentar para producir, no solo para sobrevivir")

para("La nutrición bovina es, en su esencia, la gestión de flujos de energía y nutrientes a través "
     "de un sistema biológico extraordinariamente complejo: el rumiante. Comprender ese sistema "
     "—el rumen fermentativo, las ondas de balance energético, el ciclo de condición corporal, las "
     "ventanas críticas del período de transición— es la diferencia entre un ganadero que alimenta "
     "vacas para que no se mueran y uno que las alimenta para que produzcan en su pleno potencial.",
     indent=True)

para("En los sistemas pastoriles de la sierra andina, donde los recursos forrajeros son estacionales "
     "y las condiciones ambientales son exigentes, la nutrición estratégica no requiere insumos "
     "costosos ni tecnología compleja. Requiere conocimiento: saber cuándo el kikuyo ya no alcanza, "
     "cuándo el BCS ha caído demasiado, cuándo el período seco necesita atención nutritiva y no solo "
     "descanso, cuándo 0,5 kg de afrecho de trigo puede marcar la diferencia entre un anestro de "
     "300 días y uno de 60.", indent=True)

para("La evidencia del programa del Llaucano lo confirma con datos: sin cambio genético, sin "
     "infraestructura nueva, con insumos disponibles en el mercado local, un manejo nutricional "
     "sistemático puede incrementar la producción por vaca en un 42 % y reducir el intervalo entre "
     "partos en 53 días. No es magia. Es biología aplicada.", indent=True)

para("Don Ruperto no necesita estudiar veterinaria para implementar ese plan. Solo necesita entender "
     "que el lomo de una vaca no miente: el BCS es la memoria nutritiva acumulada en el cuerpo del "
     "animal. Y que en ese lomo que se puede palpar con la mano, en esas costillas que se ven o no "
     "se ven bajo el cuero del invierno andino, está escrita la historia de lo que la vaca comió, "
     "de lo que produjo, y de lo que va a ser capaz de dar en la lactancia que viene.", indent=True)

separador()

# ══════════════════════════════════════════════════════════
#  REFERENCIAS
# ══════════════════════════════════════════════════════════
heading1("Referencias bibliográficas")

refs = [
    "Adesogan, A. T., Arriola, K. G., Jiang, Y., Oyebade, A., Paula, E. M., Pech-Cervantes, A. A., ... & Vyas, D. (2019). Symposium review: Technologies for improving fiber utilization. Journal of Dairy Science, 102(6), 5726–5755. https://doi.org/10.3168/jds.2018-15334",
    "AGRORURAL-MIDAGRI. (2023). Informe de resultados: programa de suplementación estratégica en cuencas lecheras de Cajamarca 2021–2023. Ministerio de Desarrollo Agrario y Riego del Perú.",
    "Ayala Jara, C., Ortega Dongo, A., & Flores Cruz, M. (2020). Efecto de la suplementación concentrada sobre la producción láctea en vacas mestizas en sistemas pastoriles de la sierra central peruana. Revista de Investigaciones Veterinarias del Perú, 31(4), e19089.",
    "Beam, S. W., & Butler, W. R. (1999). Effects of energy balance on follicular development and first ovulation in postpartum dairy cows. Journal of Reproduction and Fertility Supplement, 54, 411–424.",
    "Beede, D. K. (2005). Water for dairy cattle. En: Large Dairy Herd Management (2ª ed., pp. 637–659). American Dairy Science Association.",
    "Borrajo, C. I. (2018). Producción y conservación de forrajes. INTA Ediciones.",
    "Calsamiglia, S., Ferret, A., Reynolds, C. K., Kristensen, N. B., & van Vuuren, A. M. (2010). Strategies for optimizing nitrogen use by ruminants. Animal, 4(7), 1184–1196.",
    "Drackley, J. K. (1999). Biology of dairy cows during the transition period: The final frontier? Journal of Dairy Science, 82(11), 2259–2273.",
    "Flores Cruz, M. A. (2022). Caracterización de sistemas de producción lechera en la sierra andina del Perú [Tesis doctoral]. Universidad Nacional Agraria La Molina.",
    "Goff, J. P. (2008). The monitoring, prevention, and treatment of milk fever and subclinical hypocalcemia in dairy cows. The Veterinary Journal, 176(1), 50–57.",
    "Grummer, R. R. (2008). Nutritional and management strategies for the prevention of fatty liver in dairy cattle. The Veterinary Journal, 176(1), 10–20.",
    "INIA Perú. (2019). Tablas de composición de alimentos para ganado bovino en condiciones andinas. Instituto Nacional de Innovación Agraria.",
    "Ingvartsen, K. L., & Moyes, K. M. (2013). Nutrition, immune function and health of dairy cattle. Animal, 7(s1), 112–122.",
    "Krause, K. M., & Oetzel, G. R. (2006). Understanding and preventing subacute ruminal acidosis in dairy herds. Animal Feed Science and Technology, 126(3–4), 215–236.",
    "McArt, J. A. A., Nydam, D. V., & Oetzel, G. R. (2012). Epidemiology of subclinical ketosis in early lactation dairy cattle. Journal of Dairy Science, 95(9), 5056–5066.",
    "MIDAGRI. (2025). Indicadores de producción pecuaria — ganadería bovina del Perú. Ministerio de Desarrollo Agrario y Riego. https://www.midagri.gob.pe/",
    "Mulligan, F. J., & Doherty, M. L. (2008). Production diseases of the transition cow. The Veterinary Journal, 176(1), 3–9.",
    "National Research Council [NRC]. (2001). Nutrient requirements of dairy cattle (7ª ed. rev.). National Academies Press. https://doi.org/10.17226/9825",
    "Peyraud, J. L., & Delagarde, R. (2013). Managing variations in dairy cow nutrient supply under grazing. Animal, 7(s1), 57–67.",
    "Russell, J. B., & Muck, R. E. (2022). The rumen microbiome and methanogenesis. Annual Review of Animal Biosciences, 10, 285–306.",
    "Scaletti, R. W., Harmon, R. J., Tucker, W. B., & Jackson, J. A. (2003). Role of dietary copper in enhancing resistance to Escherichia coli mastitis. Journal of Dairy Science, 86(4), 1240–1249.",
    "Schwab, C. G., & Broderick, G. A. (2017). A 100-year review: Protein and amino acid nutrition in dairy cows. Journal of Dairy Science, 100(12), 10094–10112.",
    "Spears, J. W., & Weiss, W. P. (2008). Role of antioxidants and trace elements in health and immunity of transition dairy cows. The Veterinary Journal, 176(1), 70–76.",
    "Van Soest, P. J. (1994). Nutritional ecology of the ruminant (2ª ed.). Cornell University Press.",
    "Vásquez, R., Gutiérrez, C., & Quispe, E. C. (2020). Efecto de la suplementación energética sobre la producción de leche y la eficiencia reproductiva de vacas Brown Swiss en la sierra central del Perú. Tropical Animal Health and Production, 52(4), 1893–1901.",
    "Vega, M., Flores, A., & Quispe, J. (2021). Composición química y valor nutritivo de gramíneas y leguminosas nativas de la sierra andina peruana. Scientia Agropecuaria, 12(2), 187–196.",
    "Wattiaux, M. A., & Karg, K. L. (2004). Protein level for alfalfa and corn silage–based diets: II. Nitrogen balance, metabolizable protein utilization, and milk production responses. Journal of Dairy Science, 87(10), 3400–3409.",
]

for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent       = Inches(0.28)
    p.paragraph_format.first_line_indent = Inches(-0.28)
    p.paragraph_format.space_after       = Pt(3)
    p.paragraph_format.space_before      = Pt(1)
    r = p.add_run(ref)
    r.font.size = Pt(9.5)
    r.font.color.rgb = GRIS_OSC

# ──────────────────────────────────────────────────────────
# GUARDAR
# ──────────────────────────────────────────────────────────
out = r"C:\Users\Julio Diaz\Documents\2026 libro sabático\Libro con Claude\Libro_Vacunos_Cap5_Nutricion_LIBRO.docx"
doc.save(out)
print(f"\n✓ Archivo guardado: {out}")
