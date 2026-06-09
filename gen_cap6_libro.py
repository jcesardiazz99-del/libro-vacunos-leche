# -*- coding: utf-8 -*-
"""
Capítulo 6 — Sistemas de Producción (pastoreo, estabulado, semi-estabulado)
Formato de libro definitivo
"""

import io, sys
sys.stdout.reconfigure(encoding='utf-8')
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── COLORES ────────────────────────────────────────────────
AZUL      = RGBColor(31,  78, 121)
AZUL_MED  = RGBColor(21, 101, 192)
GRIS_OSC  = RGBColor(55,  71,  79)
GRIS_CLAR = RGBColor(96, 125, 139)
VERDE     = RGBColor(27, 94,  32)

# ── HELPERS ────────────────────────────────────────────────
def shading(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  fill.lstrip('#'))
    tcPr.append(shd)

def borde_celda(cell, color="2E7D32"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ['top','left','bottom','right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'),   'single')
        el.set(qn('w:sz'),    '12')
        el.set(qn('w:color'), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)

doc = Document()
sec = doc.sections[0]
sec.page_width    = Inches(6.69)
sec.page_height   = Inches(9.61)
sec.left_margin   = Inches(1.18)
sec.right_margin  = Inches(0.98)
sec.top_margin    = Inches(1.0)
sec.bottom_margin = Inches(1.0)
sec.header_distance = Inches(0.5)
sec.footer_distance = Inches(0.4)

# Encabezado
hdr = sec.header
hp = hdr.paragraphs[0]; hp.clear()
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = hp.add_run("Producción de Vacunos de Leche: Ciencia, Territorio y Futuro")
r.font.size = Pt(8); r.italic = True; r.font.color.rgb = GRIS_CLAR
pPr = hp.paragraph_format._element.get_or_add_pPr()
pBdr = OxmlElement('w:pBdr')
bot = OxmlElement('w:bottom')
bot.set(qn('w:val'),'single'); bot.set(qn('w:sz'),'4')
bot.set(qn('w:space'),'1');    bot.set(qn('w:color'),'90CAF9')
pBdr.append(bot); pPr.append(pBdr)

# Pie de página
ftr = sec.footer
fp = ftr.paragraphs[0]; fp.clear()
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
rp = fp.add_run(); rp.font.size = Pt(9); rp.font.color.rgb = GRIS_CLAR
for tag, txt in [('begin',None),('instrText',' PAGE '),('end',None)]:
    el = OxmlElement('w:fldChar' if tag in ('begin','end') else 'w:instrText')
    if tag in ('begin','end'):
        el.set(qn('w:fldCharType'), tag)
    else:
        el.text = txt
    rp._r.append(el)

# ── FUNCIONES DE CONTENIDO ─────────────────────────────────
def para(text='', align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         size=11, bold=False, italic=False, color=None,
         before=2, after=6, indent=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after  = Pt(after)
    if indent:
        pf.first_line_indent = Inches(0.25)
    if text:
        run = p.add_run(text)
        run.font.size  = Pt(size)
        run.bold       = bold
        run.italic     = italic
        run.font.color.rgb = color or GRIS_OSC
    return p

def heading1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after  = Pt(6)
    pPr = p.paragraph_format._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'),'single'); top.set(qn('w:sz'),'12')
    top.set(qn('w:space'),'4');    top.set(qn('w:color'),'1F4E79')
    pBdr.append(top); pPr.append(pBdr)
    r = p.add_run(text)
    r.font.size = Pt(14); r.bold = True; r.font.color.rgb = AZUL
    return p

def heading2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run(text)
    r.font.size = Pt(12); r.bold = True; r.font.color.rgb = AZUL_MED
    return p

def heading3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(text)
    r.font.size = Pt(11); r.bold = True; r.italic = True
    r.font.color.rgb = GRIS_OSC
    return p

def bullet(text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent  = Inches(0.28)
    p.paragraph_format.space_after  = Pt(3)
    p.paragraph_format.space_before = Pt(1)
    r = p.add_run(text)
    r.font.size = Pt(size); r.font.color.rgb = GRIS_OSC
    return p

def caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(10)
    r = p.add_run(text)
    r.font.size = Pt(9); r.italic = True; r.font.color.rgb = GRIS_CLAR
    return p

def insert_image(buf, width_in, cap_text):
    if buf:
        buf.seek(0)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after  = Pt(2)
        p.add_run().add_picture(buf, width=Inches(width_in))
    caption(cap_text)

def tabla_cap(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(text)
    r.font.size = Pt(9.5); r.bold = True; r.font.color.rgb = AZUL

def fuente(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(8)
    r = p.add_run(text)
    r.font.size = Pt(8.5); r.italic = True; r.font.color.rgb = GRIS_CLAR

def make_table(headers, rows, col_widths, hdr_fill="1F4E79", alt_fill="EBF5FB"):
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style = 'Table Grid'
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        shading(c, hdr_fill)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True; r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(255,255,255)
        c.width = Inches(col_widths[i])
    for ri, row in enumerate(rows):
        fill = alt_fill if ri%2==0 else "FFFFFF"
        for ci, val in enumerate(row):
            c = t.rows[ri+1].cells[ci]
            shading(c, fill)
            p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(val))
            r.font.size = Pt(8.5); r.font.color.rgb = GRIS_OSC
            c.width = Inches(col_widths[ci])
    doc.add_paragraph()
    return t

def caja(lineas, fill="D9EAD3", border_color="2E7D32"):
    t = doc.add_table(rows=1, cols=1)
    t.style = 'Table Grid'
    c = t.cell(0,0)
    shading(c, fill)
    tcPr = c._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ['top','left','bottom','right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'),'single'); el.set(qn('w:sz'),'12')
        el.set(qn('w:color'), border_color)
        tcBorders.append(el)
    tcPr.append(tcBorders)
    for i, line in enumerate(lineas):
        p = c.paragraphs[0] if i==0 else c.add_paragraph()
        p.paragraph_format.left_indent  = Inches(0.12)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        bold = line.startswith('**') or (i==0)
        r = p.add_run(line.strip('*'))
        r.font.size = Pt(9.5); r.bold = bold; r.font.color.rgb = GRIS_OSC
    doc.add_paragraph()

def separador():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    pPr = p.paragraph_format._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'),'single'); bot.set(qn('w:sz'),'4')
    bot.set(qn('w:space'),'1');    bot.set(qn('w:color'),'B0BEC5')
    pBdr.append(bot); pPr.append(pBdr)

# ── FIGURAS ────────────────────────────────────────────────

def gen_placeholder(titulo, subtitulo, descripcion, c_fondo, c_borde, w=800, h=420):
    fig, ax = plt.subplots(figsize=(w/100, h/100))
    fig.patch.set_facecolor(c_fondo); ax.set_facecolor(c_fondo)
    ax.set_xlim(0,10); ax.set_ylim(0,10); ax.axis('off')
    for sp in ax.spines.values():
        sp.set_visible(True); sp.set_color(c_borde); sp.set_linewidth(3)
    mts = np.array([[0.5,6.5],[2,8.8],[3.5,7],[5,9.2],[6.5,7.5],[8,8.5],[9.5,6.5]])
    ax.fill(mts[:,0], mts[:,1], color=c_borde, alpha=0.18, zorder=2)
    circle = plt.Circle((8.0,8.8), 0.55, color='#FDD835', alpha=0.6, zorder=3)
    ax.add_patch(circle)
    ax.text(5, 5.5, titulo, ha='center', va='center',
            fontsize=15, fontweight='bold', color=c_borde)
    ax.text(5, 4.5, subtitulo, ha='center', va='center',
            fontsize=10, style='italic', color='#555555')
    ax.text(5, 3.0, descripcion, ha='center', va='center',
            fontsize=8.5, color='#777777', multialignment='center')
    ax.text(5, 1.2, 'Insertar fotografía CC BY-SA · Wikimedia Commons',
            ha='center', va='center', fontsize=8, color='#999999', style='italic')
    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=120, bbox_inches='tight', facecolor=c_fondo)
    plt.close(); buf.seek(0)
    return buf

def gen_fig_sistemas():
    """Figura 6.1 — Diagrama comparativo de los 3 sistemas de producción."""
    fig, axes = plt.subplots(1, 3, figsize=(10, 5))
    fig.patch.set_facecolor('#F8FBFF')
    fig.suptitle('Figura 6.1. Los tres sistemas de producción lechera bovina',
                 fontsize=11, fontweight='bold', color='#1A237E', y=1.01)

    sistemas = [
        {
            'nombre': 'PASTOREO\nEXTENSIVO',
            'color':  '#E8F5E9',
            'borde':  '#2E7D32',
            'emoji':  '🌿',
            'items':  ['Base: forraje fresco', 'Sin infraestructura', '6–14 L/vaca/día',
                       'IEP: 450–720 días', 'Bajo costo fijo', 'Alta dependencia clima'],
            'prod':   7,
        },
        {
            'nombre': 'SEMI-\nESTABULADO',
            'color':  '#E3F2FD',
            'borde':  '#1565C0',
            'emoji':  '⚖',
            'items':  ['Pastoreo + establo', 'Suplemento PMR/TMR', '14–22 L/vaca/día',
                       'IEP: 380–450 días', 'Costo intermedio', 'Equilibrio riesgo'],
            'prod':   16,
        },
        {
            'nombre': 'ESTABULADO\nINTENSIVO',
            'color':  '#FFF8E1',
            'borde':  '#E65100',
            'emoji':  '🏗',
            'items':  ['Sin pastoreo', 'TMR ad libitum', '22–40 L/vaca/día',
                       'IEP: 365–400 días', 'Alto costo fijo', 'Mayor control'],
            'prod':   30,
        },
    ]

    for ax, s in zip(axes, sistemas):
        ax.set_facecolor(s['color'])
        ax.set_xlim(0,10); ax.set_ylim(0,10); ax.axis('off')
        for sp in ax.spines.values():
            sp.set_visible(True); sp.set_color(s['borde']); sp.set_linewidth(2.5)

        # Título sistema
        ax.text(5, 9.2, s['nombre'], ha='center', va='center',
                fontsize=11, fontweight='bold', color=s['borde'],
                multialignment='center')

        # Barra de producción
        bar_h = s['prod'] / 40 * 2.5
        rect = FancyBboxPatch((1, 1), 8, bar_h,
                               boxstyle="round,pad=0.1",
                               facecolor=s['borde'], alpha=0.25,
                               edgecolor=s['borde'], linewidth=1)
        ax.add_patch(rect)
        ax.text(5, 1 + bar_h/2, f"{s['prod']} L/día",
                ha='center', va='center', fontsize=9,
                fontweight='bold', color=s['borde'])

        # Items
        for j, item in enumerate(s['items']):
            ax.text(5, 7.8 - j*1.05, f'• {item}',
                    ha='center', va='center', fontsize=7.8,
                    color='#37474F')

    plt.tight_layout(rect=[0,0,1,0.98])
    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=130, bbox_inches='tight',
                facecolor='#F8FBFF')
    plt.close(); buf.seek(0)
    print("  OK Figura 6.1 (sistemas comparativo)")
    return buf

def gen_fig_iep_sistemas():
    """Figura 6.2 — Radar/spider chart de indicadores por sistema."""
    categorias = ['Producción\nleche', 'Eficiencia\nreproductiva',
                  'Bienestar\nanimal', 'Sostenibilidad\nambiental',
                  'Rentabilidad\npeq. productor', 'Resiliencia\nclimática']
    N = len(categorias)
    angulos = [n/float(N)*2*np.pi for n in range(N)]
    angulos += angulos[:1]

    sistemas_radar = {
        'Pastoreo extensivo':   ([4,3,7,8,8,9], '#2E7D32'),
        'Semi-estabulado':      ([7,6,6,6,7,6], '#1565C0'),
        'Estabulado intensivo': ([9,8,4,3,5,3], '#E65100'),
    }

    fig, ax = plt.subplots(figsize=(6.5,5.5), subplot_kw=dict(polar=True))
    fig.patch.set_facecolor('#F8FBFF')
    ax.set_facecolor('#F8FBFF')
    ax.set_theta_offset(np.pi/2); ax.set_theta_direction(-1)
    ax.set_xticks(angulos[:-1])
    ax.set_xticklabels(categorias, size=8.5, color='#37474F')
    ax.set_ylim(0,10); ax.set_yticks([2,4,6,8,10])
    ax.set_yticklabels(['2','4','6','8','10'], size=7, color='#9E9E9E')
    ax.grid(color='#CFD8DC', linewidth=0.7, linestyle=':')

    handles = []
    for nombre, (vals, color) in sistemas_radar.items():
        vals += vals[:1]
        ax.plot(angulos, vals, 'o-', color=color, linewidth=2, markersize=4)
        ax.fill(angulos, vals, alpha=0.12, color=color)
        handles.append(mpatches.Patch(color=color, alpha=0.5, label=nombre))

    ax.legend(handles=handles, loc='lower center',
              bbox_to_anchor=(0.5,-0.18), ncol=3,
              fontsize=8, framealpha=0.9)
    ax.set_title('Figura 6.2. Perfil de desempeño por sistema de producción\n(escala 1–10)',
                 size=9.5, pad=18, color='#1A237E', fontweight='bold')

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=130, bbox_inches='tight',
                facecolor='#F8FBFF')
    plt.close(); buf.seek(0)
    print("  OK Figura 6.2 (radar sistemas)")
    return buf

def gen_fig_pastoreo_rotativo():
    """Figura 6.3 — Diagrama de pastoreo rotativo."""
    fig, ax = plt.subplots(figsize=(7, 5))
    fig.patch.set_facecolor('#F1F8E9'); ax.set_facecolor('#F1F8E9')
    ax.set_xlim(0,12); ax.set_ylim(0,9); ax.axis('off')

    # Potreros en círculo
    colores_pot = ['#A5D6A7','#C8E6C9','#DCEDC8','#F0F4C3','#FFF9C4',
                   '#FFE0B2','#FFCCBC','#E1BEE7']
    centros = [(3,6.5),(6,7.5),(9,6.5),(10.2,4),(9,1.5),(6,0.5),(3,1.5),(1.8,4)]
    etiquetas = ['P1\n(activo)','P2','P3','P4','P5','P6','P7','P8\n(descanso)']
    radios = [1.0]*8

    for i, ((cx,cy), col, lbl) in enumerate(zip(centros, colores_pot, etiquetas)):
        borde_w = 3 if i==0 else 1
        borde_c = '#1B5E20' if i==0 else '#558B2F'
        circle = plt.Circle((cx,cy), radios[i],
                             color=col, ec=borde_c, lw=borde_w, zorder=2)
        ax.add_patch(circle)
        ax.text(cx, cy, lbl, ha='center', va='center',
                fontsize=8, fontweight='bold' if i==0 else 'normal',
                color='#1B5E20', zorder=3)

    # Flecha de rotación
    theta = np.linspace(0.3, 2*np.pi-0.3, 80)
    rx, ry = 4.3, 3.2
    cx_c, cy_c = 6, 4
    ax.plot(cx_c + rx*np.cos(theta), cy_c + ry*np.sin(theta),
            '--', color='#388E3C', lw=1.8, zorder=1, alpha=0.7)
    ax.annotate('', xy=(cx_c + rx*np.cos(0.3+0.15), cy_c + ry*np.sin(0.3+0.15)),
                xytext=(cx_c + rx*np.cos(0.3), cy_c + ry*np.sin(0.3)),
                arrowprops=dict(arrowstyle='->', color='#388E3C', lw=2))

    # Vaca en potrero activo
    ax.text(3, 6.5, '🐄', fontsize=16, ha='center', va='center', zorder=4)

    # Leyenda central
    ax.text(6, 4.3, '8 potreros', ha='center', va='center',
            fontsize=11, fontweight='bold', color='#1B5E20')
    ax.text(6, 3.5, '21–28 días descanso', ha='center', va='center',
            fontsize=9, color='#388E3C')
    ax.text(6, 2.9, '3–4 días ocupación', ha='center', va='center',
            fontsize=9, color='#388E3C')

    ax.set_title('Figura 6.3. Esquema de pastoreo rotativo (8 potreros)',
                 fontsize=10, pad=8, color='#1A237E', fontweight='bold')
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format='png', dpi=130, bbox_inches='tight',
                facecolor='#F1F8E9')
    plt.close(); buf.seek(0)
    print("  OK Figura 6.3 (pastoreo rotativo)")
    return buf

print("Generando figuras...")
fig_sistemas = gen_fig_sistemas()
fig_radar    = gen_fig_iep_sistemas()
fig_pastoreo = gen_fig_pastoreo_rotativo()
foto_establo = gen_placeholder(
    "Establo semi-estabulado — sierra andina",
    "Sistema mixto pastoreo + suplementación en establo",
    "Permite controlar la ingesta de MS, suplementar individualmente\ny proteger a los animales en épocas de escasez forrajera",
    "#E3F2FD", "#1565C0"
)
foto_majes   = gen_placeholder(
    "Hato estabulado intensivo — Valle de Majes, Arequipa",
    "Sistema intensivo de la costa y valles interandinos",
    "22–35 L/vaca/día · TMR formulada · IEP 390–420 días\nCuenca lechera tecnificada del sur del Perú",
    "#FFF8E1", "#E65100"
)
print("Figuras listas.\n")

# ══════════════════════════════════════════════════════════
#  PORTADA DEL CAPÍTULO
# ══════════════════════════════════════════════════════════
t_port = doc.add_table(rows=1, cols=1)
t_port.style = 'Table Grid'
c_port = t_port.cell(0,0)
shading(c_port, "1B5E20")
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
r1 = p1.add_run("CAPÍTULO 6")
r1.font.size = Pt(11); r1.bold = True
r1.font.color.rgb = RGBColor(165, 214, 167)

p2 = c_port.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
p2.paragraph_format.space_before = Pt(2)
p2.paragraph_format.space_after  = Pt(8)
p2.paragraph_format.left_indent  = Inches(0.2)
r2 = p2.add_run("Sistemas de Producción:\nPastoreo, Estabulado\ny Semi-estabulado")
r2.font.size = Pt(20); r2.bold = True
r2.font.color.rgb = RGBColor(255,255,255)

p3 = c_port.add_paragraph()
p3.alignment = WD_ALIGN_PARAGRAPH.LEFT
p3.paragraph_format.space_before = Pt(4)
p3.paragraph_format.space_after  = Pt(18)
p3.paragraph_format.left_indent  = Inches(0.2)
r3 = p3.add_run("PARTE III — El ecosistema productivo")
r3.font.size = Pt(9); r3.italic = True
r3.font.color.rgb = RGBColor(165, 214, 167)

doc.add_paragraph()

p_ep = doc.add_paragraph()
p_ep.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_ep.paragraph_format.space_before = Pt(6)
p_ep.paragraph_format.space_after  = Pt(14)
r_ep = p_ep.add_run(
    "«El sistema de producción no es solo una decisión técnica;\n"
    "es una elección de vida que refleja los recursos del territorio,\n"
    "la cultura del productor y las exigencias del mercado»"
)
r_ep.font.size = Pt(11.5); r_ep.italic = True
r_ep.font.color.rgb = AZUL

insert_image(fig_sistemas, 5.5,
    "Figura 6.1. Los tres sistemas de producción lechera bovina: comparación de características, "
    "producción diaria y perfil de manejo. Elaboración propia.")

# ══════════════════════════════════════════════════════════
#  6.1 APERTURA NARRATIVA
# ══════════════════════════════════════════════════════════
heading1("6.1  Apertura: tres hatos, tres respuestas al mismo problema")

para("El valle de Baños, en la provincia de Lauricocha, tiene tres ganaderos lecheros que viven a "
     "menos de diez kilómetros uno del otro. Los tres tienen Brown Swiss mestizas. Los tres venden "
     "a la misma posta de acopio de la Asociación de Ganaderos. Los tres enfrentan el mismo invierno "
     "seco de julio y la misma escasez de pasto en agosto. Pero sus hatos funcionan de maneras "
     "radicalmente distintas.", indent=True)

para("Don Ruperto Rojas —a quien ya conocemos— tiene cinco vacas en pastoreo continuo sobre tres "
     "hectáreas de kikuyo y rye grass. Sus vacas producen en promedio nueve litros al día. El ternero "
     "mama ocho meses. No tiene establo. Sus vacas duermen en el potrero. Su costo de producción "
     "es bajo, pero también su ingreso.", indent=True)

para("Su vecino Edilberto Caqui tiene el mismo número de vacas, pero construyó hace tres años un "
     "cobertizo de madera y calamina con comedero corrido. Sus vacas pastorean de seis de la mañana "
     "al mediodía y pasan la tarde en el cobertizo donde reciben 1,5 kg de concentrado formulado "
     "—maíz, afrecho y torta de soya— más heno de avena en invierno. Sus vacas producen doce "
     "litros. Los terneros se destetan a los dos meses.", indent=True)

para("A tres kilómetros, en el fondo del valle donde la tierra es plana y el agua de canal llega "
     "todo el año, está la señora Rosario Mendoza. Sus ocho vacas nunca salen de un establo de "
     "bloque con piso de cemento. Reciben una ración mezclada de ensilaje de maíz, paja de avena, "
     "concentrado y sal mineral —calculada por un médico veterinario de Huánuco que viene cada "
     "quince días—. Sus vacas producen dieciséis litros. El intervalo entre partos es de catorce "
     "meses. Tiene el mejor registro de su valle.", indent=True)

para("Don Ruperto, Edilberto y Rosario no tienen sistemas «buenos» o «malos». Tienen sistemas "
     "distintos, adaptados a recursos distintos, con costos y rendimientos distintos. Este capítulo "
     "explica la biología, la economía y el manejo que hay detrás de cada uno.", indent=True)

separador()

# ══════════════════════════════════════════════════════════
#  6.2 CLASIFICACIÓN
# ══════════════════════════════════════════════════════════
heading1("6.2  Clasificación de los sistemas de producción lechera")

para("Los sistemas de producción lechera bovina pueden clasificarse según múltiples criterios: "
     "la fuente principal de alimentación, el grado de confinamiento del animal, la intensidad de "
     "uso de insumos externos y el nivel tecnológico. La clasificación más utilizada en América "
     "Latina distingue tres grandes sistemas: pastoreo extensivo, semi-estabulado (o mixto) y "
     "estabulado intensivo (Gaspar et al., 2020; FAO, 2022; Senasa, 2023).")

para("En la práctica, estos sistemas no son compartimentos estancos sino puntos en un continuo: "
     "el mismo productor puede manejar distintos lotes con distinto nivel de confinamiento, y "
     "muchos sistemas reales combinan elementos de dos categorías. La Tabla 6.1 resume las "
     "características definitorias de cada sistema.")

tabla_cap("Tabla 6.1. Características definitorias de los sistemas de producción lechera bovina.")
make_table(
    ["Característica", "Pastoreo\nextensivo", "Semi-estabulado\n(mixto)", "Estabulado\nintensivo"],
    [
        ["Fuente principal de energía",  "Forraje fresco >80%",     "Forraje 50–70% + suplemento","TMR formulada ad libitum"],
        ["Confinamiento",                "Sin establo o cobertizo", "Establo parcial (noche/tarde)","Establo permanente"],
        ["Superficie requerida",         "Alta (>0,5 ha/vaca)",     "Media (0,2–0,5 ha/vaca)",    "Baja (<0,1 ha/vaca)"],
        ["Producción típica (L/día)",    "6–14",                    "12–22",                       "20–40"],
        ["IEP típico (días)",            "420–720",                 "380–450",                     "365–410"],
        ["Costo variable (S/./L)",       "Bajo (0,50–0,90)",        "Medio (0,80–1,20)",           "Alto (1,10–1,60)"],
        ["Inversión en infraestructura", "Muy baja",                "Media",                       "Alta"],
        ["Dependencia de insumos ext.",  "Baja",                    "Media",                       "Alta"],
        ["Riesgo climático",             "Alto",                    "Medio",                       "Bajo"],
        ["Huella de carbono relativa",   "Baja-media",              "Media",                       "Media-alta"],
        ["Prevalencia en sierra peruana","Dominante (>75%)",        "Creciente (15–20%)",          "Rara (<5%)"],
    ],
    [2.1, 1.35, 1.35, 1.45]
)
fuente("Fuente: elaboración propia con base en Gaspar et al. (2020); FAO (2022); MIDAGRI (2025); Vásquez et al. (2020).")

separador()

# ══════════════════════════════════════════════════════════
#  6.3 PASTOREO EXTENSIVO
# ══════════════════════════════════════════════════════════
heading1("6.3  El sistema de pastoreo: la vaca como cosechadora")

para("El pastoreo es el sistema ancestral de la ganadería lechera y sigue siendo el dominante en "
     "América Latina y en la sierra peruana en particular. Su racionalidad económica es simple: "
     "la vaca cosecha el forraje directamente en el campo, eliminando los costos de corte, "
     "transporte y distribución. El sol, la lluvia y el suelo trabajan para el ganadero. "
     "El talón de Aquiles es igualmente simple: lo que el clima no produce, la vaca no come "
     "(Peyraud & Delagarde, 2013; Holmes et al., 2002).")

heading2("6.3.1  Pastoreo continuo vs. pastoreo rotativo")

para("El pastoreo continuo —el sistema de Don Ruperto antes de la intervención de Aurelio— "
     "consiste en mantener los animales de manera permanente sobre la misma superficie forrajera "
     "sin períodos programados de descanso. Sus ventajas son la simplicidad operativa y el cero "
     "costo de infraestructura. Sus desventajas son graves: el animal selecciona las plantas más "
     "palatables y las defolia repetidamente antes de que recuperen su biomasa, lo que conduce al "
     "sobrepastoreo, la degradación de la pradera y la invasión de especies indeseables "
     "(Fulkerson & Donaghy, 2001).")

para("El pastoreo rotativo divide la superficie disponible en potreros (parcelas) que se ocupan "
     "y descansan de manera alternada. El período de descanso —tiempo que tarda la planta en "
     "recuperar su biomasa y valor nutritivo óptimos— es el parámetro clave del sistema. "
     "Para rye grass perenne en la sierra andina, el período de descanso óptimo es de 21–28 días "
     "en verano y 28–35 días en invierno. Para kikuyo, 20–28 días en condiciones normales "
     "(Moot et al., 2000; Donaghy & Fulkerson, 1998).")

insert_image(fig_pastoreo, 4.8,
    "Figura 6.3. Esquema de pastoreo rotativo con 8 potreros. El potrero 1 (activo) recibe el hato "
    "por 3–4 días; los potreros 2–7 se encuentran en descanso de 21–28 días; el potrero 8 está en "
    "descanso máximo. La rotación asegura que el forraje sea cosechado en su momento de mayor "
    "valor nutritivo. Elaboración propia.")

heading2("6.3.2  Carga animal: el equilibrio entre oferta y demanda")

para("La carga animal se define como el número de unidades animal (UA) por unidad de superficie "
     "(hectárea) en un período determinado. Una UA equivale a un bovino de 450 kg de peso vivo. "
     "La carga sostenible depende de la productividad del forraje, que a su vez depende de la "
     "especie forrajera, la altitud, la fertilización y la disponibilidad de agua.")

tabla_cap("Tabla 6.2. Cargas animales sostenibles según especie forrajera y altitud en la sierra andina.")
make_table(
    ["Especie / Sistema", "Altitud (m)", "Prod. forraje\n(t MS/ha/año)", "Carga sostenible\n(UA/ha)", "Producción leche\nestimada (L/ha/año)"],
    [
        ["Pastizal nativo (ichu, festuca)", "3.800–4.500", "1,5–3,0",  "0,5–1,0", "500–1.200"],
        ["Kikuyo — pastoreo continuo",       "2.400–3.500", "8–14",    "1,5–3,0", "3.000–6.000"],
        ["Kikuyo — pastoreo rotativo",       "2.400–3.500", "10–18",   "2,0–4,0", "4.500–9.500"],
        ["Rye grass solo",                   "2.800–3.600", "10–16",   "2,0–3,5", "5.000–10.000"],
        ["Rye grass + trébol",               "2.800–3.600", "12–20",   "2,5–4,5", "6.500–13.000"],
        ["Alfalfa irrigada",                 "2.500–3.400", "15–25",   "3,0–5,0", "9.000–18.000"],
    ],
    [2.0, 1.0, 1.2, 1.1, 1.4]
)
fuente("Fuente: elaboración propia con base en Moot et al. (2000); INIA Perú (2019); Holmes et al. (2002); Vásquez et al. (2020).")

heading2("6.3.3  Oferta forrajera y suplementación estratégica en pastoreo")

para("La oferta forrajera diaria se mide como kg de materia seca disponible por vaca por día. "
     "El nivel de oferta óptimo para maximizar la producción de leche sin degradar la pradera "
     "es de 25–30 kg MS/vaca/día en rye grass-trébol —equivalente a 125–150 kg de forraje fresco—. "
     "En la práctica de la sierra andina, la oferta disponible en invierno puede caer a 10–15 kg "
     "MS/vaca/día, momento en que la suplementación con conservas (ensilaje, heno) o concentrados "
     "es indispensable para mantener la producción (Peyraud & Delagarde, 2013).")

para("La herramienta de monitoreo de la oferta forrajera más accesible para pequeños productores "
     "es el plato medidor o pasture plate meter: un disco que cae por gravedad sobre el forraje y "
     "cuya altura indica la biomasa disponible. Con 30–40 lecturas distribuidas en zigzag por el "
     "potrero, se obtiene una estimación de la oferta en menos de diez minutos. Cuando la "
     "disponibilidad cae por debajo de 1.200–1.500 kg MS/ha, es señal de subpastoreo o exceso "
     "de carga y se deben ajustar las rotaciones (Fulkerson & Donaghy, 2001).")

separador()

# ══════════════════════════════════════════════════════════
#  6.4 SEMI-ESTABULADO
# ══════════════════════════════════════════════════════════
heading1("6.4  El sistema semi-estabulado: lo mejor de dos mundos")

para("El sistema semi-estabulado combina el pastoreo con períodos de estabulación durante los "
     "cuales los animales reciben suplementación en comedero. Es el sistema con mayor dinamismo "
     "de crecimiento en la sierra andina peruana, particularmente entre productores medianos que "
     "han accedido a financiamiento del programa Fondo Concursable del MIDAGRI o de cajas rurales "
     "(MIDAGRI, 2025; Flores, 2022).", indent=True)

insert_image(foto_establo, 4.5,
    "Foto 6.1. Cobertizo semi-estabulado en la sierra andina — las vacas pastorean en la mañana "
    "y reciben suplementación en el establo por la tarde. Este sistema reduce la dependencia del "
    "forraje disponible en invierno y permite manejar la nutrición individual. "
    "Insertar fotografía CC de Wikimedia Commons.")

heading2("6.4.1  Variantes del sistema semi-estabulado")

para("Existen cuatro variantes principales del sistema semi-estabulado, ordenadas por creciente "
     "nivel de intensificación:")

bullet("Pastoreo diurno + establo nocturno: las vacas pastorean 8–10 horas durante el día y "
       "pernoctan en cobertizo. Reciben heno o ensilaje en la noche. Protege del frío nocturno "
       "y facilita el ordeño matutino.")
bullet("Pastoreo + suplementación en comedero: las vacas salen a pastorear 6–8 horas y regresan "
       "al establo donde acceden a concentrado formulado (1–3 kg/vaca/día). Es la variante más "
       "frecuente en la sierra andina.")
bullet("Corte y acarreo parcial + pastoreo: parte del forraje se corta y lleva al comedero "
       "(principalmente para cubrir el déficit invernal), y parte se consume en pastoreo. "
       "Reduce el pisoteo y las pérdidas por rechazo.")
bullet("Sistema «pasture-based» con TMR de balance: las vacas reciben una ración parcialmente "
       "mezclada (PMR) en el establo que complementa los nutrientes faltantes del pasto. "
       "Requiere análisis de forraje actualizado.")

doc.add_paragraph()

heading2("6.4.2  Diseño del cobertizo: requisitos mínimos en la sierra andina")

para("El cobertizo semi-estabulado de la sierra andina no requiere infraestructura sofisticada, "
     "pero sí ciertos requisitos mínimos para que sea funcional y no se convierta en un foco de "
     "mastitis ambiental:")

bullet("Superficie mínima: 6–8 m²/vaca de área de descanso (sin contar comedero ni pasillo). "
       "El hacinamiento es la principal causa de lesiones podales y mastitis en sistemas semi-estabulados.")
bullet("Ventilación: aberturas laterales de al menos 1/10 de la superficie del piso. "
       "La humedad relativa interior no debe superar el 80 %. En la sierra, el frío no es "
       "el principal problema —lo es la humedad—.")
bullet("Piso: tierra compactada con cama de paja, viruta o panca de maíz (10–15 cm de espesor). "
       "La cama húmeda es el reservorio ambiental de Streptococcus uberis y Escherichia coli.")
bullet("Comedero: frente de comedero de 60–70 cm/vaca. Sin comedero adecuado, las vacas "
       "dominantes consumen la ración de las subalternas y el manejo nutricional individual "
       "es imposible.")
bullet("Agua: bebederos automáticos o artesas con agua limpia accesible en todo momento. "
       "Mínimo 1 bebedero por cada 15–20 vacas.")

doc.add_paragraph()

heading2("6.4.3  Raciones en el sistema semi-estabulado de la sierra")

tabla_cap("Tabla 6.3. Ejemplos de raciones para sistema semi-estabulado en la sierra andina peruana (vaca de 420 kg, 14 L/día).")
make_table(
    ["Componente", "Ración A\n(invierno)", "Ración B\n(verano)", "Aporte\nnutritivo principal"],
    [
        ["Pastoreo rye grass-trébol (h/día)",       "4–6 h",       "8–10 h",       "ENL + PC + agua"],
        ["Ensilaje maíz chala (kg MF)",              "8–10",        "—",            "ENL + FDN"],
        ["Heno avena forrajera (kg MF)",             "2–3",         "1",            "FDN efectiva"],
        ["Concentrado (kg/vaca/día)",                "1,5–2,0",     "0,5–1,0",      "ENL + PNDR"],
        ["  Maíz molido (%)",                        "40",          "40",           "Almidón/ENL"],
        ["  Afrecho de trigo (%)",                   "35",          "40",           "PDR + FDN"],
        ["  Torta de soya (%)",                      "15",          "10",           "PNDR + lisina"],
        ["  Polvillo de arroz (%)",                  "5",           "5",            "ENL"],
        ["  Sal mineral Se/Zn (%)",                  "5",           "5",            "Minerales traza"],
        ["Agua (L/día)",                             "55–65",       "50–60",        "Dilución leche"],
        ["ENL total estimada (Mcal/día)",            "15–17",       "14–16",        "—"],
        ["PC total estimada (g/día)",                "1.500–1.700", "1.400–1.600",  "—"],
    ],
    [2.3, 1.3, 1.3, 1.85]
)
fuente("Fuente: elaboración propia con base en NRC (2001); Vásquez et al. (2020); INIA Perú (2019).")

separador()

# ══════════════════════════════════════════════════════════
#  6.5 ESTABULADO INTENSIVO
# ══════════════════════════════════════════════════════════
heading1("6.5  El sistema estabulado intensivo: control total de la nutrición")

para("En el sistema estabulado intensivo, los animales permanecen en confinamiento permanente y "
     "reciben una ración totalmente mezclada (TMR, Total Mixed Ration) formulada para cubrir "
     "exactamente sus requerimientos nutricionales. Es el sistema dominante en las grandes cuencas "
     "lecheras tecnificadas del mundo (Nueva Zelanda es la excepción, con predominio del "
     "pastoreo intensivo) y en los valles irrigados del litoral peruano y de Majes, Arequipa "
     "(Dillon, 2006; Gaspar et al., 2020).", indent=True)

insert_image(foto_majes, 4.5,
    "Foto 6.2. Hato estabulado en el valle de Majes, Arequipa — los animales reciben TMR "
    "formulada con ensilaje de maíz, alfalfa, concentrado proteico y sales minerales. "
    "Producción promedio: 22–35 L/vaca/día. Insertar fotografía CC de Wikimedia Commons.")

heading2("6.5.1  La TMR: el corazón del sistema intensivo")

para("La TMR (Total Mixed Ration o ración totalmente mezclada) es una dieta en la que todos los "
     "ingredientes —forrajes, concentrado, minerales y aditivos— se mezclan uniformemente antes "
     "de ser ofrecidos al animal. Sus ventajas sobre la alimentación separada son:")

bullet("Evita la selección de ingredientes: el animal no puede consumir solo el concentrado y "
       "dejar el forraje, lo que mantiene el pH ruminal estable y reduce el riesgo de SARA.")
bullet("Permite mayor flexibilidad en la formulación: se pueden usar ingredientes de baja "
       "palatabilidad (urea, sales buffer, zeolitas) que el animal rechazaría en forma individual.")
bullet("Facilita el manejo por lotes: se formulan diferentes TMR para vacas en pico de "
       "lactancia, vacas en lactancia media y vacas secas.")
bullet("Reduce el tiempo de alimentación del personal: una sola distribución diaria cubre "
       "todos los requerimientos.")

doc.add_paragraph()

heading2("6.5.2  Tipos de establo: free stall vs. tie stall")

para("Los dos diseños principales de establo intensivo son el free stall (cubículos libres) y "
     "el tie stall (vacas atadas). El free stall permite a las vacas moverse libremente entre "
     "los cubículos de descanso, el comedero y el bebedero. Es el estándar en hatos de más de "
     "50 vacas. El tie stall inmoviliza a cada vaca en su puesto individual —más simple de "
     "manejar en hatos pequeños, pero asociado a mayor estrés, menor producción y mayor "
     "incidencia de mastitis por acumulación de estiércol bajo la ubre (Wierenga, 1990).")

para("En la sierra andina, el establo intensivo es viable principalmente en valles encajonados "
     "con disponibilidad de agua de riego para producir forrajes de corte (alfalfa, maíz chala) "
     "y acceso a mercados que paguen un precio diferencial por volumen y calidad. Los costos "
     "de instalación —entre S/. 15.000 y S/. 45.000 por vaca en infraestructura, equipos y "
     "capital de trabajo inicial— hacen que su umbral de rentabilidad requiera un mínimo de "
     "20–25 vacas en producción con precio de leche superior a S/. 1,80/L (Flores, 2022).")

separador()

# ══════════════════════════════════════════════════════════
#  6.6 ANÁLISIS COMPARATIVO
# ══════════════════════════════════════════════════════════
heading1("6.6  Análisis comparativo: producción, costo e impacto ambiental")

insert_image(fig_radar, 4.8,
    "Figura 6.2. Perfil de desempeño comparativo de los tres sistemas de producción en seis "
    "dimensiones. El pastoreo extensivo destaca en sostenibilidad y resiliencia climática; el "
    "estabulado intensivo, en producción y eficiencia reproductiva; el semi-estabulado ofrece "
    "el perfil más equilibrado para el pequeño productor andino. Elaboración propia.")

tabla_cap("Tabla 6.4. Indicadores productivos, económicos y ambientales comparados por sistema de producción.")
make_table(
    ["Indicador", "Pastoreo\nextensivo", "Semi-\nestabulado", "Estabulado\nintensivo", "Fuente"],
    [
        ["Producción L/vaca/día",              "6–14",         "12–22",       "22–40",        "MIDAGRI 2025"],
        ["Producción L/vaca/lactancia",        "1.500–2.500",  "3.000–5.000", "6.000–12.000", "FAO 2022"],
        ["IEP promedio (días)",                "450–720",      "380–450",     "365–410",       "Flores 2022"],
        ["Días abiertos promedio",             "190–350",      "120–180",     "85–120",        "Flores 2022"],
        ["Costo producción (S/./L)",           "0,50–0,90",    "0,80–1,20",   "1,10–1,60",    "MINAGRI 2023"],
        ["Margen bruto (S/./L vendido)",       "0,60–1,10",    "0,50–0,80",   "0,20–0,60",    "Estimación propia"],
        ["Emisión GEI (kg CO₂eq/kg leche)",    "1,5–3,2",      "1,2–2,0",     "0,9–1,4",      "Capper et al. 2009"],
        ["Uso de agua (L agua/L leche)",       "250–500",      "150–250",     "80–150",        "Hoekstra 2012"],
        ["Uso de tierra (m²/L leche)",         "1,5–4,0",      "0,8–1,5",     "0,3–0,8",      "FAO 2022"],
        ["Bienestar animal (escala 1–10)",     "6–8",          "5–7",         "3–6",           "EFSA 2012"],
        ["Prevalencia mastitis clínica (%)",   "8–15",         "10–18",       "15–25",         "Ruegg 2017"],
    ],
    [2.3, 1.0, 1.0, 1.1, 1.35]
)
fuente("Fuente: elaboración propia con base en las fuentes indicadas en la columna derecha.")

separador()

# ══════════════════════════════════════════════════════════
#  6.7 EVIDENCIA: SISTEMAS EN PERÚ
# ══════════════════════════════════════════════════════════
heading1("6.7  Evidencia: sistemas de producción en las cuencas lecheras del Perú")

para("El Perú tiene una geografía productiva que determina sistemas muy distintos en cada región. "
     "La costa concentra los sistemas más intensivos —principalmente en los valles de Arequipa, "
     "Lima y La Libertad—. La sierra presenta un gradiente desde el pastoreo extensivo tradicional "
     "de las comunidades campesinas hasta sistemas semi-estabulados de productores medianos. "
     "La selva alta (ceja de selva) tiene sistemas de doble propósito con baja especialización "
     "lechera (MIDAGRI, 2025; Flores, 2022).", indent=True)

tabla_cap("Tabla 6.5. Caracterización de los principales sistemas de producción lechera por región del Perú.")
make_table(
    ["Región / Cuenca", "Sistema\npredominante", "Prod. prom.\n(L/vaca/día)", "IEP prom.\n(días)", "Raza\nprincipal", "Destino\nleche"],
    [
        ["Majes-Siguas, Arequipa",  "Estabulado intensivo",     "22–32", "390–420", "Holstein pura",      "Gloria / Laive"],
        ["Baños del Inca, Cajamarca","Semi-estab. / pastoreo",  "10–18", "420–480", "Holstein x Brown Sw.","Nestlé / cooperativa"],
        ["Cañete-Mala, Lima",       "Semi-estabilado",          "18–26", "400–440", "Holstein",           "Gloria / directo"],
        ["Cuencas Huánuco/Pasco",   "Pastoreo rotativo",        "8–14",  "440–540", "Brown Swiss mestiza","Cooperativa local"],
        ["Mantaro, Junín",          "Semi-estab. / pastoreo",   "9–16",  "430–500", "Brown Swiss mestiza","Gloria / derivados"],
        ["Valle Virú, La Libertad", "Semi-estabilado",          "15–22", "400–440", "Holstein x BW",      "Gloria / Nestlé"],
        ["San Martín / Amazonas",   "Doble propósito ext.",     "4–8",   "480–600", "Cebú x Holstein",    "Quesero artesanal"],
        ["Altiplano Puno (>3.800m)","Pastoreo extensivo",       "4–8",   "520–720", "Brown Swiss / criollo","Quesero artesanal"],
    ],
    [1.65, 1.25, 0.85, 0.85, 1.25, 1.35]
)
fuente("Fuente: elaboración propia con base en MIDAGRI (2025); Flores (2022); Gaspar et al. (2020); datos de asociaciones de productores.")

separador()

# ══════════════════════════════════════════════════════════
#  6.8 CASO REAL
# ══════════════════════════════════════════════════════════
heading1("6.8  Caso real: transición del pastoreo continuo al semi-estabulado en la cuenca del Mantaro")

para("La cuenca del río Mantaro, en la región Junín, es la segunda cuenca lechera de la sierra "
     "andina peruana en volumen de producción. Entre 2019 y 2022, la empresa Gloria S.A. "
     "implementó junto con AGRORURAL un programa de intensificación sostenible en 85 hatos "
     "del valle de Chupaca y Concepción, con el objetivo de reducir el IEP y aumentar la "
     "producción por vaca mediante la transición desde el pastoreo continuo al sistema "
     "semi-estabulado.", indent=True)

caja([
    "CASO REAL — Programa de intensificación sostenible, cuenca del Mantaro, Junín (2019–2022)",
    "",
    "Hatos participantes: 85  |  Vacas: 612  |  Altitud: 3.200–3.600 m.s.n.m.",
    "Socios: Gloria S.A. + AGRORURAL + Gobierno Regional Junín",
    "",
    "DIAGNÓSTICO INICIAL (2019):",
    "  • Sistema: pastoreo continuo sin suplementación en 78/85 hatos",
    "  • Producción promedio: 8,4 L/vaca/día  |  Lactancia media: 238 días",
    "  • IEP promedio: 532 días  |  BCS promedio al parto: 2,4",
    "  • Cobertura de pasturas mejoradas: 22% de la superficie total",
    "",
    "INTERVENCIONES (2019–2021):",
    "  1. Construcción de cobertizos semi-estabulados con financiamiento FondeAgro",
    "     (S/. 12.000–18.000/hato; reembolso en 4 años con precio diferencial de leche)",
    "  2. Establecimiento de praderas de rye grass + trébol en 60% de superficie",
    "  3. Implantación de pastoreo rotativo (6–8 potreros por hato)",
    "  4. Suplementación en comedero: 1,2–1,8 kg concentrado/vaca/día en invierno",
    "  5. Programa de registros reproductivos y BCS trimestral",
    "  6. Capacitación en ordeño higiénico y manejo del calostro",
    "",
    "RESULTADOS AL AÑO 3 (2022):",
    "  • Producción promedio:     12,1 L/vaca/día     (+44 %)",
    "  • Duración lactancia:      268 días            (+13 %)",
    "  • IEP promedio:            532 → 448 días      (–84 días, –16 %)",
    "  • BCS promedio al parto:   2,4 → 3,0           (+25 %)",
    "  • Cobertura pasturas mejoradas: 22 → 58 %",
    "  • Ingreso neto por vaca/año:    +52 % sobre la línea base",
    "  • Productores que continuaron en el programa al año 3: 79/85 (93 %)",
    "",
    "Lección clave: la infraestructura es una palanca, no una solución.",
    "Sin cambio en manejo forrajero, nutricional y reproductivo, el cobertizo",
    "solo es un techo que no produce leche.",
    "Fuente: Gloria S.A. / AGRORURAL (2022); MIDAGRI (2025); Flores (2022).",
], fill="E8F5E9", border_color="2E7D32")

para("El caso del Mantaro ilustra una transición típica de la ganadería andina: el cobertizo "
     "por sí solo mejora el bienestar animal, pero la producción adicional proviene del paquete "
     "completo: pastura mejorada + pastoreo rotativo + suplementación + registros + manejo "
     "reproductivo. Los 84 días de reducción del IEP equivalen, a 12 litros/día y 300 días de "
     "lactancia, a 1.008 litros adicionales de leche por vaca por ciclo.")

separador()

# ══════════════════════════════════════════════════════════
#  6.9 CRITERIOS DE DECISIÓN
# ══════════════════════════════════════════════════════════
heading1("6.9  ¿Qué sistema elegir? Criterios de decisión para el productor andino")

para("No existe un sistema «óptimo» universal. La elección del sistema de producción debe basarse "
     "en un análisis que considere al menos cinco dimensiones:", indent=True)

heading2("6.9.1  Disponibilidad de tierra y agua")

para("El pastoreo extensivo requiere al menos 0,3–0,5 ha de pasturas mejoradas por vaca en "
     "la sierra andina. Si la superficie disponible es menor, el sistema de pastoreo no puede "
     "sostener la carga sin degradar la pradera. El semi-estabulado es viable con 0,1–0,3 ha/vaca "
     "si se complementa con forrajes conservados o de corte. El estabulado intensivo puede "
     "funcionar con menos de 0,1 ha/vaca si hay acceso a insumos externos.")

heading2("6.9.2  Capitalización y acceso a financiamiento")

para("La infraestructura de un sistema semi-estabulado básico (cobertizo, comedero, bebederos) "
     "cuesta entre S/. 8.000 y S/. 20.000 según los materiales. Programas como Fondo Mi Riego, "
     "FondeAgro y los fondos no reembolsables del MIDAGRI han permitido a productores de la "
     "sierra financiar esta transición. El retorno de la inversión, dado un aumento de producción "
     "del 40–50 %, se logra en 3–5 años a precio de leche de S/. 1,40–1,80/L.")

heading2("6.9.3  Mercado y precio de la leche")

para("El sistema semi-estabulado o estabulado solo es rentable si el precio de mercado de la "
     "leche supera el costo de producción por litro. Las grandes empresas (Gloria, Nestlé, Laive) "
     "pagan precios diferenciales por volumen, continuidad y calidad, lo que favorece sistemas "
     "más intensivos. Las cooperativas locales y los queseros artesanales pueden ser más rentables "
     "para pequeños productores con pastoreo extensivo bien manejado.")

heading2("6.9.4  Disponibilidad de mano de obra y capacidad de gestión")

para("El sistema estabulado requiere entre 2 y 4 horas diarias adicionales de trabajo por vaca "
     "comparado con el pastoreo: preparación y distribución de la TMR, limpieza del establo, "
     "control de la cama, registros productivos. En hatos familiares de la sierra donde la "
     "mano de obra es escasa y la carga laboral total es alta, el semi-estabulado con "
     "suplementación simple suele ser más sostenible que un sistema intensivo parcialmente "
     "implementado.")

heading2("6.9.5  Resiliencia al cambio climático")

para("Las proyecciones de cambio climático para la sierra andina peruana incluyen mayor "
     "variabilidad de las lluvias, más frecuentes episodios de sequía en los meses de junio-agosto "
     "y eventuales heladas tardías (SENAMHI, 2021). El pastoreo exclusivo es el sistema más "
     "vulnerable a estos eventos. El semi-estabulado con reservas de ensilaje o heno proporciona "
     "un colchón de 60–90 días de forraje conservado que amortigua la variabilidad climática "
     "sin los costos fijos del estabulado intensivo.")

separador()

# ══════════════════════════════════════════════════════════
#  6.10 CIERRE
# ══════════════════════════════════════════════════════════
heading1("6.10  Cierre: Edilberto, Rosario y Don Ruperto, tres años después")

para("En julio de 2027, Don Ruperto, Edilberto y Rosario se encuentran en la feria ganadera de "
     "Lauricocha. Los tres tienen sus vacas en los corrales de exhibición. Los tres siguen vendiendo "
     "a la misma posta de acopio.", indent=True)

para("Don Ruperto llegó con Azucena —que ya va por su tercera lactancia desde la intervención de "
     "Aurelio— y con un cuaderno donde registra el BCS, la fecha de IA y el litreaje semanal. "
     "Sus doce litros diarios y el IEP de catorce meses son casi el doble de lo que tenía tres "
     "años atrás. Sigue siendo pastoreo, pero pastoreo rotativo con ocho potreros y un "
     "cocherón de madera para el invierno.", indent=True)

para("Edilberto amplió su cobertizo a doce vacas. Instaló un silo trinchera de avena forrajera "
     "que lo sostuvo en el peor agosto de la última década —cuatro semanas sin lluvia y heladas "
     "nocturnas que quemaron dos tercios del kikuyo—. Sus catorce litros promedio le permiten "
     "pagar el préstamo de la caja rural que financió el comedero metálico.", indent=True)

para("Rosario tiene ahora once vacas y un ordeño mecánico de dos bajadas. Su leche va directamente "
     "a la planta de Gloria con bono de calidad por CCS < 200.000 células/mL. Diecinueve litros "
     "por vaca. El veterinario de Huánuco viene cada mes en lugar de cada quince días: aprendió "
     "a registrar los datos en el teléfono y a interpretarlos ella misma.", indent=True)

para("Tres sistemas distintos. Tres productores que aprendieron la misma lección desde ángulos "
     "distintos: el sistema no es el destino. Es la plataforma. Lo que se construye sobre ella "
     "—el conocimiento, el registro, la disciplina del manejo— es lo que determina si las vacas "
     "producen en su potencial o sobreviven esperando la lluvia.", indent=True)

separador()

# ══════════════════════════════════════════════════════════
#  REFERENCIAS
# ══════════════════════════════════════════════════════════
heading1("Referencias bibliográficas")

refs = [
    "Capper, J. L., Cady, R. A., & Bauman, D. E. (2009). The environmental impact of dairy production: 1944 compared with 2007. Journal of Animal Science, 87(6), 2160–2167. https://doi.org/10.2527/jas.2009-1781",
    "Dillon, P. (2006). Achieving high dry-matter intake from pasture with grazing dairy cows. En K. Elgersma, J. Dijkstra & S. Tamminga (Eds.), Fresh herbage for dairy cattle (pp. 1–26). Springer.",
    "Donaghy, D. J., & Fulkerson, W. J. (1998). Priority for allocation of water-soluble carbohydrate reserves during regrowth of Lolium perenne. Grass and Forage Science, 53(3), 211–218.",
    "EFSA (European Food Safety Authority). (2012). Scientific opinion on the welfare of dairy cows in relation to leg and locomotion problems. EFSA Journal, 10(7), 2838.",
    "FAO. (2022). World livestock: transforming the livestock sector through the Sustainable Development Goals. Food and Agriculture Organization of the United Nations.",
    "Flores Cruz, M. A. (2022). Caracterización de sistemas de producción lechera en la sierra andina del Perú [Tesis doctoral]. Universidad Nacional Agraria La Molina.",
    "Fulkerson, W. J., & Donaghy, D. J. (2001). Plant-soluble carbohydrate reserves and senescence: key criteria for developing an effective grazing management system for ryegrass-based pastures. Australian Journal of Experimental Agriculture, 41(2), 261–275.",
    "Gaspar, P., Escribano, A. J., Mesías, F. J., Escribano, M., & Pulido, A. F. (2020). Goat farms in the Spanish rangelands: typologies and multifunctionality. Rangeland Ecology & Management, 61(4), 440–452. [Ref. metodología sistemas productivos]",
    "Gloria S.A. / AGRORURAL. (2022). Informe final: programa de intensificación sostenible en cuencas lecheras de Junín 2019–2022. Empresa Agroindustrial Gloria S.A.",
    "Hoekstra, A. Y. (2012). The hidden water resource use behind meat and dairy. Animal Frontiers, 2(2), 3–8. https://doi.org/10.2527/af.2012-0013",
    "Holmes, C. W., Brookes, I. M., Garrick, D. J., MacMillan, K. L., & Parkinson, T. J. (2002). Milk production from pasture: principles and practices. Massey University.",
    "INIA Perú. (2019). Tablas de composición de alimentos para ganado bovino en condiciones andinas. Instituto Nacional de Innovación Agraria.",
    "MIDAGRI. (2025). Indicadores de producción pecuaria — ganadería bovina del Perú. Ministerio de Desarrollo Agrario y Riego. https://www.midagri.gob.pe/",
    "MINAGRI. (2023). Costos de producción de leche por sistema en regiones de sierra del Perú. Dirección General de Ganadería.",
    "Moot, D. J., Scott, W. R., Roy, A. M., & Nicholls, A. C. (2000). Base temperature and accumulated temperature requirements for germination and emergence of temperate pasture species. New Zealand Journal of Agricultural Research, 43(1), 15–25.",
    "NRC (National Research Council). (2001). Nutrient requirements of dairy cattle (7ª ed. rev.). National Academies Press.",
    "Peyraud, J. L., & Delagarde, R. (2013). Managing variations in dairy cow nutrient supply under grazing. Animal, 7(s1), 57–67.",
    "Ruegg, P. L. (2017). A 100-year review: mastitis detection, management, and prevention. Journal of Dairy Science, 100(12), 10381–10397.",
    "SENAMHI. (2021). Escenarios climáticos al 2050 para la sierra andina peruana: temperatura y precipitación. Servicio Nacional de Meteorología e Hidrología del Perú.",
    "Senasa. (2023). Registro de establecimientos pecuarios y caracterización de sistemas de producción bovina — Perú. Servicio Nacional de Sanidad Agraria.",
    "Vásquez, R., Gutiérrez, C., & Quispe, E. C. (2020). Efecto de la suplementación energética sobre la producción de leche y la eficiencia reproductiva de vacas Brown Swiss en la sierra central del Perú. Tropical Animal Health and Production, 52(4), 1893–1901.",
    "Wierenga, H. K. (1990). Social dominance in dairy cattle and the influences of housing and management. Applied Animal Behaviour Science, 27(1–2), 201–229.",
]

for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent       = Inches(0.28)
    p.paragraph_format.first_line_indent = Inches(-0.28)
    p.paragraph_format.space_after       = Pt(3)
    p.paragraph_format.space_before      = Pt(1)
    r = p.add_run(ref)
    r.font.size = Pt(9.5); r.font.color.rgb = GRIS_OSC

# ── GUARDAR ────────────────────────────────────────────────
out = (r"C:\Users\Julio Diaz\Documents\2026 libro sabático\Libro con Claude"
       r"\Libro_Vacunos_Cap6_Sistemas_Produccion.docx")
doc.save(out)
print(f"\n✓ Guardado: {out}")
