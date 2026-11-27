"""
cartas.py — Cartas de futuro (proyecto final de HIA).

cartas.yaml -> salida/Cartas_futuro.pptx (formas nativas editables, A4 apaisado, cartas a tamaño real)
            -> salida/tirador.html     (tiradas: completa, palanca, sacudida; sin conexión)
            -> revision/lamina-NN.png + contactos.png (render con PowerPoint)

Diseño v2 (2026-11-27):
- COLOR = TIPO (tendencia, emergente, ruptura): banda superior y borde. Es lo que se separa en montones.
- SÍMBOLO DEL PIE = ÁMBITO (planeta y vida, sociedad, técnica y materia), con su nombre.
- Cono de futuros en la banda: cuántos arcos están encendidos = distancia al presente (1, 2, 3).
- Fondo blanco: solo banda, borde y glifo llevan tinta de color.
Los glifos se escriben una vez (caja 0-100, y hacia abajo) y se dibujan con dos plumas: PowerPoint y SVG.

Uso: python cartas.py
"""
import base64
import io
import json
import math
import sys
from pathlib import Path

import yaml
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Mm, Pt

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))                     # copia independiente (repositorio): medir.py y render.py al lado
if len(AQUI.parents) > 4:                           # dentro de Lecturer: el motor de diapositivas
    sys.path.insert(1, str(AQUI.parents[4] / "biblioteca" / "diapos"))
import medir  # noqa: E402
from render import contactos  # noqa: E402

TINTA = "1B1D21"
TEXTO = "3D4046"
GRIS = "6B6F76"
APAGADO = "D9D6CF"
PAPEL = "F2EFE8"
BLANCO = "FFFFFF"
FUENTE = "Aptos"
W, H = 63.0, 88.0      # carta, mm
BANDA = 10.5           # alto de la banda de tipo, mm
BORDE = 1.1            # grosor del borde, mm
TRAZO_U = 3.8          # grosor del trazo del glifo, en unidades de la caja 0-100
P_G, P_M, P_S = 6.5, 4.5, 3.0   # tres tamaños de punto para todo el mazo
MM_PT = 0.3528


def rgb(h):
    return RGBColor.from_string(h)


def mezcla(a, b, t):
    ca, cb = [int(a[i:i + 2], 16) for i in (0, 2, 4)], [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(ca, cb))


def sin_estilo(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


# ================================================================ plumas
class PlumaPPTX:
    """Dibuja la caja 0-100 de un glifo en una lámina, en (x, y) mm con lado en mm."""

    def __init__(self, slide, x, y, lado, color, trazo_u=TRAZO_U):
        self.s, self.x, self.y, self.k, self.c = slide, x, y, lado / 100, color
        self.trazo_pt = trazo_u * self.k / MM_PT

    def _emu(self, p):
        return Mm(self.x + p[0] * self.k), Mm(self.y + p[1] * self.k)

    def linea(self, pts, cerrar=False, color=None, trazo=None):
        e = [self._emu(p) for p in pts]
        fb = self.s.shapes.build_freeform(e[0][0], e[0][1], scale=1.0)
        fb.add_line_segments(e[1:], close=cerrar)
        sh = fb.convert_to_shape(0, 0)
        sin_estilo(sh)
        sh.fill.background()
        sh.line.color.rgb = rgb(color or self.c)
        sh.line.width = Pt(self.trazo_pt * (trazo or 1))
        ln = sh.line._get_or_add_ln()
        ln.set("cap", "rnd")
        etree.SubElement(ln, qn("a:round"))

    def relleno(self, pts, color=None):
        e = [self._emu(p) for p in pts]
        fb = self.s.shapes.build_freeform(e[0][0], e[0][1], scale=1.0)
        fb.add_line_segments(e[1:], close=True)
        sh = fb.convert_to_shape(0, 0)
        sin_estilo(sh)
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(color or self.c)
        sh.line.fill.background()

    def punto(self, cx, cy, r, color=None):
        x, y = self._emu((cx - r, cy - r))
        d = Mm(2 * r * self.k)
        sh = self.s.shapes.add_shape(MSO_SHAPE.OVAL, x, y, d, d)
        sin_estilo(sh)
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(color or self.c)
        sh.line.fill.background()


class PlumaSVG:
    def __init__(self, trazo_u=TRAZO_U):
        self.t, self.el = trazo_u, []

    def linea(self, pts, cerrar=False, color=None, trazo=None):
        p = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        tag = "polygon" if cerrar else "polyline"
        c = f"#{color}" if color else "currentColor"
        self.el.append(f'<{tag} points="{p}" fill="none" stroke="{c}" stroke-width="{self.t * (trazo or 1):.2f}" '
                       f'stroke-linecap="round" stroke-linejoin="round"/>')

    def relleno(self, pts, color=None):
        p = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
        c = f"#{color}" if color else "currentColor"
        self.el.append(f'<polygon points="{p}" fill="{c}"/>')

    def punto(self, cx, cy, r, color=None):
        c = f"#{color}" if color else "currentColor"
        self.el.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{r:.1f}" fill="{c}"/>')

    def svg(self):
        return '<svg viewBox="-6 -6 112 112" xmlns="http://www.w3.org/2000/svg">' + "".join(self.el) + "</svg>"


class G:
    """Primitivas en la caja 0-100 sobre cualquier pluma."""

    def __init__(self, pluma):
        self.p = pluma

    def linea(self, *pts, cerrar=False, color=None, trazo=None):
        self.p.linea(list(pts), cerrar, color, trazo)

    def punto(self, cx, cy, r, color=None):
        self.p.punto(cx, cy, r, color)

    @staticmethod
    def arco_pts(cx, cy, r, a0, a1, n=None):
        n = n or max(8, int(abs(a1 - a0) / 6))
        return [(cx + r * math.cos(math.radians(a0 + (a1 - a0) * i / n)),
                 cy - r * math.sin(math.radians(a0 + (a1 - a0) * i / n))) for i in range(n + 1)]

    def arco(self, cx, cy, r, a0, a1, color=None, trazo=None):
        self.linea(*self.arco_pts(cx, cy, r, a0, a1), color=color, trazo=trazo)

    def circulo(self, cx, cy, r, color=None):
        self.linea(*self.arco_pts(cx, cy, r, 0, 360, 60)[:-1], cerrar=True, color=color)

    def zigzag(self, a0, a1, b, amp, n, vertical=False):
        pts = []
        for i in range(n + 1):
            t = a0 + (a1 - a0) * i / n
            d = amp if i % 2 else -amp
            pts.append((b + d, t) if vertical else (t, b + d))
        self.linea(*pts)

    def onda(self, x0, x1, y, amp, periodos):
        self.linea(*[(x0 + (x1 - x0) * i / 48, y + amp * math.sin(2 * math.pi * periodos * i / 48))
                     for i in range(49)])

    def cartucho(self, x0, y0, x1, y1, r, relleno=False):
        pts = []
        for cx, cy, a0 in ((x1 - r, y0 + r, 0), (x0 + r, y0 + r, 90), (x0 + r, y1 - r, 180), (x1 - r, y1 - r, 270)):
            pts += self.arco_pts(cx, cy, r, a0, a0 + 90, 8)
        if relleno:
            self.p.relleno(pts)
        else:
            self.linea(*pts, cerrar=True)

    def espiga(self, ctrl, granos=3, largo=9, colgando=False):
        """Tallo curvo con granos en forma de hoja hacia la punta; colgando = granos hacia abajo."""
        pts = self.curva_pts(ctrl)
        self.linea(*pts)
        n = len(pts) - 1
        for k in range(granos):
            i = int(n * (0.55 + 0.4 * k / max(granos - 1, 1)))
            (x0, y0), (x1, y1) = pts[i - 1], pts[i]
            ang = math.atan2(y1 - y0, x1 - x0)
            for s in (1, -1):
                a = ang + s * math.radians(40 if not colgando else 140)
                self.hoja((x1, y1), (x1 + largo * math.cos(a), y1 + largo * math.sin(a)), largo * .32)
        (x0, y0), (x1, y1) = pts[-2], pts[-1]
        ang = math.atan2(y1 - y0, x1 - x0)
        self.hoja((x1, y1), (x1 + largo * math.cos(ang), y1 + largo * math.sin(ang)), largo * .32)

    def puntos_en(self, ctrl, n, r):
        pts = self.curva_pts(ctrl)
        for k in range(n):
            x, y = pts[int((len(pts) - 1) * k / max(n - 1, 1))]
            self.punto(x, y, r)

    @staticmethod
    def bezier(p0, p1, p2, p3, n=20):
        return [((1 - s) ** 3 * p0[0] + 3 * (1 - s) ** 2 * s * p1[0] + 3 * (1 - s) * s ** 2 * p2[0] + s ** 3 * p3[0],
                 (1 - s) ** 3 * p0[1] + 3 * (1 - s) ** 2 * s * p1[1] + 3 * (1 - s) * s ** 2 * p2[1] + s ** 3 * p3[1])
                for s in (i / n for i in range(n + 1))]

    def curva_pts(self, ctrl):
        pts = []
        for i in range(0, len(ctrl) - 1, 3):
            tramo = self.bezier(*ctrl[i:i + 4])
            pts += tramo if not pts else tramo[1:]
        return pts

    def curva(self, *ctrl, color=None, trazo=None):
        """Curva de Bézier cúbica por tramos: 4, 7, 10… puntos de control."""
        self.linea(*self.curva_pts(ctrl), color=color, trazo=trazo)

    def onda_v(self, x, y0, y1, amp, periodos):
        self.linea(*[(x + amp * math.sin(2 * math.pi * periodos * i / 48), y0 + (y1 - y0) * i / 48) for i in range(49)])

    def hoja(self, base, punta, ancho, relleno=False):
        """Hoja o semilla: almendra de la base a la punta."""
        dx, dy = punta[0] - base[0], punta[1] - base[1]
        L = math.hypot(dx, dy) or 1
        nx, ny = -dy / L * ancho * 1.3, dx / L * ancho * 1.3
        a = self.bezier(base, (base[0] + dx * .25 + nx, base[1] + dy * .25 + ny),
                        (base[0] + dx * .7 + nx, base[1] + dy * .7 + ny), punta)
        b = self.bezier(punta, (base[0] + dx * .7 - nx, base[1] + dy * .7 - ny),
                        (base[0] + dx * .25 - nx, base[1] + dy * .25 - ny), base)
        pts = a + b[1:-1]
        if relleno:
            self.p.relleno(pts)
        else:
            self.linea(*pts, cerrar=True)

    def gota(self, cx, y_punta, r, relleno=False):
        """Gota con la punta arriba: círculo de radio r cuyo centro está a 2r de la punta."""
        pts = [(cx, y_punta)] + self.arco_pts(cx, y_punta + 2 * r, r, 30, -210, 40)
        if relleno:
            self.p.relleno(pts)
        else:
            self.linea(*pts, cerrar=True)

    def caja(self, x0, y0, x1, y1):
        self.linea((x0, y0), (x1, y0), (x1, y1), (x0, y1), cerrar=True)

    def casa(self, x0, y0, x1, y1, tejado):
        cx = (x0 + x1) / 2
        self.linea((x0, y1), (x0, y0 + tejado), (cx, y0), (x1, y0 + tejado), (x1, y1), cerrar=True)


# ================================================================ glifos v4: minimalistas con toque orgánico
# Inspirados en las dos tandas de Vizcom (2026-11-27): semillas, hojas, gotas y curvas suaves de la segunda;
# algunos conceptos de la primera (vasija lañada, anciano encorvado). Un solo grosor de trazo para todos.
def g_calor(g):          # el sol y tres ondas de calor que suben
    g.circulo(50, 28, 17)
    g.punto(50, 28, P_M)
    for x in (30, 50, 70):
        g.onda_v(x, 58, 94, 4.5, 1.5)


def g_agua(g):           # cuenco ancho con el agua al fondo y una gota que cae
    g.curva((16, 36), (16, 72), (32, 90), (50, 90))
    g.curva((50, 90), (68, 90), (84, 72), (84, 36))
    g.linea((16, 36), (84, 36))
    g.onda(26, 74, 76, 3.5, 1.5)
    g.gota(50, 4, 6, relleno=True)


def g_mar(g):            # la casa con el agua entrando
    g.linea((56, 92), (56, 52), (72, 36), (88, 52), (88, 92))
    g.onda(6, 94, 66, 5, 2.5)
    g.onda(6, 94, 82, 5, 2.5)


def g_especies(g):       # semillas que se apagan: llenas, luego solo contorno
    for i, (x, y) in enumerate(((14, 22), (32, 36), (50, 50), (68, 64), (86, 78))):
        s = 13 - i * 1.6
        g.hoja((x - s * .5, y + s * .75), (x + s * .5, y - s * .75), s * .55, relleno=i < 3)


def g_suelo(g):          # brote con dos hojas sobre la tierra, raíces que se abren debajo
    g.linea((8, 46), (92, 46))
    g.curva((50, 46), (50, 36), (48, 30), (50, 18))
    g.hoja((50, 33), (36, 23), 5)
    g.hoja((50, 27), (64, 15), 5)
    g.curva((50, 46), (50, 62), (48, 76), (50, 92))
    g.curva((50, 58), (42, 63), (36, 70), (30, 80))
    g.curva((50, 58), (58, 63), (64, 70), (70, 80))
    g.curva((49, 72), (44, 78), (40, 84), (37, 92))
    g.curva((51, 72), (56, 78), (60, 84), (63, 92))
    for x, y in ((18, 62), (82, 62), (20, 88), (80, 88)):
        g.punto(x, y, P_S)


def g_esponja(g):        # la lluvia entra por los huecos del suelo hasta un depósito abierto arriba
    for x, y in ((30, 4), (50, 11), (70, 4)):
        g.linea((x, y), (x, y + 13))
    for a, b in ((6, 24), (32, 42), (58, 68), (76, 94)):
        g.linea((a, 38), (b, 38))
    g.linea((50, 32), (50, 50))
    pts = ([(44, 54)] + G.arco_pts(32, 66, 12, 90, 180, 8) + G.arco_pts(32, 80, 12, 180, 270, 8)
           + G.arco_pts(68, 80, 12, 270, 360, 8) + G.arco_pts(68, 66, 12, 0, 90, 8) + [(56, 54)])
    g.linea(*pts)
    g.onda(28, 72, 74, 4, 2)


def g_salud(g):          # tres círculos que se cruzan: personas, animales, ecosistemas
    g.circulo(50, 31, 21)
    g.circulo(33, 62, 21)
    g.circulo(67, 62, 21)
    g.punto(50, 52, P_M)


def g_vuelve(g):         # muro roto y una planta que crece entre las ruinas
    g.linea((8, 92), (92, 92))
    g.linea((20, 92), (20, 30), (36, 30))
    g.linea((82, 92), (82, 62))
    g.curva((52, 92), (44, 72), (60, 52), (52, 24))
    g.hoja((49, 72), (35, 62), 5)
    g.hoja((55, 56), (70, 46), 5)
    g.hoja((53, 38), (42, 28), 4.5)
    g.hoja((52, 25), (53, 9), 4, relleno=True)


def g_antibioticos(g):   # barrera abierta: el círculo se rompe y lo de dentro escapa
    g.arco(44, 54, 34, 62, 368)
    for x, y in ((34, 52), (46, 64), (32, 68), (48, 46)):
        g.punto(x, y, P_S)
    g.punto(76, 26, P_S)
    g.punto(88, 12, P_S)


def g_cosechas(g):       # una espiga sana, otra que se dobla y una tercera caída en el suelo
    def granos(pts, n, largo):
        """Semillas rellenas a ambos lados de los últimos puntos de un tallo, y una en la punta."""
        total = len(pts) - 1
        for k in range(n):
            i = int(total * (0.45 + 0.5 * k / max(n - 1, 1)))
            (x0, y0), (x1, y1) = pts[i - 1], pts[i]
            ang = math.atan2(y1 - y0, x1 - x0)
            for s in (1, -1):
                a = ang + s * math.radians(42)
                g.hoja((x1, y1), (x1 + largo * math.cos(a), y1 + largo * math.sin(a)), largo * .3, relleno=True)
        (x0, y0), (x1, y1) = pts[-2], pts[-1]
        ang = math.atan2(y1 - y0, x1 - x0)
        g.hoja((x1, y1), (x1 + largo * math.cos(ang), y1 + largo * math.sin(ang)), largo * .3, relleno=True)
    sana = g.curva_pts(((22, 90), (22, 70), (22, 40), (22, 22)))
    g.linea(*sana)
    granos(sana, 3, 11)
    doblada = g.curva_pts(((54, 90), (54, 62), (58, 44), (74, 48)))
    g.linea(*doblada)
    granos(doblada, 2, 9)
    caida = g.curva_pts(((70, 88), (78, 87), (86, 86), (92, 82)))
    g.linea(*caida)
    granos(caida, 2, 7)
    g.linea((6, 90), (96, 90))


def g_animales(g):       # dos seres que se emiten ondas el uno al otro
    g.punto(16, 50, P_G)
    g.punto(84, 50, P_G)
    for r in (16, 28):
        g.arco(16, 50, r, -38, 38)
        g.arco(84, 50, r, 142, 218)


def g_envejecer(g):      # figura encorvada hacia delante, con la mano en el puño del bastón
    g.punto(54, 18, P_G)
    g.curva((40, 60), (31, 48), (33, 30), (46, 25))
    g.linea((40, 60), (33, 92))
    g.linea((40, 60), (50, 92))
    g.curva((45, 29), (51, 35), (57, 41), (63, 44))
    g.curva((62, 44), (62, 36), (72, 34), (74, 42))
    g.linea((66, 44), (72, 92))


def g_vivienda(g):       # una casa con demasiada gente dentro
    g.linea((16, 92), (16, 46), (50, 14), (84, 46), (84, 92), cerrar=True)
    for y in (54, 68, 82):
        for x in (34, 50, 66):
            g.punto(x, y, P_M)


def g_solos(g):          # un bloque de ventanas cerradas; en una sola, alguien
    g.cartucho(22, 6, 78, 94, 8)
    for x in (32, 56):
        for y in (16, 42, 68):
            if (x, y) == (56, 42):
                g.cartucho(x, y, x + 12, y + 16, 3)
                g.punto(x + 6, y + 8, P_S)
            else:
                g.cartucho(x, y, x + 12, y + 16, 3, relleno=True)


def g_llegan(g):         # un camino de pasos que entra en el círculo del barrio
    g.arco(62, 50, 30, 205, 515)
    for x, y in ((56, 40), (70, 50), (56, 60)):
        g.punto(x, y, P_M)
    for x, r in ((8, 2), (17, 2.6), (26, 3.2)):
        g.punto(x, 50, r)


def g_barrio(g):         # el barrio en asamblea: un círculo de vecinos alrededor de uno
    g.cartucho(8, 8, 92, 92, 18)
    for i in range(8):
        a = math.radians(22.5 + 45 * i)
        g.punto(50 + 25 * math.cos(a), 50 - 25 * math.sin(a), P_M)
    g.punto(50, 50, P_G)


def g_derechos(g):       # el río atravesado por un bastón de mando con gancho
    g.onda(6, 94, 60, 7, 2)
    g.linea((50, 92), (50, 22))
    g.arco(58, 22, 8, 180, 0)
    g.linea((66, 22), (66, 28))
    g.linea((50, 92), (43, 98))
    g.linea((50, 92), (57, 98))


def g_generaciones(g):   # alguien de hoy habla por quienes aún no están: figuras huecas, cada vez más pequeñas
    g.punto(16, 36, P_G)
    g.linea((16, 48), (16, 90))
    g.arco(16, 36, 14, -35, 35)
    for x, r, alto in ((46, 6, 34), (66, 5, 28), (84, 4, 22)):
        cy = 90 - alto - r - 6
        g.circulo(x, cy, r)
        for k in range(4):
            g.punto(x, cy + r + 6 + k * (alto - 2) / 3, 1.9)
    g.linea((4, 90), (96, 90))


def g_pueblo(g):         # una casa, el monte detrás y el sol: volver a la tierra
    g.linea((8, 90), (8, 64), (24, 50), (40, 64), (40, 90))
    g.curva((46, 90), (54, 70), (62, 40), (72, 40), (80, 40), (88, 64), (96, 90))
    g.linea((4, 90), (96, 90))
    g.circulo(84, 18, 9)


def g_prestamo(g):       # un objeto en el centro del que brotan tres caminos hacia quien lo usa
    g.cartucho(38, 38, 62, 62, 5)
    g.curva((50, 38), (50, 30), (46, 24), (50, 17))
    g.hoja((50, 18), (50, 4), 4.5, relleno=True)
    g.curva((38, 58), (30, 62), (26, 70), (18, 74))
    g.hoja((20, 74), (7, 81), 4.5, relleno=True)
    g.curva((62, 58), (70, 62), (74, 70), (82, 74))
    g.hoja((80, 74), (93, 81), 4.5, relleno=True)


def g_renta(g):          # un techo común sobre cinco figuras iguales
    g.curva((6, 40), (30, 22), (70, 22), (94, 40))
    for x in (16, 33, 50, 67, 84):
        g.punto(x, 52, P_M)
        g.linea((x, 62), (x, 90))


def g_cartilla(g):       # cartilla de racionamiento: casillas, algunas ya gastadas
    g.cartucho(14, 6, 86, 94, 8)
    for i, y in enumerate((18, 42, 66)):
        for j, x in enumerate((23, 43, 63)):
            g.cartucho(x, y, x + 14, y + 14, 2.5)
            if i == 0 or (i == 1 and j == 0):
                g.linea((x + 4.5, y + 4.5), (x + 9.5, y + 9.5), trazo=.7)
                g.linea((x + 9.5, y + 4.5), (x + 4.5, y + 9.5), trazo=.7)


def g_vela(g):           # vela hinchada por el viento: moverse sin quemar
    g.linea((48, 8), (48, 72))
    g.curva((52, 10), (72, 24), (82, 46), (80, 66))
    g.linea((80, 66), (52, 66), (52, 10))
    g.curva((12, 72), (24, 88), (76, 88), (88, 72))
    g.linea((12, 72), (88, 72))
    g.onda(6, 94, 96, 2.5, 3)


def g_minerales(g):      # la montaña vaciada por dentro: una cueva casi sin nada
    g.curva((6, 86), (16, 46), (28, 22), (40, 36))
    g.curva((40, 36), (50, 12), (66, 10), (76, 30))
    g.curva((76, 30), (84, 46), (90, 70), (94, 86))
    g.linea((6, 86), (94, 86))
    g.linea((38, 86), (38, 70))
    g.arco(50, 70, 12, 180, 0)
    g.linea((62, 70), (62, 86))
    g.punto(50, 80, P_S)


def g_petroleo(g):       # gota con el nivel muy bajo
    g.gota(50, 6, 28)
    g.onda(29, 71, 75, 3.5, 1.25)


def g_conectado(g):      # el ojo que todo lo ve, unido a la red por arriba y por abajo
    g.arco(50, 73.1, 41.1, 34.2, 145.8)
    g.arco(50, 26.9, 41.1, -34.2, -145.8)
    g.circulo(50, 50, 10)
    g.punto(50, 50, P_M)
    g.linea((50, 32), (50, 14))
    g.linea((50, 68), (50, 86))
    g.punto(50, 8, P_M)
    g.punto(50, 92, P_M)


def g_basura(g):         # un montón de piezas apiladas sobre el suelo
    for x, y in ((19, 70), (41, 70), (63, 70), (30, 50), (52, 50), (41, 30)):
        g.cartucho(x, y, x + 18, y + 18, 4)
    g.curva((6, 93), (30, 88), (70, 88), (94, 93))


def g_lowtech(g):        # la rueda: técnica simple
    g.circulo(50, 50, 34)
    g.linea((26, 26), (74, 74))
    g.linea((74, 26), (26, 74))
    g.punto(50, 50, P_M)


def g_crecen(g):         # micelio que brota hacia arriba y se mete en el bloque de material
    g.cartucho(12, 60, 88, 92, 6)
    g.linea((50, 60), (50, 40))
    g.curva((50, 46), (42, 40), (34, 30), (30, 18))
    g.curva((50, 46), (58, 40), (66, 30), (70, 18))
    g.curva((50, 54), (42, 52), (32, 48), (22, 38))
    g.curva((50, 54), (58, 52), (68, 48), (78, 38))
    for x, y in ((30, 15), (70, 15), (20, 35), (80, 35), (50, 36)):
        g.punto(x, y, P_S)
    g.curva((50, 60), (44, 68), (38, 76), (32, 86))
    g.curva((50, 60), (56, 68), (62, 76), (68, 86))
    g.linea((50, 64), (50, 86))


def g_fabrica(g):        # el taller del barrio y, dentro, una espiral: hacer, rehacer, volver a hacer
    g.linea((8, 42), (50, 12), (92, 42))
    g.linea((18, 42), (18, 92), (82, 92), (82, 42))
    pts = []
    for i in range(0, 241):
        a = math.radians(90 + i * 4.5)
        r = 18 * (1 - i / 260)
        pts.append((50 + r * math.cos(a), 66 - r * math.sin(a)))
    g.linea(*pts)


def g_reparar(g):        # la vasija lañada: rota y cosida con grapas
    g.linea((32, 10), (68, 10))
    g.curva((36, 10), (36, 22), (18, 34), (20, 60))
    g.curva((20, 60), (22, 82), (38, 92), (50, 92))
    g.curva((64, 10), (64, 22), (82, 34), (80, 60))
    g.curva((80, 60), (78, 82), (62, 92), (50, 92))
    g.linea((50, 10), (44, 30), (56, 48), (46, 66), (52, 92))
    for y0, xc in ((22, 47), (40, 51), (57, 50), (76, 49)):
        g.linea((xc - 8, y0), (xc + 8, y0))


def g_cadenas(g):        # tres eslabones: el del medio, roto
    g.cartucho(4, 36, 40, 64, 14)
    g.cartucho(60, 36, 96, 64, 14)
    g.arco(42, 50, 11, 70, 290)
    g.arco(58, 50, 11, -110, 110)


def g_apagon(g):         # la torre con la señal rota en zigzag
    g.linea((34, 92), (50, 40), (66, 92))
    g.linea((40, 74), (60, 74))
    g.punto(50, 32, P_M)
    for s in (1, -1):
        g.linea((50 + s * 14, 26), (50 + s * 20, 20), (50 + s * 24, 28), (50 + s * 30, 20))
        g.linea((50 + s * 36, 30), (50 + s * 40, 22), (50 + s * 46, 30))
        g.linea((50 + s * 16, 40), (50 + s * 22, 46), (50 + s * 26, 40))


def g_libre(g):          # la misma forma copiada muchas veces; una, cambiada
    for i, cy in enumerate((20, 50, 80)):
        for j, cx in enumerate((20, 50, 80)):
            if i == 1 and j == 1:
                g.circulo(cx, cy, 9)
            else:
                g.linea((cx - 10, cy + 8), (cx, cy - 10), (cx + 10, cy + 8), cerrar=True)


def g_desastres(g):      # la llama y la crecida a la vez
    g.linea((30, 90), (14, 68), (22, 48), (28, 60), (36, 20), (46, 50), (50, 40), (56, 68), (44, 90), cerrar=True)
    for y in (52, 68, 84):
        g.onda(64, 96, y, 4.5, 1.5)


def g_fabricante(g):     # el objeto vuelve por un camino a la fábrica que lo hizo
    g.linea((6, 92), (6, 42), (22, 30), (22, 42), (38, 30), (38, 42), (54, 30), (54, 92), cerrar=True)
    g.cartucho(68, 20, 90, 42, 4)
    g.curva((79, 42), (80, 70), (72, 80), (58, 80))
    g.punto(58, 80, P_S)


# iconos de ámbito (pie de la carta)
def i_planeta(g):        # la vida que brota dentro del círculo del mundo
    g.circulo(50, 50, 40)
    g.linea((50, 80), (50, 36))
    g.linea((50, 62), (32, 46))
    g.linea((50, 50), (68, 34))


def i_sociedad(g):
    for x, y in ((24, 36), (50, 24), (76, 36)):
        g.punto(x, y, 11)
    g.arco(50, 104, 48, 35, 145)


def i_tecnica(g):
    g.linea(*[(50 + 40 * math.cos(math.radians(30 + 60 * i)), 50 - 40 * math.sin(math.radians(30 + 60 * i)))
              for i in range(6)], cerrar=True)
    g.punto(50, 50, 9)


GLIFOS = {k[2:]: v for k, v in dict(globals()).items() if k.startswith("g_")}
ICONOS = {k[2:]: v for k, v in dict(globals()).items() if k.startswith("i_")}


def cono(g, nivel, on, off):
    """Cono de futuros de lado: el vértice es hoy; arcos encendidos = distancia (1, 2, 3)."""
    a = 30
    for s in (1, -1):
        g.linea((6, 50), (6 + 92 * math.cos(math.radians(a)), 50 - s * 92 * math.sin(math.radians(a))),
                color=on, trazo=0.7)
    for i, r in enumerate((34, 62, 90)):
        g.arco(6, 50, r, -a, a, color=on if i < nivel else off, trazo=1.25)
    g.punto(6, 50, 6, color=on)


# ================================================================ carta en PowerPoint
def caja(slide, x, y, w, h, color, radio=None, linea=None, ancho=0.75):
    forma = MSO_SHAPE.ROUNDED_RECTANGLE if radio else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(forma, Mm(x), Mm(y), Mm(w), Mm(h))
    sin_estilo(sh)
    if radio:
        sh.adjustments[0] = radio / min(w, h)
    if color:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(color)
    else:
        sh.fill.background()
    if linea:
        sh.line.color.rgb = rgb(linea)
        sh.line.width = Pt(ancho)
    else:
        sh.line.fill.background()
    return sh


def texto(slide, x, y, w, h, t, pt, color, negrita=False, alinear=PP_ALIGN.CENTER, espaciado=0,
          interlinea=1.0, ancla=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ancla
    p = tf.paragraphs[0]
    p.alignment = alinear
    p.line_spacing = interlinea
    r = p.add_run()
    r.text = t
    f = r.font
    f.name, f.size, f.bold = FUENTE, Pt(pt), negrita
    f.color.rgb = rgb(color)
    if espaciado:
        r._r.get_or_add_rPr().set("spc", str(espaciado))
    return tb


def encajar(t, ancho_mm, alto_mm, pt_max, pt_min, negrita=False, interlineado=1.0, max_lineas=None):
    pt = pt_max
    while pt >= pt_min - 1e-6:
        n = medir.lineas(t, pt, ancho_mm / 25.4, negrita)
        h = n * medir.interlinea(pt, negrita) * interlineado * MM_PT
        if h <= alto_mm and (max_lineas is None or n <= max_lineas):
            return pt, True
        pt -= 0.25
    return pt_min, False


AVISOS = []


def marco(s, x0, y0, tipo):
    """Borde y banda del color del tipo; interior blanco."""
    caja(s, x0, y0, W, H, tipo["color"], radio=3.2)
    caja(s, x0 + BORDE, y0 + BANDA, W - 2 * BORDE, H - BANDA - BORDE, BLANCO, radio=2.0)
    texto(s, x0 + 5, y0 + 0.6, 34, BANDA - 0.6, tipo["nombre"].upper(), 8, BLANCO, negrita=True,
          alinear=PP_ALIGN.LEFT, espaciado=150, ancla=MSO_ANCHOR.MIDDLE)


def anverso(s, x0, y0, carta, tipo, ambito):
    color = tipo["color"]
    marco(s, x0, y0, tipo)
    # esquina como en una baraja: con las cartas en abanico se ven tipo (color) y ámbito (símbolo)
    ICONOS[carta["ambito"]](G(PlumaPPTX(s, x0 + W - 10.6, y0 + 2.3, 6.0, BLANCO, trazo_u=10)))
    logo = AQUI / "logos" / f"{carta['glifo']}.png"
    if carta.get("logo") and logo.exists():      # logo de Vizcom preparado con logos.py
        s.shapes.add_picture(str(logo), Mm(x0 + (W - 30) / 2), Mm(y0 + 14.5), Mm(30), Mm(30))
    else:
        GLIFOS[carta["glifo"]](G(PlumaPPTX(s, x0 + (W - 30) / 2, y0 + 14.5, 30, color)))
    pt, ok = encajar(carta["titulo"], W - 10, 9.5, 13, 10.5, negrita=True, interlineado=1.0, max_lineas=2)
    if not ok:
        AVISOS.append(f"título no cabe: {carta['titulo']}")
    texto(s, x0 + 5, y0 + 47.5, W - 10, 9.5, carta["titulo"], pt, TINTA, negrita=True, ancla=MSO_ANCHOR.MIDDLE)
    caja(s, x0 + W / 2 - 4, y0 + 58.3, 8, 0.4, color)
    pt, ok = encajar(carta["texto"], W - 10, 19.5, 8.75, 7.5, interlineado=1.12)
    if not ok:
        AVISOS.append(f"texto no cabe: {carta['titulo']}")
    if pt < 8.25:
        AVISOS.append(f"texto pequeño ({pt} pt): {carta['titulo']}")
    texto(s, x0 + 5, y0 + 60.4, W - 10, 19.5, carta["texto"], pt, TEXTO, interlinea=1.12)
    ICONOS[carta["ambito"]](G(PlumaPPTX(s, x0 + 4.6, y0 + 80.9, 4.2, TINTA, trazo_u=10)))
    texto(s, x0 + 10, y0 + 80.9, 32, 4.2, ambito["nombre"].upper(), 6.5, TINTA, negrita=True,
          alinear=PP_ALIGN.LEFT, espaciado=80, ancla=MSO_ANCHOR.MIDDLE)
    texto(s, x0 + W - 25, y0 + 80.9, 20.4, 4.2, tipo["cono"], 7, color, negrita=True,
          alinear=PP_ALIGN.RIGHT, ancla=MSO_ANCHOR.MIDDLE)


def reverso(s, x0, y0, tipo, glifos, meta):
    """Dorso mosaico: los 12 glifos de ese montón en suave, y una franja con el tipo, su papel y su distancia."""
    color = tipo["color"]
    caja(s, x0, y0, W, H, color, radio=3.2)
    caja(s, x0 + BORDE, y0 + BORDE, W - 2 * BORDE, H - 2 * BORDE, BLANCO, radio=2.4)
    suave = mezcla(color, BLANCO, .62)
    lado, paso = 12, 16.5                       # 3 columnas × 4 filas: dos encima de la franja, dos debajo
    x_ini = x0 + (W - (2 * paso + lado)) / 2
    for i, g in enumerate(glifos[:12]):
        y = y0 + (5.5, 19.5, 55.5, 69.5)[i // 3]
        GLIFOS[g](G(PlumaPPTX(s, x_ini + (i % 3) * paso, y, lado, suave, trazo_u=5)))
    caja(s, x0 + BORDE, y0 + 34, W - 2 * BORDE, 18, color)
    texto(s, x0 + 5, y0 + 35, W - 10, 9, tipo["nombre"].upper(), 13, BLANCO, negrita=True, espaciado=250,
          ancla=MSO_ANCHOR.MIDDLE)
    texto(s, x0 + 5, y0 + 43.5, W - 10, 6, f"{tipo['papel']} · {tipo['cono']}", 8, mezcla(color, BLANCO, .7),
          ancla=MSO_ANCHOR.MIDDLE)
    texto(s, x0 + 5, y0 + 83.2, W - 10, 2.8, f"{meta['titulo']} · {meta['credito_corto']} · {meta['licencia']}", 4.5,
          GRIS, ancla=MSO_ANCHOR.MIDDLE)


def lamina(prs, titulo, sub):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(PAPEL)
    texto(s, 10.5, 12, 270, 8, titulo, 16, TINTA, negrita=True, alinear=PP_ALIGN.LEFT)
    texto(s, 10.5, 21, 276, 6, sub, 9, GRIS, alinear=PP_ALIGN.LEFT)
    return s


def construir_pptx(d):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Mm(297), Mm(210)
    hueco, y = 8, 58
    x_ini = (297 - (4 * W + 3 * hueco)) / 2

    # lámina 1: cómo se lee una carta
    s = lamina(prs, f"{d['meta']['titulo']} · cómo se lee una carta",
               "36 cartas · 3 tipos × 3 ámbitos × 4 · tamaño real 63 × 88 mm")
    c0 = d["cartas"][0]
    anverso(s, 40, y, c0, d["tipos"][c0["tipo"]], d["ambitos"][c0["ambito"]])
    notas = [
        ("Color y banda = TIPO", "Tendencia, emergente o ruptura: tres montones, uno por color."),
        ("Símbolo blanco de la banda = ÁMBITO", "Planeta y vida · Sociedad · Técnica y materia; se ve con las cartas en abanico."),
        ("Glifo", "El fenómeno, en abstracto (inspiración en escrituras antiguas)."),
        ("Título y texto", "El fenómeno en neutro: amenaza u oportunidad lo decide quien juega."),
        ("Pie", "Ámbito con su nombre y, en color, la distancia en el cono: probable · plausible · posible."),
    ]
    for i, (a, b) in enumerate(notas):
        texto(s, 120, y + 6 + i * 16, 150, 6, a, 11, TINTA, negrita=True, alinear=PP_ALIGN.LEFT)
        texto(s, 120, y + 12 + i * 16, 150, 6, b, 9.5, GRIS, alinear=PP_ALIGN.LEFT)
    texto(s, 10.5, 192, 276, 5, f"{d['meta']['credito']} · {d['meta']['licencia_texto']}", 8, GRIS,
          alinear=PP_ALIGN.LEFT)
    for i, (ka, a) in enumerate(d["ambitos"].items()):
        ICONOS[ka](G(PlumaPPTX(s, 120 + i * 52, 46, 6, TINTA, trazo_u=10)))
        texto(s, 128 + i * 52, 46, 42, 6, a["nombre"], 10, TINTA, negrita=True, alinear=PP_ALIGN.LEFT,
              ancla=MSO_ANCHOR.MIDDLE)
    for i, t in enumerate(d["tipos"].values()):
        caja(s, 120 + i * 52, 34, 48, 8, t["color"], radio=1.5)
        texto(s, 120 + i * 52, 34, 48, 8, f"{t['nombre']} · {t['papel']}", 9, BLANCO, negrita=True,
              ancla=MSO_ANCHOR.MIDDLE)

    for kt, t in d["tipos"].items():
        plural = {"tendencia": "Tendencias", "emergente": "Emergentes", "ruptura": "Rupturas"}[kt]
        for ka, a in d["ambitos"].items():
            cartas = [c for c in d["cartas"] if c["tipo"] == kt and c["ambito"] == ka]
            s = lamina(prs, f"{plural} · {a['nombre']}", f"{t['lectura']} ({t['cono']}) · en la tirada, {t['papel']}")
            for i, c in enumerate(cartas):
                anverso(s, x_ini + i * (W + hueco), y, c, t, a)

    s = lamina(prs, "Cartas de futuro · reversos", "Uno por montón: el dorso dice el tipo, no el ámbito")
    for i, t in enumerate(d["tipos"].values()):
        glifos = [c["glifo"] for c in d["cartas"] if c["tipo"] == list(d["tipos"])[i]]
        reverso(s, x_ini + (W + hueco) / 2 + i * (W + hueco), y, t, glifos, d["meta"])
    return prs


# ================================================================ tirador (HTML)
def construir_html(d):
    def svg_de(f, trazo=TRAZO_U):
        p = PlumaSVG(trazo)
        f(G(p))
        return p.svg()

    def img_de(c):
        from PIL import Image
        logo = AQUI / "logos" / f"{c['glifo']}.png"
        if not (c.get("logo") and logo.exists()):
            return None
        buf = io.BytesIO()
        Image.open(logo).resize((480, 480), Image.LANCZOS).save(buf, "PNG", optimize=True)
        return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()

    def svg_cono(nivel, on, off, trazo):
        p = PlumaSVG(trazo)
        cono(G(p), nivel, on, off)
        return p.svg()

    datos = {
        "tipos": {k: {**t, "cono_svg": svg_cono(t["nivel"], "FFFFFF", mezcla(t["color"], BLANCO, 0.45), 7),
                      "cono_grande": svg_cono(t["nivel"], t["color"], APAGADO, 4.2)} for k, t in d["tipos"].items()},
        "ambitos": {k: {**a, "icono": svg_de(ICONOS[k], 10)} for k, a in d["ambitos"].items()},
        "cartas": [{**c, "svg": svg_de(GLIFOS[c["glifo"]]), "img": img_de(c)} for c in d["cartas"]],
        "reverso": d["reverso"],
        "meta": d["meta"],
    }
    plantilla = (AQUI / "tirador_plantilla.html").read_text(encoding="utf-8")
    return plantilla.replace("/*DATOS*/null", json.dumps(datos, ensure_ascii=False))


# ================================================================ render
def renderizar(pptx, carpeta, ancho_px=2400):
    import pythoncom
    import win32com.client

    for viejo in Path(carpeta).glob("lamina-*.png"):
        viejo.unlink()
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("PowerPoint.Application")
    ya_abiertas = app.Presentations.Count
    pres = app.Presentations.Open(str(Path(pptx).resolve()), True, False, False)
    salida = []
    try:
        alto_px = int(ancho_px * pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth)
        for i in range(1, pres.Slides.Count + 1):
            p = Path(carpeta) / f"lamina-{i:02d}.png"
            pres.Slides(i).Export(str(p.resolve()), "PNG", ancho_px, alto_px)
            salida.append(p)
    finally:
        pres.Close()
        if ya_abiertas == 0:
            app.Quit()
    return salida


def main():
    d = yaml.safe_load((AQUI / "cartas.yaml").read_text(encoding="utf-8"))
    faltan = [c["glifo"] for c in d["cartas"] if c["glifo"] not in GLIFOS]
    if faltan:
        sys.exit(f"Glifos sin dibujar: {faltan}")
    salida = AQUI / "salida"
    salida.mkdir(exist_ok=True)
    if (AQUI / "tirador_plantilla.html").exists():
        (salida / "tirador.html").write_text(construir_html(d), encoding="utf-8")
    # python cartas.py <ruta.pptx> → borrador fuera de salida/ (p. ej. si el .pptx está abierto en PowerPoint)
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else salida / "Cartas_futuro.pptx"
    construir_pptx(d).save(destino)
    rev = AQUI / "revision"
    rev.mkdir(exist_ok=True)
    try:                                            # el render necesita Windows y PowerPoint
        pngs = renderizar(destino, rev)
        contactos(pngs, rev / "contactos.png", columnas=3, ancho=800)
    except Exception as e:                          # noqa: BLE001
        print("Sin render (hace falta PowerPoint en Windows):", e)
    print("OK", destino, len(pngs), "láminas")
    for a in AVISOS:
        print("AVISO", a)


if __name__ == "__main__":
    main()
