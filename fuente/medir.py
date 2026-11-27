"""
medir.py — Mide texto con las métricas reales de la fuente para saber si cabe.

Qué hace: parte el texto en líneas como lo haría PowerPoint (ajuste por palabras)
y calcula el alto ocupado. Con eso el motor elige el tamaño de letra que cabe en
cada hueco y avisa cuando algo no cabe ni al tamaño mínimo.

Entradas: texto (admite **negrita** y ==acento==, que se ignoran al medir),
tamaño en pt, ancho en pulgadas, peso (regular/negrita/display).
Salidas: nº de líneas, alto en pulgadas, tamaño que encaja.

Fuentes: busca Aptos en la caché de fuentes en la nube de Office; si no está,
usa Calibri de Windows (la medida será aproximada y se avisa una vez).
"""
import os
import re
from functools import lru_cache
from PIL import ImageFont

_ESCALA = 4  # px por pt al medir: precisión suficiente sin coste

# Holgura frente a fuentes sustitutas: si el visor no tiene Aptos usa otra más ancha
# (Open Sans, Noto, Verdana: +8 a +20 %). Se mide como si el hueco fuera más estrecho.
HOLGURA = 1.14

_MARCAS = re.compile(r"\*\*|==")


def limpiar(texto: str) -> str:
    return _MARCAS.sub("", texto or "")


@lru_cache(maxsize=None)
def _rutas():
    rutas = {}
    nube = os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts")
    for carpeta in ("Aptos", "Aptos Display"):
        d = os.path.join(nube, carpeta)
        if not os.path.isdir(d):
            continue
        for f in os.listdir(d):
            p = os.path.join(d, f)
            try:
                fam, estilo = ImageFont.truetype(p, 10).getname()
            except Exception:
                continue
            rutas[(fam, estilo)] = p
    r = {
        "regular": rutas.get(("Aptos", "Regular")),
        "negrita": rutas.get(("Aptos", "Bold")),
        "display": rutas.get(("Aptos", "Display")),
        "cursiva": rutas.get(("Aptos", "Italic")),
    }
    win = r"C:\Windows\Fonts"
    reserva = {"regular": "calibri.ttf", "negrita": "calibrib.ttf",
               "display": "calibri.ttf", "cursiva": "calibrii.ttf"}
    for k, v in list(r.items()):
        if not v:
            r[k] = os.path.join(win, reserva[k])
    return r


@lru_cache(maxsize=None)
def _fuente(peso: str, pt: float):
    return ImageFont.truetype(_rutas()[peso], max(1, int(round(pt * _ESCALA))))


def _peso(negrita=False, display=False, cursiva=False):
    if display:
        return "display"
    if negrita:
        return "negrita"
    if cursiva:
        return "cursiva"
    return "regular"


def interlinea(pt, negrita=False, display=False):
    """Alto de una línea a interlineado 1.0, en pt (ascendente + descendente)."""
    f = _fuente(_peso(negrita, display), pt)
    asc, desc = f.getmetrics()
    return (asc + desc) / _ESCALA


def ancho(texto, pt, negrita=False, display=False, tracking=0):
    """Ancho del texto en pulgadas. tracking en centésimas de pt (como 'spc' de PowerPoint)."""
    t = limpiar(texto)
    f = _fuente(_peso(negrita, display), pt)
    px = f.getlength(t)
    extra = len(t) * tracking / 100.0 * _ESCALA
    return (px + extra) / _ESCALA / 72.0 * HOLGURA


def lineas(texto, pt, ancho_in, negrita=False, display=False):
    """Nº de líneas que ocupa el texto en un hueco de ancho_in pulgadas."""
    f = _fuente(_peso(negrita, display), pt)
    limite = ancho_in / HOLGURA * 72.0 * _ESCALA
    total = 0
    for parrafo in limpiar(texto).split("\n"):
        palabras = parrafo.split(" ")
        n, actual = 1, ""
        for p in palabras:
            prueba = (actual + " " + p) if actual else p
            if f.getlength(prueba) <= limite or not actual:
                actual = prueba
            else:
                n += 1
                actual = p
        total += n
    return total


def alto(texto, pt, ancho_in, negrita=False, display=False, interlineado=1.0, tras_parrafo=0):
    """Alto en pulgadas. tras_parrafo: espacio tras cada párrafo, en pt."""
    n = lineas(texto, pt, ancho_in, negrita, display)
    parrafos = limpiar(texto).count("\n")
    return (n * interlinea(pt, negrita, display) * interlineado + parrafos * tras_parrafo) / 72.0


def encajar(texto, ancho_in, alto_in, pt_max, pt_min, negrita=False, display=False,
            interlineado=1.0, tras_parrafo=0, max_lineas=None):
    """Mayor tamaño (paso 1 pt) con el que el texto cabe. Devuelve (pt, cabe)."""
    pt = pt_max
    while pt >= pt_min:
        h = alto(texto, pt, ancho_in, negrita, display, interlineado, tras_parrafo)
        n = lineas(texto, pt, ancho_in, negrita, display)
        if h <= alto_in and (max_lineas is None or n <= max_lineas):
            return pt, True
        pt -= 1
    return pt_min, False


def usa_aptos():
    return "CloudFonts" in (_rutas()["regular"] or "")
