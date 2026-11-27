"""
render.py — Renderiza un .pptx a PNG con PowerPoint (COM) y monta una hoja de contactos.

Entradas: ruta del .pptx, carpeta de salida.
Salidas: lamina-NN.png por lámina y contactos.png (mosaico numerado).

Usa el PowerPoint instalado, así que el render es el que verá el alumno (fuentes,
saltos de línea reales). Si PowerPoint ya está abierto con otros archivos, no lo cierra.
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


def renderizar(pptx, carpeta, ancho_px=1600):
    import pythoncom
    import win32com.client

    carpeta = Path(carpeta)
    for viejo in carpeta.glob("lamina-*.png"):
        viejo.unlink()
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("PowerPoint.Application")
    ya_abiertas = app.Presentations.Count
    pres = app.Presentations.Open(str(Path(pptx).resolve()), True, False, False)  # solo lectura, sin ventana
    salida = []
    try:
        alto_px = int(ancho_px * 7.5 / 13.333)
        for i in range(1, pres.Slides.Count + 1):
            p = carpeta / f"lamina-{i:02d}.png"
            pres.Slides(i).Export(str(p.resolve()), "PNG", ancho_px, alto_px)
            salida.append(p)
    finally:
        pres.Close()
        if ya_abiertas == 0:
            app.Quit()
    return salida


def contactos(pngs, destino, columnas=4, ancho=520):
    if not pngs:
        return None
    ims = [Image.open(p).convert("RGB") for p in pngs]
    h = int(ancho * ims[0].height / ims[0].width)
    filas = -(-len(ims) // columnas)
    pad, rot = 14, 26
    hoja = Image.new("RGB", (columnas * (ancho + pad) + pad, filas * (h + pad + rot) + pad), (236, 238, 242))
    dr = ImageDraw.Draw(hoja)
    try:
        f = ImageFont.truetype("C:/Windows/Fonts/segoeuib.ttf", 15)
    except Exception:
        f = ImageFont.load_default()
    for i, im in enumerate(ims):
        c, r = i % columnas, i // columnas
        x, y = pad + c * (ancho + pad), pad + r * (h + pad + rot)
        dr.text((x, y), f"{i + 1:02d}", fill=(60, 66, 80), font=f)
        hoja.paste(im.resize((ancho, h), Image.LANCZOS), (x, y + rot))
    hoja.save(destino)
    return destino
