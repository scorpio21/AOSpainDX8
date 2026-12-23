"""Genera las imagenes de la pantalla principal del cliente (frmMain).

Toma el paisaje, los marcos, los botones y el logo de la pantalla de cuentas
(que solo se lee) y compone el panel derecho y el fondo en cli/Graficos/Interfaz.
Las posiciones coinciden con los controles de frmMain.

Uso: python Herramientas/generar_interfaz.py   (necesita Pillow)
"""
import pathlib
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

CLI = pathlib.Path(__file__).resolve().parent.parent / "cli"
SALIDA = CLI / "Graficos" / "Interfaz"
F = lambda n, t: ImageFont.truetype(n, t)


ARTE = Image.open(CLI / "Graficos/Principal/cuentas-copia.jpg").convert("RGB")
MARCO = ARTE.crop((150, 208, 230, 315))          # casilla de personaje: marco de plata
BOTON = ARTE.crop((508, 536, 611, 567))          # boton Conectar
PLATA, CLARO, ROTULO = (168, 170, 182), (226, 230, 240), (214, 226, 255)


def nueve(src, w, h, borde):
    """Estira un marco sin deformar sus esquinas."""
    out = Image.new("RGB", (w, h))
    sw, sh = src.size
    xs, ys = (0, borde, sw - borde, sw), (0, borde, sh - borde, sh)
    xd, yd = (0, borde, w - borde, w), (0, borde, h - borde, h)
    for i in range(3):
        for j in range(3):
            a, b = xd[i + 1] - xd[i], yd[j + 1] - yd[j]
            if a > 0 and b > 0:
                out.paste(src.crop((xs[i], ys[j], xs[i + 1], ys[j + 1])).resize((a, b), Image.LANCZOS), (xd[i], yd[j]))
    return out


def escena(w, h, caja, brillo=0.6, desenfoque=1.2):
    """Un trozo del paisaje gotico, oscurecido para que el texto se lea encima."""
    t = ARTE.crop(caja).resize((w, h), Image.LANCZOS).filter(ImageFilter.GaussianBlur(desenfoque))
    return ImageEnhance.Brightness(t).enhance(brillo)


def caja(img, x0, y0, x1, y1, borde=6):
    img.paste(nueve(MARCO, x1 - x0 + 1, y1 - y0 + 1, borde), (x0, y0))


def filete(d, x0, y0, x1, y1):
    for i, c in enumerate([(6, 6, 10), (92, 94, 110), (176, 178, 194), (62, 62, 78), (10, 10, 16)]):
        d.rectangle((x0 + i, y0 + i, x1 - i, y1 - i), outline=c)


def hundido(img, x0, y0, x1, y1, color=(9, 9, 13)):
    d = ImageDraw.Draw(img)
    d.rectangle((x0, y0, x1, y1), fill=color)
    d.line((x0 - 1, y0 - 1, x1 + 1, y0 - 1), fill=(8, 8, 12)); d.line((x0 - 1, y0 - 1, x0 - 1, y1 + 1), fill=(8, 8, 12))
    d.line((x0 - 1, y1 + 1, x1 + 1, y1 + 1), fill=(120, 122, 140)); d.line((x1 + 1, y0 - 1, x1 + 1, y1 + 1), fill=(120, 122, 140))


def gema(d, x, y, r=5, color=(60, 110, 230)):
    d.polygon([(x, y - r - 2), (x + r + 2, y), (x, y + r + 2), (x - r - 2, y)], fill=(130, 132, 150), outline=(12, 12, 20))
    d.polygon([(x, y - r + 1), (x + r - 1, y), (x, y + r - 1), (x - r + 1, y)], fill=color)
    d.point((x - 1, y - 2), fill=(230, 240, 255))


def texto(d, xy, s, fuente, color=ROTULO, ancla="mm"):
    d.text(xy, s, font=fuente, anchor=ancla, fill=color, stroke_width=2, stroke_fill=(10, 8, 22))


def placa(img, x0, y0, x1, y1, s, fuente, activa=True):
    w, h = x1 - x0 + 1, y1 - y0 + 1
    # el boton sin su rotulo: las puntas tal cual y el centro estirado desde un tramo liso
    b = Image.new("RGB", BOTON.size)
    b.paste(BOTON.crop((24, 0, 27, 31)).resize((BOTON.width, 31)), (0, 0))
    b.paste(BOTON.crop((0, 0, 22, 31)), (0, 0)); b.paste(BOTON.crop((81, 0, 103, 31)), (81, 0))
    p = nueve(b, w, h, min(9, h // 2 - 1))
    if not activa:
        p = ImageEnhance.Brightness(ImageEnhance.Color(p).enhance(0.15)).enhance(0.75)
    img.paste(p, (x0, y0))
    texto(ImageDraw.Draw(img), ((x0 + x1) // 2, (y0 + y1) // 2), s, fuente, ROTULO if activa else (138, 138, 152))


def panel():
    w, h = 239, 543
    img = escena(w, h, (20, 20, 200, 430), 0.55)
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, w - 1, h - 1)
    caja(img, 7, 3, 231, 72)
    hundido(img, 14, 9, 224, 66)                                       # nombre, nivel y experiencia
    d = ImageDraw.Draw(img)
    d.line((30, 27, 208, 27), fill=(92, 94, 120))
    hundido(img, 8, 88, 223, 381)                                      # aqui va la imagen de inventario/hechizos
    for y in (76, 389):
        d = ImageDraw.Draw(img); d.line((12, y, 226, y), fill=PLATA); d.line((12, y + 1, 226, y + 1), fill=(14, 14, 22))
        gema(d, w // 2, y)
    caja(img, 6, 391, 118, 534); caja(img, 124, 391, 233, 534)
    fuente = F("georgiab.ttf", 11)
    for nombre, y, color in (("ENERGÍA", 416, (250, 214, 90)), ("MANÁ", 439, (96, 226, 240)), ("SALUD", 460, (240, 92, 84)),
                             ("HAMBRE", 483, (110, 224, 96)), ("SED", 505, (116, 150, 255))):
        hundido(img, 19, y - 1, 108, y + 5)
        texto(ImageDraw.Draw(img), (64, y - 9), nombre, fuente, color)
    d = ImageDraw.Draw(img)
    for i, r in enumerate((6, 6, 6)):                                  # monedas
        d.ellipse((142, 403 - i * 3, 157, 409 - i * 3), fill=(222, 174, 52), outline=(92, 60, 10))
    hundido(img, 166, 397, 224, 410)
    for s, x, y in (("MAPA", 136, 411), ("AYUDA", 136, 434), ("ESTADÍSTICAS", 136, 458), ("OPCIONES", 135, 482), ("CLANES", 135, 506)):
        placa(img, x - 3, y, x + 89, y + 19, s, F("georgiab.ttf", 9 if len(s) > 9 else 10))
    for x, y in ((8, 8), (w - 9, 8), (8, h - 9), (w - 9, h - 9)):
        gema(ImageDraw.Draw(img), x, y, 4, (30, 80, 160))
    return img


def centro(hechizos):
    w, h = 216, 293
    img = escena(w, h, (600, 20, 780, 270), 0.55)
    caja(img, 1, 29, w - 2, h - 2)
    d = ImageDraw.Draw(img)
    placa(img, 3, 1, 108, 29, "INVENTARIO", F("georgiab.ttf", 11), not hechizos)
    placa(img, 112, 1, 213, 29, "HECHIZOS", F("georgiab.ttf", 11), hechizos)
    if hechizos:
        hundido(img, 16, 48, 198, 222)
        placa(img, 22, 234, 139, 260, "LANZAR", F("georgiab.ttf", 12))
        placa(img, 146, 234, 202, 260, "INFO", F("georgiab.ttf", 12))
    else:
        hundido(img, 29, 72, 189, 231)
        d = ImageDraw.Draw(img)
        for i in range(1, 5):                                          # rejilla de 5 x 5 casillas
            d.line((29 + i * 32, 72, 29 + i * 32, 231), fill=(30, 30, 42))
            d.line((29, 72 + i * 32, 189, 72 + i * 32), fill=(30, 30, 42))
    d = ImageDraw.Draw(img)
    for x, y in ((8, 36), (w - 9, 36), (8, h - 9), (w - 9, h - 9)):
        gema(d, x, y, 3)
    return img


def fondo():
    w, h = 794, 575
    img = escena(w, h, (0, 0, 800, 600), 0.42, 2.0)
    for x0, y0, x1, y1 in ((3, 3, 547, 102), (3, 105, 546, 125), (8, 128, 544, 536)):
        hundido(img, x0, y0, x1, y1)
    d = ImageDraw.Draw(img)
    filete(d, 3, 123, 549, 541)
    for x, y in ((4, 127), (548, 127), (4, 540), (548, 540)):
        gema(d, x, y)
    gema(d, 276, 126, 4, (210, 40, 60))
    # el logo del juego, centrado abajo con los bordes difuminados
    logo = ARTE.crop((252, 38, 588, 132)).resize((129, 36), Image.LANCZOS)
    suave = Image.new("L", logo.size, 0)
    ImageDraw.Draw(suave).ellipse((2, 0, logo.width - 3, logo.height - 1), fill=255)
    img.paste(logo, (212, 539), suave.filter(ImageFilter.GaussianBlur(3)))
    d = ImageDraw.Draw(img)
    for x0, x1 in ((40, 190), (362, 512)):
        d.line((x0, 558, x1, 558), fill=PLATA); d.line((x0, 559, x1, 559), fill=(14, 14, 22))
        for x in (x0, x1):
            gema(d, x, 558, 3)
    return img


if __name__ == "__main__":
    SALIDA.mkdir(parents=True, exist_ok=True)
    for nombre, img in (("panel", panel()), ("inventario", centro(False)), ("hechizos", centro(True)), ("fondo", fondo())):
        img.save(SALIDA / f"{nombre}.jpg", quality=95)
        print(nombre, img.size)
