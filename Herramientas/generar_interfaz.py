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


def placa(img, x0, y0, x1, y1, s, fuente, activa=True, tramo=(24, 27)):
    w, h = x1 - x0 + 1, y1 - y0 + 1
    # el boton sin su rotulo: las puntas tal cual y el centro estirado desde un tramo liso
    b = Image.new("RGB", BOTON.size)
    b.paste(BOTON.crop((tramo[0], 0, tramo[1], 31)).resize((BOTON.width, 31)), (0, 0))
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


def comercio(titulo="COMERCIO", izquierda="EN VENTA", precio=True):
    """Fondo de frmComerciar y, sin precio, de frmBancoObj (462 x 486)."""
    w, h = 462, 486
    img = escena(w, h, (0, 0, 800, 600), 0.42, 2.0)
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, w - 1, h - 1)
    texto(d, (w // 2, 19), titulo, F("georgiab.ttf", 17))
    for x0, x1 in ((60, 150), (312, 402)):
        d.line((x0, 19, x1, 19), fill=PLATA); d.line((x0, 20, x1, 20), fill=(14, 14, 22))
        gema(d, x0, 19, 3); gema(d, x1, 19, 3)
    caja(img, 10, 36, 451, 108)
    hundido(img, 17, 43, 444, 101)
    d = ImageDraw.Draw(img)
    filete(d, 19, 48, 64, 93)
    d.rectangle((24, 53, 59, 88), fill=(0, 0, 0))                       # aqui va el dibujo del objeto
    d.line((268, 50, 268, 94), fill=(92, 94, 120))
    pequena = F("georgiab.ttf", 10)
    if precio:
        texto(d, (74, 70), "PRECIO", pequena, (250, 214, 90), "lm")
    texto(d, (74, 89), "CANTIDAD", pequena, ROTULO, "lm")
    texto(d, (356, 53), "ATRIBUTOS", pequena)
    for x0, rotulo in ((14, izquierda), (238, "TU INVENTARIO")):
        caja(img, x0, 130, x0 + 209, 404)
        hundido(img, x0 + 8, 138, x0 + 201, 402)
        d = ImageDraw.Draw(img)
        texto(d, (x0 + 105, 121), rotulo, F("georgiab.ttf", 12))
    texto(d, (196, 463), "CANTIDAD", F("georgiab.ttf", 11), ancla="rm")
    hundido(img, 204, 453, 278, 473)
    d = ImageDraw.Draw(img)
    for x, y in ((8, 8), (w - 9, 8), (8, h - 9), (w - 9, h - 9)):
        gema(d, x, y, 4, (30, 80, 160))
    return img


def misiones():
    """Fondo de frmMisiones (420 x 400)."""
    w, h = 420, 400
    img = escena(w, h, (0, 0, 800, 600), 0.42, 2.0)
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, w - 1, h - 1)
    texto(d, (w // 2, 21), "MISIONES", F("georgiab.ttf", 17))
    for x0, x1 in ((60, 140), (280, 360)):
        d.line((x0, 21, x1, 21), fill=PLATA); d.line((x0, 22, x1, 22), fill=(14, 14, 22))
        gema(d, x0, 21, 3); gema(d, x1, 21, 3)
    caja(img, 10, 36, 409, 145)
    hundido(img, 17, 43, 402, 138)
    caja(img, 10, 156, 409, 340)
    hundido(img, 17, 163, 402, 333)
    d = ImageDraw.Draw(img)
    for x, y in ((8, 8), (w - 9, 8), (8, h - 9), (w - 9, h - 9)):
        gema(d, x, y, 4, (30, 80, 160))
    return img


def intercambio():
    """Fondo de frmComerciarUsu (420 x 448)."""
    w, h = 420, 448
    img = escena(w, h, (0, 0, 800, 600), 0.42, 2.0)
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, w - 1, h - 1)
    texto(d, (w // 2, 19), "INTERCAMBIO", F("georgiab.ttf", 16))
    for x0, x1 in ((40, 130), (290, 380)):
        d.line((x0, 19, x1, 19), fill=PLATA); d.line((x0, 20, x1, 20), fill=(14, 14, 22))
        gema(d, x0, 19, 3); gema(d, x1, 19, 3)
    caja(img, 10, 36, 409, 94)
    hundido(img, 17, 43, 402, 87)
    d = ImageDraw.Draw(img)
    filete(d, 17, 43, 61, 87)
    d.rectangle((22, 48, 56, 82), fill=(0, 0, 0))                       # aqui va el dibujo del objeto
    for x0, rotulo in ((10, "TE OFRECEN"), (214, "TU OFERTA")):
        caja(img, x0, 100, x0 + 195, 439)
        hundido(img, x0 + 7, 122, x0 + 188, 432)
        texto(ImageDraw.Draw(img), (x0 + 98, 111), rotulo, F("georgiab.ttf", 11))
    return img


def habilidades():
    """Fondo de frmSkills3 (397 x 584): una fila de 22 px por habilidad."""
    w, h = 397, 584
    img = escena(w, h, (0, 0, 800, 600), 0.42, 2.0)
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, w - 1, h - 1)
    texto(d, (w // 2, 20), "HABILIDADES", F("georgiab.ttf", 16))
    for x0, x1 in ((30, 110), (287, 367)):
        d.line((x0, 20, x1, 20), fill=PLATA); d.line((x0, 21, x1, 21), fill=(14, 14, 22))
        gema(d, x0, 20, 3); gema(d, x1, 20, 3)
    caja(img, 12, 52, w - 13, 542)
    hundido(img, 19, 56, w - 20, 538)
    d = ImageDraw.Draw(img)
    for i in range(22):
        y = 56 + i * 22
        if i % 2:
            d.rectangle((19, y, w - 20, y + 21), fill=(20, 20, 30))
        d.rectangle((290, y + 2, 327, y + 19), fill=(4, 4, 8), outline=(92, 94, 110))
    for x, y in ((8, 8), (w - 9, 8), (8, h - 9), (w - 9, h - 9)):
        gema(d, x, y, 4, (30, 80, 160))
    return img


def signo(mas):
    """Boton cuadrado de + o - (22 x 18)."""
    img = Image.new("RGB", (22, 18), (20, 20, 30))
    d = ImageDraw.Draw(img)
    filete(d, 0, 0, 21, 17)
    d.rectangle((5, 5, 16, 12), fill=(24, 40, 92))
    d.rectangle((7, 8, 14, 9), fill=CLARO)
    if mas:
        d.rectangle((10, 5, 11, 12), fill=CLARO)
    return img


def boton(w, h, s, tam, encendido=False, activo=True, tramo=(24, 27)):
    img = Image.new("RGB", (w, h))
    placa(img, 0, 0, w - 1, h - 1, s, F("georgiab.ttf", tam), activo, tramo)
    return ImageEnhance.Brightness(img).enhance(1.45) if encendido else img


if __name__ == "__main__":
    SALIDA.mkdir(parents=True, exist_ok=True)
    for nombre, img in (("panel", panel()), ("inventario", centro(False)), ("hechizos", centro(True)), ("fondo", fondo())):
        img.save(SALIDA / f"{nombre}.jpg", quality=95)
        print(nombre, img.size)
    for nombre, img in (("comercio", comercio()),
                        ("comprar", boton(190, 28, "COMPRAR", 13)), ("comprar_on", boton(190, 28, "COMPRAR", 13, True)),
                        ("vender", boton(190, 28, "VENDER", 13)), ("vender_on", boton(190, 28, "VENDER", 13, True)),
                        ("salir", boton(80, 26, "SALIR", 11)), ("salir_on", boton(80, 26, "SALIR", 11, True))):
        img.save(SALIDA / f"{nombre}.jpg", quality=95)
        print(nombre, img.size)
    img = comercio("BÓVEDA", "EN LA BÓVEDA", False); img.save(SALIDA / "banco.jpg", quality=95)
    intercambio().save(SALIDA / "intercambio.jpg", quality=95)
    for nombre, w, h, s, tam in (("retirar", 190, 28, "RETIRAR", 13), ("depositar", 190, 28, "DEPOSITAR", 13),
                                 ("ofrecer", 176, 26, "OFRECER", 12), ("aceptar", 86, 26, "ACEPTAR", 10),
                                 ("rechazar", 86, 26, "RECHAZAR", 10), ("cerrar", 84, 26, "CERRAR", 11)):
        boton(w, h, s, tam).save(SALIDA / f"{nombre}.jpg", quality=95)
        boton(w, h, s, tam, True).save(SALIDA / f"{nombre}_on.jpg", quality=95)
        if nombre in ("aceptar", "rechazar"):
            boton(w, h, s, tam, activo=False).save(SALIDA / f"{nombre}_off.jpg", quality=95)
    habilidades().save(SALIDA / "habilidades.jpg", quality=95)
    misiones().save(SALIDA / "misiones.jpg", quality=95)
    for nombre, s in (("aceptar", "ACEPTAR"), ("entregar", "ENTREGAR"), ("comerciar", "COMERCIAR"), ("cerrar", "CERRAR")):
        boton(120, 30, s, 11, tramo=(21, 23)).save(SALIDA / f"mis_{nombre}.jpg", quality=95)
    signo(True).save(SALIDA / "mas.jpg", quality=95)
    signo(False).save(SALIDA / "menos.jpg", quality=95)
    boton(90, 28, "ACEPTAR", 11).save(SALIDA / "aceptarsk.jpg", quality=95)
