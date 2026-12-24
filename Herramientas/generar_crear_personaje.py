"""Genera las imagenes de crear personaje (cli/Graficos/CrearPersonaje) y de los avisos
(cli/Graficos/Avisos), y centra el texto de los botones de crear cuenta.

Usa el paisaje y el logo de Cargando.jpg y tine de violeta los retratos y el mapa
originales, que solo se leen. Las posiciones coinciden con frmCrearPersonaje.

Uso: python Herramientas/generar_crear_personaje.py   (necesita Pillow)
"""
import pathlib
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps

GRAF = pathlib.Path(__file__).resolve().parent.parent / "cli" / "Graficos"
SALIDA = GRAF / "CrearPersonaje"
ARTE = Image.open(GRAF / "Cargando.jpg").convert("RGB")
ORO, LILA, CLARO, CAMPO, NOCHE = (214, 170, 84), (112, 84, 170), (226, 214, 240), (30, 23, 52), (16, 12, 29)
TITULO, SUAVE = (240, 208, 128), (168, 154, 194)
CLASES = ["Mago", "Clerigo", "Guerrero", "Asesino", "Ladron", "Bardo", "Druida", "Bandido", "Paladin", "Cazador",
          "Pescador", "Herrero", "Leñador", "Minero", "Carpintero"]
HABILIDADES = ["Equitación", "Magia", "Robar", "Tácticas de combate", "Combate con armas", "Meditar", "Apuñalar",
               "Ocultarse", "Supervivencia", "Talar árboles", "Comercio", "Defensa con escudos", "Pesca", "Minería",
               "Carpintería", "Herrería", "Liderazgo", "Domar animales", "Proyectiles", "Combate sin armas",
               "Navegación", "Resistencia mágica"]
BOTONES = {0: ("Crear personaje", 584, 552, 180, 34), 1: ("Volver atrás", 36, 552, 180, 34),
           2: ("Tirar dados", 40, 494, 212, 30)}


def fuente(tam, tipo="b"):
    return ImageFont.truetype({"b": "palab.ttf", "n": "pala.ttf", "i": "palai.ttf"}[tipo], tam)


def panel(img, x0, y0, x1, y1, alfa=225):
    capa = Image.new("RGB", img.size, NOCHE)
    m = Image.new("L", img.size, 0)
    ImageDraw.Draw(m).rounded_rectangle((x0, y0, x1, y1), 8, fill=alfa)
    img.paste(capa, (0, 0), m)
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((x0, y0, x1, y1), 8, outline=ORO, width=2)
    d.rounded_rectangle((x0 + 4, y0 + 4, x1 - 4, y1 - 4), 5, outline=(70, 52, 110))


def campo(d, x, y, w, h):
    d.rectangle((x, y, x + w - 1, y + h - 1), fill=CAMPO, outline=LILA)


def rotulo(d, x, y, s, tam=14, ancla="lm", color=TITULO, tipo="b"):
    d.text((x + 1, y + 1), s, font=fuente(tam, tipo), anchor=ancla, fill=(0, 0, 0))
    d.text((x, y), s, font=fuente(tam, tipo), anchor=ancla, fill=color)


def centrado(d, w, h, s, tam, color):
    """Centra en horizontal por el contorno del texto y en vertical por la altura de las mayusculas."""
    f = fuente(tam)
    alto = -f.getbbox("E", anchor="ls")[1]
    izq, _, der, _ = f.getbbox(s, anchor="ls")     # contorno real de las letras
    x, y = round((w - (der - izq)) / 2) - izq, round((h + alto) / 2)
    d.text((x + 1, y + 1), s, font=f, anchor="ls", fill=(0, 0, 0))
    d.text((x, y), s, font=f, anchor="ls", fill=color)


def boton(s, w, h, vivo, tam=15):
    img = Image.new("RGB", (w, h))
    d = ImageDraw.Draw(img)
    a, b = ((150, 96, 214), (92, 52, 150)) if vivo else ((112, 66, 170), (62, 34, 108))
    for y in range(h):
        d.line((0, y, w, y), fill=tuple(int(p + (q - p) * y / h) for p, q in zip(a, b)))
    d.rectangle((0, 0, w - 1, h - 1), outline=ORO, width=2)
    d.rectangle((3, 3, w - 4, h - 4), outline=(150, 116, 200))
    centrado(d, w, h, s, tam, (255, 244, 214) if vivo else (240, 224, 190))
    return img


def signo(d, x, y, mas):
    """Boton de 18 x 14 con + o -."""
    d.rectangle((x, y, x + 17, y + 13), fill=(82, 48, 132), outline=ORO)
    d.rectangle((x + 5, y + 6, x + 12, y + 7), fill=CLARO)
    if mas:
        d.rectangle((x + 8, y + 3, x + 9, y + 10), fill=CLARO)


def fondo():
    esc = ARTE.resize((800, 600), Image.LANCZOS)
    img = ImageEnhance.Brightness(esc.filter(ImageFilter.GaussianBlur(2))).enhance(0.6)
    # el logo y los rotulos del original se borran del todo para que no asomen detras
    borroso = ImageEnhance.Brightness(esc.filter(ImageFilter.GaussianBlur(30))).enhance(0.6)
    m = Image.new("L", img.size, 0)
    for zona in ((230, 20, 620, 140), (140, 190, 660, 600)):
        ImageDraw.Draw(m).rectangle(zona, fill=255)
    img.paste(borroso, (0, 0), m.filter(ImageFilter.GaussianBlur(12)))
    # logo del juego, con los bordes difuminados
    c = (255, 38, 592, 126)
    m = Image.new("L", (c[2] - c[0], c[3] - c[1]), 0)
    ImageDraw.Draw(m).rounded_rectangle((8, 8, m.width - 9, m.height - 9), 20, fill=255)
    lg = esc.crop(c).resize((230, 60), Image.LANCZOS)
    img.paste(lg, (285, 2), m.resize(lg.size).filter(ImageFilter.GaussianBlur(5)))
    d = ImageDraw.Draw(img)
    rotulo(d, 400, 73, "C R E A R   P E R S O N A J E", 17, "mm")
    d.line((200, 74, 262, 74), fill=ORO); d.line((538, 74, 600, 74), fill=ORO)
    d.rectangle((0, 0, 799, 599), outline=ORO, width=2)
    for x0, x1 in ((20, 272), (284, 506), (518, 780)):
        panel(img, x0, 92, x1, 538)
    d = ImageDraw.Draw(img)
    # izquierda: nombre, raza, sexo, clase y atributos
    rotulo(d, 40, 112, "Nombre")
    campo(d, 40, 122, 212, 24)
    for i, s in enumerate(("Es un juego de rol: los nombres obscenos o", "políticos se borran, y el personaje no se", "puede recuperar.")):
        rotulo(d, 40, 156 + i * 13, s, 11, color=SUAVE, tipo="i")
    for y, s in ((207, "Raza"), (241, "Sexo"), (275, "Clase")):
        rotulo(d, 40, y, s)
    d.line((40, 298, 252, 298), fill=LILA)
    rotulo(d, 146, 315, "Atributos", 15, "mm")
    for i, s in enumerate(("Fuerza", "Agilidad", "Inteligencia", "Carisma", "Constitución")):
        y = 330 + i * 31
        campo(d, 40, y, 212, 27)
        rotulo(d, 52, y + 15, s, color=CLARO, tipo="n")
        d.line((206, y + 4, 206, y + 22), fill=LILA)
    # centro: retrato y ciudad
    d.rectangle((310, 108, 479, 320), fill=CAMPO, outline=ORO)
    rotulo(d, 395, 338, "Comenzar en", 15, "mm")
    d.rectangle((310, 380, 479, 526), fill=CAMPO, outline=ORO)
    # derecha: habilidades
    rotulo(d, 534, 114, "Habilidades", 15)
    rotulo(d, 724, 114, "Puntos libres", 12, "rm", SUAVE, "n")
    campo(d, 732, 104, 34, 20)
    for i, s in enumerate(HABILIDADES):
        y = 130 + i * 18
        if i % 2 == 0:
            d.rectangle((530, y, 768, y + 17), fill=(27, 20, 47))
        rotulo(d, 536, y + 10, s, 13, color=CLARO, tipo="n")
        signo(d, 690, y + 2, False)
        d.rectangle((712, y + 1, 741, y + 16), fill=(10, 8, 20), outline=(80, 60, 122))
        signo(d, 746, y + 2, True)
    for s, x, y, w, h in BOTONES.values():
        img.paste(boton(s, w, h, False), (x, y))
    return img


def violeta(im):
    return ImageOps.colorize(im.convert("L"), (14, 9, 30), (236, 226, 250), (124, 98, 170))


def recentrar(nombre, s):
    """Borra el texto de un boton de crear cuenta (cada fila es de un solo color) y lo escribe centrado."""
    ruta = GRAF / "Principal" / f"CrearCuenta_{nombre}.jpg"
    img = Image.open(ruta).convert("RGB")
    w, h = img.size
    img.paste(img.crop((12, 6, 13, h - 6)).resize((w - 24, h - 12)), (12, 6))
    centrado(ImageDraw.Draw(img), w, h, s, 15, (240, 224, 190))
    img.save(ruta, quality=95, subsampling=0)


def fondo_aviso():
    """400 x 700: la ventana usa solo la altura que necesita."""
    esc = ARTE.crop((0, 60, 240, 480)).resize((400, 700), Image.LANCZOS).filter(ImageFilter.GaussianBlur(12))
    return Image.blend(ImageEnhance.Brightness(esc).enhance(0.6), Image.new("RGB", esc.size, NOCHE), 0.7)


if __name__ == "__main__":
    SALIDA.mkdir(exist_ok=True)
    guardar = lambda im, n: im.save(SALIDA / f"{n}.jpg", quality=95, subsampling=0)
    guardar(fondo(), "Fondo")
    for i, (s, _, _, w, h) in BOTONES.items():
        guardar(boton(s, w, h, True), f"Boton{i}")
    for c in CLASES:
        guardar(violeta(Image.open(GRAF / f"{c}.jpg")), c)
    guardar(ARTE.crop((16, 285, 118, 413)).resize((167, 210), Image.LANCZOS), "SinRetrato")
    mapa = Image.open(GRAF / "CP-Ullathorpe.jpg").convert("RGB")
    guardar(Image.blend(mapa, violeta(ImageEnhance.Brightness(mapa).enhance(1.3)), 0.6), "Mapa")
    for est in "NIA":
        recentrar("BAtras" + est, "Atrás")
        recentrar("BCrear" + est, "Crear cuenta")
    SALIDA = GRAF / "Avisos"
    SALIDA.mkdir(exist_ok=True)
    guardar(fondo_aviso(), "Fondo")
    for n, s in (("Aceptar", "Aceptar"), ("Si", "Sí"), ("No", "No")):
        guardar(boton(s, 140, 34, False), n)
        guardar(boton(s, 140, 34, True), n + "_on")
