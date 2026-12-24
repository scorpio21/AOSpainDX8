"""Genera las dos pantallas de presentacion (cli/Graficos/noland.jpg y aospain.jpg).

Uso: python Herramientas/generar_presentacion.py   (necesita Pillow)
"""
from PIL import Image, ImageChops, ImageDraw, ImageFilter
from generar_crear_personaje import GRAF, fuente
from generar_ventanas_juego import ILUSTRACIONES, marco, rombo, sombra

TAM = (800, 597)     # el interior de frmPres
ORO = (250, 220, 140)


def fondo(nombre):
    return Image.open(ILUSTRACIONES / nombre).convert("RGB").resize(TAM, Image.LANCZOS)


def logo(img, ancho, centro_y):
    """Pega el logotipo, pintado sobre negro: lo oscuro queda transparente."""
    l = Image.open(ILUSTRACIONES / "logo.jpg").convert("RGB")
    r, g, b = l.split()
    m = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: max(0, min(255, (v - 24) * 6)))
    caja = m.point(lambda v: 255 if v > 128 else 0).getbbox()
    l, m = l.crop(caja), m.crop(caja)
    tam = (ancho, round(ancho * l.height / l.width))
    l, m = l.resize(tam, Image.LANCZOS), m.resize(tam, Image.LANCZOS)
    x, y = (TAM[0] - tam[0]) // 2, centro_y - tam[1] // 2
    halo = Image.new("L", TAM, 0)
    halo.paste(m, (x, y))
    halo = halo.filter(ImageFilter.MaxFilter(9)).filter(ImageFilter.GaussianBlur(8))
    img.paste(Image.new("RGB", TAM, (8, 4, 16)), (0, 0), halo)
    img.paste(l, (x, y), m)


def frase(img, y, texto, tam, color=ORO, tipo="i"):
    f = fuente(tam, tipo)
    a = f.getlength(texto)
    sombra(img, (400 - a / 2 - 14, y - tam * 0.62, 400 + a / 2 + 14, y + tam * 0.62), 150, 14)
    ImageDraw.Draw(img).text((400, y), texto, font=f, anchor="mm", fill=color,
                             stroke_width=2, stroke_fill=(20, 10, 30))


def web(img):
    frase(img, 576, "www.aospain.com", 17, (214, 200, 236), "n")


def primera():
    img = fondo("presentacion1.jpg")
    frase(img, 42, "La realidad ya ha dejado de existir, ahora tu mundo es este...", 27)
    frase(img, 82, "Tu vida no volverá a ser la misma", 22, (236, 226, 250))
    logo(img, 330, 515)
    web(img)
    return img


def segunda():
    img = fondo("presentacion2.jpg")
    frase(img, 26, "Neptuno · Venus · Maiden · Marte · Zeus · Tempus · Pyros · Eris · Thor · Ulises", 16, (236, 226, 250), "n")
    frase(img, 64, "La realidad ha dejado de existir...", 34)
    frase(img, 448, "Ahora tu mundo es este...", 32)
    logo(img, 330, 515)
    web(img)
    return img


if __name__ == "__main__":
    for imagen, nombre in ((primera(), "NOLAND.JPG"), (segunda(), "aospain.jpg")):
        marco(imagen)
        imagen.save(GRAF / nombre, quality=95, subsampling=0)
