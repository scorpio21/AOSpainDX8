"""Genera los fondos de las ventanas de oficios (yunque, fragua y carpinteria) y de sus animaciones.

Uso: python Herramientas/generar_herreria.py   (necesita Pillow)

La lista, las pestanas, los textos y los botones los dibuja frmHerrero.frm; aqui solo van
la ilustracion, el marco y los paneles. Las medidas coinciden con las del formulario.
"""
import pathlib

from PIL import Image, ImageDraw, ImageEnhance

RAIZ = pathlib.Path(__file__).resolve().parent.parent
ANCHO, ALTO = 680, 500
ORO, ORO_OSCURO, NOCHE = (214, 170, 82), (112, 84, 40), (16, 10, 22)
PANELES = [(12, 10, 656, 80), (12, 122, 280, 366), (300, 122, 368, 366)]
CAJAS = [(20, 15, 70, 70)]     # las casillas de los lingotes las dibuja el formulario


def trabajo(arte, caja=(200, 230, 900, 680), nombre="frmTrabajo"):
    """Fondo de frmTrabajo: la forja de cerca, con un panel abajo para el progreso."""
    fondo = arte.crop(caja).resize((560, 360), Image.LANCZOS).convert("RGBA")
    capa = Image.new("RGBA", fondo.size)
    d = ImageDraw.Draw(capa)
    d.rectangle((12, 10, 547, 43), fill=NOCHE + (205,), outline=ORO_OSCURO + (255,), width=2)
    d.rectangle((12, 262, 547, 347), fill=NOCHE + (228,), outline=ORO_OSCURO + (255,), width=2)
    d.rectangle((0, 0, 559, 359), outline=ORO + (255,), width=3)
    d.rectangle((5, 5, 554, 354), outline=ORO_OSCURO + (255,))
    salida = RAIZ / "cli" / "Graficos" / "Ventanas" / (nombre + ".jpg")
    Image.alpha_composite(fondo, capa).convert("RGB").save(salida, quality=93)
    print(salida)


def main():
    madera = Image.open(RAIZ / "Herramientas" / "arte" / "frmCarp.jpg").convert("RGB")
    trabajo(madera, (190, 320, 890, 770), "frmTrabajoMadera")
    lista(madera, "frmCarp")
    pocion = Image.open(RAIZ / "Herramientas" / "arte" / "frmAlquimia.jpg").convert("RGB")
    trabajo(pocion, (60, 560, 1040, 1190), "frmTrabajoPocion")
    lista(pocion, "frmAlquimia")
    tela = Image.open(RAIZ / "Herramientas" / "arte" / "frmSastre.jpg").convert("RGB")
    trabajo(tela, (30, 540, 1010, 1170), "frmTrabajoTela")
    lista(tela, "frmSastre")
    arte = Image.open(RAIZ / "Herramientas" / "arte" / "frmHerrero.jpg").convert("RGB")
    trabajo(arte)
    lista(arte, "frmHerrero")


def lista(arte, nombre):
    alto = arte.width * ALTO // ANCHO
    arriba = (arte.height - alto) // 3
    fondo = arte.crop((0, arriba, arte.width, arriba + alto)).resize((ANCHO, ALTO), Image.LANCZOS)
    fondo = ImageEnhance.Brightness(fondo).enhance(0.55).convert("RGBA")

    capa = Image.new("RGBA", fondo.size)
    d = ImageDraw.Draw(capa)
    for x, y, w, h in PANELES:
        d.rectangle((x, y, x + w - 1, y + h - 1), fill=NOCHE + (222,), outline=ORO_OSCURO + (255,), width=2)
    for x, y, w, h in CAJAS:
        d.rectangle((x, y, x + w - 1, y + h - 1), fill=(6, 3, 10, 235), outline=ORO_OSCURO + (255,))
    d.rectangle((0, 0, ANCHO - 1, ALTO - 1), outline=ORO + (255,), width=3)
    d.rectangle((5, 5, ANCHO - 6, ALTO - 6), outline=ORO_OSCURO + (255,))
    for x in (0, ANCHO - 11):
        for y in (0, ALTO - 11):
            d.rectangle((x, y, x + 10, y + 10), fill=ORO + (255,), outline=NOCHE + (255,), width=2)

    salida = RAIZ / "cli" / "Graficos" / "Ventanas" / (nombre + ".jpg")
    Image.alpha_composite(fondo, capa).convert("RGB").save(salida, quality=93)
    print(salida)


if __name__ == "__main__":
    main()
