"""Genera el fondo de la ventana del mercado (780x560).

Uso: python Herramientas/generar_mercado.py   (necesita Pillow)

Las pestanas, listas, textos y botones los dibuja frmMercado.frm; aqui solo van la
ilustracion, el marco y los paneles. Las medidas coinciden con las del formulario.
"""
import pathlib

from PIL import Image, ImageDraw, ImageEnhance

RAIZ = pathlib.Path(__file__).resolve().parent.parent
ANCHO, ALTO = 780, 560
ORO, ORO_OSCURO, NOCHE = (214, 170, 82), (112, 84, 40), (16, 10, 22)
PANELES = [(12, 12, 756, 42), (12, 60, 572, 488), (590, 60, 178, 122), (590, 188, 178, 360)]


def main():
    arte = Image.open(RAIZ / "Herramientas" / "arte" / "frmCarp.jpg").convert("RGB")
    alto = arte.width * ALTO // ANCHO
    fondo = arte.crop((0, 100, arte.width, 100 + alto)).resize((ANCHO, ALTO), Image.LANCZOS)
    fondo = ImageEnhance.Brightness(fondo).enhance(0.4).convert("RGBA")

    capa = Image.new("RGBA", fondo.size)
    d = ImageDraw.Draw(capa)
    for x, y, w, h in PANELES:
        d.rectangle((x, y, x + w - 1, y + h - 1), fill=NOCHE + (226,), outline=ORO_OSCURO + (255,))
    d.rectangle((0, 0, ANCHO - 1, ALTO - 1), outline=ORO + (255,), width=3)
    d.rectangle((5, 5, ANCHO - 6, ALTO - 6), outline=ORO_OSCURO + (255,))

    salida = RAIZ / "cli" / "Graficos" / "Ventanas" / "frmMercado.jpg"
    Image.alpha_composite(fondo, capa).convert("RGB").save(salida, quality=93)
    print(salida)


if __name__ == "__main__":
    main()
