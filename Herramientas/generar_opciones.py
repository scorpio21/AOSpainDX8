"""Genera las imagenes de la ventana de opciones en cli/Graficos/Opciones.

Las posiciones coinciden con frmOpciones.

Uso: python Herramientas/generar_opciones.py   (necesita Pillow)
"""
from PIL import ImageDraw

from generar_crear_personaje import GRAF, boton, campo, rotulo
from generar_ventanas_cuenta import ventana

SALIDA = GRAF / "Opciones"

if __name__ == "__main__":
    SALIDA.mkdir(exist_ok=True)
    guardar = lambda im, n: im.save(SALIDA / f"{n}.jpg", quality=95, subsampling=0)
    img = ventana(392, "Opciones", (), ())
    d = ImageDraw.Draw(img)
    for i, s in enumerate(("Música", "Efectos", "Ambiente", "Voces", "Pájaros")):
        y = 82 + i * 40
        rotulo(d, 40, y, s, 15)
        campo(d, 140, y - 5, 190, 11)
    guardar(img, "Opciones")
    for vivo, fin in ((False, ""), (True, "_on")):
        for n, s, w in (("Musica_si", "Música: sí", 160), ("Musica_no", "Música: no", 160),
                        ("Efectos_si", "Efectos: sí", 160), ("Efectos_no", "Efectos: no", 160), ("Cerrar", "Cerrar", 340)):
            guardar(boton(s, w, 36, vivo), n + fin)
