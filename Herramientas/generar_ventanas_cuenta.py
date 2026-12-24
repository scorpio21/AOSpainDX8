"""Genera las imagenes de eliminar, recuperar y cambiar la clave de una cuenta en cli/Graficos/VentanasCuenta.

Las posiciones coinciden con frmEliminarCuenta, frmRecuperarCuenta y frmCambiarPass.

Uso: python Herramientas/generar_ventanas_cuenta.py   (necesita Pillow)
"""
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter
from generar_crear_personaje import ARTE, GRAF, LILA, NOCHE, ORO, SUAVE, boton, campo, rotulo

SALIDA = GRAF / "VentanasCuenta"
ANCHO = 420
ROJIZO = (244, 150, 140)


def ventana(alto, titulo, texto, campos, color=SUAVE, sin_caja=()):
    esc = ARTE.crop((0, 0, 640, 480)).resize((ANCHO * 2, ANCHO * 3 // 2), Image.LANCZOS).crop((0, 100, ANCHO, 100 + alto))
    img = ImageEnhance.Brightness(esc.filter(ImageFilter.GaussianBlur(10))).enhance(0.7)
    img = Image.blend(img, Image.new("RGB", img.size, NOCHE), 0.7)
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, ANCHO - 1, alto - 1), outline=ORO, width=2)
    d.rectangle((5, 5, ANCHO - 6, alto - 6), outline=(70, 52, 110))
    rotulo(d, ANCHO // 2, 28, titulo, 17, "mm")
    d.line((40, 46, ANCHO - 40, 46), fill=ORO)
    for i, s in enumerate(texto):
        rotulo(d, ANCHO // 2, 64 + i * 17, s, 13, "mm", color, "n")
    for i, s in enumerate(campos):
        y = 106 + i * 56
        rotulo(d, 40, y, s, 14)
        if i not in sin_caja:
            campo(d, 40, y + 12, 340, 27)
    return img


def rojo(img):
    r, g, b = img.split()
    return Image.merge("RGB", (b, g.point(lambda v: int(v * 0.85)), r.point(lambda v: int(v * 0.7))))


if __name__ == "__main__":
    SALIDA.mkdir(exist_ok=True)
    guardar = lambda im, n: im.save(SALIDA / f"{n}.jpg", quality=95, subsampling=0)
    guardar(ventana(392, "Eliminar cuenta", ("Se eliminará la cuenta con todos sus personajes.", "Esta acción no se puede deshacer."),
                    ("Nombre de la cuenta", "Contraseña", "Correo electrónico", "Respuesta secreta"), ROJIZO), "Eliminar")
    ayuda = ("Recupera una cuenta perdida o robada.", "Escribe los datos con los que la creaste.")
    guardar(ventana(280, "Recuperar cuenta", ayuda, ("Nombre de la cuenta", "Correo electrónico")), "Recuperar1")
    guardar(ventana(392, "Recuperar cuenta", ("Responde a tu pregunta secreta", "para recibir una contraseña nueva."),
                    ("Nombre de la cuenta", "Correo electrónico", "Pregunta secreta", "Respuesta"), sin_caja=(2,)), "Recuperar2")
    guardar(ventana(448, "Cambiar contraseña", ("Responde a tu pregunta secreta", "y elige una contraseña nueva."),
                    ("Pregunta secreta", "Respuesta secreta", "Contraseña actual", "Contraseña nueva", "Repite la contraseña nueva"),
                    sin_caja=(0,)), "Cambiar")
    for n, s in (("Cancelar", "Cancelar"), ("Siguiente", "Siguiente"), ("Recuperar", "Recuperar"), ("Cambiar_b", "Cambiar")):
        guardar(boton(s, 160, 36, False), n)
        guardar(boton(s, 160, 36, True), n + "_on")
    for vivo, fin in ((False, ""), (True, "_on")):
        # el fondo se vuelve rojo; el borde dorado y el texto se conservan
        b = boton("Eliminar", 160, 36, vivo)
        r = rojo(b)
        m = b.convert("RGB")
        px, pr = m.load(), r.load()
        for x in range(160):
            for y in range(36):
                c = px[x, y]
                if c[2] > c[0] + 12:
                    px[x, y] = pr[x, y]
        guardar(m, "Eliminar_b" + fin)
