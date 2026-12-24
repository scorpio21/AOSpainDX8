"""Genera en cli/Graficos/Ventanas los fondos y botones de las ventanas del juego
(oficios, clanes, foro, estadisticas, ayuda...).

VENTANAS describe cada una: lo que se dibuja y donde va cada control de su .frm, en pixeles.
Las que tienen una ilustracion en Herramientas/arte la llevan de fondo, con marco y botones labrados,
y al generarlas se colocan tambien los controles en el formulario.

Uso: python Herramientas/generar_ventanas_juego.py   (necesita Pillow)
"""
import re
import unicodedata
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter
from generar_crear_personaje import ARTE, GRAF, NOCHE, ORO, SUAVE, boton, campo, centrado, fuente, rotulo

SALIDA = GRAF / "Ventanas"
ILUSTRACIONES = GRAF.parent.parent / "Herramientas" / "arte"
CODIGO = GRAF.parent / "codigo" / "formularios"
VENTANAS = {}


class Ventana:
    def __init__(self, form, ancho, alto, titulo, cerrar, intro=None):
        self.form, self.ancho, self.alto, self.titulo = form, ancho, alto, titulo
        self.cerrar, self.intro = cerrar, intro      # botones de Escape y de Intro
        self.dibujo, self.controles = [], []
        self.arte = (ILUSTRACIONES / (form + ".jpg")).exists()
        VENTANAS[form] = self

    def rot(self, x, y, s, suave=False, centro=False):
        self.dibujo.append(("rot", x, y, s, suave, centro))
        return self

    def caja(self, x, y, w, h):
        self.dibujo.append(("caja", x, y, w, h))
        return self

    def ctl(self, tipo, nombre, x, y, w, h, i=None, **p):
        self.controles.append((tipo, nombre, i, x, y, w, h, p))
        return self

    def txt(self, nombre, x, y, w, h=27, i=None, **p):
        """Campo de texto, metido dentro de su caja."""
        self.caja(x, y, w, h)
        m = 6 if p.get("MultiLine") else 5
        return self.ctl("TextBox", nombre, x + 8, y + m, w - 16, h - 2 * m, i, **p)

    def lista(self, nombre, x, y, w, filas, i=None, caja=True, **p):
        if caja:
            self.caja(x, y, w, filas * 14 + 8)
        return self.ctl("ListBox", nombre, x + 3, y + 3, w - 6, filas * 14 + 2, i, **p)

    def eti(self, nombre, x, y, w, i=None, h=17, **p):
        return self.ctl("Label", nombre, x, y, w, h, i, **p)

    def bot(self, nombre, s, x, y, w, i=None, **p):
        return self.ctl("Image", nombre, x, y, w, 32, i, Texto=s, **p)

    def fila(self, *botones, w=None):
        """Botones repartidos abajo: (nombre, texto[, indice])."""
        n = len(botones)
        w = w or min(150, (self.ancho - 40 - 10 * (n - 1)) // n)
        x = (self.ancho - n * w - 10 * (n - 1)) // 2
        for k, b in enumerate(botones):
            self.bot(b[0], b[1], x + k * (w + 10), self.alto - 50, w, b[2] if len(b) > 2 else None)
        return self


def V(*a, **k):
    return Ventana(*a, **k)


V("frmCantidad", 400, 320, "¿Cuántos quieres tirar?", "Unload Me", "Command1") \
    .txt("Text1", 90, 222, 220).fila(("Command1", "Aceptar"), ("Command2", "Tirar todo"), w=120)
V("frmMSG", 460, 580, "Mensajes a los GM", "Command1") \
    .rot(230, 232, "Elige un usuario y lo que quieres hacer", True, True).lista("List1", 70, 248, 320, 14) \
    .bot("mnuIR", "Ir con él", 70, 470, 100).bot("mnutraer", "Traerlo", 180, 470, 100).bot("mnuBorrar", "Borrar", 290, 470, 100) \
    .fila(("Command1", "Cerrar"))
v = V("frmForo", 520, 600, "Foro", "Command2").caja(40, 262, 440, 260) \
    .lista("List", 40, 262, 440, 18, caja=False) \
    .ctl("TextBox", "Text", 48, 268, 430, 248, 0, MultiLine=1, Locked=1, Visible=0) \
    .eti("Label1", 52, 270, 100, Caption="Título", Visible=0) \
    .ctl("TextBox", "MiMensaje", 52, 290, 416, 22, 0, BorderStyle=1, Visible=0) \
    .eti("Label2", 52, 320, 100, Caption="Mensaje", Visible=0) \
    .ctl("TextBox", "MiMensaje", 52, 340, 416, 176, 1, BorderStyle=1, MultiLine=1, Visible=0) \
    .fila(("Command1", "Dejar mensaje"), ("Command3", "Ver mensajes"), ("Command2", "Cerrar"), w=130)
v = V("frmEstadisticas", 720, 584, "Estadísticas", "Command1", "Command1") \
    .rot(46, 212, "Atributos").caja(40, 224, 190, 100).rot(46, 344, "Reputación").caja(40, 356, 190, 160) \
    .rot(256, 212, "Habilidades").caja(250, 224, 430, 292)
for k in range(5):
    v.eti("Atri", 52, 230 + k * 18, 170, k + 1)
for k in range(7):
    v.eti("Label4", 52, 362 + k * 22, 170, k + 1)
for k in range(22):
    v.eti("Skills", 264 + 212 * (k // 11), 232 + (k % 11) * 26, 196, k + 1)
v.fila(("Command1", "Cerrar"))
V("frmtip", 460, 420, "¿Sabías que...?", "Command1", "Command1") \
    .caja(40, 238, 380, 96).eti("tip", 52, 250, 356, h=72, Alignment=2) \
    .ctl("CheckBox", "Check1", 52, 369, 13, 13) \
    .rot(72, 376, "Mostrar la próxima vez", True).bot("Command1", "Aceptar", 300, 360, 120)
V("frmPasswd", 460, 580, "Datos del personaje", "Command2", "Command1") \
    .rot(230, 292, "Escribe un correo válido: ahí te llegará", True, True) \
    .rot(230, 309, "la contraseña si la pierdes.", True, True) \
    .rot(60, 338, "Correo electrónico").txt("txtCorreo", 60, 350, 340) \
    .rot(60, 394, "Contraseña").txt("txtPasswd", 60, 406, 340, PasswordChar="*") \
    .rot(60, 450, "Repite la contraseña").txt("txtPasswdCheck", 60, 462, 340, PasswordChar="*") \
    .fila(("Command2", "Volver"), ("Command1", "Aceptar"))
V("frmEntrenador", 480, 584, "Entrenador", "Command2", "Command1") \
    .rot(240, 320, "¿Con qué criatura deseas combatir?", True, True).lista("lstCriaturas", 92, 338, 296, 12) \
    .bot("Command2", "Salir", 92, 530, 143).bot("Command1", "Luchar", 245, 530, 143)
V("frmSpawnList", 440, 580, "Crear criatura", "Command2", "Command1") \
    .rot(220, 264, "Selecciona la criatura", True, True).lista("lstCriaturas", 70, 280, 300, 14) \
    .fila(("Command2", "Salir"), ("Command1", "Crear"), w=130)
V("frmHerrero", 480, 584, "Herrería", "Command4", "Command3") \
    .bot("Command1", "Armas", 92, 296, 143).bot("Command2", "Armaduras", 245, 296, 143) \
    .lista("lstArmas", 92, 338, 296, 12).lista("lstArmaduras", 92, 338, 296, 12, caja=False, Visible=0) \
    .bot("Command4", "Salir", 92, 530, 143).bot("Command3", "Construir", 245, 530, 143)
V("frmCarp", 480, 584, "Carpintería", "Command4", "Command3") \
    .lista("lstArmas", 92, 296, 296, 12).rot(210, 502, "Cantidad").txt("Text1", 288, 488, 100, Text="1", MaxLength=4) \
    .bot("Command4", "Salir", 92, 530, 143).bot("Command3", "Construir", 245, 530, 143)
V("frmayuda", 640, 600, "Ayuda", "Command1", "Command1") \
    .txt("Text1", 40, 316, 560, 222, MultiLine=1, Locked=1).fila(("Command1", "Cerrar"))

V("frmGuildFoundation", 460, 580, "Fundar un clan", "Command2", "Command1") \
    .rot(230, 356, "No se permiten nombres obscenos ni discriminatorios:", True, True) \
    .rot(230, 373, "los administradores borrarán el clan y a sus miembros.", True, True) \
    .rot(60, 406, "Nombre del clan").txt("txtClanName", 60, 418, 340, MaxLength=30) \
    .rot(60, 464, "Web del clan").txt("Text2", 60, 476, 340).fila(("Command2", "Cancelar"), ("Command1", "Siguiente"))
v = V("frmGuildDetails", 720, 600, "Descripción y código del clan", "Command1(0)") \
    .rot(40, 328, "Descripción").txt("txtDesc", 40, 340, 640, 52, MultiLine=1) \
    .rot(40, 406, "Código de conducta").rot(40, 423, "Escribe al menos cuatro mandamientos para tus miembros.", True)
for k in range(8):
    v.txt("txtCodex1", 40 + 325 * (k // 4), 436 + (k % 4) * 27, 315, 25, k)
v.fila(("Command1", "Cancelar", 0), ("Command1", "Aceptar", 1))
V("frmGuildAdm", 460, 580, "Clanes", "Command3", "Command1") \
    .rot(230, 298, "Clanes registrados", True, True).lista("GuildsList", 80, 314, 300, 14) \
    .fila(("Command3", "Cerrar"), ("Command1", "Detalles"), w=135)
v = V("frmGuildBrief", 760, 600, "Detalles del clan", "Command1").caja(30, 198, 700, 92) \
    .rot(36, 306, "Código de conducta").caja(30, 318, 700, 140).rot(36, 472, "Descripción") \
    .txt("Desc", 30, 484, 700, 56, MultiLine=1, Locked=1)
for k, n in enumerate("nombre fundador creacion lider web Miembros eleccion Oro Enemigos Aliados".split()):
    v.eti(n, 40 + 350 * (k // 5), 202 + (k % 5) * 17, 330)
for k in range(8):
    v.eti("Codex", 40, 320 + k * 17, 680, k)
v.fila(("Command1", "Cerrar"), ("Command3", "Ofrecer paz"), ("aliado", "Declarar aliado"), ("Guerra", "Declarar guerra"),
       ("Command2", "Pedir ingreso"))
V("frmGuildLeader", 760, 600, "Administración del clan", "Command8") \
    .rot(34, 252, "Clanes").lista("guildslist", 28, 264, 226, 7).bot("Command4", "Ver clan", 28, 376, 226) \
    .rot(273, 252, "Miembros").lista("members", 267, 264, 226, 7).bot("Command2", "Ver miembro", 267, 376, 226) \
    .rot(512, 252, "Solicitudes de ingreso").lista("solicitudes", 506, 264, 226, 7) \
    .bot("Command1", "Ver solicitud", 506, 376, 226) \
    .rot(34, 426, "Noticias del clan").txt("txtguildnews", 28, 438, 420, 62, MultiLine=1) \
    .bot("Command3", "Actualizar", 168, 506, 140) \
    .bot("Command5", "Editar código y descripción", 472, 426, 260).bot("Command6", "Cambiar la web del clan", 472, 464, 260) \
    .bot("Command7", "Propuestas de paz", 472, 502, 260) \
    .caja(28, 550, 236, 27).eti("Miembros", 36, 555, 222).bot("Command8", "Cerrar", 280, 548, 200)
v = V("frmCharInfo", 680, 600, "Información del personaje", "Command1") \
    .rot(30, 308, "General").caja(24, 320, 310, 146) \
    .rot(352, 308, "Clanes").caja(346, 320, 310, 112).rot(352, 450, "Reputación").caja(346, 462, 310, 60)
for x, y, ns in ((34, 326, "Nombre Raza Clase Genero Nivel Oro Banco status"),
                 (356, 326, "Solicitudes solicitudesRechazadas fundo lider integro faccion"),
                 (356, 468, "Ciudadanos criminales reputacion")):
    for k, n in enumerate(ns.split()):
        v.eti(n, x, y + k * 17, 290)
v.fila(("Command1", "Cerrar"), ("Echar", "Echar"), ("desc", "Petición"), ("Rechazar", "Rechazar"), ("Aceptar", "Aceptar"))
V("frmGuildSol", 460, 580, "Solicitud de ingreso", "Command2") \
    .rot(230, 324, "Tu solicitud le llegará al líder del clan.", True, True) \
    .rot(230, 341, "Cuéntale por qué quieres entrar.", True, True) \
    .txt("Text1", 50, 358, 360, 136, MultiLine=1).fila(("Command2", "Cancelar"), ("Command1", "Enviar"))
V("frmUserRequest", 460, 580, "Petición de ingreso", "Command1") \
    .txt("Text1", 50, 344, 360, 160, MultiLine=1, Locked=1).fila(("Command1", "Cerrar"))
V("frmGuildNews", 720, 600, "Noticias del clan", "Command1") \
    .txt("news", 30, 300, 660, 108, MultiLine=1, Locked=1) \
    .rot(36, 426, "Clanes en guerra con nosotros").lista("guerra", 30, 438, 320, 6) \
    .rot(376, 426, "Clanes aliados").lista("aliados", 370, 438, 320, 6).fila(("Command1", "Cerrar"))
V("frmGuildURL", 460, 420, "Web del clan", "Unload Me", "Command1") \
    .rot(60, 296, "Dirección de la página").txt("Text1", 60, 308, 340).fila(("Command1", "Guardar"))
V("frmPeaceProp", 480, 580, "Ofertas de paz", "Command1").lista("lista", 50, 352, 380, 10) \
    .fila(("Command1", "Cerrar"), ("Command2", "Detalles"), ("Command3", "Aceptar"))
V("frmCommet", 460, 580, "Oferta de paz", "Command2") \
    .rot(230, 336, "Escribe un mensaje para el líder del otro clan.", True, True) \
    .txt("Text1", 50, 354, 360, 144, MultiLine=1).fila(("Command2", "Cancelar"), ("Command1", "Enviar"))


def imagen(texto, ancho, arte=False):
    """Nombre del fichero de un boton: el texto sin acentos ni espacios y su ancho."""
    s = unicodedata.normalize("NFD", texto).encode("ascii", "ignore").decode().lower()
    return ("l_%s_%d" if arte else "b_%s_%d") % (re.sub(r"\W+", "-", s), ancho)


def rombo(d, x, y, r):
    """Gema violeta engarzada en oro."""
    d.polygon(((x, y - r), (x + r, y), (x, y + r), (x - r, y)), fill=(120, 60, 200), outline=(236, 200, 120))
    d.polygon(((x, y - r + 2), (x + r - 2, y), (x, y)), fill=(196, 140, 255))


def marco(img):
    """Marco de hierro y oro con gemas en las esquinas y en el centro de cada lado."""
    w, h = img.size
    d = ImageDraw.Draw(img)
    for i, c in enumerate(((8, 6, 14), (92, 66, 34), (226, 184, 98), (150, 108, 50), (40, 28, 30), (18, 13, 26), (18, 13, 26),
                           (52, 38, 74), (112, 84, 170))):
        d.rectangle((i, i, w - 1 - i, h - 1 - i), outline=c)
    for sx, sy in ((0, 0), (1, 0), (0, 1), (1, 1)):
        p = lambda x, y: (w - 1 - x if sx else x, h - 1 - y if sy else y)
        d.polygon([p(0, 0), p(34, 0), p(24, 10), p(10, 10), p(10, 24), p(0, 34)], fill=(30, 22, 38), outline=(226, 184, 98))
        d.line([p(12, 34), p(12, 12), p(34, 12)], fill=(190, 146, 72))
        rombo(d, *p(9, 9), 6)
    for x, y in ((w // 2, h - 6), (5, h // 2), (w - 6, h // 2)):
        rombo(d, x, y, 5)


def sombra(img, caja, fuerza, borde):
    """Oscurece una zona con el borde difuminado, para que se lea lo que va encima."""
    m = Image.new("L", img.size, 0)
    ImageDraw.Draw(m).rounded_rectangle(caja, borde, fill=fuerza)
    img.paste(Image.new("RGB", img.size, (9, 6, 16)), (0, 0), m.filter(ImageFilter.GaussianBlur(borde)))


def cartel(img, texto):
    """Placa con el titulo, colgada del borde de arriba."""
    w = img.width
    f = fuente(22)
    a = round(f.getlength(texto)) // 2 + 34
    m = w // 2
    d = ImageDraw.Draw(img)
    forma = lambda e: ((m - a + e, 3 + e), (m + a - e, 3 + e), (m + a - e, 32), (m + a - 14, 46 - e), (m - a + 14, 46 - e), (m - a + e, 32))
    d.polygon(forma(0), fill=(24, 16, 34), outline=(226, 184, 98))
    d.polygon(forma(3), outline=(104, 74, 40))
    d.text((m + 1, 26), texto, font=f, anchor="mm", fill=(0, 0, 0))
    d.text((m, 25), texto, font=f, anchor="mm", fill=(250, 220, 140))
    rombo(d, m - a + 15, 24, 5)
    rombo(d, m + a - 15, 24, 5)


def boton_labrado(s, w, h, vivo):
    """Boton de metal violeta con cantos de oro; con el raton encima se enciende."""
    img = Image.new("RGB", (w, h))
    d = ImageDraw.Draw(img)
    a, b, c = ((178, 116, 240), (104, 54, 172), (66, 30, 116)) if vivo else ((98, 62, 142), (54, 32, 88), (30, 18, 52))
    for y in range(h):
        k = y / (h - 1)
        x, z, t = (a, b, k / 0.45) if k < 0.45 else (b, c, (k - 0.45) / 0.55)
        d.line((0, y, w, y), fill=tuple(int(p + (q - p) * t) for p, q in zip(x, z)))
    for i, o in enumerate(((20, 13, 20), (255, 222, 140) if vivo else (206, 164, 84), (120, 84, 40), (24, 14, 38))):
        d.rectangle((i, i, w - 1 - i, h - 1 - i), outline=o)
    d.line((4, 4, w - 5, 4), fill=(226, 190, 255) if vivo else (150, 114, 196))
    for x, sg in ((1, 1), (w - 2, -1)):
        for y, t in ((1, 1), (h - 2, -1)):
            d.polygon(((x, y), (x + 7 * sg, y), (x, y + 7 * t)), fill=(216, 174, 92))
    centrado(d, w, h, s, 15, (255, 250, 226) if vivo else (244, 222, 172))
    return img


def colocar(v):
    """Pone los controles del formulario donde dice la tabla (en twips: 15 por pixel)."""
    ruta = next(p for p in CODIGO.glob("*.frm") if p.stem.lower() == {"frmGuildSol": "frmsolicitud"}.get(v.form, v.form.lower()))
    t = ruta.read_bytes().decode("cp1252")
    corte = t.index("Attribute VB_Name")
    cab, resto = t[:corte], t[corte:]
    poner = lambda bloque, k, n: re.sub(r"(?m)^(\s+%s +=   )[^\r\n]*" % k, lambda m: m[1] + str(n), bloque, count=1)
    for k, n in (("ClientHeight", v.alto * 15), ("ClientWidth", v.ancho * 15), ("ScaleHeight", v.alto), ("ScaleWidth", v.ancho)):
        cab = poner(cab, k, n)
    for tipo, nombre, i, x, y, w, h, p in v.controles:
        for m in re.finditer(r"(?ms)^   Begin VB\.%s %s \r\n.*?^   End\r\n" % (tipo, nombre), cab):
            j = re.search(r"(?m)^      Index +=   (\d+)", m[0])
            if i is None or (j and int(j[1]) == i):
                b = m[0]
                for k, n in (("Left", x * 15), ("Top", y * 15), ("Width", w * 15), ("Height", h * 15)):
                    b = poner(b, k, n)
                if tipo == "Image":
                    b = poner(b, "Tag", '"%s"' % imagen(p["Texto"], w, v.arte))
                cab = cab[:m.start()] + b + cab[m.end():]
                break
        else:
            raise SystemExit("No esta en el formulario: %s.%s" % (v.form, nombre))
    ruta.write_bytes((cab + resto).encode("cp1252"))


def fondo_arte(v):
    img = Image.open(ILUSTRACIONES / (v.form + ".jpg")).convert("RGB")
    e = max(v.ancho / img.width, v.alto / img.height)
    img = img.resize((round(img.width * e), round(img.height * e)), Image.LANCZOS)
    x, y = (img.width - v.ancho) // 2, (img.height - v.alto) // 2
    img = img.crop((x, y, x + v.ancho, y + v.alto)).filter(ImageFilter.UnsharpMask(0.8, 60, 2))
    img = ImageEnhance.Brightness(img).enhance(1.12)
    for t, *a in v.dibujo:
        if t == "caja":
            x, y, w, h = a
            sombra(img, (x - 6, y - 6, x + w + 6, y + h + 6), 190, 8)
        else:
            x, y, s, suave, centro = a
            n = round(fuente(15).getlength(s))
            x -= n // 2 if centro else 0
            sombra(img, (x - 10, y - 13, x + n + 10, y + 13), 200, 7)
    d = ImageDraw.Draw(img)
    for t, *a in v.dibujo:
        if t == "caja":
            x, y, w, h = a
            d.rectangle((x - 2, y - 2, x + w + 1, y + h + 1), fill=(30, 23, 52), outline=(206, 164, 84))
            d.rectangle((x - 1, y - 1, x + w, y + h), outline=(84, 58, 34))
        else:
            x, y, s, suave, centro = a
            rotulo(d, x, y, s, 14 if suave else 15, "mm" if centro else "lm", *(((214, 200, 236), "n") if suave else ()))
    marco(img)
    cartel(img, v.titulo)
    return img


def fondo(v):
    if v.arte:
        return fondo_arte(v)
    esc = ARTE.crop((0, 0, 640, 480)).resize((max(840, v.ancho + 200), 700), Image.LANCZOS).crop((0, 80, v.ancho, 80 + v.alto))
    img = ImageEnhance.Brightness(esc.filter(ImageFilter.GaussianBlur(10))).enhance(0.7)
    img = Image.blend(img, Image.new("RGB", img.size, NOCHE), 0.7)
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, v.ancho - 1, v.alto - 1), outline=ORO, width=2)
    d.rectangle((5, 5, v.ancho - 6, v.alto - 6), outline=(70, 52, 110))
    rotulo(d, v.ancho // 2, 28, v.titulo, 17, "mm")
    d.line((20, 46, v.ancho - 20, 46), fill=ORO)
    for t, *a in v.dibujo:
        if t == "caja":
            campo(d, *a)
        else:
            x, y, s, suave, centro = a
            rotulo(d, x, y, s, 13 if suave else 14, "mm" if centro else "lm", *((SUAVE, "n") if suave else ()))
    return img


if __name__ == "__main__":
    SALIDA.mkdir(exist_ok=True)
    guardar = lambda im, n: im.save(SALIDA / f"{n}.jpg", quality=95, subsampling=0)
    for v in VENTANAS.values():
        guardar(fondo(v), v.form)
        if v.arte:
            colocar(v)
        for tipo, _, _, _, _, w, h, p in v.controles:
            if tipo == "Image":
                for vivo in (False, True):
                    b = boton_labrado(p["Texto"], w, h, vivo) if v.arte else boton(p["Texto"], w, h, vivo, 14)
                    guardar(b, imagen(p["Texto"], w, v.arte) + ("_on" if vivo else ""))
