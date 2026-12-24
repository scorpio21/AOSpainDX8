"""Genera en cli/Graficos/Ventanas los fondos y botones de las ventanas del juego
(oficios, clanes, foro, estadisticas, ayuda...).

VENTANAS describe cada una: lo que se dibuja y donde va cada control de su .frm, en pixeles.
Si se mueve algo aqui, hay que mover igual el control en el formulario.

Uso: python Herramientas/generar_ventanas_juego.py   (necesita Pillow)
"""
import re
import unicodedata
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter
from generar_crear_personaje import ARTE, GRAF, NOCHE, ORO, SUAVE, boton, campo, rotulo

SALIDA = GRAF / "Ventanas"
VENTANAS = {}


class Ventana:
    def __init__(self, form, ancho, alto, titulo, cerrar, intro=None):
        self.form, self.ancho, self.alto, self.titulo = form, ancho, alto, titulo
        self.cerrar, self.intro = cerrar, intro      # botones de Escape y de Intro
        self.dibujo, self.controles = [], []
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


V("frmCantidad", 300, 160, "¿Cuántos quieres tirar?", "Unload Me", "Command1") \
    .txt("Text1", 40, 62, 220).fila(("Command1", "Aceptar"), ("Command2", "Tirar todo"), w=120)
V("frmMSG", 380, 400, "Mensajes a los GM", "Command1") \
    .rot(190, 64, "Elige un usuario y lo que quieres hacer", True, True).lista("List1", 30, 82, 320, 14) \
    .bot("mnuIR", "Ir con él", 30, 296, 100).bot("mnutraer", "Traerlo", 140, 296, 100).bot("mnuBorrar", "Borrar", 250, 296, 100) \
    .fila(("Command1", "Cerrar"))
v = V("frmForo", 460, 500, "Foro", "Command2").caja(20, 60, 420, 372) \
    .lista("List", 20, 60, 420, 26, caja=False) \
    .ctl("TextBox", "Text", 28, 66, 410, 360, 0, MultiLine=1, Locked=1, Visible=0) \
    .eti("Label1", 32, 70, 100, Caption="Título", Visible=0) \
    .ctl("TextBox", "MiMensaje", 32, 90, 396, 22, 0, BorderStyle=1, Visible=0) \
    .eti("Label2", 32, 122, 100, Caption="Mensaje", Visible=0) \
    .ctl("TextBox", "MiMensaje", 32, 142, 396, 280, 1, BorderStyle=1, MultiLine=1, Visible=0) \
    .fila(("Command1", "Dejar mensaje"), ("Command3", "Ver mensajes"), ("Command2", "Cerrar"), w=130)
v = V("frmEstadisticas", 610, 470, "Estadísticas", "Command1", "Command1") \
    .rot(30, 66, "Atributos").caja(24, 78, 190, 98).rot(30, 196, "Reputación").caja(24, 208, 190, 190) \
    .rot(236, 66, "Habilidades").caja(230, 78, 356, 320)
for k in range(5):
    v.eti("Atri", 36, 84 + k * 18, 170, k + 1)
for k in range(7):
    v.eti("Label4", 36, 216 + k * 25, 170, k + 1)
for k in range(22):
    v.eti("Skills", 242 + 174 * (k // 11), 86 + (k % 11) * 28, 164, k + 1)
v.fila(("Command1", "Cerrar"))
V("frmtip", 420, 230, "¿Sabías que...?", "Command1", "Command1") \
    .eti("tip", 30, 62, 360, h=90, Alignment=2).ctl("CheckBox", "Check1", 32, 187, 13, 13) \
    .rot(52, 194, "Mostrar la próxima vez", True).bot("Command1", "Aceptar", 270, 178, 120)
V("frmPasswd", 420, 330, "Datos del personaje", "Command2", "Command1") \
    .rot(210, 64, "Escribe un correo válido: ahí te llegará", True, True) \
    .rot(210, 81, "la contraseña si la pierdes.", True, True) \
    .rot(40, 106, "Correo electrónico").txt("txtCorreo", 40, 118, 340) \
    .rot(40, 162, "Contraseña").txt("txtPasswd", 40, 174, 340, PasswordChar="*") \
    .rot(40, 218, "Repite la contraseña").txt("txtPasswdCheck", 40, 230, 340, PasswordChar="*") \
    .fila(("Command2", "Volver"), ("Command1", "Aceptar"))
V("frmEntrenador", 340, 352, "Entrenador", "Command2", "Command1") \
    .rot(170, 64, "¿Con qué criatura deseas combatir?", True, True).lista("lstCriaturas", 30, 82, 280, 14) \
    .fila(("Command2", "Salir"), ("Command1", "Luchar"), w=130)
V("frmSpawnList", 340, 352, "Crear criatura", "Command2", "Command1") \
    .rot(170, 64, "Selecciona la criatura", True, True).lista("lstCriaturas", 30, 82, 280, 14) \
    .fila(("Command2", "Salir"), ("Command1", "Crear"), w=130)
V("frmHerrero", 380, 404, "Herrería", "Command4", "Command3") \
    .bot("Command1", "Armas", 30, 60, 155).bot("Command2", "Armaduras", 195, 60, 155) \
    .lista("lstArmas", 30, 104, 320, 16).lista("lstArmaduras", 30, 104, 320, 16, caja=False, Visible=0) \
    .fila(("Command4", "Salir"), ("Command3", "Construir"))
V("frmCarp", 380, 390, "Carpintería", "Command4", "Command3") \
    .lista("lstArmas", 30, 60, 320, 16).rot(180, 314, "Cantidad").txt("Text1", 260, 300, 90, Text="1", MaxLength=4) \
    .fila(("Command4", "Salir"), ("Command3", "Construir"))
V("frmayuda", 460, 440, "Ayuda", "Command1", "Command1") \
    .txt("Text1", 24, 60, 412, 316, MultiLine=1, Locked=1).fila(("Command1", "Cerrar"))

V("frmGuildFoundation", 420, 330, "Fundar un clan", "Command2", "Command1") \
    .rot(210, 64, "No se permiten nombres obscenos ni discriminatorios:", True, True) \
    .rot(210, 81, "los administradores borrarán el clan y a sus miembros.", True, True) \
    .rot(40, 118, "Nombre del clan").txt("txtClanName", 40, 130, 340, MaxLength=30) \
    .rot(40, 184, "Web del clan").txt("Text2", 40, 196, 340).fila(("Command2", "Cancelar"), ("Command1", "Siguiente"))
v = V("frmGuildDetails", 500, 546, "Descripción y código del clan", "Command1(0)") \
    .rot(30, 64, "Descripción").txt("txtDesc", 30, 76, 440, 92, MultiLine=1) \
    .rot(30, 190, "Código de conducta").rot(30, 209, "Escribe al menos cuatro mandamientos para tus miembros.", True)
for k in range(8):
    v.txt("txtCodex1", 30, 222 + k * 32, 440, 27, k)
v.fila(("Command1", "Cancelar", 0), ("Command1", "Aceptar", 1))
V("frmGuildAdm", 360, 380, "Clanes", "Command3", "Command1") \
    .rot(180, 64, "Clanes registrados", True, True).lista("GuildsList", 30, 82, 300, 16) \
    .fila(("Command3", "Cerrar"), ("Command1", "Detalles"), w=135)
v = V("frmGuildBrief", 680, 590, "Detalles del clan", "Command1").caja(20, 58, 640, 184) \
    .rot(26, 260, "Código de conducta").caja(20, 272, 640, 148).rot(26, 438, "Descripción") \
    .txt("Desc", 20, 450, 640, 76, MultiLine=1, Locked=1)
for k, n in enumerate("nombre fundador creacion lider web Miembros eleccion Oro Enemigos Aliados".split()):
    v.eti(n, 30, 64 + k * 17, 620)
for k in range(8):
    v.eti("Codex", 30, 278 + k * 17, 620, k)
v.fila(("Command1", "Cerrar"), ("Command3", "Ofrecer paz"), ("aliado", "Declarar aliado"), ("Guerra", "Declarar guerra"),
       ("Command2", "Pedir ingreso"))
V("frmGuildLeader", 560, 540, "Administración del clan", "Command8") \
    .rot(26, 62, "Clanes").lista("guildslist", 20, 74, 252, 7).bot("Command4", "Ver clan", 20, 186, 252) \
    .rot(294, 62, "Miembros").lista("members", 288, 74, 252, 7).bot("Command2", "Ver miembro", 288, 186, 252) \
    .rot(26, 238, "Noticias del clan").txt("txtguildnews", 20, 250, 400, 62, MultiLine=1) \
    .bot("Command3", "Actualizar", 430, 265, 110) \
    .rot(26, 332, "Solicitudes de ingreso").lista("solicitudes", 20, 344, 252, 7).bot("Command1", "Ver solicitud", 20, 456, 252) \
    .eti("Miembros", 26, 500, 250) \
    .bot("Command5", "Editar código y descripción", 288, 344, 252).bot("Command6", "Cambiar la web del clan", 288, 382, 252) \
    .bot("Command7", "Propuestas de paz", 288, 420, 252).bot("Command8", "Cerrar", 288, 490, 252)
v = V("frmCharInfo", 480, 510, "Información del personaje", "Command1").rot(26, 62, "General").caja(20, 74, 440, 146) \
    .rot(26, 238, "Clanes").caja(20, 250, 440, 112).rot(26, 380, "Reputación").caja(20, 392, 440, 60)
for y, ns in ((80, "Nombre Raza Clase Genero Nivel Oro Banco status"),
              (256, "Solicitudes solicitudesRechazadas fundo lider integro faccion"), (396, "Ciudadanos criminales reputacion")):
    for k, n in enumerate(ns.split()):
        v.eti(n, 30, y + k * 17, 420)
v.fila(("Command1", "Cerrar"), ("Echar", "Echar"), ("desc", "Petición"), ("Rechazar", "Rechazar"), ("Aceptar", "Aceptar"))
V("frmGuildSol", 420, 300, "Solicitud de ingreso", "Command2") \
    .rot(210, 64, "Tu solicitud le llegará al líder del clan.", True, True) \
    .rot(210, 81, "Cuéntale por qué quieres entrar.", True, True) \
    .txt("Text1", 30, 98, 360, 136, MultiLine=1).fila(("Command2", "Cancelar"), ("Command1", "Enviar"))
V("frmUserRequest", 420, 270, "Petición de ingreso", "Command1") \
    .txt("Text1", 30, 60, 360, 144, MultiLine=1, Locked=1).fila(("Command1", "Cerrar"))
V("frmGuildNews", 420, 490, "Noticias del clan", "Command1") \
    .txt("news", 30, 60, 360, 138, MultiLine=1, Locked=1) \
    .rot(36, 216, "Clanes en guerra con nosotros").lista("guerra", 30, 228, 360, 6) \
    .rot(36, 336, "Clanes aliados").lista("aliados", 30, 348, 360, 5).fila(("Command1", "Cerrar"))
V("frmGuildURL", 420, 180, "Web del clan", "Unload Me", "Command1") \
    .rot(40, 68, "Dirección de la página").txt("Text1", 40, 80, 340).fila(("Command1", "Guardar"))
V("frmPeaceProp", 480, 300, "Ofertas de paz", "Command1").lista("lista", 24, 60, 432, 12) \
    .fila(("Command1", "Cerrar"), ("Command2", "Detalles"), ("Command3", "Aceptar"))
V("frmCommet", 420, 280, "Oferta de paz", "Command2") \
    .rot(210, 64, "Escribe un mensaje para el líder del otro clan.", True, True) \
    .txt("Text1", 30, 80, 360, 134, MultiLine=1).fila(("Command2", "Cancelar"), ("Command1", "Enviar"))


def imagen(texto, ancho):
    """Nombre del fichero de un boton: el texto sin acentos ni espacios y su ancho."""
    s = unicodedata.normalize("NFD", texto).encode("ascii", "ignore").decode().lower()
    return "b_%s_%d" % (re.sub(r"\W+", "-", s), ancho)


def fondo(v):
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
        for tipo, _, _, _, _, w, h, p in v.controles:
            if tipo == "Image":
                for vivo in (False, True):
                    guardar(boton(p["Texto"], w, h, vivo, 14), imagen(p["Texto"], w) + ("_on" if vivo else ""))
