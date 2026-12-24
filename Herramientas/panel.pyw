"""Panel de herramientas de AOSpain: una ventana para ejecutar los generadores.

Uso: doble clic en este fichero, o  pythonw Herramientas/panel.pyw
"""
import os
import pathlib
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk

AQUI = pathlib.Path(__file__).resolve().parent
RAIZ = AQUI.parent

FONDO, TARJETA, TARJETA_ON = "#100b1c", "#1b1430", "#261c44"
BORDE, VIOLETA, ORO = "#3a2d63", "#8f5cf0", "#f0d488"
TEXTO, SUAVE, BIEN, MAL = "#ece6fa", "#a99fc4", "#7ee08a", "#ff7b7b"

CLIENTE = "Hay que volver a generar el cliente."
SERVIDOR = "Hay que reiniciar el servidor."

# (fichero, titulo, que hace, que hay que hacer despues)
GRUPOS = {
    "Mundo y datos": [
        ("generar_vales.py", "Rutas de los vales", "Recalcula las flechas hasta cada mazmorra. Tarda un poco.", SERVIDOR),
        ("generar_vecinos.py", "Vecinos de los mapas", "Qué mapa hay al otro lado de cada borde.", SERVIDOR),
        ("generar_mazmorras.py", "Lista de mazmorras", "Los mapas sin día ni noche.", ""),
        ("generar_mapa_juego.py", "Mapa del mundo (F2)", "Datos e imágenes del mapa dentro del juego.", ""),
        ("generar_mapa_mundo.py", "Mapa del mundo en imagen", "Escribe docs/mapa-mundo.png.", ""),
        ("generar_wiki.py", "Wiki de misiones", "Escribe docs/wiki/Misiones.md.", ""),
    ],
    "Imágenes": [
        ("generar_ventanas_juego.py", "Ventanas del juego", "Fondos, botones y posición de los controles.", CLIENTE),
        ("generar_ventanas_cuenta.py", "Ventanas de la cuenta", "Eliminar, recuperar y cambiar la clave.", ""),
        ("generar_interfaz.py", "Pantalla principal", "El panel y el fondo del juego.", ""),
        ("generar_crear_personaje.py", "Crear personaje", "Crear personaje y avisos. Recomprime los botones de crear cuenta en cada vez.", ""),
        ("generar_opciones.py", "Opciones", "La ventana de opciones.", ""),
        ("generar_presentacion.py", "Presentación", "Las dos pantallas antes de conectar.", ""),
        ("generar_clima.py", "Nieve y desierto", "Copos, arena y sus vientos.", ""),
    ],
    "Sonidos": [
        ("generar_ambiente.py", "Pájaros", "El canto de fondo.", ""),
        ("generar_truenos.py", "Truenos", "Los tres truenos.", ""),
        ("generar_pasos.py", "Pasos por terreno", "Suelo de cada gráfico y sonidos de pasos.", ""),
    ],
}


def cambios():
    """Ficheros que git ve distintos, con la hora de cada uno."""
    try:
        r = subprocess.run(["git", "status", "--porcelain", "-uall", "-z"], cwd=RAIZ, capture_output=True,
                           timeout=60, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.TimeoutExpired):
        return None
    if r.returncode:
        return None
    res = {}
    for linea in r.stdout.decode("utf-8", "replace").split("\0"):
        ruta = linea[3:]
        if ruta and not ruta.startswith("cli/Logs") and (RAIZ / ruta).is_file():
            res[ruta] = (RAIZ / ruta).stat().st_mtime_ns
    return res


class Panel(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("AOSpain · Herramientas")
        self.configure(bg=FONDO)
        self.geometry("1120x720")
        self.minsize(900, 560)
        self.cola = queue.Queue()
        self.proceso = None
        self.ocupado = False
        self.botones = []
        self.pestana = None
        self.cabecera()
        cuerpo = tk.Frame(self, bg=FONDO)
        cuerpo.pack(fill="both", expand=True, padx=18, pady=(0, 16))
        cuerpo.columnconfigure(0, weight=1, uniform="c")
        cuerpo.columnconfigure(1, weight=1, uniform="c")
        cuerpo.rowconfigure(0, weight=1)
        self.izquierda(cuerpo)
        self.derecha(cuerpo)
        self.abrir(next(iter(GRUPOS)))
        self.after(80, self.leer)
        self.protocol("WM_DELETE_WINDOW", self.cerrar)

    def cabecera(self):
        c = tk.Frame(self, bg=FONDO)
        c.pack(fill="x", padx=18, pady=(12, 10))
        try:
            from PIL import Image, ImageChops, ImageTk
            logo = Image.open(AQUI / "arte" / "logo.jpg").convert("RGB")
            r, g, b = logo.split()
            m = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: max(0, min(255, (v - 24) * 6)))
            caja = m.point(lambda v: 255 if v > 128 else 0).getbbox()
            logo = Image.composite(logo, Image.new("RGB", logo.size, FONDO), m).crop(caja)
            logo.thumbnail((250, 64), Image.LANCZOS)
            self.logo = ImageTk.PhotoImage(logo)
            tk.Label(c, image=self.logo, bg=FONDO).pack(side="left")
        except (ImportError, OSError):
            tk.Label(c, text="AOSpain", font=("Palatino Linotype", 26, "bold"), fg=ORO, bg=FONDO).pack(side="left")
        tk.Label(c, text="Herramientas", font=("Palatino Linotype", 20), fg=SUAVE, bg=FONDO).pack(side="left", padx=14)
        tk.Frame(self, bg=VIOLETA, height=2).pack(fill="x", padx=18, pady=(0, 12))

    def boton(self, padre, texto, orden, fondo=VIOLETA, color="white"):
        b = tk.Button(padre, text=texto, command=orden, font=("Segoe UI Semibold", 10), bg=fondo, fg=color,
                      activebackground=ORO, activeforeground=FONDO, disabledforeground="#6d6488",
                      relief="flat", bd=0, padx=14, pady=5, cursor="hand2")
        return b

    def izquierda(self, padre):
        i = tk.Frame(padre, bg=FONDO)
        i.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        barra = tk.Frame(i, bg=FONDO)
        barra.pack(fill="x", pady=(0, 8))
        self.pestanas = {}
        for nombre in GRUPOS:
            b = self.boton(barra, nombre, lambda n=nombre: self.abrir(n), TARJETA, TEXTO)
            b.pack(side="left", padx=(0, 6))
            self.pestanas[nombre] = b
        self.lienzo = tk.Canvas(i, bg=FONDO, highlightthickness=0)
        estilo = ttk.Style(self)
        estilo.theme_use("clam")
        estilo.configure("Vertical.TScrollbar", background=BORDE, troughcolor=FONDO, bordercolor=FONDO,
                         arrowcolor=SUAVE, lightcolor=BORDE, darkcolor=BORDE)
        estilo.map("Vertical.TScrollbar", background=[("active", VIOLETA)])
        desliza = ttk.Scrollbar(i, command=self.lienzo.yview)
        self.lienzo.configure(yscrollcommand=desliza.set)
        desliza.pack(side="right", fill="y")
        self.lienzo.pack(side="left", fill="both", expand=True)
        self.lista = tk.Frame(self.lienzo, bg=FONDO)
        v = self.lienzo.create_window(0, 0, window=self.lista, anchor="nw")
        self.lista.bind("<Configure>", lambda e: self.lienzo.configure(scrollregion=(0, 0, e.width, e.height)))
        self.lienzo.bind("<Configure>", lambda e: self.lienzo.itemconfigure(v, width=e.width - 6))
        self.bind_all("<MouseWheel>", self.rueda)

    def rueda(self, e):
        if str(e.widget).startswith(str(self.lienzo)) and self.lista.winfo_height() > self.lienzo.winfo_height():
            self.lienzo.yview_scroll(-e.delta // 120, "units")

    def derecha(self, padre):
        d = tk.Frame(padre, bg=TARJETA, highlightthickness=1, highlightbackground=BORDE)
        d.grid(row=0, column=1, sticky="nsew")
        arriba = tk.Frame(d, bg=TARJETA)
        arriba.pack(fill="x", padx=12, pady=10)
        self.estado = tk.Label(arriba, text="Elige una herramienta", font=("Palatino Linotype", 13, "bold"),
                               fg=ORO, bg=TARJETA, anchor="w")
        self.estado.pack(side="left", fill="x", expand=True)
        self.parar = self.boton(arriba, "Detener", self.detener, BORDE)
        self.parar.pack(side="right")
        self.parar.configure(state="disabled")
        self.salida = tk.Text(d, bg="#0a0713", fg=TEXTO, font=("Consolas", 10), relief="flat", wrap="word",
                              padx=10, pady=8, state="disabled")
        self.salida.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        for etiqueta, color in (("oro", ORO), ("bien", BIEN), ("mal", MAL), ("suave", SUAVE)):
            self.salida.tag_configure(etiqueta, foreground=color)

    def abrir(self, grupo):
        self.pestana = grupo
        for nombre, b in self.pestanas.items():
            b.configure(bg=VIOLETA if nombre == grupo else TARJETA)
        for hijo in self.lista.winfo_children():
            hijo.destroy()
        self.botones = []
        for fichero, titulo, detalle, despues in GRUPOS[grupo]:
            t = tk.Frame(self.lista, bg=TARJETA, highlightthickness=1, highlightbackground=BORDE)
            t.pack(fill="x", pady=(0, 8))
            b = self.boton(t, "Ejecutar", lambda f=fichero, n=titulo, d=despues: self.ejecutar(f, n, d))
            b.pack(side="right", padx=12)
            if self.ocupado or not (AQUI / fichero).exists():
                b.configure(state="disabled", bg=BORDE)
            self.botones.append(b)
            tk.Label(t, text=titulo, font=("Palatino Linotype", 12, "bold"), fg=TEXTO, bg=TARJETA,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            tk.Label(t, text=detalle, font=("Segoe UI", 9), fg=SUAVE, bg=TARJETA, anchor="w", justify="left",
                     wraplength=350).pack(fill="x", padx=12)
            tk.Label(t, text=fichero, font=("Consolas", 8), fg=VIOLETA, bg=TARJETA,
                     anchor="w").pack(fill="x", padx=12, pady=(0, 8))
        self.lienzo.yview_moveto(0)

    def escribir(self, texto, etiqueta=None):
        self.salida.configure(state="normal")
        self.salida.insert("end", texto, etiqueta)
        self.salida.see("end")
        self.salida.configure(state="disabled")

    def ejecutar(self, fichero, titulo, despues):
        if self.ocupado:
            return
        if not messagebox.askokcancel(titulo, f"Se va a ejecutar {fichero}.\n\nVuelve a escribir los ficheros que "
                                              "genera, y pisa lo que hayas retocado a mano en ellos.", parent=self):
            return
        self.ocupado = True
        for b in self.botones:
            b.configure(state="disabled", bg=BORDE)
        self.parar.configure(state="normal", bg=MAL)
        self.salida.configure(state="normal")
        self.salida.delete("1.0", "end")
        self.salida.configure(state="disabled")
        self.estado.configure(text=f"Ejecutando: {titulo}…", fg=ORO)
        self.escribir(f"> python Herramientas/{fichero}\n\n", "suave")
        threading.Thread(target=self.trabajar, args=(fichero, titulo, despues), daemon=True).start()

    def trabajar(self, fichero, titulo, despues):
        """En otro hilo: no toca la ventana, solo deja mensajes en la cola."""
        inicio = time.time()
        antes = cambios()
        python = pathlib.Path(sys.executable).with_name("python.exe")
        try:
            self.proceso = subprocess.Popen(
                [str(python if python.exists() else sys.executable), "-u", str(AQUI / fichero)], cwd=RAIZ,
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=dict(os.environ, PYTHONIOENCODING="utf-8"),
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            for linea in self.proceso.stdout:
                self.cola.put(("linea", linea.decode("utf-8", "replace").replace("\r", "")))
            codigo = self.proceso.wait()
        except OSError as e:
            self.cola.put(("linea", f"{e}\n"))
            codigo = -1
        despues_de = cambios()
        nuevos = None
        if antes is not None and despues_de is not None:
            nuevos = sorted(r for r, h in despues_de.items() if antes.get(r) != h)
        self.cola.put(("fin", (titulo, despues, codigo, time.time() - inicio, nuevos)))

    def leer(self):
        while not self.cola.empty():
            tipo, dato = self.cola.get()
            if tipo == "linea":
                self.escribir(dato)
            else:
                self.terminar(*dato)
        self.after(80, self.leer)

    def terminar(self, titulo, despues, codigo, segundos, nuevos):
        self.ocupado = False
        self.proceso = None
        self.parar.configure(state="disabled", bg=BORDE)
        self.abrir(self.pestana)
        if codigo:
            self.estado.configure(text=f"Falló: {titulo}", fg=MAL)
            self.escribir(f"\nTerminó con error ({codigo}). El motivo está en las líneas de arriba.\n", "mal")
        else:
            self.estado.configure(text=f"Hecho: {titulo}", fg=BIEN)
            self.escribir(f"\nTerminado en {segundos:.1f} s.\n", "bien")
        if nuevos is not None:
            if nuevos:
                self.escribir(f"\nFicheros que han cambiado ({len(nuevos)}):\n", "oro")
                self.escribir("".join(f"  {r}\n" for r in nuevos[:40]))
                if len(nuevos) > 40:
                    self.escribir(f"  … y {len(nuevos) - 40} más\n", "suave")
            else:
                self.escribir("\nNingún fichero del repositorio ha cambiado.\n", "suave")
        if despues and nuevos != [] and not codigo:
            self.escribir(f"\n{despues}\n", "oro")

    def detener(self):
        if self.proceso and self.proceso.poll() is None:
            self.proceso.terminate()

    def cerrar(self):
        if self.ocupado and not messagebox.askokcancel(
                "Cerrar", "Hay una herramienta en marcha. ¿Detenerla y cerrar?", parent=self):
            return
        self.detener()
        self.destroy()


if __name__ == "__main__":
    Panel().mainloop()
