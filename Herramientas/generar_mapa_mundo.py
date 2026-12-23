"""Genera docs/mapa-mundo.png: el terreno de todos los mapas unidos, con nombre y numero."""
import collections
import pathlib
import struct

from PIL import Image, ImageDraw, ImageFont

RAIZ = pathlib.Path(__file__).resolve().parent.parent
CLI = RAIZ / "cli"
ANCHO, ALTO = 78, 80          # zona propia de un mapa, en casillas
ESCALA = 3                    # pixeles por casilla
LADO = {"N": (0, -1), "S": (0, 1), "E": (1, 0), "O": (-1, 0)}


def leer_grh():
    b = (CLI / "Init" / "Graficos.ind").read_bytes()
    pos, grh = 273, {}

    def entero():
        nonlocal pos
        v = struct.unpack_from("<h", b, pos)[0]
        pos += 2
        return v

    while pos + 4 <= len(b):
        i, n = entero(), entero()
        if i <= 0:
            break
        if n > 1:
            grh[i] = ("anim", entero())
            pos += 2 * (n - 1) + 2
        else:
            grh[i] = ("fijo", [entero() for _ in range(5)])   # fichero, sx, sy, ancho, alto
    return grh


GRH = leer_grh()
hojas, colores = {}, {}


def color(i):
    """Color medio de un grafico (None si no se puede leer o es transparente)."""
    if i not in colores:
        colores[i] = None
        g = GRH.get(i)
        if g and g[0] == "anim":
            colores[i] = color(g[1])
        elif g:
            f, sx, sy, w, h = g[1]
            if f not in hojas:
                ruta = CLI / "Graficos" / f"{f}.bmp"
                hojas[f] = Image.open(ruta).convert("RGB") if ruta.exists() else None
            if hojas[f] and w > 0 and h > 0:
                px = [p for p in hojas[f].crop((sx, sy, sx + w, sy + h)).get_flattened_data() if p != (0, 0, 0)]
                if px:
                    colores[i] = tuple(sum(c) // len(px) for c in zip(*px))
    return colores[i]


def terreno(mapa):
    b = (CLI / "Mapas" / f"Mapa{mapa}.map").read_bytes()
    ini = len(b) - 130000
    img = Image.new("RGB", (ANCHO, ALTO))
    px = img.load()
    for y in range(ALTO):
        for x in range(ANCHO):
            celda = ini + ((y + 10) * 100 + x + 11) * 13
            capas = struct.unpack_from("<4h", b, celda + 1)
            px[x, y] = next((c for c in (color(g) for g in reversed(capas[:3]) if g > 0) if c), (0, 0, 0))
    return img.resize((ANCHO * ESCALA, ALTO * ESCALA), Image.LANCZOS)


def leer_ini(ruta):
    datos, sec = {}, None
    for linea in ruta.read_text(encoding="latin-1").splitlines():
        linea = linea.strip()
        if linea.startswith("["):
            sec = datos.setdefault(linea[1:-1].lower(), {})
        elif "=" in linea and sec is not None:
            k, v = linea.split("=", 1)
            sec[k.strip().lower()] = v.strip()
    return datos


def regiones(tabla):
    """Coloca cada grupo de mapas unidos en una rejilla. Un choque abre otra region."""
    pendientes, grupos = sorted(tabla), []
    puestos = set()
    for raiz in pendientes:
        if raiz in puestos:
            continue
        sitio, cola = {(0, 0): raiz}, collections.deque([(raiz, 0, 0)])
        puestos.add(raiz)
        while cola:
            m, x, y = cola.popleft()
            for lado, (dx, dy) in LADO.items():
                v = tabla.get(m, {}).get(lado)
                if v and v not in puestos and (x + dx, y + dy) not in sitio:
                    sitio[(x + dx, y + dy)] = v
                    puestos.add(v)
                    cola.append((v, x + dx, y + dy))
        grupos.append(sitio)
    return sorted(grupos, key=len, reverse=True)


def main():
    vec = leer_ini(CLI / "Init" / "vecinos.ini")
    tabla = {int(s[4:]): {l: int(d[l.lower()]) for l in LADO if l.lower() in d} for s, d in vec.items()}
    grupos = regiones(tabla)

    # Las regiones se apilan en filas; la mayor va primera
    cajas = []
    for g in grupos:
        xs, ys = [p[0] for p in g], [p[1] for p in g]
        cajas.append((g, min(xs), min(ys), max(xs) - min(xs) + 1, max(ys) - min(ys) + 1))
    ancho_max = max(c[3] for c in cajas) + 4
    x = y = fila = 0
    colocadas = []
    for g, x0, y0, w, h in cajas:
        if x + w > ancho_max:
            x, y, fila = 0, y + fila + 1, 0
        colocadas.append((g, x - x0, y - y0))
        x, fila = x + w + 1, max(fila, h)
    cw, ch = ANCHO * ESCALA, ALTO * ESCALA
    lienzo = Image.new("RGB", (ancho_max * cw + 40, (y + fila) * ch + 40), (18, 20, 26))
    d = ImageDraw.Draw(lienzo)
    fuente = ImageFont.truetype("arialbd.ttf", 26)
    pequena = ImageFont.truetype("arial.ttf", 19)

    for g, ox, oy in colocadas:
        for (gx, gy), m in g.items():
            px, py = 20 + (gx + ox) * cw, 20 + (gy + oy) * ch
            lienzo.paste(terreno(m), (px, py))
            datos = RAIZ / "Servidor" / "Maps" / f"Mapa{m}.dat"
            info = leer_ini(datos).get(f"mapa{m}", {}) if datos.exists() else {}
            segura = info.get("pk", "0") != "0"   # el servidor: pk=0 significa combate permitido
            d.rectangle((px, py, px + cw - 1, py + ch - 1), outline=(255, 215, 90) if segura else (40, 40, 40), width=3 if segura else 1)
            d.text((px + 8, py + 6), str(m), font=fuente, fill="white", stroke_width=2, stroke_fill="black")
            nombre = info.get("name", "")
            if nombre:
                d.text((px + cw // 2, py + ch - 16), nombre[:24], font=pequena, fill=(255, 235, 170), anchor="mm", stroke_width=2, stroke_fill="black")

    salida = RAIZ / "docs" / "mapa-mundo.png"
    lienzo.save(salida, optimize=True)
    print(salida, lienzo.size, "regiones:", [len(g) for g in grupos])


if __name__ == "__main__":
    main()
