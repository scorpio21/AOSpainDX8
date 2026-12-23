"""Genera los datos del mapa del mundo del cliente (tecla F2).

Salida: cli/Init/mapamundo.ini y cli/Recursos/MapaMundo/*.bmp.
Volver a ejecutar despues de cambiar mapas, criaturas u objetos.
"""
import collections
import math
import re
import struct

from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

import generar_mapa_mundo as mm

RAIZ, CLI = mm.RAIZ, mm.CLI
SRV = RAIZ / "Servidor"
DESTINO = CLI / "Recursos" / "MapaMundo"
MAX_W, MAX_H = 640, 548
AZUL_MAR = (32, 72, 118)          # hueco del mapa en la ventana, en pixeles
FICHA = (150, 130)               # imagen de la criatura
FONDO_FICHA = (30, 30, 30)


def secciones(ruta, prefijo):
    """{numero: {clave: valor}} de las secciones [PREFIJOn]; quita comentarios tras '."""
    datos, sec = {}, None
    for linea in ruta.read_text(encoding="latin-1").splitlines():
        linea = linea.strip()
        m = re.match(r"\[%s(\d+)\]" % prefijo, linea, re.I)
        if m:
            sec = datos.setdefault(int(m[1]), {})
        elif linea.startswith("["):
            sec = None
        elif sec is not None and "=" in linea:
            k, v = linea.split("=", 1)
            sec[k.strip().lower()] = v.split("'")[0].strip()
    return datos


def numero(d, clave):
    m = re.match(r"-?\d+", d.get(clave, ""))
    return int(m[0]) if m else 0


def criaturas_por_mapa(npcs):
    """Criaturas hostiles colocadas en cada mapa (registro .inf de 16 bytes, NPC en el byte 6)."""
    res = {}
    for ruta in (SRV / "Maps").glob("Mapa*.inf"):
        b = ruta.read_bytes()
        c = collections.Counter(struct.unpack_from("<h", b, 10 + i * 16 + 6)[0] for i in range((len(b) - 10) // 16))
        res[int(ruta.stem[4:])] = [(n, k) for n, k in c.most_common() if npcs.get(n, {}).get("hostile") == "1"]
    return res


def indices(nombre, formato):
    b = (CLI / "Init" / nombre).read_bytes()
    total = struct.unpack_from("<h", b, 263)[0]          # cabecera de 263 bytes
    paso = struct.calcsize(formato)
    return {i + 1: struct.unpack_from(formato, b, 265 + i * paso) for i in range(total)}


def recorte(grh):
    """Primer fotograma de un grafico, con el negro transparente."""
    g = mm.GRH.get(grh)
    if g and g[0] == "anim":
        g = mm.GRH.get(g[1])
    if not g or g[0] != "fijo":
        return None
    f, sx, sy, w, h = g[1]
    ruta = CLI / "Graficos" / f"{f}.bmp"
    if not ruta.exists() or w <= 0 or h <= 0:
        return None
    img = Image.open(ruta).convert("RGB").crop((sx, sy, sx + w, sy + h)).convert("RGBA")
    img.putdata([(r, g_, b, 0 if (r, g_, b) == (0, 0, 0) else 255) for r, g_, b, _ in img.get_flattened_data()])
    return img


def retrato(npc, cuerpos, cabezas):
    """Criatura mirando al sur, colocada como la dibuja el cliente."""
    cuerpo = cuerpos.get(numero(npc, "body"))
    if not cuerpo:
        return None
    piezas = []
    img = recorte(cuerpo[2])                              # 2 = sur
    if img:
        piezas.append((img, 16 - img.width // 2, 32 - img.height))
    cabeza = cabezas.get(numero(npc, "head"))
    if cabeza:
        img = recorte(cabeza[2])
        if img:
            piezas.append((img, cuerpo[4] + 16 - img.width // 2, cuerpo[5] + 32 - img.height))
    if not piezas:
        return None
    x0, y0 = min(p[1] for p in piezas), min(p[2] for p in piezas)
    lienzo = Image.new("RGBA", (max(p[1] + p[0].width for p in piezas) - x0, max(p[2] + p[0].height for p in piezas) - y0))
    for img, x, y in piezas:
        lienzo.alpha_composite(img, (x - x0, y - y0))
    lienzo.thumbnail(FICHA, Image.LANCZOS)
    zoom = min(3, FICHA[0] // lienzo.width, FICHA[1] // lienzo.height)   # las pequenas, ampliadas
    if zoom > 1:
        lienzo = lienzo.resize((lienzo.width * zoom, lienzo.height * zoom), Image.NEAREST)
    fondo = Image.new("RGBA", FICHA, FONDO_FICHA + (255,))
    fondo.alpha_composite(lienzo, ((FICHA[0] - lienzo.width) // 2, (FICHA[1] - lienzo.height) // 2))
    return fondo.convert("RGB")


def salidas():
    """{(origen, destino): Counter(lado)} a partir de las casillas de salida (lado "" = teletransporte)."""
    res = collections.defaultdict(collections.Counter)
    for ruta in (SRV / "Maps").glob("Mapa*.inf"):
        m, b = int(ruta.stem[4:]), ruta.read_bytes()
        for i in range((len(b) - 10) // 16):
            d = struct.unpack_from("<h", b, 10 + i * 16)[0]
            if d and d != m:
                x, y = i % 100 + 1, i // 100 + 1
                res[(m, d)]["O" if x <= 15 else "E" if x >= 86 else "N" if y <= 12 else "S" if y >= 89 else ""] += 1
    return res


def unir(grupos, pasos):
    """Junta las regiones en un solo mundo {(x, y): mapa}. Cada isla va lo mas cerca posible
    de donde dicen sus salidas; las que no tienen ninguna, donde menos agranden el mundo."""
    mundo = dict(grupos[0])
    pendientes = grupos[1:]

    def enlaces(g):
        pos_g = {m: p for p, m in g.items()}
        pos_w = {m: p for p, m in mundo.items()}
        votos = collections.Counter()
        for (a, b), lados in pasos.items():
            for lado, n in lados.items():
                if not lado:
                    continue
                dx, dy = mm.LADO[lado]
                if a in pos_w and b in pos_g:
                    votos[(pos_w[a][0] + dx - pos_g[b][0], pos_w[a][1] + dy - pos_g[b][1])] += n
                elif a in pos_g and b in pos_w:
                    votos[(pos_w[b][0] - dx - pos_g[a][0], pos_w[b][1] - dy - pos_g[a][1])] += n
        return votos

    while pendientes:
        g = max(pendientes, key=lambda g: (sum(enlaces(g).values()), len(g)))
        pendientes.remove(g)
        votos = enlaces(g)
        xs, ys = [p[0] for p in mundo], [p[1] for p in mundo]

        def libre(o, hueco):
            return not any((x + o[0] + i, y + o[1] + j) in mundo for x, y in g
                           for i in range(-hueco, hueco + 1) for j in range(-hueco, hueco + 1))

        def agranda(o):
            todos_x = xs + [x + o[0] for x, _ in g]
            todos_y = ys + [y + o[1] for _, y in g]
            return max((max(todos_x) - min(todos_x) + 1) / (MAX_W / MAX_H), max(todos_y) - min(todos_y) + 1)

        rango = [(x, y) for x in range(min(xs) - 25, max(xs) + 26) for y in range(min(ys) - 25, max(ys) + 26)]
        if votos:
            meta = votos.most_common(1)[0][0]
            sitio = min((o for o in rango if libre(o, 0)), key=lambda o: (abs(o[0] - meta[0]) + abs(o[1] - meta[1]), agranda(o)))
        else:
            cx, cy = sum(xs) / len(xs), sum(ys) / len(ys)
            sitio = min((o for o in rango if libre(o, 1)),
                        key=lambda o: (agranda(o), abs(o[0] - cx) + abs(o[1] - cy)))
        mundo.update({(x + sitio[0], y + sitio[1]): m for (x, y), m in g.items()})
    x0, y0 = min(p[0] for p in mundo), min(p[1] for p in mundo)
    return {(x - x0, y - y0): m for (x, y), m in mundo.items()}


def base(nombre):
    """"Minas Rapajik 2" y "Dungeon Oscuro Planta1" son el mismo sitio que sin el final."""
    return re.sub(r"(?i)[\s.\-]*(planta|nivel|piso|parte)?\s*([0-9]+|I{1,3}|IV|V)$", "", nombre).strip() or nombre


def rotular(img, rotulos, huecos=(0, -12, 12, -24, 24, -36, 36)):
    """Escribe (texto, x, y) centrado, buscando un hueco para que no se pisen."""
    d = ImageDraw.Draw(img)
    fuente = ImageFont.truetype("arialbd.ttf", 11)
    puestos = []
    for texto, x, y in rotulos:
        for dy in huecos:
            caja = d.textbbox((x, y + dy), texto, font=fuente, anchor="mm", stroke_width=2)
            ajuste = max(2 - caja[0], 0) + min(img.width - 2 - caja[2], 0)
            caja = (caja[0] + ajuste, caja[1], caja[2] + ajuste, caja[3])
            if not any(caja[0] < c[2] and c[0] < caja[2] and caja[1] < c[3] and c[1] < caja[3] for c in puestos):
                puestos.append(caja)
                d.text((x + ajuste, y + dy), texto, font=fuente, anchor="mm", fill=(255, 196, 70), stroke_width=2, stroke_fill="black")
                break
    return img


def centro(celdas, rect):
    """Centro del mapa mas centrado de un conjunto (para poner su rotulo encima de tierra)."""
    cs = [(rect[m][0] + rect[m][2] // 2, rect[m][1] + rect[m][3] // 2) for m in celdas]
    mx, my = sum(c[0] for c in cs) / len(cs), sum(c[1] for c in cs) / len(cs)
    return min(cs, key=lambda c: abs(c[0] - mx) + abs(c[1] - my))


# Graficos de agua: no se dibujan, para que el mar sea un fondo liso y se recorten las costas
AGUA = set(range(1505, 1521)) | set(range(5665, 5681)) | set(range(13547, 13563))
CASILLA, MARGEN = 32, 8
_graficos, _terrenos = {}, {}


def grafico(g):
    if g not in _graficos:
        _graficos[g] = recorte(g)
    return _graficos[g]


def terreno_real(mapa):
    """La zona propia del mapa dibujada con sus graficos (las 4 capas), transparente donde hay mar."""
    if mapa not in _terrenos:
        b = (CLI / "Mapas" / f"Mapa{mapa}.map").read_bytes()
        ini = len(b) - 130000
        img = Image.new("RGBA", ((mm.ANCHO + 2 * MARGEN) * CASILLA, (mm.ALTO + 2 * MARGEN) * CASILLA))
        for capa in range(4):
            for y in range(mm.ALTO + 2 * MARGEN):
                for x in range(mm.ANCHO + 2 * MARGEN):
                    cx, cy = x - MARGEN + 11, y - MARGEN + 10          # casilla 0..99 del mapa
                    if not (0 <= cx < 100 and 0 <= cy < 100):
                        continue
                    g = struct.unpack_from("<h", b, ini + (cy * 100 + cx) * 13 + 1 + capa * 2)[0]
                    if g <= 0 or (capa == 0 and g in AGUA):
                        continue
                    t = grafico(g)
                    if t:
                        img.alpha_composite(t, (max(x * CASILLA + 16 - t.width // 2, 0), max(y * CASILLA + CASILLA - t.height, 0)))
        m = MARGEN * CASILLA
        img = img.crop((m, m, m + mm.ANCHO * CASILLA, m + mm.ALTO * CASILLA))
        _terrenos[mapa] = img.reduce(8)                                # 312x320: de sobra para reducir despues
    return _terrenos[mapa]


def realzar(img):
    img = ImageEnhance.Brightness(img).enhance(1.25)
    img = ImageEnhance.Color(img).enhance(1.15)
    return ImageEnhance.Contrast(img).enhance(1.15)


def reducir(mapa, lado):
    """Mapa reducido a lado x lado, con colores vivos y enfocado."""
    t = terreno_real(mapa).resize((lado, lado), Image.LANCZOS)
    alfa = t.getchannel("A")
    rgb = realzar(t.convert("RGB")).filter(ImageFilter.UnsharpMask(radius=0.8, percent=90))
    rgb.putalpha(alfa)
    return rgb


def con_tierra(mapa):
    alfa = terreno_real(mapa).getchannel("A")
    return sum(alfa.histogram()[128:]) > alfa.width * alfa.height * 0.01


def juntar(celdas):
    """Quita las filas y columnas sin nada de tierra. Devuelve {mapa: (x, y, ancho_en_celdas, alto_en_celdas)};
    los mapas de solo mar que caen en ellas quedan con tamano 0, en la junta."""
    tierra = {p for p, m in celdas.items() if con_tierra(m)}
    cols, filas = sorted({x for x, _ in tierra}), sorted({y for _, y in tierra})
    res = {m: (sum(c < x for c in cols), sum(f < y for f in filas), int(x in cols), int(y in filas))
           for (x, y), m in celdas.items()}
    return res, len(cols), len(filas)


def vista_mundo(celdas):
    sitios, w, h = juntar(celdas)
    lado = min((MAX_W - 16) // w, (MAX_H - 16) // h)
    ox, oy = (MAX_W - w * lado) // 2, (MAX_H - h * lado) // 2
    tierra = Image.new("RGBA", (MAX_W, MAX_H))
    rect = {}
    for m, (x, y, a, b) in sorted(sitios.items()):
        rect[m] = (ox + x * lado, oy + y * lado, a * lado, b * lado)
        if a and b:
            tierra.alpha_composite(reducir(m, lado), rect[m][:2])
    # Mar con aguas poco profundas y una sombra junto a la costa, para que la tierra destaque
    img = Image.new("RGBA", (MAX_W, MAX_H), AZUL_MAR + (255,))
    forma = tierra.getchannel("A")
    orla = forma.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.GaussianBlur(5))
    img.paste((74, 140, 180, 255), (0, 0), orla)
    img.paste((8, 24, 44, 255), (2, 3), forma.filter(ImageFilter.GaussianBlur(1.5)))
    img.alpha_composite(tierra)
    return img.convert("RGB"), rect


def grupos_dungeon(dungeons, pasos):
    vecinos = collections.defaultdict(set)
    for a, b in pasos:
        if a in dungeons and b in dungeons:
            vecinos[a].add(b)
            vecinos[b].add(a)
    vistos, res = set(), []
    for raiz in sorted(dungeons):
        if raiz in vistos:
            continue
        orden, cola = [], [raiz]
        vistos.add(raiz)
        while cola:
            m = cola.pop(0)
            orden.append(m)
            for v in sorted(vecinos[m] - vistos):
                vistos.add(v)
                cola.append(v)
        res.append(orden)
    return sorted(res, key=len, reverse=True)


def vista_dungeons(grupos, titulos):
    fuente = ImageFont.truetype("arialbd.ttf", 11)
    for lado in range(48, 15, -1):              # el tamano mayor con el que caben todos
        x = y = fila = 0
        sitios = []
        for g, t in zip(grupos, titulos):
            ancho = math.ceil(math.sqrt(len(g)))
            w, h = ancho * lado, math.ceil(len(g) / ancho) * lado
            caja = max(w, int(fuente.getlength(t)) + 6)
            if x and x + caja > MAX_W - 16:
                x, y, fila = 0, y + fila, 0
            sitios.append((g, ancho, x + (caja - w) // 2, y, x + caja // 2, y + h + 8))
            x += caja + 8
            fila = max(fila, h + 24)
        if y + fila <= MAX_H - 12:
            break
    img = Image.new("RGB", (MAX_W, MAX_H), (0, 0, 0))
    oy = (MAX_H - y - fila) // 2
    rect, pies = {}, []
    for g, ancho, gx, gy, tx, ty in sitios:
        for i, m in enumerate(g):
            rect[m] = (8 + gx + i % ancho * lado, oy + gy + i // ancho * lado, lado, lado)
            img.paste(reducir(m, lado), rect[m][:2], reducir(m, lado))
        pies.append((g, 8 + tx, oy + ty))
    return img, rect, pies


# Ventana: posiciones en pixeles, las mismas que usa frmMapaMundo
VENTANA = (896, 640)
ORO, TEXTO, PANEL = (222, 178, 92), (222, 222, 222), (20, 19, 18)


def piel():
    """Fondo de la ventana y las dos imagenes de casilla."""
    img = Image.new("RGB", VENTANA, PANEL)
    d = ImageDraw.Draw(img)
    letra = lambda nombre, t: ImageFont.truetype(nombre, t)
    titulo, seccion, chica = letra("georgiab.ttf", 22), letra("georgiab.ttf", 12), letra("arial.ttf", 11)

    def marco(x0, y0, x1, y1, relleno=None):
        d.rectangle((x0, y0, x1, y1), fill=relleno, outline=(8, 8, 8))
        d.rectangle((x0 + 1, y0 + 1, x1 - 1, y1 - 1), outline=(82, 72, 58))
        d.rectangle((x0 + 2, y0 + 2, x1 - 2, y1 - 2), outline=(36, 32, 27))

    for y in range(66):                                                     # cabecera con degradado
        v = 34 - y // 3
        d.line((0, y, VENTANA[0], y), fill=(v, v - 3, v - 6))
    marco(0, 0, VENTANA[0] - 1, VENTANA[1] - 1)
    marco(5, 5, VENTANA[0] - 6, VENTANA[1] - 6)
    d.line((8, 66, VENTANA[0] - 9, 66), fill=(110, 92, 60))
    d.text((338, 36), "MAPA DEL MUNDO", font=titulo, anchor="mm", fill=(238, 232, 218), stroke_width=2, stroke_fill=(0, 0, 0))
    for x0, x1 in ((60, 196), (480, 616)):                                  # filetes a los lados del titulo
        d.line((x0, 36, x1, 36), fill=(120, 100, 62))
        for x in (x0, x1):
            d.polygon([(x, 32), (x + 4, 36), (x, 40), (x - 4, 36)], fill=ORO)

    marco(690, 22, 824, 48, (8, 8, 8))                                      # buscador
    marco(828, 22, 854, 48, (30, 26, 20))
    d.ellipse((835, 28, 845, 38), outline=ORO, width=2)
    d.line((843, 36, 849, 43), fill=ORO, width=3)
    marco(862, 10, 884, 32, (30, 26, 20))                                   # cerrar
    d.line((868, 16, 878, 26), fill=ORO, width=2)
    d.line((878, 16, 868, 26), fill=ORO, width=2)

    marco(13, 73, 13 + MAX_W + 5, 73 + MAX_H + 5)                           # mapa
    marco(668, 73, 882, 626)                                                # panel derecho

    def cabecera(y, texto):
        marco(674, y, 876, y + 20, (34, 31, 27))
        d.text((775, y + 11), texto, font=seccion, anchor="mm", fill=(236, 230, 214))

    d.line((682, 138, 868, 138), fill=(70, 60, 44))
    cabecera(146, "CRIATURAS")
    d.text((680, 172), "Nombre", font=chica, fill=(150, 140, 122))
    d.text((870, 172), "Cantidad", font=chica, anchor="ra", fill=(150, 140, 122))
    cabecera(286, "INFORMACI\u00d3N")
    marco(674, 310, 876, 444, FONDO_FICHA)
    for x, y in ((676, 448), (778, 448), (676, 472), (778, 472)):           # casillas de datos
        d.rounded_rectangle((x, y, x + 96, y + 20), radius=9, fill=(10, 10, 10))
    d.rectangle((682, 456, 694, 460), fill=(196, 36, 36))                   # vida
    d.rectangle((686, 452, 690, 464), fill=(196, 36, 36))
    d.line((786, 465, 798, 452), fill=(205, 210, 220), width=2)             # golpe
    d.line((784, 459, 792, 467), fill=(160, 130, 80), width=2)
    d.text((690, 482), "EXP", font=letra("georgiab.ttf", 9), anchor="mm", fill=(90, 222, 196))
    d.ellipse((785, 476, 797, 488), fill=(214, 170, 52), outline=(255, 222, 130))   # oro
    cabecera(498, "RECOMPENSAS")
    for y in (524, 558, 592):
        marco(678, y, 709, y + 31, (12, 12, 12))
    img.save(DESTINO / "fondo.bmp")

    for nombre, marcada in (("check_on", True), ("check_off", False)):
        c = Image.new("RGB", (16, 16), PANEL)
        d2 = ImageDraw.Draw(c)
        d2.rectangle((0, 0, 15, 15), fill=(8, 8, 8), outline=(110, 92, 60))
        if marcada:
            d2.line((3, 8, 6, 12), fill=(255, 200, 60), width=3)
            d2.line((6, 12, 13, 3), fill=(255, 200, 60), width=3)
        c.save(DESTINO / f"{nombre}.bmp")


def icono(grh, numero_obj):
    img = recorte(grh)
    if not img:
        return
    img.thumbnail((28, 28), Image.LANCZOS)
    fondo = Image.new("RGBA", (28, 28), (12, 12, 12, 255))
    fondo.alpha_composite(img, ((28 - img.width) // 2, (28 - img.height) // 2))
    fondo.convert("RGB").save(DESTINO / f"obj{numero_obj}.bmp")


def limpio(texto):
    return " ".join(texto.replace('"', "").split())


def main():
    DESTINO.mkdir(parents=True, exist_ok=True)
    npcs = secciones(SRV / "Dat" / "NPCs.dat", "NPC")
    npcs.update(secciones(SRV / "Dat" / "NPCs-HOSTILES.dat", "NPC"))
    objetos = secciones(SRV / "Dat" / "Obj.dat", "OBJ")
    criaturas = criaturas_por_mapa(npcs)

    infos = {}
    for ruta in (SRV / "Maps").glob("Mapa*.dat"):
        m = int(ruta.stem[4:])
        infos[m] = mm.leer_ini(ruta).get(f"mapa{m}", {})
    nombre = {m: limpio(i.get("name", "")) for m, i in infos.items()}
    zona = {m: i.get("zona", "").upper() for m, i in infos.items()}
    hay_terreno = {int(p.stem[4:]) for p in (CLI / "Mapas").glob("Mapa*.map") if p.stem[4:].isdigit()}
    dungeons = {m for m in infos if zona[m] == "DUNGEON" and m in hay_terreno}
    pasos = salidas()

    vec = mm.leer_ini(CLI / "Init" / "vecinos.ini")
    tabla = {int(s[4:]): {l: int(d[l.lower()]) for l in mm.LADO if l.lower() in d} for s, d in vec.items()}
    grupos = [{p: m for p, m in g.items() if m not in dungeons} for g in mm.regiones(tabla)]
    grupos = sorted((g for g in grupos if g), key=len, reverse=True)
    mundo, rect = vista_mundo(unir(grupos, pasos))
    mazmorras = grupos_dungeon(dungeons, pasos)
    fondo, rect_d, pies = vista_dungeons(mazmorras, [base(nombre[g[0]]) for g in mazmorras])

    # Rotulos: ciudades y entradas en el mundo; nombre de cada mazmorra en la otra vista
    ciudades = collections.defaultdict(list)
    for m in rect:
        if zona.get(m) == "CIUDAD" and nombre[m] and nombre[m].lower() != "mar":
            ciudades[base(nombre[m])].append(m)
    rotulos = [(n, *centro(ms, rect)) for n, ms in sorted(ciudades.items(), key=lambda c: -len(c[1]))]
    puestos = set(ciudades)
    for g in mazmorras:
        entradas = [a for (a, b) in pasos if b in g and a in rect]
        titulo = base(nombre[g[0]])
        if entradas and titulo and titulo not in puestos:
            puestos.add(titulo)
            rotulos.append((titulo, *centro(entradas[:1], rect)))

    mundo.save(DESTINO / "mundo.bmp")
    rotular(mundo, rotulos).save(DESTINO / "mundo_ref.bmp")
    fondo.save(DESTINO / "dungeons.bmp")
    rotular(fondo, [(base(nombre[g[0]]), x, y) for g, x, y in pies], (0, 11, 22)).save(DESTINO / "dungeons_ref.bmp")

    ini = []
    for seccion, celdas in (("General", rect), ("Dungeons", rect_d)):
        ini += [f"[{seccion}]", f"N={len(celdas)}"]
        ini += [f"C{i}={m},{x},{y},{a},{b}" for i, (m, (x, y, a, b)) in enumerate(sorted(celdas.items()), 1)]

    usados = set()
    for ruta in sorted((SRV / "Maps").glob("Mapa*.dat"), key=lambda p: int(p.stem[4:])):
        m = int(ruta.stem[4:])
        info = mm.leer_ini(ruta).get(f"mapa{m}", {})
        lista = criaturas.get(m, [])
        usados.update(n for n, _ in lista)
        ini += [f"[Mapa{m}]", "Nombre=" + limpio(info.get("name", "")),
                "Seguro=" + ("1" if info.get("pk", "0") != "0" else "0"), f"N={len(lista)}"]
        ini += [f"B{i}={n},{k}" for i, (n, k) in enumerate(lista, 1)]

    cuerpos, cabezas = indices("Personajes.ind", "<6h"), indices("Cabezas.ind", "<4h")
    for n in sorted(usados):
        d = npcs[n]
        suelta = []
        for i in range(1, numero(d, "nroitems") + 1):
            obj = numero(d, f"obj{i}")
            if obj in objetos:
                suelta.append(f'{obj},{limpio(objetos[obj].get("name", ""))}')
                icono(numero(objetos[obj], "grhindex"), obj)
        ini += [f"[Npc{n}]", "Nombre=" + limpio(d.get("name", "")), f"Vida={numero(d, 'maxhp')}",
                f"Golpe={numero(d, 'minhit')}/{numero(d, 'maxhit')}", f"Exp={numero(d, 'giveexp')}",
                f"Oro={numero(d, 'givegld')}", f"Premios={len(suelta)}"]
        ini += [f"P{i}={v}" for i, v in enumerate(suelta, 1)]
        img = retrato(d, cuerpos, cabezas)
        if img:
            img.save(DESTINO / f"npc{n}.bmp")

    piel()
    (CLI / "Init" / "mapamundo.ini").write_text("\n".join(ini) + "\n", encoding="latin-1", errors="replace", newline="\r\n")
    print(f"mundo {len(rect)} mapas, dungeons {len(rect_d)} en {len(mazmorras)} grupos, {len(rotulos)} rotulos, {len(usados)} criaturas")


if __name__ == "__main__":
    main()
