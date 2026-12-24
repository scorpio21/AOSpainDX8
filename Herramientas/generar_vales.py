"""Calcula las rutas de los vales de viaje y escribe Servidor/Dat/Vales.dat.

Uso: python Herramientas/generar_vales.py
Hay que ejecutarlo de nuevo si cambian las salidas, los bloqueos o el agua de algun mapa.

Para cada mazmorra, a pie (modo 0) y navegando (modo 1), guarda a cuantos pasos de la
mazmorra esta cada salida de cada mapa. El servidor elige con eso la salida mas corta.
"""
import collections
import pathlib
import struct

SERVIDOR = pathlib.Path(__file__).resolve().parent.parent / "Servidor"
NUM_MAPAS = 191
OBJ_BASE = 2059     # el primer vale en obj.dat; el resto van seguidos
VALES = [
    ("Darks", [158]),
    ("Catacumbas", [40, 41, 42, 43, 44, 45]),
    ("Minas Thyr", [31]),
    ("Dungeon de Hadas", [55]),
    ("Dungeon Dragones", [82]),
    ("Cueva Oscura", [97]),
    ("Dungeon Veriil", [120, 121, 122, 123, 124]),
    ("Dungeon de Hielo", [151]),
]


def leer_mundo():
    bloqueo, agua, salidas = set(), set(), {}
    for m in range(1, NUM_MAPAS + 1):
        a = (SERVIDOR / "Maps" / f"Mapa{m}.map").read_bytes()
        b = (SERVIDOR / "Maps" / f"Mapa{m}.inf").read_bytes()
        for i in range(10000):
            k = (m, i % 100 + 1, i // 100 + 1)
            o = 273 + i * 13
            g1, g2 = struct.unpack_from("<2h", a, o + 1)
            if a[o]:
                bloqueo.add(k)
            if 1505 <= g1 <= 1520 and g2 == 0:
                agua.add(k)
            destino = struct.unpack_from("<3h", b, 10 + i * 16)
            if 0 < destino[0] <= NUM_MAPAS:
                salidas[k] = destino
    return bloqueo, agua, salidas


def distancias(mundo, mapas, barco):
    """{casilla: pasos hasta entrar en alguno de los mapas}"""
    bloqueo, agua, salidas = mundo
    hacia = collections.defaultdict(list)
    for e, d in salidas.items():
        hacia[d].append(e)

    def pisa(k):
        return k not in bloqueo and (barco or k not in agua)

    dist = {e: 0 for e, d in salidas.items() if d[0] in mapas and e[0] not in mapas and pisa(e)}
    cola = collections.deque(dist)
    while cola:
        k = cola.popleft()
        m, x, y = k
        antes = [(m, x2, y2) for x2, y2 in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1))
                 if 1 <= x2 <= 100 and 1 <= y2 <= 100]
        antes = [p for p in antes if p not in salidas and pisa(p)]
        if k not in salidas:
            antes += [e for e in hacia.get(k, ()) if pisa(e)]
        for p in antes:
            if p not in dist and p[0] not in mapas:
                dist[p] = dist[k] + 1
                cola.append(p)
    return dist


def caminos():
    """Que graficos son camino (piedra, madera o tierra) para que la flecha vaya por ellos."""
    terreno = (SERVIDOR.parent / "cli" / "Init" / "pasos.dat").read_bytes()
    return struct.pack("<h", len(terreno)) + bytes(1 if t in (4, 5, 6) else 0 for t in terreno)


def main():
    mundo = leer_mundo()
    cabeza = struct.pack("<h", len(VALES))
    registros = []
    for n, (nombre, mapas) in enumerate(VALES, 1):
        cabeza += struct.pack(f"<hh{len(mapas)}h", OBJ_BASE + n - 1, len(mapas), *mapas)
        for modo in (0, 1):
            dist = distancias(mundo, set(mapas), modo == 1)
            salidas = sorted((e[0], e[1], e[2], dist[e]) for e in mundo[2] if e in dist)
            registros += [struct.pack("<BBhBBh", n, modo, m, x, y, min(d, 32767)) for m, x, y, d in salidas]
            print(f"{nombre:18} modo {modo}: {len(salidas)} salidas en {len({s[0] for s in salidas})} mapas")
    (SERVIDOR / "Dat" / "Vales.dat").write_bytes(cabeza + struct.pack("<l", len(registros)) + b"".join(registros) + caminos())


if __name__ == "__main__":
    main()
