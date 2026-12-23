"""Genera vecinos.ini (cliente y servidor) a partir de las salidas de los mapas del servidor."""
import collections
import glob
import os
import re
import struct

# Paso (destino - origen) de una salida hacia cada lado.
# Los mapas usan dos medidas: 78 u 82 en horizontal y 80 u 86 en vertical.
PASOS = {
    "N": [(0, 80), (0, 86)],
    "S": [(0, -80), (0, -86)],
    "E": [(-78, 0), (-82, 0)],
    "O": [(78, 0), (82, 0)],
}
OPUESTO = {"N": "S", "S": "N", "E": "O", "O": "E"}
MIN_SALIDAS = 5


def salidas(maps_dir):
    """{mapa: {lado: {(destino, paso): numero de casillas}}} y los destinos de todas las salidas."""
    lados, todas = {}, {}
    for ruta in glob.glob(os.path.join(maps_dir, "*.inf")):
        nombre = re.fullmatch(r"mapa(\d+)\.inf", os.path.basename(ruta), re.I)
        if not nombre:
            continue
        m = int(nombre.group(1))
        with open(ruta, "rb") as f:
            datos = f.read()
        por_lado = collections.defaultdict(collections.Counter)
        destinos = collections.Counter()
        for i in range(10000):
            t, tx, ty = struct.unpack_from("<3h", datos, 10 + i * 16)
            if t <= 0 or t == m:
                continue
            destinos[t] += 1
            delta = (tx - (i % 100 + 1), ty - (i // 100 + 1))
            for lado, pasos in PASOS.items():
                if delta in pasos:
                    por_lado[lado][t, abs(delta[0] or delta[1])] += 1
        lados[m], todas[m] = por_lado, destinos
    return lados, todas


def vecinos(maps_dir, lados=None):
    lados = lados or salidas(maps_dir)[0]
    elegido = {
        m: {l: c.most_common(1)[0][0] for l, c in v.items() if c.most_common(1)[0][1] >= MIN_SALIDAS}
        for m, v in lados.items()
    }
    # El vecino tiene que devolver el enlace con la misma medida
    res = {
        m: {l: (t, paso) for l, (t, paso) in v.items() if elegido.get(t, {}).get(OPUESTO[l]) == (m, paso)}
        for m, v in elegido.items()
    }
    return {m: v for m, v in res.items() if v}


def main():
    raiz = os.path.join(os.path.dirname(__file__), "..")
    maps_dir = os.path.join(raiz, "Servidor", "Maps")
    lados, todas = salidas(maps_dir)
    v = vecinos(maps_dir, lados)
    # El cliente y el servidor usan la misma tabla
    for destino in (("cli", "Init"), ("Servidor", "Dat")):
        with open(os.path.join(raiz, *destino, "vecinos.ini"), "w", newline="\r\n") as f:
            for m in sorted(v):
                f.write("[Mapa%d]\n" % m)
                f.writelines("%s=%d\nPaso%s=%d\n" % (l, v[m][l][0], l, v[m][l][1]) for l in "NSEO" if l in v[m])
    fuera = [
        (m, t) for m, d in sorted(todas.items()) for t, n in sorted(d.items())
        if n >= MIN_SALIDAS and t not in [d for d, _ in v.get(m, {}).values()]
    ]
    print("Mapas con vecinos: %d, uniones: %d" % (len(v), sum(map(len, v.values()))))
    print("Uniones fuera de la rejilla (origen->destino): " + ", ".join("%d->%d" % p for p in fuera))


if __name__ == "__main__":
    main()
