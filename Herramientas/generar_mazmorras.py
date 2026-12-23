"""Escribe cli/Init/mazmorras.ini: los mapas con Zona=DUNGEON, donde no hay dia ni noche.

El cliente no recibe la zona del mapa. Ejecutar de nuevo si cambian los .dat del servidor.
"""
import pathlib
import re

RAIZ = pathlib.Path(__file__).resolve().parent.parent
mapas = []
for n in range(1, 1000):
    dat = RAIZ / "Servidor" / "Maps" / f"Mapa{n}.dat"
    if dat.exists() and re.search(r"(?im)^Zona=DUNGEON\s*$", dat.read_text(encoding="latin-1")):
        mapas.append(n)

destino = RAIZ / "cli" / "Init" / "mazmorras.ini"
destino.write_bytes(("[INIT]\r\nMapas=" + ",".join(map(str, mapas)) + "\r\n").encode("ascii"))
print(len(mapas), "mazmorras en", destino)
