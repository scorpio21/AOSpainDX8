"""Crea los sonidos de los hechizos, cli/Wav/201.wav a 212.wav, con grabaciones CC0.

De https://opengameart.org/content/ : rpg-sound-pack, 80-cc0-rpg-sfx, magic-spell-sfx,
spell-sounds e ice-spells. Cada paquete va en CARPETA/<nombre>, y si es un zip, en su
subcarpeta "contenido". El hechizo elige su sonido con WAV= en Servidor/Dat/Hechizos.dat.

Uso: python Herramientas/adaptar_hechizos.py CARPETA   (necesita numpy, scipy y soundfile)
"""
import sys
from math import gcd
from pathlib import Path

import numpy as np
import soundfile as sf
from scipy.signal import resample_poly

HZ = 22050
WAV = Path(__file__).resolve().parent.parent / "cli" / "Wav"


def leer(ruta, desde=0, hasta=None):
    x, hz = sf.read(ruta)
    x = x.mean(1) if x.ndim > 1 else x
    x = x[int(desde * hz): int(hasta * hz) if hasta else None]
    g = gcd(HZ, hz)
    return resample_poly(x, HZ // g, hz // g)


def nivelar(x, fuerza=0.12):
    """Mismo volumen para todos, midiendo solo la parte que suena."""
    n = len(x) // 441
    e = np.sqrt((x[: n * 441].reshape(n, 441) ** 2).mean(1))
    return x / np.sqrt((e[e > e.max() * 0.1] ** 2).mean()) * fuerza


def terminar(x, maximo=2.2):
    x = x - x.mean()
    suena = np.where(np.abs(x) > np.abs(x).max() * 0.02)[0]
    x = x[max(0, suena[0] - 100): suena[-1] + 400][: int(maximo * HZ)].copy()
    k = min(len(x) // 3, int(0.25 * HZ))
    x[:60] *= np.linspace(0, 1, 60)
    x[-k:] *= np.linspace(1, 0, k)
    return np.tanh(nivelar(x) * 1.05) * 0.95


def mezclar(*partes):
    """Cada parte: sonido, cuando entra (segundos) y volumen."""
    y = np.zeros(max(len(x) + int(d * HZ) for x, d, _ in partes))
    for x, d, g in partes:
        i = int(d * HZ)
        y[i: i + len(x)] += nivelar(x) * g
    return y


def lento(x, v):
    return np.interp(np.arange(0, len(x) - 1, v), np.arange(len(x)), x)


def rafaga():
    """Viento: tres silbidos que suben y bajan, creados por programa."""
    n = int(1.1 * HZ)
    t = np.arange(n) / HZ
    f = np.fft.rfftfreq(n, 1 / HZ)
    ruido = np.fft.rfft(np.random.default_rng(3).standard_normal(n))
    return sum(g * np.fft.irfft(ruido * np.exp(-((f - f0) / (f0 * 0.25)) ** 2), n) * np.exp(-((t - 0.35 - f0 / 6000) / 0.2) ** 2)
               for f0, g in ((450, 1), (900, 0.8), (1500, 0.5)))


if __name__ == "__main__":
    base = Path(sys.argv[1])
    rpg = base / "rpg-sound-pack" / "contenido" / "RPG Sound Pack"
    fuego = base / "80-cc0-rpg-sfx" / "contenido" / "spell_fire_03.ogg"
    magia = base / "magic-spell-sfx"
    sonidos = {
        201: leer(base / "spell-sounds" / "healing.ogg", 11.4, 12.8),                    # curacion
        202: leer(fuego),                                                               # fuego
        203: leer(base / "ice-spells" / "contenido" / "coldsnap.wav", 0, 0.9),          # hielo
        204: mezclar((lento(leer(rpg / "inventory" / "bubble3.wav"), 0.8), 0, 1),
                     (leer(rpg / "NPC" / "slime" / "slime8.wav"), 0.15, 0.7)),          # veneno
        205: leer(base / "spell-sounds" / "electricspell.ogg", 11.25, 13),              # rayo
        206: leer(magia / "magical_7_0.ogg"),                                           # luz
        207: rafaga(),                                                                  # viento
        208: leer(rpg / "NPC" / "shade" / "shade8.wav"),                                # oscuridad
        209: leer(magia / "magical_1_0.ogg"),                                           # musica
        210: mezclar((leer(rpg / "battle" / "spell.wav"), 0, 1), (leer(fuego), 0.1, 0.8)),   # apocalipsis
        211: mezclar((leer(WAV / "trueno1.wav", 0, 2.2), 0.15, 1),
                     (leer(rpg / "battle" / "magic1.wav"), 0, 0.8)),                    # nuclear
        212: leer(magia / "magical_6_0.ogg"),                                           # invisibilidad
    }
    for numero, x in sonidos.items():
        sf.write(WAV / f"{numero}.wav", terminar(x), HZ, subtype="PCM_16")
