"""Crea cli/Wav/pajaros.wav y cli/Wav/grillos.wav por sintesis (sin grabaciones de nadie).

Los dos se repiten sin salto: lo que pasa del final sigue por el principio.

Uso: python Herramientas/generar_ambiente.py   (necesita numpy)
"""
import wave
from pathlib import Path

import numpy as np

HZ = 22050
SALIDA = Path(__file__).resolve().parent.parent / "cli" / "Wav"


def poner(x, y, seg):
    np.add.at(x, (int(seg * HZ) + np.arange(len(y))) % len(x), y)


def silbo(f, dura):
    """Nota cuya frecuencia recorre los puntos de f, con ataque y caida suaves."""
    n = int(dura * HZ)
    t = np.linspace(0, 1, n)
    hz = np.interp(t, np.linspace(0, 1, len(f)), f)
    fase = 2 * np.pi * np.cumsum(hz) / HZ
    return (np.sin(fase) + 0.12 * np.sin(2 * fase)) * np.sin(np.pi * t) ** 0.8


def eco(x):
    """Algo de bosque alrededor: repeticiones flojas y sin brillo."""
    y = x.copy()
    apagado = (np.roll(x, 1) + x + np.roll(x, -1)) / 3
    for ms, g in ((47, 0.22), (83, 0.16), (131, 0.11), (197, 0.07)):
        y += g * np.roll(apagado, int(ms * HZ / 1000))
    return y


def pajaros():
    rng = np.random.default_rng(12)
    x = np.zeros(32 * HZ)

    def pinzon(seg, g, base):       # frase que baja y acaba en floreo
        for k in range(rng.integers(5, 8)):
            poner(x, g * silbo([base * (1.25 - 0.05 * k), base * (1.0 - 0.05 * k)], 0.07), seg)
            seg += 0.115 - 0.006 * k
        poner(x, g * silbo([base * 0.8, base * 1.15, base * 0.85], 0.16), seg + 0.02)

    def carbonero(seg, g, base):    # dos notas repetidas
        for _ in range(rng.integers(2, 5)):
            poner(x, g * silbo([base * 1.22, base * 1.2], 0.11), seg)
            poner(x, g * silbo([base, base * 0.98], 0.14), seg + 0.16)
            seg += 0.40

    def gorrion(seg, g, base):      # piadas sueltas
        for _ in range(rng.integers(1, 4)):
            poner(x, g * silbo([base * 0.9, base * 1.2, base * 0.95], 0.08), seg)
            seg += rng.uniform(0.18, 0.4)

    seg = 0.6
    while seg < 31:
        canto = (pinzon, carbonero, gorrion, gorrion)[rng.integers(4)]
        canto(seg, rng.choice([0.25, 0.45, 0.8]), {pinzon: 3600, carbonero: 3300, gorrion: 3900}[canto] * rng.uniform(0.92, 1.08))
        seg += rng.uniform(0.9, 2.8)
    return eco(x)


def grillos():
    rng = np.random.default_rng(5)
    dura = 24
    x = np.zeros(dura * HZ)
    # cada grillo: tono, segundos entre cantos, golpes por canto y volumen
    for hz, cada, golpes, g in ((4150, 0.75, 3, 0.8), (4480, 1.0, 4, 0.4), (3900, 1.2, 3, 0.3), (4700, 0.6, 2, 0.18)):
        seg = rng.uniform(0, cada)
        callado = 0
        for _ in range(int(dura / cada)):
            if callado > 0:
                callado -= 1
            else:
                for k in range(golpes):
                    poner(x, g * (0.7 + 0.15 * k) * silbo([hz, hz * 1.01, hz * 0.995], 0.024), seg + k * 0.036 + rng.normal(0, 0.001))
                if rng.random() < 0.07:
                    callado = rng.integers(2, 5)
            seg += cada
    return eco(x)


if __name__ == "__main__":
    for nombre, x in (("pajaros", pajaros()), ("grillos", grillos())):
        with wave.open(str(SALIDA / f"{nombre}.wav"), "wb") as w:
            w.setparams((1, 2, HZ, 0, "NONE", ""))
            w.writeframes((x * 0.6 / np.abs(x).max() * 32767).astype("<i2").tobytes())
