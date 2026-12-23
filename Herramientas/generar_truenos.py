"""Crea los truenos cli/Wav/trueno1..3.wav por sintesis (sin grabaciones de nadie).

Uso: python Herramientas/generar_truenos.py   (necesita numpy)
"""
import wave
from pathlib import Path

import numpy as np

HZ = 22050
SALIDA = Path(__file__).resolve().parent.parent / "cli" / "Wav"


def ruido(rng, n, grave, agudo):
    """Ruido entre dos frecuencias, con mas peso en los graves."""
    f = np.fft.rfftfreq(n, 1 / HZ)
    e = np.fft.rfft(rng.standard_normal(n))
    peso = 1 / np.sqrt(np.maximum(f, 25)) * (f > grave) / (1 + (f / agudo) ** 4)
    x = np.fft.irfft(e * peso, n)
    return x / np.abs(x).max()


def trueno(semilla, dura, cerca):
    rng = np.random.default_rng(semilla)
    n = int(dura * HZ)
    t = np.arange(n) / HZ
    # retumbo: varios golpes que se solapan y se van apagando
    env = np.zeros(n)
    for k in range(9):
        ini = 0 if k == 0 else rng.uniform(0.1, dura * 0.6)
        s = np.clip(t - ini, 0, None)
        env += rng.uniform(0.4, 1) * np.exp(-ini / (dura * 0.35)) * (1 - np.exp(-s / 0.05)) * np.exp(-s / rng.uniform(0.4, 1.0))
    x = ruido(rng, n, 30, 260 if cerca else 170) * env / env.max()
    # chasquido inicial, solo en los cercanos
    if cerca:
        chasquido = ruido(rng, n, 200, 3500) * np.exp(-t / 0.12) * (0.55 + 0.45 * np.sign(np.sin(2 * np.pi * 23 * t + rng.uniform(0, 6))))
        x += cerca * chasquido
    x = np.tanh(2.2 * x)
    x *= np.clip((dura - t) / 1.0, 0, 1) * np.clip(t / 0.004, 0, 1)
    return x * 0.85 / np.abs(x).max()


if __name__ == "__main__":
    for i, (semilla, dura, cerca) in enumerate(((3, 5.0, 0.8), (8, 5.5, 0.3), (21, 6.5, 0.0)), 1):
        with wave.open(str(SALIDA / f"trueno{i}.wav"), "wb") as w:
            w.setparams((1, 2, HZ, 0, "NONE", ""))
            w.writeframes((trueno(semilla, dura, cerca) * 32767).astype("<i2").tobytes())
