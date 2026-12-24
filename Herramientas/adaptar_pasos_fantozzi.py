"""Pasos de hierba, arena y piedra a partir de las grabaciones de Fantozzi (CC0).

Origen: https://opengameart.org/content/fantozzis-footsteps-grasssand-stone
Hierba y arena salen del mismo grupo (Sand): la hierba, mas aguda; la arena, mas grave.
La piedra original (Stone) es un roce largo que parecia cesped: se deja solo su golpe y se
le suma un taconazo seco creado por programa.

Uso: python Herramientas/adaptar_pasos_fantozzi.py CARPETA_FLAC [SALIDA]
     (necesita numpy, soundfile y librosa)
"""
import sys
import wave
from pathlib import Path

import librosa
import numpy as np
import soundfile as sf

HZ = 22050


def cargar(ruta):
    x, hz = sf.read(ruta)
    x = x.mean(1) if x.ndim > 1 else x
    x = librosa.resample(x.astype(float), orig_sr=hz, target_sr=HZ)
    e = np.abs(x)
    return x[max(0, int(np.argmax(e > 0.06 * e.max())) - 60):]      # sin el silencio del principio


def ajustar(x, segundos):
    """Recorta, suaviza los extremos y deja el volumen de los demas pasos."""
    x = x[: int(segundos * HZ)].copy()
    k = min(len(x), int(0.05 * HZ))
    x[-k:] *= np.linspace(1, 0, k)
    x[:30] *= np.linspace(0, 1, 30)
    x -= x.mean()
    return np.tanh(x / np.sqrt((x[: int(0.2 * HZ)] ** 2).mean()) * 0.09) * 0.95


def tono(x, f):
    return np.interp(np.arange(0, len(x) - 1, f), np.arange(len(x)), x)


def filtrar(x, curva):
    return np.fft.irfft(np.fft.rfft(x) * curva(np.fft.rfftfreq(len(x), 1 / HZ)), len(x))


def golpe_seco(x, rng):
    """Talon y punta: el golpe de la grabacion, sin el roce, sobre un toque duro y corto."""
    n = int(0.22 * HZ)
    t = np.arange(n) / HZ
    pico = int(np.argmax(np.convolve(x ** 2, np.ones(110), "same")))
    roce = np.resize(x[max(0, pico - 60):], n) * np.exp(-t / 0.012)
    roce /= np.abs(roce).max()
    toque = sum(g * np.sin(2 * np.pi * hz * rng.uniform(0.94, 1.06) * t) * np.exp(-t / b)
                for hz, b, g in ((190, 0.016, 0.3), (620, 0.010, 0.5), (1350, 0.008, 0.9), (2600, 0.005, 0.8)))
    talon = toque + 0.9 * roce
    punta = int(rng.uniform(0.06, 0.08) * HZ)
    y = talon.copy()
    y[punta:] += 0.4 * talon[: n - punta]
    y[-400:] *= np.linspace(1, 0, 400)
    y -= y.mean()
    return np.tanh(y / np.sqrt((y[: int(0.2 * HZ)] ** 2).mean()) * 0.07) * 0.95


if __name__ == "__main__":
    origen = Path(sys.argv[1])
    salida = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).resolve().parent.parent / "cli" / "Wav" / "Pasos"
    for i, cual in enumerate(("L1", "R1", "L2", "R2", "L3", "R3"), 1):
        blando = cargar(origen / f"Fantozzi-Sand{cual}.flac")
        duro = cargar(origen / f"Fantozzi-Stone{cual}.flac")
        for nombre, x in (("hierba", ajustar(filtrar(tono(blando, 1.08), lambda f: 0.6 + 0.9 * (f > 1800)), 0.32)),
                          ("arena", ajustar(filtrar(tono(blando, 0.92), lambda f: 1 / (1 + (f / 4500) ** 2)), 0.36)),
                          ("piedra", golpe_seco(duro, np.random.default_rng(i)))):
            with wave.open(str(salida / f"{nombre}{i}.wav"), "wb") as w:
                w.setparams((1, 2, HZ, 0, "NONE", ""))
                w.writeframes((np.clip(x, -1, 1) * 32767).astype("<i2").tobytes())
