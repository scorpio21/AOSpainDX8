"""Crea cli/Wav/grillos.wav con la grabacion CC0 "Crickets ambient noise", de Wolfgang_.

https://opengameart.org/content/crickets-ambient-noise-loopable (crickets.mp3)

Uso: python Herramientas/adaptar_grillos.py crickets.mp3   (necesita numpy, scipy y soundfile)
"""
import sys
from math import gcd
from pathlib import Path

import numpy as np
import soundfile as sf
from scipy.signal import butter, resample_poly, sosfiltfilt

HZ = 22050
SALIDA = Path(__file__).resolve().parent.parent / "cli" / "Wav" / "grillos.wav"
FUERZA = 0.053

x, hz = sf.read(sys.argv[1])
x = x.mean(1) if x.ndim > 1 else x
g = gcd(HZ, hz)
x = resample_poly(x, HZ // g, hz // g)
suena = np.where(np.abs(x) > np.abs(x).max() * 0.01)[0]
x = x[suena[0]:suena[-1]]  # sin el silencio que mete el mp3
x = sosfiltfilt(butter(4, [1500, 5000], "band", fs=HZ, output="sos"), x)
k = int(0.8 * HZ)  # el final se funde con el principio, para que se repita sin salto
t = np.linspace(0, np.pi / 2, k)
y = x[:-k].copy()
y[:k] = x[:k] * np.sin(t) + x[-k:] * np.cos(t)
y *= FUERZA / np.sqrt((y ** 2).mean())
sf.write(SALIDA, np.tanh(y / 0.8) * 0.8, HZ, subtype="PCM_16")
