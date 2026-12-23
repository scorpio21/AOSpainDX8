"""Crea por programa los dibujos y el viento de la nieve y del desierto.

  cli/Graficos/32030.bmp  copo pequeno       32031.bmp  copo grande
  cli/Graficos/32032.bmp  grano de arena     32033.bmp  velo de polvo (se repite sin junta)
  cli/Wav/viento_nieve.wav y viento_arena.wav (se repiten sin salto)

Los dibujos se suman a la pantalla: el negro no se ve. Se dan de alta en la
seccion [GRAFICOS] de cli/Init/particulas.ini.

Uso: python Herramientas/generar_clima.py   (necesita Pillow y numpy)
"""
import wave
from pathlib import Path

import numpy as np
from PIL import Image

CLI = Path(__file__).resolve().parent.parent / "cli"
HZ = 22050


def guardar(numero, luz):
    gris = (np.clip(luz, 0, 1) * 255).astype("u1")
    Image.fromarray(np.dstack([gris] * 3)).save(CLI / "Graficos" / f"{numero}.bmp")


def mancha(ancho, alto, rx, ry):
    """Punto difuminado en la esquina de un dibujo de 32 x 32."""
    y, x = np.mgrid[0:32, 0:32]
    d = ((x - (ancho - 1) / 2) / rx) ** 2 + ((y - (alto - 1) / 2) / ry) ** 2
    luz = np.exp(-d * 2)
    luz[alto:, :] = 0
    luz[:, ancho:] = 0
    return np.where(luz < 0.04, 0, luz)


def nubes(rng, n):
    """Ruido suave que casa por los cuatro lados, estirado en horizontal."""
    fy, fx = np.meshgrid(np.fft.fftfreq(n) * n, np.fft.fftfreq(n) * n, indexing="ij")
    r = np.sqrt((fx * 1.3) ** 2 + (fy * 1.0) ** 2)
    e = np.fft.fft2(rng.standard_normal((n, n))) / np.maximum(r, 2) ** 1.6
    e[0, 0] = 0
    x = np.fft.ifft2(e).real
    return (x - x.min()) / (x.max() - x.min())


def viento(semilla, dura, bandas, rachas):
    """Suma de bandas de ruido (centro, ancho, volumen), cada una con sus rachas."""
    rng = np.random.default_rng(semilla)
    n = dura * HZ
    t = np.arange(n) / n
    f = np.fft.rfftfreq(n, 1 / HZ)
    x = np.zeros(n)
    for centro, ancho, g in bandas:
        ruido = np.fft.irfft(np.fft.rfft(rng.standard_normal(n)) * np.exp(-((np.log2(np.maximum(f, 1) / centro) / ancho) ** 2)), n)
        racha = sum(np.sin(2 * np.pi * (k * t + rng.random())) / k ** 0.5 for k in range(1, 7))
        racha = 1 + rachas * racha / np.abs(racha).max()
        x += g * ruido / ruido.std() * racha
    return x * 0.5 / np.abs(x).max()


if __name__ == "__main__":
    guardar(32030, mancha(5, 5, 2.0, 2.0))
    guardar(32031, mancha(9, 9, 3.6, 3.6))
    guardar(32032, mancha(22, 3, 10, 1.1))
    guardar(32033, nubes(np.random.default_rng(4), 256) ** 1.5)
    for nombre, x in (("viento_nieve", viento(7, 20, ((260, 0.8, 1.0), (620, 0.35, 0.35)), 0.55)),
                      ("viento_arena", viento(9, 20, ((330, 0.9, 1.0), (900, 0.5, 0.45), (3200, 0.8, 0.22)), 0.7))):
        with wave.open(str(CLI / "Wav" / f"{nombre}.wav"), "wb") as w:
            w.setparams((1, 2, HZ, 0, "NONE", ""))
            w.writeframes((x * 32767).astype("<i2").tobytes())
