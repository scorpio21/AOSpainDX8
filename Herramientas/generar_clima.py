"""Crea por programa los dibujos y el viento de la nieve y del desierto.

  cli/Graficos/32030.bmp  copo pequeno       32031.bmp  copo grande
  cli/Graficos/32032.bmp  grano de arena     32033.bmp  velo de polvo (se repite sin junta)
  cli/Wav/viento_nieve.wav y viento_arena.wav (se repiten sin salto)

  cli/Graficos/32035.bmp a 32038.bmp  gota que da en el suelo, en cuatro pasos

  cli/Graficos/32039.bmp y 32040.bmp  aviso de rayo (1 y 3 casillas); 32043.bmp  fogonazo del impacto
  (32041, 32044 y 32045, los rayos, son fotos pintadas con Z-Image Turbo)
  cli/Graficos/32042.bmp  suelo quemado (este no se suma: se pinta encima, el negro no se ve)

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


def salpicadura(paso):
    """Anillo que se abre visto desde arriba, con dos gotitas que saltan, en 16 x 8."""
    y, x = np.mgrid[0:32, 0:32].astype(float)
    rx, ry = (2.0, 4.0, 5.6, 7.0)[paso], (1.0, 1.8, 2.5, 3.2)[paso]
    fuerza = (1.0, 0.85, 0.55, 0.3)[paso]
    d = np.sqrt(((x - 7.5) / rx) ** 2 + ((y - 4) / ry) ** 2)
    luz = np.clip(1 - np.abs(d - 1) * min(rx, ry), 0, 1) * fuerza
    if paso < 2:
        alto = (2, 0)[paso]
        for gx in (7 - 2 - paso * 3, 8 + 2 + paso * 3):
            luz[alto:alto + 2, gx] = 0.9
    luz[8:, :] = 0
    luz[:, 16:] = 0
    return np.where(luz < 0.08, 0, luz)


def aviso(ancho, alto):
    """Doble anillo brillante en el suelo, visto desde arriba."""
    y, x = np.mgrid[0:alto, 0:ancho].astype(float)
    rx, ry = ancho / 2 - 2, alto / 2 - 2
    d = np.sqrt(((x - (ancho - 1) / 2) / rx) ** 2 + ((y - (alto - 1) / 2) / ry) ** 2)
    borde = np.clip(1 - np.abs(d - 0.92) * ry / 2.5, 0, 1)
    dentro = np.clip(1 - np.abs(d - 0.5) * ry / 2.0, 0, 1) * 0.6
    luz = np.maximum(borde, dentro) + np.clip(1 - d, 0, 1) * 0.35
    return np.where(luz < 0.05, 0, luz)


def resplandor():
    """Fogonazo en el suelo donde pega el rayo, en 128 x 64."""
    y, x = np.mgrid[0:64, 0:128].astype(float)
    d = np.hypot((x - 63.5) / 60, (y - 31.5) / 28)
    luz = np.clip(1 - d, 0, 1) ** 2 + np.exp(-(d * 5) ** 2)
    return np.where(luz < 0.03, 0, luz)


def quemado():
    """Mancha negruzca e irregular, con algunas brasas, en 64 x 40. En color."""
    rng = np.random.default_rng(5)
    y, x = np.mgrid[0:40, 0:64].astype(float)
    ang = np.arctan2((y - 19.5) * 1.6, x - 31.5)
    borde = 1 + 0.18 * np.sin(5 * ang + 1) + 0.12 * np.sin(9 * ang + 4)
    d = np.hypot((x - 31.5) / 26, (y - 19.5) / 15) / borde
    hay = d < 1 - rng.random(d.shape) * 0.45         # el borde se deshace
    img = np.zeros((40, 64, 3))
    img[hay] = (24, 16, 10)
    img[hay & (d < 0.55)] = (12, 9, 8)
    img[hay & (rng.random(d.shape) < 0.07)] = (52, 34, 18)
    img[(d < 0.6) & (rng.random(d.shape) < 0.025)] = (150, 60, 12)
    return img.astype("u1")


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
    for paso in range(4):
        guardar(32035 + paso, salpicadura(paso))
    guardar(32039, aviso(48, 32))
    guardar(32040, aviso(112, 96))
    guardar(32043, resplandor())
    Image.fromarray(quemado()).save(CLI / "Graficos" / "32042.bmp")
    guardar(32033, nubes(np.random.default_rng(4), 256) ** 1.5)
    for nombre, x in (("viento_nieve", viento(7, 20, ((260, 0.8, 1.0), (620, 0.35, 0.35)), 0.55)),
                      ("viento_arena", viento(9, 20, ((330, 0.9, 1.0), (900, 0.5, 0.45), (3200, 0.8, 0.22)), 0.7))):
        with wave.open(str(CLI / "Wav" / f"{nombre}.wav"), "wb") as w:
            w.setparams((1, 2, HZ, 0, "NONE", ""))
            w.writeframes((x * 32767).astype("<i2").tobytes())
