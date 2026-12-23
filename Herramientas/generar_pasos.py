"""Pasos segun el terreno: que suelo es cada grafico, y los sonidos.

  cli/Init/pasos.dat    un byte por grafico (el primero es el 1) con su terreno, 0 si no es suelo
  cli/Wav/Pasos/*.wav   cuatro versiones de cada paso, creadas por programa

Uso: python Herramientas/generar_pasos.py   (necesita Pillow y numpy)
"""
import wave

import numpy as np

import generar_mapa_mundo as mm

HZ = 22050
NOMBRES = ("hierba", "arena", "nieve", "piedra", "madera", "tierra", "pesado")
HIERBA, ARENA, NIEVE, PIEDRA, MADERA, TIERRA = range(1, 7)

# Terreno de cada fichero de suelo. "color" mira cada baldosa: bordes, caminos y costas.
FICHEROS = {
    HIERBA: (6000, 6001, 6002, 6003, 6004),
    ARENA: (6021,),
    NIEVE: (6014, 426, 407),
    MADERA: (5503, 418, 1860, 5516, 9548, 9550, 9551, 9555, 2030, 12001, 12006, 12026, 12028, 12030, 7557, 7558, 7559),
    TIERRA: (7505, 7506, 7507, 7508, 7516, 101, 102, 103, 104, 105, 106, 107, 411, 412, 413, 414, 9510, 12192),
    PIEDRA: (988, 989, 994, 995, 441, 442, 443, 444, 1174, 1175, 1176, 1177, 1530, 1531, 1532, 1533,
             7500, 7501, 7502, 7503, 7513, 7518, 7520, 7522, 9511, 9512, 9513, 9514, 9515, 9516, 9517, 9518,
             9714, 9715, 9716, 9717, 9720, 9900, 9901, 9902, 9903, 9904, 9905, 9906, 9907, 9909, 9991,
             12182, 12183, 12184, 12185, 12186, 12187, 12188, 12193, 12194, 12195, 12196),
    "color": (6005, 6006, 6007, 6008, 6009, 6013, 6015, 6016, 6018, 6019, 6020, 8007),
}
DE_FICHERO = {f: t for t, fs in FICHEROS.items() for f in fs}


def de_baldosa(grh):
    """La hoja 215: grupos de cuatro graficos, diez por fila."""
    grupo = (grh - 8686) // 4
    if grupo in (0, 68) or (grupo >= 72 and grupo != 94):
        return MADERA
    if 48 <= grupo <= 64:
        return TIERRA
    return PIEDRA


def por_color(fichero, grh):
    c = mm.color(grh)
    if not c:
        return 0
    r, g, b = c
    if fichero in (6013, 6015, 6016):
        return NIEVE if min(c) > 225 else PIEDRA
    if g >= r:
        return HIERBA
    return TIERRA if fichero < 6010 else ARENA


def terrenos():
    tabla = bytearray(max(mm.GRH))
    for i, g in mm.GRH.items():
        fijo = mm.GRH.get(g[1]) if g[0] == "anim" else g
        if not fijo or fijo[0] != "fijo":
            continue
        f = fijo[1][0]
        if f == 215:
            tabla[i - 1] = de_baldosa(i)
        elif DE_FICHERO.get(f) == "color":
            tabla[i - 1] = por_color(f, i)
        else:
            tabla[i - 1] = DE_FICHERO.get(f, 0)
    return tabla


def ruido(rng, n, grave, agudo):
    f = np.fft.rfftfreq(n, 1 / HZ)
    peso = 1 / ((1 + (grave / np.maximum(f, 1)) ** 4) * (1 + (f / agudo) ** 4))
    x = np.fft.irfft(np.fft.rfft(rng.standard_normal(n)) * peso, n)
    return x / x.std()


def golpe(t, cuando, sube, baja):
    s = t - cuando
    return np.where(s > 0, (1 - np.exp(-np.maximum(s, 0) / sube)) * np.exp(-np.maximum(s, 0) / baja), 0)


def granos(rng, t, cuantos, desde, hasta, dura):
    """Crujido: muchos chasquidos pequenos repartidos."""
    return sum(rng.uniform(0.3, 1) * golpe(t, rng.uniform(desde, hasta), 0.0005, dura * rng.uniform(0.6, 1.4)) for _ in range(cuantos))


def tono(rng, t, hz, baja):
    return np.sin(2 * np.pi * hz * rng.uniform(0.95, 1.05) * t) * np.exp(-t / baja)


def paso(que, rng):
    n = int((0.45 if que == "pesado" else 0.30) * HZ)
    t = np.arange(n) / HZ
    punta = rng.uniform(0.065, 0.09)            # primero el talon, luego la punta
    r = lambda a, b: ruido(rng, n, a, b)
    if que == "hierba":
        x = 0.5 * r(60, 260) * golpe(t, 0, 0.004, 0.03) + 0.5 * r(900, 4200) * (golpe(t, 0.005, 0.012, 0.035) + 0.8 * golpe(t, punta, 0.015, 0.045)) + 0.3 * r(1800, 6500) * granos(rng, t, 14, 0.0, 0.16, 0.004)
    elif que == "arena":
        x = 0.35 * r(70, 300) * golpe(t, 0, 0.006, 0.03) + 0.7 * r(1500, 5500) * (0.7 * golpe(t, 0.0, 0.02, 0.05) + golpe(t, punta, 0.03, 0.05))
    elif que == "nieve":
        x = 0.4 * r(80, 350) * golpe(t, 0, 0.006, 0.04) + 0.9 * r(500, 2600) * granos(rng, t, 45, 0.0, 0.17, 0.006) + 0.25 * r(2500, 7000) * granos(rng, t, 25, 0.01, 0.18, 0.003)
    elif que == "piedra":
        x = r(500, 3200) * (golpe(t, 0, 0.0006, 0.010) + 0.55 * golpe(t, punta, 0.001, 0.012)) + 0.6 * tono(rng, t, 190, 0.02) + 0.25 * tono(rng, t, 1250, 0.012) + 0.08 * r(2500, 7000) * golpe(t, punta, 0.004, 0.03)
    elif que == "madera":
        x = sum(g * tono(rng, t, hz, b) for hz, b, g in ((125, 0.06, 1.0), (235, 0.045, 0.8), (410, 0.03, 0.5), (690, 0.018, 0.3)))
        x = x + 0.45 * np.roll(x, int(punta * HZ)) * (t > punta) + 0.4 * r(400, 2200) * golpe(t, 0, 0.0008, 0.008)
    elif que == "tierra":
        x = 0.9 * r(80, 420) * golpe(t, 0, 0.003, 0.03) + 0.45 * r(400, 2200) * (golpe(t, 0.002, 0.006, 0.025) + 0.7 * golpe(t, punta, 0.01, 0.03)) + 0.25 * r(1500, 5000) * granos(rng, t, 10, 0.01, 0.15, 0.003)
    else:
        x = 1.3 * tono(rng, t, 62, 0.09) + 0.8 * r(40, 220) * golpe(t, 0, 0.004, 0.09) + 0.25 * r(300, 1800) * granos(rng, t, 16, 0.01, 0.2, 0.008)
    x *= np.clip((t[-1] - t) / 0.05, 0, 1)
    x -= x.mean()
    # todos igual de fuertes: se mide la parte que suena
    fuerza = np.sqrt((x[: int(0.2 * HZ)] ** 2).mean())
    return np.tanh(x / fuerza * (0.16 if que == "pesado" else 0.09)) * 0.95


if __name__ == "__main__":
    (mm.CLI / "Init" / "pasos.dat").write_bytes(terrenos())
    salida = mm.CLI / "Wav" / "Pasos"
    salida.mkdir(exist_ok=True)
    for k, que in enumerate(NOMBRES):
        for v in range(1, 5):
            with wave.open(str(salida / f"{que}{v}.wav"), "wb") as w:
                w.setparams((1, 2, HZ, 0, "NONE", ""))
                w.writeframes((paso(que, np.random.default_rng(100 * k + v)) * 32767).astype("<i2").tobytes())
