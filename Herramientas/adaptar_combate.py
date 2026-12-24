"""Crea los sonidos de los golpes y de las criaturas en cli/Wav, con grabaciones CC0.

De https://opengameart.org/content/ : rpg-sound-pack, 80-cc0-rpg-sfx, 80-cc0-creature-sfx,
80-cc0-creture-sfx-2 y 20-sword-sound-effects-attacks-and-clashes. Cada paquete va en
CARPETA/<nombre>/contenido.

N.wav es la primera version de un sonido y N_2.wav, N_3.wav... las demas: el cliente las
va alternando. Los golpes (2, 10, 12 y 37) conservan su N.wav de siempre. Cada familia de
criaturas usa tres numeros seguidos: ataque, dano y muerte (Snd1, Snd2 y Snd3 en los NPCs).

Uso: python Herramientas/adaptar_combate.py CARPETA   (necesita numpy, scipy y soundfile)
"""
import sys
from pathlib import Path

import numpy as np
import soundfile as sf

from adaptar_hechizos import HZ, WAV, leer, lento, mezclar, terminar

# familia: primer numero, velocidad, ataque, dano y muerte (o/ rpg, a/ y b/ creature-sfx 1 y 2)
FAMILIAS = {
    "lobo": (220, 1, "a/barking_02 o/misc/wolfman", "a/barking_01 a/hurt_03", "a/howl"),
    "muerto": (223, 1, "a/grunt_01 a/grunt_03", "b/monster_08 a/weird_02", "b/roar_05"),
    "espectro": (226, 1, "o/shade/shade1 o/shade/shade14", "o/shade/shade2 o/shade/shade3", "o/shade/shade12"),
    "insecto": (229, 1, "o/beetle/bite-small o/beetle/bite-small3", "b/bug_05 b/bug_08", "a/bug_04"),
    "reptil": (232, 1, "b/attack_03 a/spit_01", "b/alien_11 a/alien_05", "b/attack_04"),
    "ogro": (235, 1, "o/ogre/ogre1 o/ogre/ogre5", "o/ogre/ogre2 o/ogre/ogre4", "o/ogre/ogre3"),
    "duende": (238, 1.45, "o/ogre/ogre1 o/ogre/ogre5", "o/ogre/ogre2 o/ogre/ogre4", "o/ogre/ogre3"),
    "gigante": (241, 0.85, "o/giant/giant1 o/giant/giant3", "o/giant/giant4 o/giant/giant5", "o/giant/giant2"),
    "bestia": (244, 1, "o/gutteral beast/mnstr1 o/gutteral beast/mnstr13",
               "o/gutteral beast/mnstr12 o/gutteral beast/mnstr15", "o/gutteral beast/mnstr14"),
    "demonio": (247, 1, "b/roar_04 b/roar_06", "b/monster_12 b/monster_09", "b/monster_20"),
    "fango": (250, 1, "o/slime/slime10 o/slime/slime5", "b/slime_02 b/slime_07", "a/burble_02"),
    "hombre": (253, 1, "b/human_02 b/human_05", "a/hurt_05 a/hurt_01", "b/die_03"),
    "mujer": (256, 1, "b/human_04 b/human_08", "a/hurt_02", "a/scream_02"),
    "alimana": (259, 1.6, "a/cute_04 a/cute_05", "a/cute_01 a/cute_06", "a/cute_09"),
    "ave": (262, 1.7, "a/scream_02", "a/hurt_02", "a/scream_01"),
}


def preparar(base):
    """Devuelve {fichero sin extension: sonido}."""
    rpg = base / "rpg-sound-pack" / "contenido" / "RPG Sound Pack"
    espadas = base / "20-sword-sound-effects-attacks-and-clashes" / "contenido"
    carpetas = {"o": (rpg / "NPC", ".wav"), "a": (base / "80-cc0-creature-sfx" / "contenido", ".ogg"),
                "b": (base / "80-cc0-creture-sfx-2" / "contenido", ".ogg")}
    s = {}
    for numero, velocidad, *momentos in FAMILIAS.values():
        for i, lista in enumerate(momentos):
            # los nombres llevan espacios ("gutteral beast"): cada uno empieza por o/, a/ o b/
            nombres = lista.replace(" o/", "|o/").replace(" a/", "|a/").replace(" b/", "|b/").split("|")
            for v, nombre in enumerate(nombres, 1):
                carpeta, ext = carpetas[nombre[0]]
                x = terminar(lento(leer(carpeta / (nombre[2:] + ext)), velocidad), 1.6)
                s[f"{numero + i}" + (f"_{v}" if v > 1 else "")] = x * 0.85

    def golpe(cuerpo, corte, fuerza):
        return terminar(mezclar((leer(cuerpo), 0, 1), (leer(corte), 0.02, fuerza)), 0.6)

    aire = [rpg / "battle" / f"swing{n}.wav" for n in ("", 2, 3)]
    a = carpetas["a"][0]
    b = carpetas["b"][0]
    filo = base / "80-cc0-rpg-sfx" / "contenido"
    for v in (2, 3):
        s[f"2_{v}"] = terminar(leer(aire[v - 2]), 0.4)                                      # golpe al aire
        s[f"10_{v}"] = golpe((a / "hurt_04.ogg", b / "stomp_01.ogg")[v - 2], aire[1], 0.5) * 0.8   # te dan
        s[f"12_{v}"] = golpe(aire[v - 1], filo / f"blade_0{v - 1}.ogg", 0.6) * 0.8          # das a una criatura
        s[f"37_{v}"] = terminar(leer(espadas / f"sword_clash.{(2, 5)[v - 2]}.ogg"), 0.8)    # escudo
    return s


if __name__ == "__main__":
    for nombre, x in preparar(Path(sys.argv[1])).items():
        assert np.isfinite(x).all()
        sf.write(WAV / f"{nombre}.wav", x, HZ, subtype="PCM_16")
