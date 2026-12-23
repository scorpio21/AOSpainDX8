"""Genera las voces de Herramientas/voces.txt con Chatterbox (espanol de Espana).

Uso, con el Python donde este instalado Chatterbox:
    python generar_voces.py --modelo D:/ChatterboxAOSpain/modelo --salida CARPETA
        [--voz grabacion.wav] [--solo banquero] [--tomas 3]

Carpeta del modelo: los ficheros de ResembleAI/Chatterbox-Multilingual-es-es mas ve.pt,
conds.pt y Cangjie5_TC.json de ResembleAI/chatterbox. chatterbox-tts 0.1.7 busca nombres
fijos: t3_es_es.safetensors debe llamarse t3_mtl23ls_v2.safetensors, y s3gen_v3.pt, s3gen.pt.

--voz: grabacion limpia de 10 a 20 segundos de quien presta su voz (con su permiso).
Sin ella se usa la voz que trae el modelo.
"""
import argparse
from pathlib import Path

import librosa
import numpy as np
import soundfile as sf
import torch
from chatterbox.mtl_tts import ChatterboxMultilingualTTS, S3Gen

FRASES = Path(__file__).with_name("voces.txt")
HZ = 22050
# Voz mas grave para distinguirlo del comerciante. Se baja ralentizando un poco, como una
# cinta: librosa.effects.pitch_shift deja un eco de tinaja.
GRAVE = {"banquero": 1.09}


# s3gen_v3 no trae dos tablas que S3Gen ya calcula al crearse; cualquier otra falta es un error
CALCULADAS = {"tokenizer._mel_filters", "tokenizer.window"}
_cargar = S3Gen.load_state_dict


def cargar_v3(self, pesos, strict=True):
    r = _cargar(self, pesos, strict=False)
    if set(r.missing_keys) - CALCULADAS or r.unexpected_keys:
        raise RuntimeError(f"s3gen no encaja: faltan {r.missing_keys}, sobran {r.unexpected_keys}")
    return r


S3Gen.load_state_dict = cargar_v3


def frases():
    for linea in FRASES.read_text(encoding="utf-8").splitlines():
        if "|" in linea and not linea.startswith("#"):
            nombre, texto = linea.split("|", 1)
            yield nombre.strip(), texto.strip()


def arreglar(onda, hz, grave):
    onda = librosa.resample(onda, orig_sr=hz, target_sr=round(HZ * grave))
    onda, _ = librosa.effects.trim(onda, top_db=38)
    borde = int(HZ * 0.01)
    onda[:borde] *= np.linspace(0, 1, borde)
    onda[-borde:] *= np.linspace(1, 0, borde)
    onda *= 0.1 / max(np.sqrt(np.mean(onda ** 2)), 1e-6)     # mismo volumen en todas
    onda *= min(1.0, 0.89 / np.abs(onda).max())
    return np.pad(onda, (int(HZ * 0.05), int(HZ * 0.1)))


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--modelo", required=True)
    p.add_argument("--salida", required=True, type=Path)
    p.add_argument("--voz")
    p.add_argument("--solo", default="")
    p.add_argument("--tomas", type=int, default=1)
    a = p.parse_args()
    a.salida.mkdir(parents=True, exist_ok=True)

    tts = ChatterboxMultilingualTTS.from_local(a.modelo, "cuda" if torch.cuda.is_available() else "cpu")
    # con una voz de otro idioma, cfg_weight=0 evita que se cuele su acento
    cfg = 0.5 if a.voz else 0.0
    for nombre, texto in frases():
        if not nombre.startswith(a.solo):
            continue
        for toma in range(1, a.tomas + 1):
            torch.manual_seed(1000 + toma)
            onda = tts.generate(texto, "es", audio_prompt_path=a.voz, cfg_weight=cfg, exaggeration=0.6)
            onda = arreglar(onda.squeeze(0).cpu().numpy(), tts.sr, GRAVE.get(nombre.rstrip("0123456789"), 1))
            fichero = a.salida / (nombre + (f"_{toma}" if a.tomas > 1 else "") + ".wav")
            sf.write(fichero, onda, HZ, subtype="PCM_16")
            print(f"{fichero.name}  {len(onda) / HZ:.1f} s  {len(texto) * HZ / len(onda):.0f} letras/s", flush=True)
