"""Escribe docs/wiki/Misiones.md a partir de los datos del servidor.

Uso: python Herramientas/generar_wiki.py   (despues de cambiar Quests.dat)
"""
import pathlib
import re
import struct
from collections import Counter

RAIZ = pathlib.Path(__file__).resolve().parent.parent
SRV = RAIZ / "Servidor"
SALIDA = RAIZ / "docs" / "wiki" / "Misiones.md"


def ini(ruta):
    """Secciones de un .dat: {"NPC157": {"name": ...}}. Los comentarios con ' se quitan de los numeros."""
    datos, actual = {}, None
    for linea in ruta.read_text(encoding="latin-1").splitlines():
        linea = linea.strip()
        m = re.match(r"\[(.+?)\]", linea)
        if m:
            actual = datos.setdefault(m.group(1).upper(), {})
        elif actual is not None and "=" in linea and not linea.startswith("'"):
            clave, valor = linea.split("=", 1)
            actual.setdefault(clave.strip().lower(), valor.strip())
    return datos


def num(texto, por_defecto=0):
    m = re.match(r"\s*(-?\d+)", texto or "")
    return int(m.group(1)) if m else por_defecto


NPCS = {**ini(SRV / "Dat" / "NPCs.dat"), **ini(SRV / "Dat" / "NPCs-HOSTILES.dat")}
OBJS = ini(SRV / "Dat" / "Obj.dat")
QUESTS = ini(SRV / "Dat" / "Quests.dat")


def nombre_npc(n):
    return NPCS[f"NPC{n}"]["name"]


def nombre_obj(n):
    return OBJS[f"OBJ{n}"]["name"]


def donde_estan():
    """{numero de npc: Counter({mapa: cuantos})}, leido de los mapas originales."""
    lugares = {}
    for f in (SRV / "Maps").glob("Mapa*.inf"):
        mapa, datos = num(f.stem[4:]), f.read_bytes()
        if not mapa or len(datos) < 160010:
            continue
        for i in range(10000):
            npc = struct.unpack_from("<h", datos, 10 + i * 16 + 6)[0]
            if npc > 0:
                lugares.setdefault(npc, Counter())[mapa] += 1
    return lugares


def nombre_mapa(m):
    ruta = SRV / "Maps" / f"Mapa{m}.dat"
    nombre = ini(ruta).get(f"MAPA{m}", {}).get("name", "") if ruta.exists() else ""
    return f"{nombre} (mapa {m})" if nombre else f"Mapa {m}"


LUGARES = donde_estan()


def sitios(npc, maximo=6, con_cantidad=True):
    mapas = LUGARES.get(npc, Counter()).most_common()
    if not mapas:
        return "no está en ningún mapa"
    textos = [nombre_mapa(m) + (f": {c}" if con_cantidad else "") for m, c in mapas[:maximo]]
    resto = len(mapas) - maximo
    return "; ".join(textos) + (f"; y {resto} mapas más" if resto > 0 else "")


def vendedores(obj):
    for clave, d in NPCS.items():
        if num(d.get("comercia")) != 1:
            continue
        n = num(clave[3:])
        if n in LUGARES and any(num(d.get(f"obj{i}")) == obj for i in range(1, num(d.get("nroitems")) + 1)):
            yield n


def mision(n):
    q = QUESTS[f"QUEST{n}"]
    da, entrega = num(q.get("npcda")), num(q.get("npcentrega")) or num(q.get("npcda"))
    lineas = [f"## {n}. {q['nombre']}", "", f"> {q.get('texto', '')}", "",
              "| | |", "|---|---|",
              f"| Nivel mínimo | {num(q.get('nivel'))} |",
              f"| La da | {nombre_npc(da)} |",
              f"| Se entrega a | {nombre_npc(entrega)} |"]
    premio = [f"{num(q.get('oro'))} de oro"] if num(q.get("oro")) else []
    if num(q.get("exp")):
        premio.append(f"{num(q.get('exp'))} de experiencia")
    lineas.append(f"| Premio | {' y '.join(premio)} |")
    antes = num(q.get("requiere"))
    if antes:
        lineas.append(f"| Antes hay que terminar | {antes}. {QUESTS[f'QUEST{antes}']['nombre']} |")
    if "matar" not in q and "llevar" not in q:
        lineas.append(f"| Objetivo | Ir a hablar con {nombre_npc(entrega)} |")

    pistas = []
    if "matar" in q:
        npc, cant = (num(x) for x in q["matar"].split(",")[:2])
        lineas.append(f"| Matar | {cant} × {nombre_npc(npc)} |")
        vida = num(NPCS[f"NPC{npc}"].get("maxhp"))
        pistas.append(f"- **{nombre_npc(npc)}** ({vida} de vida): {sitios(npc)}.")
    if "llevar" in q:
        obj, cant = (num(x) for x in q["llevar"].split(",")[:2])
        lineas.append(f"| Llevar | {cant} × {nombre_obj(obj)} |")
        quien = sorted(set(vendedores(obj)))
        if quien:
            for v in quien[:5]:
                pistas.append(f"- **{nombre_obj(obj)}** lo vende {nombre_npc(v)}: {sitios(v, 4, False)}.")
        else:
            pistas.append(f"- **{nombre_obj(obj)}**: ningún comerciante lo vende.")
    if entrega != da:
        pistas.append(f"- **{nombre_npc(entrega)}**: {sitios(entrega, 4, False)}.")
    if pistas:
        lineas += ["", "**Dónde ir**", ""] + pistas
    return lineas


def main():
    total = num(QUESTS["INIT"]["total"])
    numeros = [n for n in range(1, total + 1) if f"QUEST{n}" in QUESTS]
    dadores = list(dict.fromkeys(num(QUESTS[f"QUEST{n}"]["npcda"]) for n in numeros))

    doc = ["# Misiones de AOSpain", "",
           "<!-- Generado por Herramientas/generar_wiki.py: no editar a mano. -->", "",
           "## Cómo funcionan", "",
           "- Haz **doble clic** sobre un NPC de misiones estando a 3 casillas o menos.",
           "- Sobre su cabeza, **!** es que tiene una misión nueva y **?** que puedes entregarle una.",
           "- Algunas misiones piden **terminar otra antes**: se ven como **Bloqueada** con lo que falta.",
           "- Puedes llevar **5 misiones** a la vez, y cada una se hace **una vez por personaje**.",
           "- Cumplir el objetivo no basta: hay que **entregarla** en el NPC.",
           "- Cuentan las criaturas que matas tú o tu mascota.",
           "",
           "## El panel", "",
           "| Para | Haz |", "|---|---|",
           "| Moverlo | Arrastra la barra «Misiones» |",
           "| Plegarlo | Pulsa la flecha de la derecha |",
           "| Cerrarlo y abrirlo | La X y **F3** |",
           "| Seguir una misión | Clic sobre ella. Las flechas te llevan al NPC cuando toca ir a verlo; las criaturas y los objetos los buscas tú |",
           "| Abandonarla | Dos clics derechos en menos de 3 segundos |",
           "",
           "## Quién da misiones", ""]
    doc += [f"- **{nombre_npc(n)}**: {sitios(n, con_cantidad=False)}." for n in dadores]
    doc += ["", "## Lista", "", "| Misión | Nivel | Oro | Experiencia |", "|---|---|---|---|"]
    for n in numeros:
        q = QUESTS[f"QUEST{n}"]
        doc.append(f"| {n}. {q['nombre']} | {num(q.get('nivel'))} | {num(q.get('oro'))} | {num(q.get('exp'))} |")
    for n in numeros:
        doc += [""] + mision(n)

    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    SALIDA.write_text("\n".join(doc) + "\n", encoding="utf-8")
    print(f"{SALIDA.relative_to(RAIZ)}: {len(numeros)} misiones")


if __name__ == "__main__":
    main()
