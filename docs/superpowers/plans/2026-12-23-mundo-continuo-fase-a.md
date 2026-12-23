# Mundo continuo, fase A: plan de implementación

> **Para quien lo ejecute:** usar superpowers:executing-plans (o subagent-driven-development) tarea a tarea.

**Objetivo:** ver el terreno del mapa vecino antes de cruzar, sin salto al cambiar de mapa.

**Arquitectura:** un script genera la tabla de vecinos desde los `.inf` del servidor. Al cargar un mapa, el cliente sustituye los gráficos del margen por los de sus vecinos.

**Tecnología:** VB6 (cliente), Python 3 (script).

**Diseño:** `docs/superpowers/specs/2026-12-23-mundo-continuo-fase-a-design.md`

## Restricciones

- No se toca el servidor ni ningún `.map` o `.inf`.
- Zona central: x de 12 a 89, y de 11 a 90. Paso entre mapas: 78 en horizontal, 80 en vertical.
- Solo se copian las 4 capas gráficas. `blocked`, `trigger`, personajes y objetos son los del mapa actual.
- `General.bas` no es UTF-8: editar conservando bytes y finales de línea.
- El cliente no se puede compilar por línea de comandos (`Permiso denegado`): se prueba desde VB6. Antes de abrirlo, cerrar VB6 sin guardar.
- Sin commits hasta que el usuario los pida (hay otros cambios sin commit en los mismos archivos).

## Qué vigilar

- Mapa sin vecinos, o sin `vecinos.ini` (mazmorras, interiores): se carga como hoy.
- Falta el `.map` de un vecino: ese lado queda como hoy, sin error.
- Esquinas sin mapa en diagonal: queda el margen original.
- Caminar manteniendo la tecla al cruzar: sin salto de casilla ni doble paso.
- Ir y volver por la misma frontera varias veces: sin gráficos arrastrados del mapa anterior.

## Tarea 1: tabla de vecinos

**Archivos:** crear `Herramientas/generar_vecinos.py` y `Herramientas/test_generar_vecinos.py`; genera `cli/Init/vecinos.ini`.

**Produce:**
- `vecinos(maps_dir: str) -> dict[int, dict[str, int]]`, claves `"N"`, `"S"`, `"E"`, `"O"`.
- `cli/Init/vecinos.ini`, una sección `[Mapa16]` por mapa con líneas `O=15`, `E=17` (solo los lados que existan).

**Regla:** un mapa `t` es vecino por un lado si al menos 5 salidas a `t` tienen (destino − origen) igual a N `(0,80)`, S `(0,-80)`, E `(-78,0)` u O `(78,0)`, y `t` devuelve el enlace por el lado contrario. `.inf`: cabecera de 10 bytes, 10000 casillas de 16 bytes por filas; los 3 primeros `int16` son mapa, x, y de destino. El script lista las uniones que deja fuera.

- [ ] Prueba (`unittest`) sobre `Servidor/Maps`:

```python
v = vecinos(MAPS)
self.assertEqual(len(v), 111)
self.assertEqual(sum(len(x) for x in v.values()), 246)
self.assertEqual(v[16], {"O": 15, "E": 17})
for m, lados in v.items():
    for lado, t in lados.items():
        self.assertEqual(v[t][{"N": "S", "S": "N", "E": "O", "O": "E"}[lado]], m)
```

- [ ] `python -m unittest discover -s Herramientas -p test_generar_vecinos.py`: falla (no existe `vecinos`).
- [ ] Escribir el script.
- [ ] Repetir la prueba: pasa. Ejecutar el script y comprobar que `vecinos.ini` tiene 111 secciones.

## Tarea 2: cargar los márgenes en el cliente

**Archivo:** `cli/codigo/General.bas` (`SwitchMap`, hacia la línea 699).

**Consume:** `vecinos.ini`, `GetVar(File, Main, Var)`, `DirMapas`.

**Produce:** `Private Sub CargarMargenVecinos(ByVal Map As Integer)`, llamada desde `SwitchMap` justo después de `Close #1`.

- [ ] Vecino de cada lado: `Val(GetVar(App.Path & "\Init\vecinos.ini", "Mapa" & Map, lado))`; 0 = no hay. Diagonal: el E u O del vecino N o S y, si no existe, el N o S del vecino E u O.
- [ ] Para cada una de las 8 zonas con mapa (y con `FileExist`), copiar las 4 capas. Origen: x+78 (oeste), x−78 (este), y+80 (norte), y−80 (sur). Lectura directa: la casilla (x,y) empieza en el byte `274 + ((y-1)*100 + (x-1))*13`; 1 byte de bloqueo y luego 4 `Integer`. Usar `FreeFile`.
- [ ] Asignar `GrhIndex` siempre, también cuando es 0; `InitGrh` solo si es mayor que 0.
- [ ] Probar en VB6: en el mapa 16, caminar hacia el oeste o el este: antes de cruzar se ve el terreno del otro lado.

## Tarea 3: comprobar el cruce

**Archivos:** los que señale la prueba (`CM` e `IP` en `cli/codigo/TCP.bas` son los candidatos).

- [ ] Cruzar en las cuatro direcciones y junto a una esquina, con la tecla mantenida: la imagen no cambia al cruzar.
- [ ] Recorrer la lista «Qué vigilar».
- [ ] Entrar y salir de una mazmorra o teletransporte: como antes.
- [ ] Medir `SwitchMap` con `GetTickCount` (antes y después). Si supera 100 ms, guardar en memoria los mapas vecinos ya leídos.
- [ ] Si hay salto o parpadeo, buscar la causa (superpowers:systematic-debugging) antes de cambiar código.
