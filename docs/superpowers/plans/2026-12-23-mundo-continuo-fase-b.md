# Mundo continuo, fase B: plan de implementación

> **Para quien lo ejecute:** usar superpowers:executing-plans (o subagent-driven-development) tarea a tarea.

**Objetivo:** ver en la franja vecina los jugadores, NPC y objetos reales. Solo ver.

**Arquitectura:** un módulo nuevo del servidor (`modFrontera`) decide quién ve cada casilla y traduce las coordenadas. El código actual lo llama desde donde cambia algo visible.

**Tecnología:** VB6 (servidor y cliente), Python 3 (tabla).

**Diseño:** `docs/superpowers/specs/2026-12-23-mundo-continuo-fase-b-design.md`

## Restricciones

- Nada de atacar, hechizos, comercio ni clic a través de la frontera.
- Márgenes por lado, con paso `p`: oeste/norte `1..(100-p)\2`; este/sur `(100-p)\2+p+1..100`. Paso por defecto: 78 horizontal, 80 vertical. Igual que `CargarMargenVecinos` del cliente, esquinas incluidas.
- En un margen **con vecino** no se envían los NPC ni los objetos propios. Los jugadores propios sí (solo pisan ahí al cruzar).
- Los `.bas` y `.frm` no son UTF-8: editar conservando bytes y finales de línea.
- El proyecto completo no se compila por línea de comandos: la lógica se prueba aparte y el resto desde VB6. Antes de reabrir, cerrar VB6 **sin guardar** y parar el servidor.
- Sin commits hasta que el usuario los pida.

## Qué vigilar

- Sin `Servidor/Dat/vecinos.ini`: el servidor se comporta como hoy, sin error.
- Mensajes sobre un personaje que el cliente no tiene (`MP`, `BP`, `CP`, `CFX`, texto): no deben enviarse, el cliente no los protege.
- Jugador que se desconecta o muere estando visible al otro lado: desaparece o cambia también allí.
- Jugador invisible: tampoco se ve desde el vecino.
- NPC propio que sale de un margen oculto a la zona central: a los de su mapa hay que mandarle `CC`, no `MP`.

## Tarea 1: tabla para el servidor

**Archivos:** `Herramientas/generar_vecinos.py`, `Herramientas/test_generar_vecinos.py`; genera `Servidor/Dat/vecinos.ini`.

- [ ] Prueba: tras ejecutar `main()`, `Servidor/Dat/vecinos.ini` y `cli/Init/vecinos.ini` son iguales byte a byte.
- [ ] Ver que falla, escribir el segundo archivo y ver que pasa (`python -m unittest discover -s Herramientas -p test_generar_vecinos.py`).

## Tarea 2: regla y traducción (`modFrontera.bas`)

**Archivos:** crear `Servidor/Codigo/Modulos/modFrontera.bas`; añadirlo a `Servidor/SERVER.VBP`; llamar a `CargarVecinos` en `Sub Main` (`General.bas`) antes de cargar los mapas.

**Produce:**
- `Sub CargarVecinos()` (tabla en memoria, 8 direcciones por mapa, con su desplazamiento).
- `Function EnMargenCubierto(Map, X, Y) As Boolean`
- `Function Ve(MapaVisor, MapaOrigen, X, Y, vX As Integer, vY As Integer) As Boolean`: verdadero si el visor, en otro mapa, ve la casilla; devuelve la casilla traducida.
- `Function HayMiradores(Map) As Boolean`: hay usuarios en algún mapa vecino.

- [ ] Prueba VB6 aparte que incluya las funciones reales y recorra las 10000 casillas de los mapas 16, 20, 2 y 123: cada casilla traducida coincide con la que copia el cliente (mismo cálculo que `chk.py` de la fase A). Ida y vuelta: `Ve(V, M, x, y)` da `(vx, vy)` y ese punto está en el margen de `V`.
- [ ] Ver que falla, escribir el módulo, ver que pasa.

## Tarea 3: enviar al vecino

**Archivos:** `modFrontera.bas`, `Modulo_UsUaRiOs.bas`, `MODULO_NPCs.bas`, `InvUsuario.bas`, `TCP.bas` (`SendData`), `GameLogic.bas`, `Formulario/frmMain.frm`.

**Consume:** tarea 2.

**Produce:** en `modFrontera`, `AparecePersonaje`, `DesapareceCasilla`, `MuevePersonaje(Map, X0, Y0, X1, Y1, ...)`, `CambiaObjeto`, `ReenviarSiSeVe(Map, X, Y, Msg)` y `EnviarFranjas(UserIndex)`.

- [ ] `MakeUserChar` y `MakeNPCChar`: parámetros opcionales con la casilla a escribir en `CC`, sin tocar `MapData` con ella.
- [ ] `EnviarFranjas`, al final de `UpdateUserMap`; su recorrido del mapa propio salta NPC y objetos en margen cubierto.
- [ ] Aparecer y desaparecer: `MakeUserChar`/`MakeNPCChar` (envío `ToMap`), `EraseUserChar`, `EraseNPCChar`.
- [ ] Moverse: `MoveUserChar` y las dos ramas de `MoveNPCChar`, antes de actualizar `Pos`. Entrar en la franja = `CC`, dentro = `MP`, salir = `BP`.
- [ ] Objetos: `MakeObj` y `EraseObj` con envío `ToMap`.
- [ ] Aspecto e invisibilidad: `ChangeUserChar`, `ChangeNPCChar` y los envíos de `NOVER`.
- [ ] Texto y efectos: en `SendData`, caso `ToPCArea`, reenviar `CFX` y `||` con `°`.
- [ ] `LegalPosNPC`: falso si el destino está en margen cubierto.
- [ ] IA de NPC (`frmMain.frm`, `NumUsers > 0`): añadir `Or HayMiradores(mapa)`.
- [ ] Revisar con `grep` que no quede otro envío de `CC`, `BP`, `MP`, `HO` o `BO` sin pasar por el módulo.

## Tarea 4: cliente

**Archivos:** `cli/codigo/General.bas` (`CargarMargenVecinos`), `cli/codigo/TileEngine.bas` (`MoveToLegalPos`).

- [ ] `CargarMargenVecinos` guarda qué márgenes tienen vecino; `Public Function EnMargenVecino(X, Y) As Boolean`.
- [ ] `MoveToLegalPos`: un personaje en `EnMargenVecino` no bloquea.
- [ ] Buscar otras comprobaciones de `CharIndex` que afecten al paso.

## Tarea 5: prueba en el juego

- [ ] Arrancar el servidor desde VB6 sin errores de compilación.
- [ ] Recorrer «Cómo se comprueba» del diseño con dos personajes, y la lista «Qué vigilar».
- [ ] Ante cualquier fallo, superpowers:systematic-debugging antes de cambiar código.
