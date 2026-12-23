# Mundo continuo, fase B (ver al otro lado): diseño

Estado: **pendiente de aprobación**. Fase anterior: [fase A](2026-12-23-mundo-continuo-fase-a-design.md), probada en el juego.

## Qué se quiere

Ver en la franja del mapa vecino lo que hay de verdad: jugadores, NPC y objetos del suelo, con sus movimientos, cambios de aspecto y lo que dicen. Que al cruzar no aparezcan de golpe.

**Solo ver (decisión del usuario).** No se puede pegar, lanzar hechizos, comerciar ni hacer clic a través de la frontera. Las criaturas no persiguen de un mapa a otro.

## Alternativas

- **Traduce el servidor (elegida):** el servidor avisa también a los jugadores del vecino, con las casillas ya traducidas. El cliente casi no cambia.
- **Traduce el cliente:** el servidor manda los datos tal cual con el número de mapa. Cambia el protocolo en los dos lados.

## Regla única de visibilidad

Cada casilla del mundo tiene un solo dueño. Para un jugador en el mapa V:

- En la zona central de V se ve lo de V.
- En un margen **con vecino**, se ve lo del vecino, en la casilla traducida. Lo propio de V que esté ahí no se envía.
- En un margen **sin vecino**, se ve lo de V, como hoy.

La medida de los márgenes y la traducción son las mismas que en el cliente (`vecinos.ini`, con `PasoN/S/E/O`, y las 4 esquinas).

## Servidor

1. **Tabla:** `generar_vecinos.py` escribe además `Servidor/Dat/vecinos.ini`. Se lee una vez al arrancar.
2. **Módulo nuevo `modFrontera.bas`:** la regla de visibilidad, la traducción y el envío a los jugadores de los mapas vecinos. Todo lo nuevo vive aquí.
3. **Al entrar en un mapa** (`UpdateUserMap`): enviar también las franjas vecinas (personajes, NPC, objetos, invisibles).
4. **Mientras está:** llamar al módulo desde los pocos sitios que cambian lo que se ve:

| Cambio | Aviso al vecino |
|---|---|
| Aparece un jugador o NPC | `CC` traducido |
| Desaparece | `BP` |
| Se mueve | Entra en la franja: `CC`. Se mueve dentro: `MP` traducido. Sale: `BP` |
| Objeto en el suelo | `HO` / `BO` traducidos |
| Aspecto, invisible, efecto, texto sobre la cabeza | Igual (`CP`, `NOVER`, `CFX`, `\|\|`), solo si se le ve |

Los sonidos y los mensajes de consola no cruzan.

5. **NPC fuera de los márgenes:** un NPC no puede **entrar** en un margen con vecino (si no, atacaría sin verse).
6. **NPC del vecino:** hoy solo se mueven si hay jugadores en su mapa. Pasarán a moverse también si hay jugadores en un mapa vecino.

## Cliente

Un cambio: un personaje en un margen con vecino no bloquea el paso (hoy impediría cruzar si alguien está justo donde él se ve). Quién ocupa de verdad el destino lo sigue decidiendo el servidor.

## Límites que se aceptan

- Se ve a alguien a una casilla de la frontera y no se le puede atacar.
- Los 45 NPC y 890 objetos colocados dentro de márgenes con vecino dejan de verse (30 y 49 mapas). Si alguno importa, se mueve con el WorldEditor.
- Las 23 salidas fuera de la rejilla siguen como hoy.

## Carga

Máximo 150 jugadores. Por cada cambio se recorre la lista de jugadores una vez más, como ya hace el envío por mapa.

## Cómo se comprueba

1. Prueba aparte, con VB6, de la regla y la traducción: mismas casillas que el cliente copia en los márgenes, para mapas con paso 78, 82, 80 y 86.
2. Con dos personajes en mapas vecinos: aparecer, moverse, salir de la franja, cruzar, hablar, ponerse invisible, tirar y recoger un objeto.
3. Con un solo personaje: un NPC del otro lado se mueve y no entra en el margen.
4. Sin jugadores en los vecinos y en una mazmorra: todo como hoy.
