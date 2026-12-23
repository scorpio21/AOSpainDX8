# Mundo continuo, fase A (solo visual): diseño

Estado: **pendiente de aprobación**. Estudio previo: [estudio-mundo-continuo.md](../../estudio-mundo-continuo.md).

## Qué se quiere

Caminar de un mapa al vecino sin ver el salto: el terreno del otro lado se ve antes de llegar. Es el primer paso hacia la fase B (ver y atacar a quien está al otro lado).

**No entra en A:** ver jugadores, NPC u objetos tirados del mapa vecino, cambios en el servidor, cambios en los mapas.

## Cómo

Cada mapa aporta al mundo su zona central (x de 12 a 89, y de 11 a 90). El resto es un margen que el jugador ve pero no pisa. Al cargar un mapa, el cliente **sustituye los gráficos de ese margen por los de los mapas vecinos**:

| Margen del mapa actual | Se copia del vecino |
|---|---|
| x menor que 12 | oeste, casilla x+78 |
| x mayor que 89 | este, casilla x-78 |
| y menor que 11 | norte, casilla y+80 |
| y mayor que 90 | sur, casilla y-80 |

Las esquinas salen del vecino en diagonal. Solo se copian las 4 capas de dibujo. Los bloqueos y disparadores (`trigger`) siguen siendo los del mapa actual.

Con esto, la vista justo antes y justo después de cruzar es la misma, sin ampliar `MapData` ni tocar el recorte del dibujo.

### Piezas

1. **Tabla de vecinos** (`cli/Init/vecinos.ini`): por cada mapa, su vecino N, S, E y O. La genera un script una sola vez a partir de los `.inf` del servidor. Solo entran las uniones de ida y vuelta con paso exacto de 78 u 80. Las demás se quedan como hoy y el script las lista.
2. **Carga** (`SwitchMap`, en `cli/codigo/General.bas`): después de leer el mapa, leer los vecinos que existan y copiar el margen. Sin tabla o sin vecino, el margen queda como hoy.
3. **Cruce:** comprobar que al cambiar de mapa no hay parpadeo ni un salto de una casilla. Si lo hay, se arregla como parte de A.

**Ampliación (tras la primera prueba):** algunas uniones usan 82 casillas en horizontal u 86 en vertical (por ejemplo, 16 y 20). `vecinos.ini` guarda la medida de cada lado (`PasoN`, `PasoS`, `PasoE`, `PasoO`) y el margen se calcula con ella. La tabla queda en 123 mapas y 272 uniones.

## Alternativas descartadas

- **Ampliar `MapData`** con un borde extra (lo que decía el estudio): toca todo lo que asume 100x100. Ya no hace falta, porque el margen que existe es suficiente.
- **Retocar los archivos `.map`** copiando los vecinos dentro: no necesita código, pero modifica 126 mapas y hay que repetirlo cada vez que se edita uno.

## Lo que se verá

- La prueba con dos grupos de cuatro mapas encaja: caminos, puentes, murallas y costas continúan ([imagen](../../mundo-continuo/prueba-costuras-bosque.png)).
- Quedan algunos cortes rectos pequeños en costas. Se corrigen con el WorldEditor cuando molesten, no con código.
- Los jugadores y NPC seguirán apareciendo de golpe al cruzar, hasta la fase B.

## Cómo se comprueba

1. El script de la tabla informa de cuántos mapas tienen vecinos y qué uniones deja fuera.
2. Cruzar una frontera en las cuatro direcciones y en una esquina: la imagen no cambia al cruzar.
3. Entrar y salir de una mazmorra o teletransporte: todo como antes.
4. Cronometrar el cambio de mapa: son hasta 9 archivos de 130 KB en vez de 1. Si se nota, guardar en memoria los ya leídos.
