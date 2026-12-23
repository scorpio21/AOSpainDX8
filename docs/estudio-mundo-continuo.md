# Estudio: mundo continuo (sin cambios de mapa)

Referencia: [Aitor3ML, "Mundo continuo, adiós a los cambios de mapa en el AO"](https://www.aitor3ml.com/2016/10/22/mundo-continuo-adios-a-los-cambios-de-mapa-en-el-ao/) (2016).

## Qué propone el artículo

- El mundo es uno solo, en regiones de 82x86 casillas.
- Cada región se divide en 4x4 subregiones. Cada jugador recibe la suya y las 8 de alrededor.
- El servidor manda: dice qué subregiones cargar, qué soltar y quién entra o sale. El cliente nunca borra por su cuenta.
- Es un diseño de otro proyecto (DinastyAO), con otra tecnología. No trae código para VB6 ni medidas de rendimiento.

## Cómo está tu juego hoy

- 191 mapas de 100x100, en cliente y servidor.
- Al pisar una casilla de salida, el servidor hace `WarpUserChar`, envía `CM` y el cliente carga el mapa nuevo (`SwitchMap`).
- El servidor solo avisa de lo que pasa dentro del mismo mapa (`ToMap`, `ToPCArea`). En sus módulos hay unas 290 líneas que usan `Pos.Map`.

## Lo que dicen tus mapas (analizadas las salidas de los 191 `.inf`)

- **Hay un continente de 111 mapas que encaja en una rejilla sin ninguna contradicción.** Además hay 5 grupos pequeños (de 2 a 4 mapas).
- De 284 uniones por los bordes, 274 son de ida y vuelta.
- El paso habitual entre mapas es de **78 casillas en horizontal y 80 en vertical**. Cada mapa aporta al mundo su zona central; el resto es margen.
- Algunas uniones usan otra medida (82 u 86 casillas). Hay que revisarlas una a una.
- **Los márgenes de dos mapas vecinos no contienen lo mismo.** El suelo a veces se parece porque es un patrón repetido, pero árboles, objetos y techos coinciden en un 10 % o menos. Al unirlos puede haber árboles o casas cortados en la costura.

## Tres formas de hacerlo

| | A. Solo visual | B. Vecinos en servidor | C. Mundo único (artículo) |
|---|---|---|---|
| Qué se nota | Se ve el terreno del mapa vecino y se cruza sin salto | Además se ven y se atacan jugadores y NPC del otro lado | Igual que B |
| Cliente | Carga los vecinos y los dibuja en el margen | Igual, más personajes con posición en mapa vecino | Carga y descarga por subregiones |
| Servidor | Sin cambios | Los avisos por zona miran también mapas vecinos | Coordenadas globales y suscripciones: se reescribe gran parte |
| Formato de mapas | Igual, más un archivo con los vecinos de cada mapa | Igual que A | Nuevo |
| Riesgo | Bajo | Medio | Alto |
| Límite | Los NPC y jugadores aparecen de golpe al cruzar | Los NPC no persiguen entre mapas (se puede añadir) | Meses de trabajo y de fallos nuevos |

## Recomendación

**B, empezando por A.** A sirve por sí sola, se puede probar pronto y todo lo que se hace en ella se aprovecha en B. C no merece la pena: tus mapas ya forman una rejilla, así que se consigue el efecto sin cambiar el formato ni las coordenadas.

### Pasos

1. **Prueba de costuras.** Una herramienta que genere una imagen o vista con dos o cuatro mapas unidos a 78x80. Sirve para ver cuánto hay que retocar antes de programar nada.
2. **Tabla de vecinos.** Generarla desde los `.inf` (el cliente no los tiene) y revisar las uniones raras.
3. **Cliente.** En `SwitchMap`, sustituir el margen de cada mapa por el terreno de sus vecinos (ver el [diseño de la fase A](superpowers/specs/2026-12-23-mundo-continuo-fase-a-design.md)).
4. **Comprobar A** cruzando fronteras en las cuatro direcciones.
5. **Servidor (B).** Cambiar el envío por zona (`ToPCArea`, `ToNPCArea`) para incluir mapas vecinos, y enviar al cliente los personajes de esa franja.
6. **Combate, hechizos y objetos en la frontera.** Decidir qué puede cruzar.

### Antes de empezar

- Terminar de estabilizar el paso a DX8: mezclarlo con esto haría difícil saber qué causa cada fallo.
- Las mazmorras, los interiores y los teletransportes siguen como ahora.

## Sin comprobar

- Las costuras se han dibujado solo en dos grupos de cuatro mapas: encajan bien, con pequeños cortes en costas.
- No he leído el PDF ni las imágenes del artículo.
- No he medido cuánto tarda el cliente en cargar 9 mapas (son unos 130 KB cada uno).
