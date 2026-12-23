# Misiones y panel en pantalla (partes 1 y 2)

## Qué se busca

Dar al jugador algo que hacer y a dónde ir: un NPC ofrece una misión, el
jugador la acepta, ve su avance en un panel y la entrega para cobrar.

Las flechas hasta el NPC (mismo mapa y entre mapas) y las marcas `!` / `?`
quedan para después, cada una con su diseño. La idea viene de Guildlands; los
textos, dibujos y misiones son propios.

## Alcance

Entra:
- Misiones de **matar criaturas** y **llevar objetos** (una o las dos).
- Cada misión se hace **una vez por personaje**.
- Premio: oro y experiencia.
- Máximo **5 misiones activas**.
- Panel movible y desplegable.

No entra: diarias, cadenas, elegir premio, repartir muertes en grupo,
premios de objetos, editor dentro del juego.

## Cómo se define una misión

Archivo `Servidor/Dat/Quests.dat`, editable a mano:

```ini
[INIT]
Total=1

[QUEST1]
Nombre=Plaga de serpientes
Texto=Las serpientes rondan el pueblo. Acaba con unas cuantas.
NpcDa=157
NpcEntrega=157
Nivel=1
Matar=504,10        ' numero de NPC, cantidad (opcional)
Llevar=0,0         ' numero de objeto, cantidad (opcional)
Oro=500
Exp=1000
```

Quien da las 3 misiones de prueba es el **Organizador Quest** (NPC 157), que ya
está en los mapas 34 (35,66) y 1 (61,46) y hoy no hace nada. Los números de NPC y
objeto se comprueban al arrancar; una misión mal definida se ignora y se anota
en el registro de errores, sin parar el servidor.

## En el juego

**Con el NPC.** Doble clic sobre él (a 3 casillas como mucho, y vivo). Si tiene
algo para ti se abre una ventana al estilo AOSpain con sus misiones: primero las
que puedes entregar, luego las nuevas y las que van en curso. Cada una muestra
texto, objetivo y premio, con Aceptar o Entregar. Si además es comerciante, la
ventana tiene un botón Comerciar. Si no tiene nada para ti, el doble clic hace
lo de siempre.

**Avance.**
- Matar: cuenta la criatura que mata el jugador o su mascota. No cuentan las que
  mata un guardia u otra criatura.
- Llevar: se cuenta lo que hay en el inventario; baja si lo sueltas o vendes.
  Los objetos se quitan al entregar.
- Al completar un objetivo sale un aviso en la consola.
- Al entregar se comprueba todo de nuevo en el servidor.

**Panel.**

```
┌ ✕ Misiones              ⌄ ┐
│▌Plaga de serpientes       │
│ Matar: Serpiente    4/10  │
│ ━━━━━━━━────────────────  │
│ Cuero para el herrero     │
│ Llevar: Piel de lobo 2/2  │
│ ━━━━━━━━━━━━━━━━━━━━━━━━  │
└───────────────────────────┘
```

- Aparece sobre el juego cuando hay alguna misión activa.
- La flecha de la cabecera lo despliega o lo pliega.
- Se arrastra por la cabecera y no se sale del área de juego.
- La ✕ lo cierra; **F3** lo vuelve a abrir.
- Clic en una misión: queda marcada como seguida (para las flechas futuras).
- Posición, plegado y cerrado se recuerdan al volver a entrar.
- Los clics sobre el panel no mueven al personaje ni atacan.
- **Abandonar:** clic derecho sobre una misión, con confirmación.

## Enfoques

| Enfoque | A favor | En contra |
|---|---|---|
| **Panel dibujado dentro del juego (elegido)** | Se mueve sin parpadeos, puede ser translúcido y va con el resto | Hay que programar los clics y el arrastre |
| Control de Visual Basic encima del juego | Clics gratis | El dibujo de DirectX lo tapa o parpadea |
| Ventana aparte | La más sencilla | No parece parte del juego y roba el teclado |

## Partes

| Parte | Responsabilidad |
|---|---|
| Servidor `modQuests` | Leer `Quests.dat`, aceptar, contar, entregar, abandonar |
| Ficha `.chr`, sección `[QUESTS]` | Activas, contadores y completadas |
| Protocolo | Lista del NPC, estado de las activas, avance |
| Cliente `modPanelMisiones` | Dibujar el panel y atender ratón |
| Cliente `frmMisiones` | Ventana del NPC |

Los personajes sin sección `[QUESTS]` empiezan sin misiones. Si se borra de
`Quests.dat` una misión que alguien tiene activa, se descarta al entrar.

## Pruebas

- Aparte, sin abrir el juego: cargar un `Quests.dat` bueno y uno con errores,
  aceptar la sexta misión, entregar sin cumplir, entregar dos veces, contar
  muertes y guardar y cargar la ficha.
- En el juego: el recorrido completo con las 3 misiones de prueba y mover,
  plegar y cerrar el panel.

## Flechas (añadido después de la primera prueba)

Se adelantan las flechas al mismo mapa y entre mapas. Las marcas `!`/`?` se añaden a continuación: `!` amarilla si el NPC tiene una misión nueva, `?` verde si se le puede entregar una; el cliente las pide cada 2 segundos (`ZQM`) y el servidor contesta `MISM char^marca^…` con los NPC a la vista.

- El cliente pregunta cada segundo por la misión seguida (`ZQG<id>`); el servidor contesta `MISF x^y` (casilla del mapa actual) o `MISF0^0`.
- Destino: la criatura viva más cercana; si está en otro mapa, la salida más cercana del camino más corto; con la misión cumplida, quien la recibe.
- Los objetos que hay que llevar no tienen flecha: no hay un sitio fijo donde conseguirlos.
- Con el panel cerrado no hay flechas. `ZQG` no cuenta como actividad del jugador.

## Flechas por el camino

Solo apuntan al NPC que recibe la mision (cumplida o de ir a hablar), nunca a las criaturas.

Las flechas no van en recto al destino: el servidor busca el camino a pie en el mapa actual y apunta al punto mas lejano al que se puede ir en linea recta. Si no se llega (mostrador, puerta cerrada), va a la casilla mas cercana.
