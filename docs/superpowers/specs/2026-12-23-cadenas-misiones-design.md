# Cadenas de misiones con candado

## Qué y para qué

Convertir las misiones sueltas en una historia en orden que haga recorrer el mundo: cada misión abre la siguiente y se entrega a quien da la próxima.

## Formas de hacerlo

- **A (elegida por recomendación): un requisito por misión.** `Requiere=<número>` en `Quests.dat`, además del `Nivel` que ya existe. Basta para una historia en línea y para cadenas cortas aparte.
- **B: varios requisitos y elegir rama.** Permite árboles como los de Guildlands, pero pide más código, más pantalla y mucho más contenido. Se puede añadir después sobre A.

## Cambios

- `Quests.dat`: campo `Requiere`. Si apunta a una misión que no existe o a sí misma, la misión se ignora y se anota en el registro.
- Objetivo **hablar**: una misión sin `Matar` ni `Llevar` es válida si `NpcEntrega` es otro NPC. Se cumple al ir a verlo.
- Ventana del NPC: las que aún no puedes coger salen al final, apagadas, con **Bloqueada** y lo que falta («termina Bienvenida», «llega a nivel 5»). Sin botón Aceptar. Un comerciante que solo tenga bloqueadas abre su tienda como siempre.
- Marcas: una misión bloqueada no pone `!`.
- Al entregar, las marcas se actualizan al momento y aparece la `!` de la siguiente.
- La wiki muestra qué pide cada misión para abrirse.
- Las tres misiones actuales conservan su número, así que lo ya hecho por un personaje no cambia.

## Historia de prueba

Todas a nivel 1 para poder probarla seguida.

| Nº | Misión | La da | Se entrega a | Objetivo |
|---|---|---|---|---|
| 4 | Bienvenida | Organizador Quest | Gobernador (Ullathorpe) | Hablar |
| 5 | El pueblo en peligro | Gobernador | Gobernador | Matar criaturas cerca de Ullathorpe |
| 6 | Noticias para Nix | Gobernador | Herrero de Nix | Hablar |
| 7 | El encargo del herrero | Herrero de Nix | Herrero de Nix | Llevar material |
| 8 | Camino a Banderbill | Herrero de Nix | Herrero de Banderbill | Hablar |

Cada una requiere la anterior. Las misiones 1, 2 y 3 quedan como secundarias.

## Fuera de alcance

Diarias, elegir premio, ramas y misiones en el mapa F2.

## Pruebas

Aparte: requisito sin cumplir y cumplido, nivel insuficiente, `Requiere` erróneo, hablar con el NPC correcto y con otro, y la cadena entera. En el juego: recorrer la historia.
