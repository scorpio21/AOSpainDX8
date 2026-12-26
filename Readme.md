# AOSpain DX8

Cliente y servidor de **AOSpain**, un MMORPG 2D basado en Argentum Online, escrito en Visual Basic 6.

Este proyecto continúa el AOSpain original (2003–2014), lleva su motor gráfico y de audio de DirectX 7 a **DirectX 8** y añade un mundo continuo entre mapas.

## Características

**Motor DirectX 8**
- Renderizado del mapa, los personajes, el inventario y los textos.
- Sonido y música con DirectSound8 y DirectMusic8.

**Mundo continuo**
- El terreno de los mapas vecinos se ve antes de llegar al borde.
- Los jugadores, las criaturas y los objetos del otro lado son visibles. No se puede atacar ni interactuar a través de la frontera.

**Hechizos**
- La ventana de hechizos muestra un icono por hechizo, con el nombre al pasar el ratón.
- Se ordenan arrastrándolos y el servidor guarda el orden.
- La última casilla es un candado: cerrado, no se pueden mover.

**Partículas**
- Al meditar salen partículas según el nivel. Los efectos se definen en `cli/Init/particulas.ini`.
- Los hechizos viajan hasta el objetivo con un rastro propio: fuego, hielo, rayo, veneno, luz, oscuridad y otros. Se elige con `Estela=` en `Servidor/Dat/Hechizos.dat`.
- En el panel de la cuenta, el personaje elegido lleva un aura según su clase.

**Clima, día y noche**
- El servidor lleva la hora del mundo, igual para todos. Un día dura 2 horas reales y se puede cambiar.
- La luz cambia poco a poco con la hora, salvo en las mazmorras. `/LUZ 22` prueba una hora y `/LUZ` vuelve a la del mundo.
- La lluvia empieza y termina poco a poco, con el cielo más oscuro, relámpagos y truenos.
- Debajo de CLANES, una tira del cielo muestra la hora del mundo y el tiempo: el sol o la luna sobre las montañas, estrellas, y lluvia con rayos, nieve o arena animadas. Al pasar el ratón sale la hora; en las mazmorras se oculta.
- Las gotas de lluvia dejan marcas al dar en el suelo.
- Cuando llueve caen rayos solos sobre quien esté a la intemperie, fuera de zonas seguras (ni novatos ni GM). Avisan 1,5 s antes en el suelo: el normal quita el 30 % de la vida y el gordo mata. Dejan el suelo quemado y algunos prenden árboles. Se ajusta en `Servidor/Server.ini`, sección `[RAYOS]`; los GM prueban con `/RAYO`, `/RAYOGORDO` y `/RAYOARBOL`.
- En IceBill y sus bosques nieva, y en el desierto hay tormentas de arena.
- De día se oyen pájaros y de noche, grillos. Callan bajo techo y cuando llueve.

**Sonido**
- Los efectos se mezclan sin cortarse, y se oyen más flojos y hacia un lado según dónde ocurren.
- Al arrancar suena la música de introducción y al entrar, la de cada mapa.
- Cada tipo de magia tiene su sonido.
- Las criaturas suenan según su familia al atacar, al recibir daño y al morir, y los golpes alternan varias versiones.
- Los pasos cambian con el suelo: hierba, arena, nieve, piedra, madera y tierra. Si existen sonidos propios en `cli/Wav/PasosLocal/`, el cliente usa esos.
- Comerciantes y banqueros hablan en español de España.
- La ventana de opciones tiene un volumen para la música, los efectos, el ambiente, las voces y los pájaros.

**Misiones** (tecla **F3**)
- Panel movible, flechas que guían hasta el NPC y marcas **!** y **?** sobre los que tienen misiones.
- Algunas forman cadenas y piden terminar otra antes. Están todas en la [wiki de misiones](docs/wiki/Misiones.md).

**Oficios**
- Ventanas propias para el yunque, la fragua, la carpintería, la sastrería y la alquimia, con lo que se puede fabricar y lo que pide cada pieza.
- Los materiales salen de la mochila y de la bóveda del banco. Si lo fabricado no cabe en la mochila, va a la bóveda.
- Fabricar lleva tiempo, de unos segundos a varios minutos por pieza, con hasta 100 por encargo. El personaje no se mueve mientras trabaja, el encargo sigue aunque se desconecte y, al cancelarlo, se devuelven los materiales sin usar.
- **Sastrería**, habilidad nueva: las ovejas del corral de Nix se esquilan con tijeras, un tijeretazo por clic y 10 para dejarlas peladas. La lana vuelve a crecer. Con las agujas se cose.
- **Alquimia**, habilidad nueva: las hierbas y las flores del huerto de Nix se cortan con la hoz de mano y vuelven a crecer. Con el mortero y botellas vacías se preparan 10 pociones.
- El Sastre de Ullathorpe vende las agujas y las tijeras; la Hechicera, el mortero, la hoz y las botellas.

**Mercado**
- En Nix, el **Subastador** está entre los dos banqueros. Con doble clic se abre el mercado, con últimas publicaciones, objetos, venta y «Lo mío».
- Se vende a un precio fijo durante 24 o 48 horas, y el comprador no necesita que el vendedor esté conectado. El dinero y los objetos llegan al banco, al momento o al volver a entrar.
- Publicar cuesta un 1 % del precio, que no se devuelve, y al vender se descuenta un 5 %. Máximo 10 anuncios por personaje.
- Las pujas todavía no están.

**Puertas**
- Un clic las abre o las cierra. Se abren solas al acercarse y se cierran cuando no queda nadie al lado. Las que tienen llave siguen necesitándola.

**Vales de viaje**
- El Mercader vende un vale de un solo uso para cada mazmorra.
- Al usarlo, una flecha sigue los caminos hasta la entrada y avisa si hace falta navegar. El vale se gasta al llegar.

**Cuentas y ventanas**
- Panel de cuenta con sus personajes; `/salir` devuelve a él tras una cuenta atrás de 10 segundos, que se cancela al moverse.
- Ventanas ilustradas para la cuenta, el personaje, el comercio, la bóveda, los oficios, los clanes, el foro, las estadísticas y la ayuda, entre otras.

**Nombres y muerte**
- El nombre y las palabras mágicas indican quién es cada uno: azul el ciudadano, rojo el criminal, blanco el newbie y amarillo el GM.
- El sacerdote resucita y cura al muerto que se le acerca, sin tener que hacer clic.

**Inventario**
- Arrastra un objeto a otra casilla para moverlo, o a la pantalla del juego para tirarlo.
- Al pasar el ratón por un objeto se ven su cantidad, valor de venta, daño o defensa y las clases que pueden usarlo.

**Mapa del mundo** (tecla **F2**)
- Muestra dónde estás y, al hacer clic en un mapa, sus criaturas, sus datos y lo que sueltan.
- Casillas **Dungeons** (mazmorras) y **Referencias** (nombres), y buscador por número de mapa, nombre o criatura.

**Invocaciones**
- Los elementales atacan cuando atacas o te atacan, rodean los obstáculos y también pueden morir.

**Comportamiento de las criaturas**
- Las hostiles llevan una barra de vida.
- Una criatura persigue como máximo 15 casillas, incluso al mapa vecino y, tras 10 segundos sin avanzar, regresa a su sitio.
- En zona segura, los guardias eliminan a las criaturas hostiles que ven. No sueltan objetos ni oro y no dan experiencia.

## Estructura

```
├── cli/                 Cliente
│   ├── Client.vbp       Proyecto VB6
│   ├── codigo/          Código fuente
│   │   ├── formularios/
│   │   ├── Modulos/
│   │   └── modulos_de_clases/
│   ├── Init/            Configuración e índices gráficos
│   ├── Graficos/        Imágenes
│   ├── Wav/             Sonidos, voces y pasos
│   └── Mapas/           Mapas del cliente
├── Servidor/            Servidor
│   ├── SERVER.VBP       Proyecto VB6
│   ├── Codigo/          Código fuente, con las mismas tres carpetas
│   ├── Dat/             Datos del juego (objetos, criaturas, ciudades)
│   ├── Maps/            Mapas del servidor
│   └── Server.ini       Configuración
├── Herramientas/        Utilidades de desarrollo
└── docs/                Estudios y diseños técnicos
```

## Requisitos

- Windows con Visual Basic 6 (SP6).
- DirectX 8 para VB (`cli/DX8VB.DLL`), registrado en el sistema.
- Controles registrados: `CSWSK32.OCX`, `RICHTX32.OCX` y `MSINET.OCX` para el cliente; `CSWSK32.OCX` y `COMCTL32.OCX` para el servidor.
- Python 3, solo para las utilidades de `Herramientas/`. Algunas necesitan Pillow o NumPy.

Para registrar la librería de DirectX, desde una consola de administrador en la raíz del proyecto:

```powershell
C:\Windows\SysWOW64\regsvr32.exe "$PWD\cli\DX8VB.DLL"
```

Los controles `.OCX` se registran del mismo modo.

## Puesta en marcha

1. **Servidor.** Abre `Servidor/SERVER.VBP` y ejecútalo con **Ctrl+F5**.
2. **Cliente.** Abre `cli/Client.vbp` y ejecútalo, o genera `aoscorpio2.exe` desde *Archivo → Generar*.
3. Selecciona **Servidor local** (`127.0.0.1:7666`), crea una cuenta y un personaje.

## Configuración

| Qué | Dónde |
|---|---|
| Puerto del servidor | `Servidor/Server.ini`, `StartPort` |
| Lista de servidores del cliente | `cli/Init/servers.txt` |
| Registros de depuración del cliente | `cli/Init/config.ini`, sección `[LOGS]` |
| Duración del día, en horas reales | `Servidor/Server.ini`, `HorasPorDia` (24 es la hora real) |
| Mapas con nieve y con desierto | `cli/Init/climas.ini` y `Servidor/Dat/climas.ini`, siempre iguales |
| Ciudades de inicio | `Servidor/Dat/Ciudades.Dat` |
| Distancia y espera de la persecución | `Servidor/Codigo/Modulos/modCorrea.bas` |

### Mapas vecinos

La tabla que une los mapas se genera a partir de sus salidas. Ejecútalo después de modificar mapas:

```powershell
python Herramientas/generar_vecinos.py
```

Actualiza `cli/Init/vecinos.ini` y `Servidor/Dat/vecinos.ini`. Las uniones que no encajan en la rejilla se listan al terminar y conservan el cambio de mapa tradicional.

### Recetas de alquimia y animales del campo

Se cambian sin recompilar y se aplican al reiniciar el servidor:

- `Servidor/Dat/Alquimia.dat`: ingredientes, habilidad y tiempo de cada poción.
- `Servidor/Dat/Campo.dat`: dónde salen las ovejas, las matas de hierba y las flores.

### Vales de viaje

Las rutas de las flechas se calculan de antemano. Ejecútalo después de cambiar salidas, bloqueos o agua de algún mapa, y reinicia el servidor:

```powershell
python Herramientas/generar_vales.py
```

Actualiza `Servidor/Dat/Vales.dat`. Si el mapa tiene copia en `Servidor/WorldBackUp/`, el servidor carga esa y hay que cambiarla también.

### Panel de herramientas

Una ventana para ejecutar los generadores sin escribir órdenes:

```powershell
pythonw Herramientas/panel.pyw
```

### Mapa del mundo del juego

Los datos de la tecla F2 se generan a partir de los mapas y las criaturas. Requiere Python con Pillow:

```powershell
python Herramientas/generar_mapa_juego.py
```

### Pantalla principal

El fondo y el panel derecho se generan a partir del arte de la pantalla de cuentas. Requiere Python con Pillow:

```powershell
python Herramientas/generar_interfaz.py
```

### Otros datos, imágenes y sonidos

Cada script explica su uso en las primeras líneas.

| Script de `Herramientas/` | Qué genera |
|---|---|
| `generar_ventanas_juego.py` | Ventanas ilustradas del juego y posición de sus controles |
| `generar_herreria.py` | Fondos de las ventanas de los oficios |
| `generar_mercado.py` | Fondo de la ventana del mercado |
| `generar_iconos_res.py` | `cli/hechizos.res`, con los iconos de `cli/Recursos/Hechizos/` y las imágenes de la tira del tiempo de `cli/Recursos/Clima/`; después hay que recompilar el cliente |
| `generar_presentacion.py` | Pantallas de presentación |
| `generar_mapa_mundo.py` | Imagen de todos los mapas unidos (`docs/mapa-mundo.png`) |
| `generar_mazmorras.py` | Lista de mapas sin día ni noche |
| `generar_wiki.py` | Wiki de misiones |
| `generar_crear_personaje.py`, `generar_ventanas_cuenta.py`, `generar_opciones.py` | Imágenes de las ventanas |
| `generar_clima.py`, `generar_truenos.py`, `generar_ambiente.py` | Nieve, arena, viento, truenos, pájaros, salpicaduras y dibujos de los rayos |
| `generar_pasos.py` | Terreno de cada suelo y los pasos creados por programa |
| `adaptar_pasos_fantozzi.py` | Pasos de hierba, arena y piedra, a partir de las grabaciones originales |
| `adaptar_hechizos.py` | Sonidos de los hechizos, a partir de las grabaciones originales |
| `adaptar_grillos.py` | Grillos de noche, a partir de la grabación original |
| `adaptar_combate.py` | Sonidos de los golpes y de las criaturas, a partir de las grabaciones originales |
| `generar_voces.py` | Voces de `voces.txt`, con [Chatterbox](https://huggingface.co/ResembleAI/Chatterbox-Multilingual-es-es) |

## Limitaciones conocidas

- El cliente y el servidor deben ser de la misma versión: mezclar uno antiguo con uno nuevo hace fallar el sonido y el clima.

- Al cruzar de mapa puede notarse una pausa muy breve.
- Una criatura pegada a la frontera no puede atacar al otro lado.

## Documentación

- [Wiki de misiones](docs/wiki/Misiones.md) (se regenera con `python Herramientas/generar_wiki.py`)
- [Diseño: misiones y panel](docs/superpowers/specs/2026-12-23-misiones-panel-design.md)
- [Diseño: mercado y pujas](docs/superpowers/specs/2026-12-25-mercado-subastas-design.md) y su [plan](docs/superpowers/plans/2026-12-25-mercado-subastas.md)
- [Estudio del mundo continuo](docs/estudio-mundo-continuo.md)
- [Diseño: terreno de los mapas vecinos](docs/superpowers/specs/2026-12-23-mundo-continuo-fase-a-design.md)
- [Diseño: visibilidad entre mapas](docs/superpowers/specs/2026-12-23-mundo-continuo-fase-b-design.md)

## Créditos de sonido

- **Pasos de hierba, arena y piedra:** grabaciones de [Fantozzi](https://opengameart.org/content/fantozzis-footsteps-grasssand-stone), con licencia CC0.
- **Hechizos:** grabaciones CC0 de varios autores de OpenGameArt, con la lista en [LEEME-hechizos.txt](cli/Wav/LEEME-hechizos.txt).
- **Golpes y criaturas:** grabaciones CC0 de varios autores de OpenGameArt, con la lista en [LEEME-combate.txt](cli/Wav/LEEME-combate.txt).
- **Grillos:** [Crickets ambient noise](https://opengameart.org/content/crickets-ambient-noise-loopable), de Wolfgang_, con licencia CC0.
- **Truenos, viento, pájaros y los demás pasos:** creados por programa para este proyecto.

## Créditos de imágenes

- **Iconos de los hechizos, tira del tiempo y rayos:** creados para este proyecto con [Z-Image Turbo](https://huggingface.co/Tongyi-MAI/Z-Image-Turbo) (licencia Apache 2.0).

## Licencia

Basado en Argentum Online, de Pablo Márquez (2003). Se permite usar, estudiar y modificar el código. **No se permite venderlo** ni cobrar por el acceso al cliente o al servidor, y las modificaciones sustanciales deben indicar qué se cambió y quién lo hizo. El texto completo está en [License.txt](License.txt).
