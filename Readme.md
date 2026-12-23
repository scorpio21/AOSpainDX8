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

**Partículas**
- Al meditar salen partículas según el nivel. Los efectos se definen en `cli/Init/particulas.ini`.
- Los hechizos viajan hasta el objetivo dejando una estela de color según su tipo.
- Cuando llueve se ve caer la lluvia, salvo bajo techo.
- La luz cambia poco a poco según la hora del equipo (`/LUZ 22` para probar). En las mazmorras no cambia; su lista se genera con `Herramientas/generar_mazmorras.py`.

**Inventario**
- Arrastra un objeto a otra casilla para moverlo, o a la pantalla del juego para tirarlo.
- Al pasar el ratón por un objeto se ven su cantidad, valor de venta, daño o defensa y las clases que pueden usarlo.

**Mapa del mundo** (tecla **F2**)
- Muestra dónde estás y, al hacer clic en un mapa, sus criaturas, sus datos y lo que sueltan.
- Casillas **Dungeons** (mazmorras) y **Referencias** (nombres), y buscador por número de mapa, nombre o criatura.

**Comportamiento de las criaturas**
- Una criatura persigue como máximo 15 casillas, incluso al mapa vecino y, tras 10 segundos sin avanzar, regresa a su sitio.
- En zona segura, los guardias eliminan a las criaturas hostiles que ven. No sueltan objetos ni oro y no dan experiencia.

## Estructura

```
├── cli/                 Cliente
│   ├── Client.vbp       Proyecto VB6
│   ├── codigo/          Código fuente
│   ├── Init/            Configuración e índices gráficos
│   ├── Graficos/        Imágenes
│   └── Mapas/           Mapas del cliente
├── Servidor/            Servidor
│   ├── SERVER.VBP       Proyecto VB6
│   ├── Codigo/          Código fuente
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
- Python 3, solo para regenerar la tabla de mapas vecinos.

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
| Ciudades de inicio | `Servidor/Dat/Ciudades.Dat` |
| Distancia y espera de la persecución | `Servidor/Codigo/Modulos/modCorrea.bas` |

### Mapas vecinos

La tabla que une los mapas se genera a partir de sus salidas. Ejecútalo después de modificar mapas:

```powershell
python Herramientas/generar_vecinos.py
```

Actualiza `cli/Init/vecinos.ini` y `Servidor/Dat/vecinos.ini`. Las uniones que no encajan en la rejilla se listan al terminar y conservan el cambio de mapa tradicional.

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

## Limitaciones conocidas

- Al cruzar de mapa puede notarse una pausa muy breve.
- Una criatura pegada a la frontera no puede atacar al otro lado.

## Documentación

- [Wiki de misiones](docs/wiki/Misiones.md) (se regenera con `python Herramientas/generar_wiki.py`)
- [Diseño: misiones y panel](docs/superpowers/specs/2026-12-23-misiones-panel-design.md)
- [Estudio del mundo continuo](docs/estudio-mundo-continuo.md)
- [Diseño: terreno de los mapas vecinos](docs/superpowers/specs/2026-12-23-mundo-continuo-fase-a-design.md)
- [Diseño: visibilidad entre mapas](docs/superpowers/specs/2026-12-23-mundo-continuo-fase-b-design.md)

## Licencia

Basado en Argentum Online, de Pablo Márquez (2003). Se permite usar, estudiar y modificar el código. **No se permite venderlo** ni cobrar por el acceso al cliente o al servidor, y las modificaciones sustanciales deben indicar qué se cambió y quién lo hizo. El texto completo está en [License.txt](License.txt).
