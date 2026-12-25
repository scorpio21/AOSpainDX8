# Mercado (ventas y pujas) — plan de implementación

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Un mercado común donde vender y pujar aunque el otro jugador no esté conectado.

**Architecture:** Toda la lógica en un módulo nuevo del servidor (`modMercado.bas`), con sus datos en memoria y en `Servidor/Mercado/mercado.dat`. El cliente solo pinta y envía peticiones desde `frmMercado`. Primero las ventas (tareas 1-4), después las pujas (5-6).

**Tech Stack:** VB6 (servidor y cliente), Python + Pillow para el fondo de la ventana.

**Spec:** `docs/superpowers/specs/2026-12-25-mercado-subastas-design.md` (maqueta: `2026-12-25-mercado-maqueta.png`)

## Global Constraints

- Tasa de publicación 1 % del precio mayor puesto (mínimo 1), del oro encima; comisión de venta 5 %.
- 10 anuncios por personaje, 1.000 en total, 8 por página; precios 1..90.000.000 (`MAXORO`); duración 24 o 48 h.
- Puja mínima siguiente: actual + 5 % (y al menos +1); prórroga a 5 min si quedan menos.
- Subastador: `NPCTYPE_SUBASTADOR = 30`, vivo y a distancia <= 3.
- Nunca escribir el `.chr` de un desconectado. Ningún mensaje pasa de 2.048 bytes.
- Los `.bas/.frm/.dat` usan CRLF y Windows-1252: no usar `sed -i` ni las herramientas Edit/Write sobre ellos si tienen acentos; editar con Python leyendo y escribiendo en `cp1252`.
- No hacer commit ni subir nada hasta que el usuario lo diga. Al subir: un issue por fase.
- El usuario ejecuta desde el IDE: avisarle de cerrar VB6 **sin guardar** tras cambiar código.

**Cómo se prueba:** como las pruebas de encargos: un `Sub Main` en `D:\AospainArte\pruebas\PruebaMercado.bas` compilado con VB6 `/make` sobre la copia de `pruebas\srvvales` (ver `compila.py`), que escribe `r.txt`. Cada comprobación escribe `OK nombre` o `FALLO nombre: obtenido/esperado`. Pasa si no hay ningún `FALLO` y la última línea es `FIN`.

## Review Focus

- Dos compradores (o un doble clic) sobre el mismo anuncio: el segundo recibe «ya no está» y no paga.
- Cantidades y precios `0`, negativos, `99999999999` o texto: se rechazan sin error de desbordamiento (validar como `Double` antes de convertir).
- Texto de búsqueda con `~` o `,`: se limpia y no rompe el mensaje.
- `mercado.dat` ausente o con una línea rota: arranca, salta la línea y la anota en el log.
- Oro del banco que superaría `MAXORO` al cobrar: lo que no cabe sigue pendiente.

---

### Task 1: Datos del mercado y publicar

**Files:**
- Create: `Servidor/Codigo/Modulos/modMercado.bas`; `D:\AospainArte\pruebas\PruebaMercado.bas`
- Modify: `Servidor/SERVER.VBP` (añadir el módulo), `Servidor/Codigo/Modulos/Declares.bas`, `General.bas` (cargar al arrancar), `.git/info/exclude` (`Servidor/Mercado/`)

**Interfaces — Produces:**
- `Type tAnuncio`: `Id As Long, Vendedor As String, Obj As Integer, Cant As Integer, Precio As Long, PujaIni As Long, Puja As Long, Pujador As String, Caduca As Double` (segundos sobre `Now`; `Id = 0` es hueco libre). `Anuncios(1 To 1000)`.
- `Type tVenta`: `Obj As Integer, Cant As Integer, Precio As Long, Cuando As Double`; `Ventas(1 To 20)`, la más reciente primero (línea `V|...`).
- `Type tPendiente`: `Nombre As String, Obj As Integer, Cant As Long` (`Obj = 0` es oro). `Pendientes()`.
- `Sub MercadoCargar(ByVal Archivo As String)`, `Sub MercadoGrabar()` (temporal + renombrar)
- `Function Publicar(ByVal UserIndex As Integer, ByVal Slot As Double, ByVal Cant As Double, ByVal Precio As Double, ByVal PujaIni As Double, ByVal Horas As Double) As String` — `""` si va bien; si no, el aviso para el jugador.

- [ ] **Step 1: Pruebas.** `publica_ok`: 5 de 20 pociones a 1.000, 24 h → quedan 15, oro −10, un anuncio. `rechaza_novato`, `rechaza_equipado`, `rechaza_sin_oro_tasa`, `rechaza_11o_anuncio`, `rechaza_horas_12`, `rechaza_sin_precio`, `numeros_absurdos` (Review Focus): devuelven texto y no cambian inventario ni oro. `recarga`: grabar, vaciar, cargar → mismo anuncio. `archivo_roto`: línea basura → carga el resto.
- [ ] **Step 2: Compilar y ver que falla** (no existe `Publicar`).
- [ ] **Step 3: Implementar.** Archivo de texto, una línea por registro (`A|...` anuncio, `P|...` pendiente). Orden al publicar: quitar objeto y tasa (`QuitarUserInvItem`), `SaveUser`, `MercadoGrabar`.
- [ ] **Step 4: Pruebas sin `FALLO`.**

### Task 2: Comprar, retirar, caducar y entregar

**Files:** Modify: `modMercado.bas`, `PruebaMercado.bas`, `formularios/frmMain.frm` (`Auditoria_Timer`: `Call MercadoPasar`), `TCP.bas` (`ConnectUser`: `MercadoEntregar`; borrado y renombrado a copia de personajes, hacia las líneas 824 y 2022-2081: `MercadoBorrarPersonaje`)

**Interfaces — Produces:**
- `Function Comprar(ByVal UserIndex As Integer, ByVal Id As Double, ByVal PrecioVisto As Double) As String`
- `Function Retirar(ByVal UserIndex As Integer, ByVal Id As Double) As String`
- `Sub MercadoPasar()`, `Sub MercadoEntregar(ByVal UserIndex As Integer)`, `Sub MercadoBorrarPersonaje(ByVal Nombre As String)`

- [ ] **Step 1: Pruebas.** `compra_conectado`: a 1.000, vendedor dentro → comprador −1.000 y objeto en banco; vendedor +950 en banco. `compra_desconectado`: queda pendiente 950 y llega con `MercadoEntregar`. `compra_dos_veces`: la segunda no cobra. `precio_cambiado`, `compra_propia`, `sin_oro`: rechazan. `retirar`: objeto al banco, tasa no vuelve. `caduca`: `Caduca` en el pasado + `MercadoPasar` → objeto al vendedor. `banco_lleno` y `banco_tope_oro`: sigue pendiente, sin perder nada. `borrar_vendedor`: sus anuncios y pendientes desaparecen. `ultimas_ventas`: tras 21 compras quedan 20, la nueva primero.
- [ ] **Step 2: Ver que fallan.**
- [ ] **Step 3: Implementar.** `MercadoEntregar`: quitar el pendiente, `MercadoGrabar`, dar, `SaveUser`; lo que no quepa se vuelve a apuntar.
- [ ] **Step 4: Pruebas sin `FALLO`.**

### Task 3: Subastador y protocolo

**Files:** Modify: `modMercado.bas`, `Declares.bas`, `Acciones.bas` (`AccionConSubastador`, como `AccionConBanquero`), `TCP.bas` (órdenes), `Servidor/Dat/NPCs.dat` (NPC nuevo, número siguiente libre, `NpcType=30`, `Name=Subastador`), `.inf` del mapa 34 (colocarlo junto al banquero; con copia previa del mapa)

**Interfaces — Produces** (antes, el prefijo previsto, `MK`, chocaba con la orden de moverse (`M`): se usa `ZM`):
- Cliente → servidor: `ZMO pagina,categoria,texto` (fichas por objeto) · `ZMV` (últimas ventas) · `ZMB pagina,categoria,texto,obj` (anuncios recientes; `obj` 0 = todos) · `ZMP hueco,cant,precio,pujaIni,horas,obj` · `ZMC id,precioVisto` · `ZMR id` · `ZMY` (lo mío)
- Servidor → cliente: `ZMI oro` (abrir) · `ZMO pagina,total` + `~obj,grh,desde,anuncios,nombre` (12 por página) · `ZMV` + `~grh,cant,precio,nombre` (6) · `ZML pagina,total` seguido de `~id,obj,grh,cant,precio,puja,segundosQueQuedan,mio,vendedor,nombre` por anuncio · `ZMY` con el mismo formato · `ZME texto` (pendientes)
- Categorías: 0 todo, 1 armas (tipos 2 y 32), 2 ropa (tipo 3), 3 pociones (11), 4 materiales (14, 23, 29 y los objetos de hierba, flores y lana), 5 otros.

- [ ] **Step 1: Pruebas.** `pagina_de_8`: 20 anuncios → 8, total 3, el publicado último primero, mensaje < 2.048. `fichas`: 3 anuncios de un objeto → una ficha, `desde` = el menor, anuncios 3.  `categoria_pociones`, `buscar_sin_mayusculas`, `buscar_separadores` (Review Focus). `sin_subastador`: cualquier orden `ZM*` lejos o sin NPC no hace nada.
- [ ] **Step 2: Ver que fallan.**
- [ ] **Step 3: Implementar.** Todas las órdenes validan NPC, distancia y vivo antes de llamar a `modMercado`.
- [ ] **Step 4: Pruebas sin `FALLO`; arrancar el servidor y ver que carga sin errores.**

### Task 4: Ventana del mercado (fin de la fase 1)

**Files:** Create: `cli/codigo/formularios/frmMercado.frm`, `Herramientas/generar_mercado.py` (como `generar_herreria.py`), `cli/Graficos/Ventanas/frmMercado.jpg`. Modify: `cli/Client.vbp`, `cli/codigo/Modulos/TCP.bas`, `frmMain.frm` (bloquear teclas como con `frmHerrero`)

**Interfaces — Consumes:** los mensajes de la tarea 3. **Produces:** `frmMercado.Cargar(Datos As String)`.

- [ ] **Step 1: Fondo** de 780x560 con el reparto de la maqueta (pestañas Recientes, Objetos, Vender, Lo mío y columna derecha); generar y mirar la imagen.
- [ ] **Step 2: Formulario.** Toda la ventana dibujada, como `frmHerrero`; confirmación antes de comprar y de publicar, mostrando la tasa.
- [ ] **Step 3: Prueba de foto** (como `carp_cli.py` / `carp_foto.py`): con datos fijos, capturar las cuatro pestañas y revisarlas.
- [ ] **Step 4: Compilar cliente y servidor.** Pedir al usuario que pruebe con dos personajes: publicar, salir, comprar con el otro, volver a entrar y ver el oro en el banco.

### Task 5: Pujas en el servidor

**Files:** Modify: `modMercado.bas`, `TCP.bas`, `PruebaMercado.bas`

**Interfaces — Produces:** `Function Pujar(ByVal UserIndex As Integer, ByVal Id As Double, ByVal Oferta As Double) As String`; `Function PujaMinima(ByRef A As tAnuncio) As Long`; orden `ZMU id,oferta`.

- [ ] **Step 1: Pruebas.** `primera_puja` (>= inicial, oro descontado), `corta` (menos de +5 % se rechaza), `superado` (se le devuelve al banco, conectado o no), `prorroga` (quedan 60 s → 300 s), `gana_al_caducar` (objeto al pujador, 95 % al vendedor), `retirar_con_puja` (rechaza), `comprar_ya_con_puja` (devuelve al pujador), `comprar_ya_menor_que_puja` (no disponible), `borrar_pujador` y `borrar_vendedor_con_puja` (oro devuelto, sin herencias), `solo_puja` (sin comprar ya, no se puede `Comprar`).
- [ ] **Step 2: Ver que fallan.**
- [ ] **Step 3: Implementar.** Pujar de nuevo sobre la propia puja solo cobra la diferencia.
- [ ] **Step 4: Todas las pruebas sin `FALLO`.**

### Task 6: Pujas en la ventana (fin de la fase 2)

**Files:** Modify: `frmMercado.frm`, `generar_mercado.py`, `cli/codigo/Modulos/TCP.bas`, `Readme.md`

- [ ] **Step 1:** columna «Puja actual», botón «Pujar» con la mínima ya escrita, campo de puja inicial en Vender, «Mis pujas» en Lo mío.
- [ ] **Step 2:** foto de las cuatro pestañas y revisión.
- [ ] **Step 3:** compilar, añadir el mercado al `Readme.md` y pedir prueba al usuario con dos personajes.
