# Memoria de continuidad — AOspain / cliente gráfico

## Objetivo

Continuar el proyecto partiendo del cliente original DX7 y migrar el motor gráfico a DX8 de forma incremental. El cliente usa mapas `.map` y gráficos `.bmp`/`.jpg`; ya no se usa `.csv`.

La base original de trabajo es:

`K:\Proyectos\Aospain\`

El cliente original está en:

`K:\Proyectos\Aospain\cli\`

La referencia de otro cliente DX8 es:

`I:\civilization11.5dx8\Cliente Argentum Online 11.5 Dx8\`

El puerto DX8 que se estaba depurando está en:

`I:\AospainOri\cli\`

## Estado actual

- El cliente DX7 original de `K:\Proyectos\Aospain\` funciona visualmente y en movimiento; debe conservarse como base y respaldarse antes de modificarlo.
- El puerto DX8 actual no debe usarse como base: presenta terreno dibujado incorrectamente, hueco negro inferior, velocidad excesiva, duplicación de personajes, personajes desproporcionados y texto/gráficos demasiado grandes.
- En el puerto actual se hicieron ajustes experimentales, pero no hay una verificación final fiable.
- No se creó ningún commit durante esta sesión. El repositorio ya estaba modificado antes de continuar.
- `HEAD` de referencia: `51131df`.
- Commit histórico relacionado: `ca18dc7 Add logging system for inventory texture debugging`.
- Hay cambios y archivos generados en el árbol de trabajo. No hacer `reset --hard` ni borrar archivos sin revisar.

## Diagnóstico técnico confirmado

1. El DX7 original dibuja el mapa con `BltFast`, usando rectángulos de origen exactos de cada gráfico y límites de cámara fijos.
2. El puerto DX8 cambió simultáneamente el render del mapa, la cámara, la temporización, las fuentes y los personajes.
3. Los mapas regulares son de 100x100 celdas. Cliente y servidor deben mantener esa dimensión.
4. En VB6, `.Width` y `.Height` están en twips; `ScaleWidth` y `ScaleHeight` están en píxeles.
5. La velocidad debe depender de un único reloj y una única constante de desplazamiento.
6. La composición del personaje debe conservar el tamaño, frame, rectángulo de origen y punto de anclaje del DX7.

## Referencias de código

- DX7 original: `K:\Proyectos\Aospain\cli\Client.vbp:2` usa las referencias DX7.
- Render DX7: `K:\Proyectos\Aospain\cli\codigo\TileEngine.bas:1394` aproximadamente, `RenderScreen` con `BltFast`.
- Creación de personajes DX7: `K:\Proyectos\Aospain\cli\codigo\TileEngine.bas:573` aproximadamente, `MakeChar`.
- Movimiento DX7: `K:\Proyectos\Aospain\cli\codigo\TileEngine.bas:791` aproximadamente, `MoveCharbyPos`.
- Temporizador de frames DX7: `K:\Proyectos\Aospain\cli\codigo\General.bas:1218` aproximadamente.
- Puerto DX8 actual: `I:\AospainOri\cli\codigo\TileEngine.bas`.
- Cálculo de viewport experimental del puerto: `I:\AospainOri\cli\codigo\TileEngine.bas:2292-2308`.
- Limpieza temporal de índices de personajes: `I:\AospainOri\cli\codigo\General.bas:255`.
- Reducción temporal de fuente: `I:\AospainOri\cli\codigo\clsDX8Font.cls:70`.

## Plan para el nuevo chat

1. Hacer una copia de seguridad de `K:\Proyectos\Aospain\` antes de modificarla. Conservar una copia intacta.
2. Compilar y ejecutar el DX7 original sin DX8. Capturar una posición conocida y verificar mapa, personaje, movimiento, fuentes, inventario y UI.
3. Añadir únicamente referencias, dispositivo y ventana DX8, manteniendo temporalmente el render DX7.
4. Implementar el loader DX8 y una rutina `DrawGrh` que respete los rectángulos de `Graficos.ind` y las imágenes `.bmp`/`.jpg`.
5. Migrar solo la capa base del mapa y comparar con DX7.
6. Migrar por separado capas transparentes, objetos, personajes, animaciones, fuentes e interfaz.
7. Fijar el temporizador antes de ajustar tamaños; usar un tamaño lógico de 32x32 por tile y una escala explícita.
8. Eliminar el render DX7 únicamente cuando cada capa DX8 tenga paridad visual y de rendimiento.

## Compilación y verificación

No se encontró `vb6.exe` disponible en el `PATH`. Compilar desde el IDE de Visual Basic 6:

- Abrir `K:\Proyectos\Aospain\cli\Client.vbp`.
- Ejecutar con `F5`.
- Generar con `File > Make Project`.
- Probar la misma coordenada/mapa y comparar una captura con el DX7 original.

Si aparece un hueco negro, tiles cuadrados, UV bleeding, duplicación o cambio de velocidad, detener la migración y comparar con `RenderScreen` del DX7.

## Reglas para continuar

- No usar `.csv`; trabajar con `.map`, `.bmp` y `.jpg`.
- No modificar la copia de seguridad original DX7.
- No mezclar archivos de `I:\AospainOri\cli` con la nueva base salvo que se porten y prueben individualmente.
- No copiar logs, `.codebase-memory` ni temporales al nuevo cliente.
- No corregir el tamaño del personaje escalando toda la escena; comprobar primero origen, frame y anclaje.
- No corregir la velocidad con multiplicadores arbitrarios; localizar si el desplazamiento se aplica varias veces por frame.
- Actualizar esta memoria al cerrar cada sesión indicando la etapa verificada.

## Próxima acción concreta

Comenzar desde `K:\Proyectos\Aospain\cli\`, ejecutar el DX7 sin cambios y confirmar el funcionamiento. Después iniciar la integración DX8 desde el dispositivo y el loader, dejando el render DX7 como referencia de seguridad.

## EncodeNet8 — estado 2026-10-28

- Regla de trabajo: cada issue que se complete debe actualizar `K:\AO_Aospain\utilidades\EncodeNet8\MANUAL_ENCODE_NET8.md` con su porcentaje y cobertura real, añadir la entrada correspondiente en `CHANGELOG.md`, verificar compilación/pruebas y después cerrar el issue mediante `gh issue close` si la integración MCP devuelve 403.

- Objetivo activo: completar el issue #14 de `K:\AO_Aospain\utilidades\EncodeNet8` hasta verificar el autoindexador al 100% frente a `K:\AO_Aospain\utilidades\Code\FormAuto.frm`.
- Reglas aplicadas: leer `AGENTS.md`, usar el diseñador para los controles, no reintroducir `AutoIndexerForm`, editar con `apply_patch`, compilar y probar antes de publicar.
- Hecho en esta sesión: las plantillas direccionales `(pj) clásico` y `(pj) Alkon` usan las posiciones X/Y exactas de VB6 y las referencias base `1..22`; NPC y offset mantienen sus cuadrículas y referencias propias (`EncodeNet8\FormAuto.cs`).
- Verificado: `dotnet build K:\AO_Aospain\utilidades\EncodeNet8\EncodeNet8.slnx -c Release --nologo` terminó con 0 advertencias y 0 errores; las pruebas existentes terminaron correctamente.
- Verificado visualmente con CUA: `Herramientas > Autoindexador` abre `FormAuto`; funcionan los modos Animación normal, Animación avanzada, Animación con offset e Indexación simple; el panel avanzado muestra los controles y el offset.
- Hecho en esta continuación: se añadió `PreviewRecords` y el evento `PreviewChanged` a `FormAuto`; el visor principal puede mostrar temporalmente el BMP y los rectángulos de los frames sin modificar `Graficos.ind`.
- Se corrigió el refresco del visor propietario durante el diálogo modal y se mantuvo separada la previsualización de la generación real.
- Verificado de nuevo: build Release 0 advertencias/0 errores y pruebas existentes correctas.
- Limitación actual: la comprobación visual de los rectángulos con recursos reales aún debe repetirse con un BMP/índice de prueba cuyo primer índice sea válido; no cerrar issue ni declarar 100% todavía.
- Publicado en GitHub: commit `00070a0` (`Añadir previsualización del autoindexador del issue 14`), versión `0.0.50-beta`; el árbol queda limpio.
- La verificación automatizada sigue limpia: build Release 0/0 y pruebas existentes correctas. La prueba CUA confirmó la apertura del Autoindexador y la edición de sus parámetros; queda una comprobación visual concluyente de los rectángulos con un recurso real válido.
- Corrección adicional publicada en `031ef2d` (`Conservar el offset clásico del issue 14`), versión `0.0.51-beta`: el modo clásico vuelve a mostrar exactamente `-38º0`.
- Se añadió una prueba WinForms STA en `EncodeNet8.Tests/Program.cs` y quedó verificada: crea una animación clásica de 26 GRH con grupos 6/6/5/5 y posiciones VB6, una animación con offset de 5 registros y un índice simple.
- Publicado en GitHub el commit `cff8610` (`Añadir pruebas WinForms del autoindexador`), versión `0.0.52-beta`; árbol limpio.
- La prueba STA se amplió para verificar round-trip de los 26 GRH en `Graficos.ind` Long y del enlace `Personajes.ind` Integer; pasó correctamente.
- Publicado en GitHub el commit `6f7c588` (`Verificar guardado y enlaces direccionales del issue 14`), versión `0.0.53-beta`; árbol limpio.
- Se implementó la equivalencia de `TextDatos3_Change`: el modo simple avisa a `MainForm` al introducir un BMP válido y muestra el recurso sin indexar; la prueba STA verifica el evento.
- Publicado en GitHub el commit `2369902` (`Integrar recursos del modo simple del issue 14`), versión `0.0.54-beta`; build y pruebas pasan, árbol limpio.
- Se igualó también el comportamiento de recursos de `TextDatos_Change` y `TextDatos2_Change`; normal/avanzado/simple notifican el BMP válido a `MainForm`.
- Publicado en GitHub el commit `285ed49` (`Sincronizar previsualización de BMP del issue 14`), versión `0.0.55-beta`; build y pruebas pasan, árbol limpio.
- Se igualó `Form_Load`: `OpenAutoIndexer` cambia a `Resource` al abrir el diálogo, no solo al editar un BMP.
- Publicado en GitHub el commit `87eec27` (`Igualar ciclo de vida del autoindexador`), versión `0.0.56-beta`; build y pruebas pasan, árbol limpio.
- Se detectó y corrigió una diferencia real al cambiar a `Normal (NPC)`: el total de frames no se recalculaba porque WinForms no repetía la asignación que en VB6 disparaba `TextDatos2_Change`.
- La regresión STA ahora verifica BMP consecutivos, restablecimiento 1x1, `AutoCalcular`, plantillas NPC/Alkon y normalización de límites del offset.
- Verificado de nuevo: `dotnet build EncodeNet8.slnx -c Release --nologo` con 0 advertencias/0 errores y `dotnet run --project EncodeNet8.Tests\EncodeNet8.Tests.csproj -c Release --no-build` correcto.
- Documentación y proyecto versionados a `0.0.57-beta`.
- Publicado en GitHub el commit `ae08736` (`Completar regresion del autoindexador issue 14`), rama `main`; issue #14 listo para cierre.

## EncodeNet8 — issue #11 en curso (2026-10-28)

- Se corrigió `CambiarEstado` para reproducir los estados VB6 de `MainForm`: visibilidad, etiquetas, `Enabled`, color de validación, ayuda, selector direccional y controles de guardado/borrado.
- Se corrigió `ClickEnLista`: GRH direccionales muestran las cuatro direcciones en `TextDatos(0),(2),(3),(4)` y el offset `YºX` en Body/Alas; recursos muestran tamaño, alto, ancho, bits y situación; FX muestra GRH y offset.
- Se completó `BuscarNuevoF` para GRH, recursos, índices direccionales y FX, incluyendo selección y creación en memoria con confirmación; se añadió doble clic en campos de datos para volver al GRH relacionado.
- Se añadió una prueba STA que verifica el mapeo real de Body, además de los estados Resource, Body, Cabezas y FX.
- Verificado: `dotnet build K:\AO_Aospain\utilidades\EncodeNet8\EncodeNet8.slnx -c Release --nologo` y `dotnet run --project K:\AO_Aospain\utilidades\EncodeNet8\EncodeNet8.Tests\EncodeNet8.Tests.csproj -c Release --no-build`: 0 advertencias, 0 errores y regresión correcta.
- Documentación actualizada: `MANUAL_ENCODE_NET8.md` y `CHANGELOG.md`; versión prevista/publicada para este avance: `0.0.58-beta`.
- Pendiente de cierre: commit/push y cierre del issue #11 tras verificar el estado remoto.
- Issue #11 completado: commit `fba56f3`, versión `0.0.58-beta`, documentación actualizada, build/pruebas limpias e issue cerrado en GitHub.
- Issue #10 completado: la búsqueda por BMP conserva la lista completa y F3 recorre coincidencias; la búsqueda de BMP sin indexar cambia a Resource y muestra tamaño, dimensiones, bits y situación. Se añadió prueba WinForms con BMP real temporal.
- Issue #10 publicado en GitHub: commit `0892902`, versión `0.0.59-beta`; build Release 0 advertencias/0 errores, issue cerrado. Siguiente objetivo: issue #12 (`LUlitError` y validaciones).
- Issue #12 completado: validación en vivo equivalente a `TextDatos_Change`, `LUlitError`, colores rojo/amarillo/blanco, frames, BMP, dimensiones y referencias direccionales. Publicado en `5d59ee2`, versión `0.0.60-beta`; build/pruebas limpias e issue cerrado.
- Siguiente objetivo: issue #13, rendimiento y regresión real del visor.

## EncodeNet8 — progreso posterior (2026-10-28)

- Issue #13 completado: temporización VB6, caché de BMP, precarga y avance seguro de animaciones. Publicado en `ac3e690`, versión `0.0.61-beta`; build/pruebas limpias e issue cerrado.
- Issue #5 completado: regresión del visor, referencias, animaciones de 1/4/15/25 frames y manejo seguro de frames inexistentes. Publicado en `2975627`, versión `0.0.62-beta`; build/pruebas limpias e issue cerrado.
- Issue #6 completado: edición y guardado, confirmación de sobrescritura, slots 0-9 y copia de recuperación `.bak`. Publicado en `88a1e2f`, versión `0.0.63-beta`; build/pruebas limpias e issue cerrado.
- Issues abiertos restantes: #7 superficies/búsquedas/autoindexador, #8 regresión con recursos reales y #9 sustitución controlada de DirectX7.
- Próximo objetivo: issue #7.
- Issue #7 completado: búsquedas, autoindexador y generación de `Indices.ini` para WE mediante `WeIndexFile`, con referencias consecutivas, preservación y confirmación. Publicado en `1b000bb`, versión `0.0.64-beta`; build/pruebas limpias e issue cerrado.
- Issues abiertos restantes: #8 regresión con recursos reales y #9 sustitución controlada de DirectX7.
- Próximo objetivo: issue #8.
- Issue #8 completado: fixtures temporales no destructivos, autodetección Integer/Long, todos los estados, BMP/frames inválidos y archivos truncados. Publicado en `cf0d834`, versión `0.0.65-beta`; build/pruebas limpias e issue cerrado.
- Issue abierto restante: #9 sustitución controlada de DirectX7.
- Próximo objetivo: issue #9.
- Issue #9 completado: arquitectura del visor GDI+ documentada, límites del indexador definidos y verificación sin referencias DirectX7 en C#. Publicado en `fdc3e82`, versión `0.0.66-beta`; build/pruebas limpias e issue cerrado.
- Los issues #5, #6, #7, #8, #9, #10, #11, #12, #13 y #14 están cerrados en GitHub.
- El repositorio `K:\AO_Aospain\utilidades\EncodeNet8` queda limpio después del push. La equivalencia declarada es 100 % para el alcance del indexador; el gestor de superficies runtime del cliente queda fuera explícitamente.
- Auditoría final corregida: el manual ahora declara 100 % funcional para el indexador, con `clsSurfaceManager` explícitamente fuera por pertenecer al runtime del cliente. Publicado en `3193fc0`, versión `0.0.67-beta`; build/pruebas limpias.
- Corrección posterior: `ArgumentOutOfRangeException` en `ValidateCurrentGrhInput` al seleccionar GRH con frames sobrantes. Se corrigió el relleno/recorte seguro y se añadió regresión. Publicado en `fce9c79`, versión `0.0.68-beta`; build/pruebas limpias.

## EncodeNet8 — flujo WE visual (2026-10-28)

- Se completó la integración visual pendiente del código VB6 `MenuHerramientasWE_Click`, `BotonI_Click` y `ChaGenerarIndices_Click`.
- El diseñador C# contiene ahora `surfaceGroup` (equivalente a `FraDatosIndice`), `generateSurfaceButton` (equivalente a `ChaGenerarIndices`) y `capasButton` (equivalente a `BotonI(7)`).
- El menú `Indexar Superficies` y el botón `Capas` alternan el modo, muestran/ocultan sus controles y sincronizan GRH, alto, ancho y referencias.
- La generación valida nombre/alto, confirma sobrescritura, actualiza `Indices.ini` y conserva el contador `INIT/Referencias`.
- Versión preparada: `0.0.69-beta`. Build Release y pruebas WinForms: 0 advertencias, 0 errores.

## WorldEditor .NET — migración progresiva (2026-10-30)

- Repositorio .NET: `K:\AO_Aospain\utilidades\WorldEditor\WorldEditorNet`; remoto `https://github.com/scorpio21/world_editor`.
- `modDeclaraciones.bas` migrado estructuralmente a `Core\LegacyDeclarations.vb`; compatibilidad estimada documentada: 55 %, con DirectX/sonido/ADO pendientes.
- `clsIniReader.cls` migrado a `Core\clsIniReader.vb`; compatibilidad estimada documentada: 92 %, incluyendo ordenación, búsqueda binaria, normalización y codificación ANSI.
- `modGameIni.bas` migrado parcialmente a `Core\GameIni.vb`; compatibilidad estimada: 45 %. Estructuras, estado global e `IniciarCabecera` portados.
- `LeerGameIni` y `EscribirGameIni` quedan bloqueados explícitamente: `tGameIni` contiene `String` variables y el formato real de `Inicio.con` escrito por `Get/Put` de VB6 aún no está especificado. No se inventó un codec incompatible.
- Verificado: `dotnet build K:\AO_Aospain\utilidades\WorldEditor\WorldEditorNet\WorldEditorNet.vbproj --configuration Release` terminó con 0 advertencias y 0 errores.
- Siguiente archivo: `modGeneral.bas`, después de analizar sus consumidores y la integración con `clsIniReader`/rutas.
- `modGeneral.bas` analizado completo y dividido por dependencias. Se portó la parte independiente a `Core\GeneralUtilities.vb`: `MinInt`, `MaxInt`, `ReadField`, rutas, INI Win32 y `RandomNumber`.
- Compatibilidad estimada de la parte portada: 90 %; compatibilidad global provisional del módulo: 25 % por quedar pendientes arranque, DirectDraw, teclado, mapas, radar y configuración visual.
- Verificado: `dotnet build K:\AO_Aospain\utilidades\WorldEditor\WorldEditorNet\WorldEditorNet.vbproj --configuration Release` terminó con 0 advertencias y 0 errores.
- Siguiente etapa: documentar y portar `CargarMapIni`/configuración, cuando exista la superficie WinForms equivalente; no portar todavía el bucle `Main` ni DirectDraw.
- `CargarMapIni` aislado en `Core\WorldEditorSettings.vb` como `WorldEditorSettingsLoader`; conserva secciones, defaults, rutas, validaciones, posiciones, límites y opciones de visualización sin acoplarse a formularios.
- Diferencia controlada: las rutas inválidas lanzan `DirectoryNotFoundException` en vez de `MsgBox + End`; la futura UI decidirá cómo mostrar el error.
- Verificado: las cuatro rutas del `Datos\WorldEditor.ini` actual existen y el build Release terminó con 0 advertencias y 0 errores.
- Siguiente etapa: aplicar `WorldEditorSettings` a una `MainForm` real; después continuar con `modMapIO` y el formato de mapas antes de portar el bucle DirectDraw.
- `modMapIO.bas` analizado completo. Se portó la parte textual `.dat` a `Core\MapInfoFile.vb`: `FileSize`, existencia de archivos/directorios, `MapInfo_Guardar` y `MapInfo_Cargar`.
- Se conserva documentadamente la incoherencia original: escribe `SeCaenItems` pero lee `SeCaeItems`.
- Compatibilidad estimada: 85 % para la parte textual, 20 % global del módulo; el binario `.map/.inf` queda pendiente de verificación byte a byte.
- Verificado: build Release `WorldEditorNet.vbproj` con 0 advertencias y 0 errores.
- Siguiente etapa: analizar el layout real de `.map/.inf` y portar un codec aislado antes de conectarlo al editor o a DirectDraw.
- Verificación del layout V1: `Mapa1.map` = 130273 bytes (`273 + 10000*13`), `Mapa1.inf` = 160010 bytes (`10 + 10000*16`); la cabecera empieza en byte 2 y la primera celda en byte 273.
- `MapV1Codec.vb` añadido para carga/guardado aislado de V1 y build Release correcto (0 advertencias, 0 errores). El round-trip dinámico no se ejecutó porque el terminal bloqueó la carga temporal del ensamblado mediante `Add-Type`; no se modificaron mapas originales.
- Siguiente etapa: añadir una prueba .NET controlada para el round-trip V1 y después conectar el documento a una superficie de edición.
- Añadido `WorldEditorNet.Tests` con round-trip V1 temporal: comprueba tamaños exactos, cabecera y datos de una celda; resultado `MapV1Codec smoke test: OK`.
- Build de la prueba y del proyecto principal: 0 advertencias, 0 errores. La prueba no modifica mapas originales.
- Siguiente etapa: integrar `MapV1Document` con una superficie de edición WinForms y mantener V2/V3 aislados hasta analizarlos.
- La prueba V1 quedó ubicada dentro del repositorio .NET (`WorldEditorNet.Tests`) tras corregir una primera ubicación fuera del repo.
- Commit publicado: `99ccdee` (`test: verify v1 map codec round trip`); build y `MapV1Codec smoke test: OK` verificados.
- Siguiente etapa: integrar `MapV1Document` con una superficie WinForms; el codec ya tiene prueba reproducible y no modifica mapas reales.
## WorldEditor .NET - integración inicial de MainForm

- Añadida una superficie WinForms inicial en `WorldEditorNet/MapSurfaceControl.vb`.
- `MainForm` ya permite crear, abrir, guardar y cerrar mapas V1 mediante el menú `Archivo`.
- La superficie muestra una cuadrícula 100x100, el GRH de la capa 1, celdas bloqueadas y selección con coordenadas.
- Verificado con `dotnet build` del proyecto principal y del proyecto de pruebas: 0 errores y 0 advertencias.
- Verificado `MapV1Codec smoke test: OK`.
- Compatibilidad estimada de esta primera superficie: 20 %. Faltan BMP/Graficos.ind, capas 2-4, NPC, objetos, triggers, translados, radar, edición y renderer equivalente a DirectDraw.
- Documentación añadida en `WorldEditorNet/Documentacion/MainForm_Integracion.md`.
- `MainForm` ahora carga `Datos/WorldEditor.ini` al arrancar mediante
  `WorldEditorSettingsLoader`; si falta usa valores predeterminados y si hay
  rutas históricas inválidas lo informa en la barra de estado sin cerrar.
- Las opciones todavía no están conectadas a menús ni al renderer.
- El menú `Ver` de `MainForm` ya aplica Capa 1-4, bloqueos y cuadrícula a la
  superficie inicial; las capas se muestran como índices GRH hasta integrar
  `Graficos.ind` y los BMP.
- Añadido `Core/GraficosIndReader.vb`: lee el formato Integer real de
  `Graficos.ind`, admite Long como formato explícito, resuelve animaciones al
  primer frame y carga/cacha el BMP recortado en `MapSurfaceControl`.
- Prueba sintética añadida para registros simples y animaciones; compilación y
  prueba siguen correctas.
- `MapSurfaceControl` incorpora animación por celda/capa con temporizador de
  16 ms, `SpeedCounter` y `FrameNumber`, siguiendo la lógica observada en
  `modRenderer.bas`. Falta validación visual de fluidez contra el VB6.
- Añadidos al menú `Ver` los estados NPCs, objetos, translados y triggers; la
  superficie los muestra como marcadores diagnósticos (`N`, `O`, `E`, `T`).
  Sus sprites y paneles de edición todavía no están migrados.
- Añadido guardado de configuración al cerrar mediante `WorldEditorSettingsSaver`;
  se persisten rutas, opciones de vista, última posición y último mapa.
- Corregido `clsIniReader` para registrar CodePages y leer INI ANSI/CP1252 en
  .NET 8. La prueba de persistencia ya pasa.

### WorldEditor .NET — edición básica de celdas (2026-10-30)

- Añadido `MapV1Document.Changed`, equivalente al estado `MapInfo.Changed` del
  original para el documento V1.
- Añadido `Edición > Alternar bloqueo de la celda`: modifica la celda
  seleccionada, actualiza `Blocked`, refresca la superficie y marca el mapa
  como modificado.
- El estado `Changed` se limpia al cargar o guardar y la prueba de round-trip
  lo verifica.
- Build Release del proyecto y de las pruebas: 0 advertencias y 0 errores.
- Pendiente: resto de herramientas de edición VB6, confirmación de cambios al
  abrir/crear/cerrar, deshacer/rehacer y edición de capas/NPC/objetos.

### WorldEditor .NET — confirmación de cambios sin guardar (2026-10-30)

- Añadida la confirmación equivalente al uso de `MapInfo.Changed` antes de
  crear un mapa, abrir otro o cerrar el editor.
- `Sí` guarda mediante el flujo actual; `No` continúa sin guardar; `Cancelar`
  mantiene la operación detenida.
- Verificado con build Release y prueba `MapV1Codec smoke test: OK`.
- Pendiente: resto de herramientas de edición, deshacer/rehacer y ediciones
  de capas, NPC y objetos.

### WorldEditor .NET — deshacer básico (2026-10-31)

- Añadido `Edición > Deshacer` para revertir la última alternancia de bloqueo.
- El menú se habilita solo después de una edición y se limpia al cargar o crear
  otro documento.
- Es una adaptación de un nivel; la pila completa de `Deshacer_Add` y
  `Deshacer_Recover` del VB6 queda pendiente.
- Build Release y pruebas verificados sin errores ni advertencias.

### WorldEditor .NET — edición manual de capas (2026-10-31)

- Añadidos comandos de edición para establecer el GRH de las capas 1, 2, 3 y
  4 de la celda seleccionada.
- La entrada se valida entre `0` y `32767`, se marca `Changed` y se integra con
  el deshacer de un nivel.
- La adaptación corresponde al bloque de asignación de
  `MapData(tX, tY).Graphic(capa).GrhIndex` de `ClickEdit`.
- Pendiente: mosaicos/autocompletado, borrado de capas, NPC, objetos,
  translados, triggers y la pila completa de deshacer.

### WorldEditor .NET — borrado completo de capas (2026-10-31)

- Añadidos comandos para borrar completamente las capas 1–4.
- Se mantiene el comportamiento de `Quitar_Capa`: capa 1 queda en GRH `1` y
  capas 2–4 en `0`, recorriendo las 10.000 celdas.
- Se solicita confirmación antes de aplicar la operación y se marca el mapa
  como modificado.
- La operación invalida el deshacer de un nivel porque la pila completa del
  VB6 todavía no está migrada.

### WorldEditor .NET — bloqueos globales (2026-10-31)

- Añadidos `Bloquear todo el mapa` y `Quitar todos los bloqueos`, equivalentes
  a `Bloqueo_Todo(1)` y `Bloqueo_Todo(0)` del VB6.
- Ambas operaciones solicitan confirmación, recorren las 10.000 celdas,
  actualizan `Changed` y refrescan la superficie.
- Al ser operaciones globales, limpian el deshacer de un nivel hasta migrar la
  pila completa.

### WorldEditor .NET — rellenado completo de capas (2026-10-31)

- Añadidos comandos para aplicar un GRH a todas las celdas de las capas 1–4,
  equivalentes a la rama no mosaico de `Superficie_Todo`.
- Se valida el GRH, se solicita confirmación, se actualiza `Changed` y se
  refresca la superficie.
- El modo mosaico/autocompletado queda pendiente hasta migrar `frmConfigSup`,
  `mLargo`, `mAncho` y el desplazamiento del mosaico.

### WorldEditor .NET — configuración avanzada de superficies (2026-10-31)

- Añadido `SurfaceConfigForm` con diseñador WinForms, equivalente a
  `frmConfigSup`.
- Incluye mosaico, ancho/largo, desplazamiento X/Y y validación de valores.
- `Opciones > Configuración avanzada de superficie...` actualiza la fórmula
  usada por el rellenado completo de capas.
- Añadida prueba para la fórmula con y sin mosaico.
- Pendiente: vista previa avanzada y autocompletado por selección.

### WorldEditor .NET — pintura individual con mosaico (2026-10-31)

- Añadido `Edición > Pintar celda seleccionada...`.
- Solicita capa y GRH base, calcula el GRH final con la configuración de
  `SurfaceConfigForm` y las coordenadas de la celda, y marca `Changed`.
- La operación utiliza el deshacer de un nivel.
- Pendiente: vista previa avanzada y autocompletado por selección.

### WorldEditor .NET — pincel continuo (2026-10-31)

- Añadido `Edición > Activar pincel...` con configuración de capa y GRH base.
- El control pinta mientras se arrastra el botón izquierdo, aplicando también
  el patrón de mosaico y marcando `Changed`.
- El pincel se desactiva automáticamente al crear o abrir otro mapa.
- Pendiente: vista previa avanzada, autocompletado por selección y una pila de
  deshacer que agrupe todo el trazo como una sola operación.
