# Mercado: ventas y pujas — diseño

## Para qué

Que un jugador pueda vender lo que fabrica o consigue aunque comprador y vendedor no coincidan conectados, y que las comisiones saquen algo de oro del juego.

**Dentro:** publicar, buscar, comprar ya, pujar, entregas sin estar conectado, ventana propia con el estilo de AOSpain.
**Fuera (por ahora):** tendencias y gráficas de precios, seguidos, órdenes de compra, venta de casas o de personajes.
**Fracasa si:** se puede duplicar o perder un objeto u oro, o hace falta que el otro jugador esté conectado.

## Opciones consideradas

| Opción | A favor | En contra |
|---|---|---|
| **A. Mercado guardado por el servidor, con ventana (elegida)** | Funciona con el vendedor desconectado | Más trabajo |
| B. Subastas en directo por el chat | Rápida de hacer | Exige gente conectada |
| C. Puestos de cada jugador en el suelo | Visible en el mundo | El vendedor no puede irse |

El usuario aprobó A en dos fases el 25-12-2026.

## Reglas

- Se entra por un NPC **Subastador** (tipo 30), a 3 casillas como máximo y vivo. Un mercado común para todas las ciudades.
- Un anuncio es: un objeto, una cantidad, precio de «comprar ya», precio inicial de puja (fase 2) o ambos, y 24 o 48 horas reales.
- **Tasa de publicación:** 1 % del precio mayor puesto (mínimo 1), del oro que se lleva encima. No se devuelve.
- **Comisión de venta:** 5 %, se descuenta al vendedor.
- Máximo 10 anuncios por personaje y 1.000 en total. Precios de 1 a 90.000.000 (`MAXORO`).
- No se venden objetos de novato ni equipados.
- No se compra ni se puja en un anuncio propio.
- Se puede retirar un anuncio sin pujas; el objeto vuelve al banco.
- Sin comprador al caducar, el objeto vuelve al banco.

### Pujas (fase 2)

- El oro se descuenta al pujar. Al que es superado se le devuelve al banco.
- La primera puja es al menos el precio inicial; cada siguiente, al menos un 5 % más (y 1 de oro).
- Una puja en los últimos 5 minutos deja 5 minutos por delante.
- Con pujas, el anuncio no se puede retirar. «Comprar ya» sigue disponible mientras la puja sea menor, y devuelve el oro al pujador.
- Al caducar, gana la puja más alta.

## Entregas

Todo lo que el mercado debe a alguien (objeto u oro) va primero a una **lista de pendientes** a nombre del personaje:

- Si está conectado, se entrega en el momento: objetos al banco, oro al oro del banco.
- Si no, al entrar al juego.
- Si no cabe (banco lleno), se queda pendiente y se reintenta al entrar y al abrir el mercado.

Nunca se escribe en el `.chr` de un jugador desconectado. Al borrar un personaje se eliminan sus anuncios, pendientes y pujas (las pujas ajenas en sus anuncios se devuelven), para que un personaje nuevo con el mismo nombre no herede nada.

## Datos y seguridad

- `Servidor/Mercado/mercado.dat`: se carga al arrancar y se reescribe entero tras cada cambio (primero a un temporal y luego se renombra). Los pendientes van en el mismo archivo. No se sube a git.
- El `.chr` solo se graba al salir. Por eso, al tocar el mercado se graba junto todo lo que lleva oro u objetos (oro, banco, mochila, bóveda, encargo y misiones), solo lo que haya cambiado.
- Si `mercado.dat` no se puede escribir, el servidor sigue, no entrega nada y reintenta cada segundo.
- Al publicar, el cliente manda también el objeto: si el hueco cambió, se rechaza.
- Orden al quitar algo a un jugador: quitarlo, grabar su `.chr`, grabar el mercado. Al entregar: quitar el pendiente, grabar el mercado, dar y grabar el `.chr`. Si el servidor se cae en medio, se puede perder algo pero **nunca duplicar**.
- El servidor comprueba todo lo que llega del cliente: NPC y distancia, hueco, cantidad, precio, saldo y que el anuncio siga existiendo y con el mismo precio que el jugador vio.
- Las listas van en páginas de 8 anuncios: un mensaje de más de 2.048 bytes se pierde sin aviso.
- La caducidad se revisa una vez por segundo con la hora real; lo caducado con el servidor apagado se resuelve al arrancar.

## Ventana

`frmMercado`, 780x560, con el aspecto de las ventanas de AOSpain. Reparto pedido por el usuario a partir de sus capturas; maqueta en `2026-12-25-mercado-maqueta.png`.

- Pestañas **Recientes** (lo último publicado: objeto, vendedor, tiempo que queda, puja, comprar ya), **Objetos** (una ficha por objeto con el precio más bajo y cuántos anuncios hay; al pulsarla salen sus anuncios), **Vender** (mochila, cantidad, precios, duración, tasa) y **Lo mío** (mis anuncios, mis pujas, pendientes).
- Buscador y categorías Todo/Armas/Ropa/Pociones/Materiales/Otros.
- Columna derecha: **Lo tuyo** (ventas y pujas) y **Últimas ventas** (las 20 últimas se guardan en `mercado.dat`; se ven 6).

## Decisiones tomadas por Claude (revisables)

Retirar sin pujas; no comprar lo propio; qué pasa al borrar un personaje; duración 24/48 h; 8 anuncios por página; tope de 1.000; subastador primero en Nix (mapa 34) y después en Ullathorpe (mapa 1).
