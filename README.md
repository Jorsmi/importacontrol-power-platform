# ImportaControl - Power Platform

Sistema de pedidos, inventario y notificaciones para un negocio de importación.
Proyecto de práctica con datos ficticios.

![Dashboard](docs/images/dashboard.png)

## Qué incluye

- **Power Apps:** pedidos con búsqueda delegable sobre 3 000 registros y validaciones.
- **Power Automate:** aviso de pedido nuevo con Try/Catch, correos masivos y alerta de stock.
- **Conector personalizado:** tipo de cambio USD a PEN para calcular márgenes.
- **Power BI:** modelo estrella y medidas DAX.
- **Buenas prácticas:** soluciones y variables de entorno.

## Capturas

![Pedidos](docs/images/app-orders.png)
![Precios](docs/images/app-prices.png)
![Flujo con manejo de errores](docs/images/flow-try-catch.png)

## Desafíos resueltos

1. **Excel solo devolvía 256 filas:** se activó la paginación.
2. **Un error controlado figuraba como exitoso:** se agregó Terminate en Catch.
3. **Columnas con nombres internos (field_5):** se identificaron antes de usarlas.

## Estructura

- `solution/`: soluciones de Power Platform descomprimidas
- `data/`: datos ficticios
- `docs/`: modelo de datos y capturas
- `importacontrol-dashboard.pbix`: reporte

Tipo de cambio: [Rates By Exchange Rate API](https://www.exchangerate-api.com)