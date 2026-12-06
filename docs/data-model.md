# Modelo de datos

Tres listas de SharePoint relacionadas por claves de texto (`SKU`, `CustomerEmail`).

```mermaid
erDiagram
    Customers ||--o{ Orders : "realiza"
    Products  ||--o{ Orders : "incluye"
    Customers { text Title  text Email  text Phone  choice City }
    Products  { text Title  text SKU  choice Category  number UnitCostUSD  number SalePricePEN  number Stock  number MinStock }
    Orders    { text Title  text CustomerEmail  text SKU  number Quantity  number UnitPrice  number Total  date OrderDate  choice Status  choice Channel }
```

| Lista | Registros |
|---|---|
| Products | 60 |
| Customers | 300 |
| Orders | 3 000 |

## Decisiones de diseño

- **Claves de texto en lugar de columnas lookup:** el filtrado por texto es delegable en SharePoint y los datos se importan fácil desde Excel.
- **Columnas de tipo opción** (Status, Channel, City, Category) sin valores manuales, para evitar errores de escritura.
- **Phone como texto:** no se hacen cálculos con teléfonos y así no se pierden ceros ni aparecen separadores de miles.
- **3 000 pedidos a propósito:** supera el límite de 2 000 registros de Power Apps y obliga a usar consultas delegables.
- **Índices** en Status, OrderDate, CustomerEmail y SKU: las columnas por las que filtra la app. Evita el umbral de 5 000 elementos de SharePoint (máximo 20 índices por lista).

## Problemas encontrados y cómo se resolvieron

1. **La importación desde Excel no respetó los tipos.** Algunas columnas de opción quedaron como texto o sin opciones definidas. Se corrigió revisando cada columna después de importar.
2. **La importación de Orders se cortó en 250 registros.** La carga se hace desde el navegador y se detuvo al cambiar de página. Se eliminó la lista y se volvió a importar sin salir de la pestaña.
3. **Fechas con horas incorrectas.** SharePoint guarda las fechas en UTC y el sitio tenía otra zona horaria. Se configuró `(UTC-05:00) Lima` y la columna OrderDate como "solo fecha".