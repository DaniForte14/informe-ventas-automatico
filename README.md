# Demo: informe de ventas automático

**El problema:** una tienda con 3 locales monta cada mes su informe de ventas a mano en Excel. Los datos llegan sucios: tiendas mal escritas, ventas duplicadas e importes vacíos.

**La solución:** un comando que limpia los datos y genera el informe mensual con formato y gráfico en un segundo.

```powershell
python generar_datos.py      # crea datos/ventas.xlsx (datos inventados)
python informe.py            # informe del último mes  → salida/informe_2026-06.xlsx
python informe.py 2026-03    # informe de un mes concreto
```

![Resumen del informe](captura-resumen.png)

![Evolución mensual](captura-evolucion.png)

## Qué sale
- **Resumen:** ventas, unidades, nº de tickets, ticket medio, variación respecto al mes anterior y un bloque de **calidad de datos** (qué se ha corregido y cuánto).
- **Por tienda** y **Por producto:** ventas, unidades y % sobre el total.
- **Evolución:** ventas mes a mes con gráfico de líneas.

## Cómo se limpian los datos
| Problema | Cómo se resuelve |
|---|---|
| `"terrassa "` en vez de `"Terrassa"` | se quitan espacios y se pone en formato título |
| Ventas duplicadas | se eliminan por nº de ticket (filas idénticas) |
| Importe vacío | se recalcula como unidades × precio |

> Sin un identificador de ticket, dos ventas reales idénticas (mismo día, tienda, producto y unidades) parecen duplicadas, y quitarlas se come ventas de verdad. En el proyecto real, lo primero es preguntar al cliente qué identifica una venta.

Requisitos: Python 3 con `pandas` y `openpyxl`.

¿Quieres algo así con tus datos? Escríbeme: [dfortebello@gmail.com](mailto:dfortebello@gmail.com) · [dashboard de demo](https://datastudio.google.com/reporting/ded2868c-5142-4b8f-a7a7-03c3555e41eb)
