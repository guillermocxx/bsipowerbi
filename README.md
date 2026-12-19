# bsipowerbi

Modelo semántico de Power BI que compara los archivos de una carpeta de SharePoint contra la columna `ENVIADO_A_UNITY`.

## Qué hay aquí
- `MovimientoDiarioUnity.SemanticModel/definition/`: modelo en formato TMDL (tabla `Archivos`, tabla auxiliar `Comparativo` y medidas).
- `Reporte.Report/`: informe en formato PBIR (tarjetas, comparativo, barras por fecha, top 15 cuentas y archivos sin check).

## Origen de datos
- Sitio: `https://glmsistemas.sharepoint.com/sites/tesoreria`
- Biblioteca `XP`, carpeta `REPORTE DE MOVIMIENTO DIARIO`.
- Columna booleana `ENVIADO_A_UNITY`; los vacíos se tratan como `false`.

## Medidas
| Medida | Definición |
|---|---|
| Total archivos | `COUNTROWS(Archivos)` |
| Con check Unity | archivos con `EnviadoUnity = TRUE` |
| Sin check Unity | Total − Con check |
| Cobertura Unity | Con check / Total |

Valores verificados el 2026-12-18: 231 / 230 / 1 / 99.6 %.

## Dónde está publicado
- Espacio de trabajo de Power BI: `BSIProd` (tipo Premium por usuario, prueba de 60 días desde 2026-12-18).
- Modelo: `Movimiento Diario Unity`. Informe: `Reporte Movimiento Diario vs Unity`.

## Ruta local y remoto
- Ruta local: `$HOME\source\repos\bsipowerbi` (fuera de OneDrive).
- Remoto: https://github.com/guillermocxx/bsipowerbi.git

## Cómo restaurar
1. Clonar el repo y abrir la carpeta `MovimientoDiarioUnity.SemanticModel` con Power BI Desktop (proyecto PBIP/TMDL), o publicarla con el MCP `powerbi-modeling` (`DeployToFabric`) en un espacio con capacidad PPU/Premium/Fabric.
2. En el servicio, configurar las credenciales de la fuente SharePoint (OAuth2) en la configuración del conjunto de datos.
3. Actualizar el modelo y programar la actualización.

## Informe
Se publica con la API de Fabric (`updateDefinition`) a partir de `Reporte.Report`. La definición apunta al modelo por conexión (`definition.pbir`).

## Pendientes
- Programar la actualización.
- Tras 60 días sin licencia PPU, el espacio deja de funcionar.
