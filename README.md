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
- Espacio de trabajo de Power BI: `BSIProd`, tipo Power BI Pro (antes PPU en prueba). Quien vea el informe necesita licencia Pro.
- Modelo: `Movimiento Diario Unity`. Informe: `Reporte Movimiento Diario vs Unity`.

## Ruta local y remoto
- Ruta local: `$HOME\source\repos\bsipowerbi` (fuera de OneDrive).
- Remoto: https://github.com/guillermocxx/bsipowerbi.git

## Cómo restaurar
1. Clonar el repo. Crear el modelo en un espacio Pro con la API de Fabric (`POST /v1/workspaces/{id}/semanticModels`, formato TMDL con los archivos de `MovimientoDiarioUnity.SemanticModel`) o abrir la carpeta con Power BI Desktop. El punto de conexión XMLA y `DeployToFabric` solo funcionan en espacios PPU, Premium o Fabric.
2. En el servicio, configurar las credenciales de la fuente SharePoint (OAuth2) en la configuración del conjunto de datos.
3. Actualizar el modelo y programar la actualización.

## Informe
Se publica con la API de Fabric (`updateDefinition`) a partir de `Reporte.Report`. La definición apunta al modelo por conexión (`definition.pbir`).

## Pendientes
- Un espacio movido de PPU a Pro deja el modelo bloqueado hasta refrescarlo; aquí se resolvió recreando el modelo en el espacio Pro y reasociando el informe (`Rebind`).
- Programar la actualización de datos.
