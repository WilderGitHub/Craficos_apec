# Gráficos Pro — Paso 1: Refactor fundacional

Este paso **no cambia nada de la UI**. El panel lateral se ve y funciona exactamente
igual que antes. Lo que cambia es la estructura interna para preparar los siguientes pasos.

## Archivos eliminados

- `ChartFormatter.cs` — contenía una lógica duplicada con paleta azul (no la paleta León).
  Su función (botón "Formatear Gráfico" del ribbon) ahora la hace `ChartEngine.FormatoRapidoConDefaults()`,
  que sí aplica el Formato León real.

## Archivos movidos (sin cambios de código)

| Antes | Ahora |
|---|---|
| `ChartInspector.cs` | `Inspector/ChartInspector.cs` |
| `ChartPanelControl.cs` | `UI/ChartPanelControl.cs` |
| `LeonPalette.cs` | `Services/LeonPalette.cs` |

## Archivos reescritos

- **`ChartEngine.cs`** — ahora es una **fachada delgada** (facade) que mantiene la
  API pública idéntica a la que usa el panel, pero internamente delega en los
  nuevos servicios. Esto permite reescribir internamente sin romper el panel.
- **`RibbonController.cs`** — el botón "Formatear Gráfico" se renombró a
  "Formato Rápido" y ahora llama a `ChartEngine.FormatoRapidoConDefaults()`.
- **`TaskPaneManager.cs`** — se añadió `CerrarPanel()` para limpieza al cerrar Excel.

## Archivos nuevos

### Ciclo de vida

- `AddIn.cs` — implementa `IExcelAddIn`. Excel-DNA lo invoca al abrir/cerrar.

### Models/ (datos planos, sin lógica COM)

- `Enums.cs` — Incluye `FrecuenciaSerie` y `TipoReglaEtiquetado` nuevos.
- `SerieConfig.cs` — Añade propiedad `TramaDestacada` (reservada para Paso 3).
- `OpcionesFormatoLeon.cs` — igual que antes.
- `LabelingRule.cs` — regla declarativa de etiquetado (nuevo).
- `PointHighlight.cs` — puntos destacados dentro de una serie (nuevo).
- `ChartConfig.cs` — configuración completa serializable como preset (nuevo).

### Services/ (lógica de negocio)

- `LeonPalette.cs` — movido tal cual.
- `SafeCom.cs` — envoltorios defensivos para COM. Reemplaza los `LeerSeguro`/`EjecutarSeguro` dispersos.
- `ChartReader.cs` — todo lo que lee del gráfico (series, roles, colores, etc.).
- `ChartStyleApplier.cs` — todo lo que escribe estilo al gráfico. **Ya incluye trama diagonal**
  (`msoPatternWideDownwardDiagonal`) cuando `SerieConfig.TramaDestacada = true`.
- `ChartContextService.cs` — lista los gráficos de la hoja activa (clave del flujo "panel-first").
- `FrequencyDetector.cs` — detecta frecuencia temporal y expone opciones
  dinámicas de etiquetado ("Cada enero", "Cada Q1", etc.).
- `LabelingRuleEngine.cs` — resuelve una `LabelingRule` a índices concretos de puntos.
- `UndoHistory.cs` — pila de snapshots (10 niveles) para "Deshacer".

### Inspector/

- `ChartInspector.cs` — movido tal cual.

### UI/

- `ChartPanelControl.cs` — movido tal cual. **Se reescribirá en el Paso 2.**

## Qué probar antes de pasar al Paso 2

1. Abrir el proyecto en VSCode.
2. `dotnet restore` → `dotnet build -c Release`.
3. Comprobar que el `.xll` se genere en `bin/Release/net48/publish/`.
4. Instalarlo en Excel y verificar:
   - El ribbon "Gráficos Pro" aparece con los 2 botones.
   - El botón "Panel Gráficos" abre el panel igual que antes.
   - El botón "Formato Rápido" **ahora aplica el Formato León real** (antes
     aplicaba la paleta azul vieja).
   - Las 3 pestañas del panel (Diseño / Series y Colores / Inspector) siguen
     funcionando idénticamente.
5. Si todo funciona → arrancar Paso 2 (nueva UI compacta con flujo panel-first).

## Próximos pasos

- **Paso 2** — nueva UI: dropdown de gráfico activo arriba + secciones colapsables + swatches circulares.
- **Paso 3** — editor de puntos destacados por checklist + trama diagonal.
- **Paso 4** — reglas de etiquetado dinámicas según frecuencia detectada.
- **Paso 5** — vista previa en vivo + Deshacer.
- **Paso 6** — presets JSON en `%APPDATA%\GraficosPro\presets\`.
