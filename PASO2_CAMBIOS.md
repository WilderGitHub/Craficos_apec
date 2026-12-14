# Gráficos Pro — Paso 2: Nueva UI compacta con flujo "panel-first"

Este paso reescribe por completo el panel lateral manteniendo los services
del Paso 1. El código no-UI (Models, Services, Inspector, ChartEngine)
queda igual.

## Qué cambia visualmente

### Antes (pestañas rígidas)
- 3 pestañas: Diseño / Series y Colores / Inspector
- Dropdown de arquetipo con texto
- DataGridView para series
- Había que hacer click sobre el gráfico para editarlo

### Ahora (panel contextual con acordeones)
- **Dropdown de gráfico activo arriba** — lista todos los gráficos de la hoja,
  seleccionás con un click sin tocar el gráfico mismo. Resuelve el problema de
  series pequeñas difíciles de seleccionar.
- **Botón de refresh (↻)** al lado del dropdown para reescanear la hoja.
- **Galería de arquetipos con iconos** dibujados en código (en vez de dropdown).
  Hover + estado seleccionado.
- **Tabla de series mejorada**: cada fila tiene
  - Swatch circular clickeable → abre popup con paleta León completa
  - Nombre de la serie
  - Combo compacto de rol
  - Toggle "2°" para eje primario/secundario
- **Secciones colapsables** (acordeón) en vez de pestañas:
  - Arquetipo del gráfico
  - Series (N) — título dinámico con cantidad
  - Título y unidad
  - Tamaño, fondo y leyenda
- **Inspector** ahora se abre en una **ventana modal aparte** (botón en la
  barra inferior), liberando espacio del panel.
- **Barra inferior fija**: Aplicar Formato León (rojo) + Copiar imagen (violeta) + Inspector (gris).

## Archivos nuevos

- `UI/Controls/SwatchCircleControl.cs` — swatch circular con color y hover.
- `UI/Controls/ArquetipoIconControl.cs` — botón con icono vectorial dibujado
  para cada uno de los 7 arquetipos.
- `UI/Controls/CollapsibleSection.cs` — contenedor colapsable/acordeón.
- `UI/Controls/ColorPickerPopup.cs` — popup con los 12 colores institucionales
  como círculos clickeables.
- `UI/Dialogs/InspectorDialog.cs` — ventana modal con el inspector de gráfico.

## Archivos modificados

- `UI/ChartPanelControl.cs` — **reescrito por completo**. Mantiene la misma
  firma pública (hereda de UserControl, es `[ComVisible]`), por lo que
  `TaskPaneManager` no cambia.

## Archivos sin cambios

Todo lo del Paso 1 (ChartEngine, ChartReader, ChartStyleApplier, FrequencyDetector,
LabelingRuleEngine, ChartContextService, UndoHistory, Models, Inspector,
RibbonController, TaskPaneManager, AddIn).

## Flujo de trabajo típico (panel-first)

1. Abrís el panel con el botón del ribbon.
2. En el dropdown "Gráfico activo" aparecen todos los gráficos de la hoja.
3. Elegís uno → el panel carga automáticamente sus series.
4. Modificás:
   - Cambiás arquetipo clickeando un ícono.
   - Cambiás color de una serie clickeando su swatch → popup de paleta.
   - Cambiás rol o eje desde los controles de cada fila.
   - Expandís "Título y unidad" si querés agregar/editar.
5. Click en "Aplicar Formato León al gráfico".
6. Click en "Copiar como imagen" para llevarlo a PowerPoint.

**Nunca hiciste click sobre el gráfico.**

## Qué probar

1. `dotnet clean` → `dotnet build -c Release`.
2. Cerrar Excel completo, reabrir.
3. Abrir el panel. Deberías ver:
   - Header marrón "GRÁFICOS PRO · FORMATO LEÓN"
   - Botón "Crear gráfico desde selección"
   - Dropdown "Gráfico activo" con los gráficos de la hoja
   - 4 secciones colapsables
   - Barra inferior con Aplicar + Copiar + Inspector
4. Crear un gráfico nuevo → debería aparecer en el dropdown.
5. Hacer click en un swatch → debería abrirse el popup de paleta.
6. Cambiar arquetipo → el ícono seleccionado se resalta en marrón.
7. Click en "Inspector" → debería abrirse una ventana aparte con el reporte.

## Próximos pasos

- **Paso 3** — "Destacar puntos" (nueva sección colapsable): checklist de puntos
  por serie + trama diagonal + etiqueta/color individual.
- **Paso 4** — "Reglas de etiquetado" (nueva sección): opciones dinámicas según
  frecuencia detectada ("Cada enero", "Cada Q1", "Máx y mín", etc.).
- **Paso 5** — Vista previa en vivo + Deshacer con UndoHistory.
- **Paso 6** — Presets JSON.
