using System.Collections.Generic;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Excel = Microsoft.Office.Interop.Excel;

namespace GraficosProAddIn;

/// <summary>
/// Administra el panel lateral. Mantiene UN panel por VENTANA de Excel
/// (identificada por su Hwnd), para que podás tener el panel abierto
/// en varios libros simultáneamente.
/// </summary>
public static class TaskPaneManager
{
    // Hwnd de la ventana → su CustomTaskPane
    private static readonly Dictionary<int, CustomTaskPane> _paneles = new();

    // Hwnd de la ventana → el control (ChartPanelControl) que vive dentro de su panel
    private static readonly Dictionary<int, ChartPanelControl> _controles = new();

    /// <summary>
    /// Devuelve el panel de la ventana de Excel activa, o null si no se ha creado
    /// (o ya fue descartado). Lo usa ChartPanelHub para enrutar las acciones del ribbon.
    /// </summary>
    public static ChartPanelControl? PanelDeVentanaActiva()
    {
        // Se llama cada 0,5 s desde el panel: el objeto Window se libera al terminar.
        Excel.Window? ventana = null;
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            ventana = app.ActiveWindow;
            int hwnd = ventana?.Hwnd ?? 0;
            return _controles.TryGetValue(hwnd, out var c) && !c.IsDisposed ? c : null;
        }
        catch
        {
            return null;
        }
        finally
        {
            ChartContextService.LiberarCom(ventana);
        }
    }

    public static void AlternarPanel()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var window = app.ActiveWindow;
        int hwnd = window?.Hwnd ?? 0;

        // Si ya hay un panel para esta ventana, alternar su visibilidad
        if (_paneles.TryGetValue(hwnd, out var panelExistente))
        {
            try
            {
                panelExistente.Visible = !panelExistente.Visible;
                return;
            }
            catch
            {
                // Panel corrupto (p. ej. ventana cerrada) — lo descartamos y creamos uno nuevo
                _paneles.Remove(hwnd);
                _controles.Remove(hwnd);
            }
        }

        // Crear nuevo panel asociado a la ventana activa
        var control = new ChartPanelControl();
        CustomTaskPane panel;
        try
        {
            panel = CustomTaskPaneFactory.CreateCustomTaskPane(control, "Gráficos APEC", window);
        }
        catch
        {
            // Fallback: sin ventana específica (Excel decide)
            panel = CustomTaskPaneFactory.CreateCustomTaskPane(control, "Gráficos APEC");
        }
        panel.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
        panel.Width = 380;
        panel.Visible = true;
        _paneles[hwnd] = panel;
        _controles[hwnd] = control;
    }

    /// <summary>
    /// Cierra todos los paneles. Invocado por AddIn.AutoClose al apagar Excel.
    /// </summary>
    public static void CerrarPanel()
    {
        foreach (var kv in _paneles)
        {
            try { kv.Value.Visible = false; }
            catch { /* Excel cerrándose */ }
        }
        _paneles.Clear();
        _controles.Clear();
    }
}
