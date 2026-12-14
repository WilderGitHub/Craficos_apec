using ExcelDna.Integration;

namespace GraficosProAddIn;

/// <summary>
/// Ciclo de vida del add-in. Excel-DNA invoca AutoOpen al cargar el .xll
/// y AutoClose al cerrar Excel. Usamos esto para limpieza de recursos.
/// </summary>
public class AddIn : IExcelAddIn
{
    public void AutoOpen()
    {
        // Reservado para futura inicialización
        // (por ejemplo, cargar presets de %APPDATA%).
    }

    public void AutoClose()
    {
        try
        {
            TaskPaneManager.CerrarPanel();
        }
        catch
        {
            // Durante el cierre de Excel, algunas interfaces COM
            // pueden estar en estado inválido. Ignorar en silencio.
        }
    }
}
