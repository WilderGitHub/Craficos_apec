using System;

namespace GraficosProAddIn;

/// <summary>
/// Envoltorios defensivos para llamadas COM de Excel.
/// Las APIs de Interop pueden lanzar excepciones aleatorias cuando
/// una propiedad no aplica al contexto (ej. eje secundario inexistente).
/// </summary>
public static class SafeCom
{
    public static T Read<T>(Func<T> accion, T valorPorDefecto)
    {
        try { return accion(); }
        catch { return valorPorDefecto; }
    }

    public static void Run(Action accion)
    {
        try { accion(); }
        catch { /* ignorado deliberadamente */ }
    }
}
