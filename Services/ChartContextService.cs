using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace GraficosProAddIn;

/// <summary>
/// Lista los gráficos de la hoja activa y permite activarlos sin que el
/// usuario tenga que clickearlos en el gráfico mismo. Esto resuelve el
/// problema de las series pequeñas difíciles de seleccionar.
/// </summary>
public sealed class ChartContextService
{
    public sealed class GraficoItem
    {
        public string Nombre { get; set; } = string.Empty;
        public string NombreHoja { get; set; } = string.Empty;
        public int IndiceEnHoja { get; set; }

        public override string ToString() =>
            string.IsNullOrEmpty(NombreHoja) ? Nombre : $"{Nombre} · {NombreHoja}";
    }

    /// <summary>
    /// Devuelve todos los ChartObject de la hoja activa, en orden de aparición.
    /// </summary>
    public List<GraficoItem> ListarGraficosHojaActiva()
    {
        var lista = new List<GraficoItem>();
        var app = (Excel.Application)ExcelDnaUtil.Application;
        if (app.ActiveSheet is not Excel.Worksheet ws) return lista;

        string nombreHoja = SafeCom.Read(() => ws.Name, "Hoja");
        var chartObjects = SafeCom.Read<Excel.ChartObjects?>(
            () => (Excel.ChartObjects)ws.ChartObjects(), null);
        if (chartObjects == null) return lista;

        int total = SafeCom.Read(() => chartObjects.Count, 0);
        for (int i = 1; i <= total; i++)
        {
            var co = SafeCom.Read<Excel.ChartObject?>(
                () => (Excel.ChartObject)chartObjects.Item(i), null);
            if (co == null) continue;

            string nombre = SafeCom.Read(() => co.Name, $"Chart {i}");
            lista.Add(new GraficoItem
            {
                Nombre = nombre,
                NombreHoja = nombreHoja,
                IndiceEnHoja = i
            });
        }

        return lista;
    }

    /// <summary>
    /// Devuelve (hoja, nombre) del gráfico incrustado que está activo/seleccionado en Excel,
    /// o null si no hay ninguno (por ejemplo, si hay celdas seleccionadas) o si Excel está
    /// ocupado (edición de celda, diálogo abierto...).
    /// </summary>
    public (string Hoja, string Nombre)? ObtenerGraficoActivoIncrustado()
    {
        // Se consulta cada 0,5 s desde el panel: cada objeto COM obtenido se libera al terminar
        // (una liberación por cada adquisición, así no afecta a otras referencias).
        Excel.Chart? chart = null;
        object? padre = null;
        object? hoja = null;
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            chart = app.ActiveChart;
            if (chart == null) return null;

            padre = chart.Parent;
            if (padre is not Excel.ChartObject co) return null;

            string nombre = co.Name;
            hoja = co.Parent;
            string nombreHoja = ((Excel.Worksheet)hoja).Name;
            return (nombreHoja, nombre);
        }
        catch
        {
            return null;
        }
        finally
        {
            LiberarCom(hoja);
            LiberarCom(padre);
            LiberarCom(chart);
        }
    }

    internal static void LiberarCom(object? o)
    {
        try
        {
            if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o);
        }
        catch
        {
            // ya liberado: nada que hacer
        }
    }

    /// <summary>
    /// Activa el gráfico indicado (equivale a clickearlo) y lo devuelve.
    /// </summary>
    public Excel.Chart? ActivarGrafico(GraficoItem item)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        if (app.ActiveSheet is not Excel.Worksheet ws) return null;

        try
        {
            var chartObjects = (Excel.ChartObjects)ws.ChartObjects();
            var co = (Excel.ChartObject)chartObjects.Item(item.IndiceEnHoja);
            co.Select();
            return co.Chart;
        }
        catch
        {
            return null;
        }
    }
}
