using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace GraficosProAddIn;

/// <summary>
/// Fachada estática que mantiene la API pública que consume el panel UI.
/// Delega en ChartReader y ChartStyleApplier. No contiene lógica propia.
/// Esto permite reescribir internamente los services sin romper el panel.
/// </summary>
public static class ChartEngine
{
    private const double PuntosPorCm = 72.0 / 2.54;

    public static string[] NombresArquetipos => new[]
    {
        "1. Líneas de tendencia (1 o 2 ejes)",
        "2. Líneas con marcadores / Comparativo",
        "3. Panel individual (1 serie + título)",
        "4. Columnas agrupadas",
        "5. Columnas apiladas + Total",
        "6. Barras horizontales",
        "7. Área base + Líneas"
    };

    public static string[] NombresRoles => new[]
    {
        "Línea",
        "Línea c/marcador",
        "Ref. punteada",
        "Columna",
        "Columna apilada",
        "Total (línea)",
        "Total (diamante)",
        "Barra horizontal",
        "Área"
    };

    public static string RolATexto(RolSerie rol) => rol switch
    {
        RolSerie.Linea => "Línea",
        RolSerie.LineaMarcador => "Línea c/marcador",
        RolSerie.LineaPunteadaRef => "Ref. punteada",
        RolSerie.ColumnaAgrupada => "Columna",
        RolSerie.ColumnaApilada => "Columna apilada",
        RolSerie.TotalLineaMarcador => "Total (línea)",
        RolSerie.TotalDiamanteSinLinea => "Total (diamante)",
        RolSerie.BarraHorizontal => "Barra horizontal",
        RolSerie.Area => "Área",
        _ => "Línea"
    };

    public static RolSerie TextoARol(string? texto) => texto switch
    {
        "Línea" => RolSerie.Linea,
        "Línea c/marcador" => RolSerie.LineaMarcador,
        "Ref. punteada" => RolSerie.LineaPunteadaRef,
        "Columna" => RolSerie.ColumnaAgrupada,
        "Columna apilada" => RolSerie.ColumnaApilada,
        "Total (línea)" => RolSerie.TotalLineaMarcador,
        "Total (diamante)" => RolSerie.TotalDiamanteSinLinea,
        "Barra horizontal" => RolSerie.BarraHorizontal,
        "Área" => RolSerie.Area,
        _ => RolSerie.Linea
    };

    public static (bool Exito, string Mensaje) CrearGraficoDesdeSeleccion(OpcionesFormatoLeon opciones)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        if (app.ActiveSheet is not Excel.Worksheet ws)
            return (false, "Abre una hoja de cálculo con datos antes de crear un gráfico.");

        if (app.Selection is not Excel.Range rango)
            return (false, "Selecciona primero el rango de celdas (fechas/categorías y series) en la hoja.");

        double totalCeldas = Convert.ToDouble(rango.Cells.CountLarge, CultureInfo.InvariantCulture);
        if (totalCeldas < 2)
            return (false, "Selecciona al menos dos celdas (encabezados y valores) para crear el gráfico.");

        bool prevUpdating = app.ScreenUpdating;
        app.ScreenUpdating = false;
        try
        {
            double left = Convert.ToDouble(rango.Left, CultureInfo.InvariantCulture)
                          + Convert.ToDouble(rango.Width, CultureInfo.InvariantCulture) + 24.0;
            double top = Convert.ToDouble(rango.Top, CultureInfo.InvariantCulture);
            double anchoPts = (opciones.AplicarDimensiones ? opciones.AnchoCm : 21.5) * PuntosPorCm;
            double altoPts = (opciones.AplicarDimensiones ? opciones.AltoCm : 11.5) * PuntosPorCm;

            var chartObjects = (Excel.ChartObjects)ws.ChartObjects();
            Excel.ChartObject co = chartObjects.Add(left, top, anchoPts, altoPts);
            Excel.Chart chart = co.Chart;

            chart.ChartType = ChartStyleApplier.TipoBaseDeArquetipo(opciones.Arquetipo);
            chart.SetSourceData(rango);
            co.Select();

            var seriesAuto = ChartReader.ConstruirConfiguracionPorArquetipo(chart, opciones.Arquetipo);
            ChartStyleApplier.Aplicar(chart, opciones, seriesAuto, respetarTamanoActual: true);

            return (true, $"Gráfico creado ({seriesAuto.Count} serie/s) con Formato León.");
        }
        finally
        {
            app.ScreenUpdating = prevUpdating;
        }
    }

    /// <summary>
    /// Lee del gráfico activo las opciones básicas que el panel debe reflejar al cambiar
    /// de gráfico: leyenda, fondo y orientación de las etiquetas del eje X
    /// (null si no se pudo leer). Así el panel muestra lo que el gráfico YA tiene y no
    /// lo modifica hasta que el usuario cambia algo.
    /// </summary>
    public static (bool? Leyenda, TipoFondo? Fondo, OrientacionEjeX? Orientacion) LeerOpcionesBasicasGraficoActivo()
    {
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var chart = app.ActiveChart;
            if (chart == null) return (null, null, null);

            bool? leyenda = SafeCom.Read<bool?>(() => chart.HasLegend, null);

            TipoFondo? fondo = SafeCom.Read<TipoFondo?>(() =>
            {
                // MsoTriState: 0 = msoFalse (sin relleno)
                int visible = Convert.ToInt32((object)chart.ChartArea.Format.Fill.Visible,
                    CultureInfo.InvariantCulture);
                if (visible == 0) return TipoFondo.Transparente;

                int ole = Convert.ToInt32((object)chart.ChartArea.Format.Fill.ForeColor.RGB,
                    CultureInfo.InvariantCulture);
                var c = System.Drawing.ColorTranslator.FromOle(ole);
                if (c.R == 255 && c.G == 255 && c.B == 255) return TipoFondo.Blanco;
                return TipoFondo.PiedraClara;
            }, null);

            OrientacionEjeX? orientacion = SafeCom.Read<OrientacionEjeX?>(() =>
            {
                var ejeX = (Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary);
                dynamic tl = ejeX.TickLabels;
                int o = Convert.ToInt32((object)tl.Orientation, CultureInfo.InvariantCulture);
                // XlTickLabelOrientation: -4128 horizontal, -4171 hacia arriba, -4170 hacia abajo,
                // -4166 vertical, -4105 automática; o un ángulo en grados (-90..90)
                if (o == 0 || o == -4128) return OrientacionEjeX.Horizontal;
                if (o == 90 || o == -90 || o == -4171 || o == -4170 || o == -4166) return OrientacionEjeX.Vertical;
                return OrientacionEjeX.Automatica;      // automática o inclinada
            }, null);

            return (leyenda, fondo, orientacion);
        }
        catch
        {
            return (null, null, null);
        }
    }

    /// <summary>
    /// Tamaño de fuente (pt) real de las etiquetas del eje X del gráfico activo
    /// (null si no se pudo leer). El panel lo muestra al seleccionar el gráfico.
    /// </summary>
    public static float? LeerFuenteEjesGraficoActivo()
    {
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var chart = app.ActiveChart;
            if (chart == null) return null;

            return SafeCom.Read<float?>(() =>
            {
                var ejeX = (Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary);
                dynamic tl = ejeX.TickLabels;
                float f = Convert.ToSingle((object)tl.Font.Size, CultureInfo.InvariantCulture);
                return f > 0 ? f : (float?)null;
            }, null);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Tamaño de fuente (pt) que corresponde al gráfico activo en modo automático,
    /// o null si no hay gráfico activo. Lo usa el panel para mostrar el valor calculado.
    /// </summary>
    public static float? CalcularFuenteAutoGraficoActivo()
    {
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var chart = app.ActiveChart;
            return chart == null ? null : ChartStyleApplier.CalcularFuenteAuto(chart);
        }
        catch
        {
            return null;
        }
    }

    public static (bool Exito, string Mensaje, List<SerieConfig> Series) LeerSeriesGraficoActivo()
        => ChartReader.LeerSeriesGraficoActivo();

    public static (bool Exito, string Mensaje, List<SerieConfig> Series) AplicarFormatoLeonAGraficoActivo(
        OpcionesFormatoLeon opciones,
        List<SerieConfig>? seriesPersonalizadas,
        List<LabelingRule>? reglasEtiquetado = null,
        List<PointHighlight>? puntosDestacados = null,
        Dictionary<string, EstiloEtiqueta>? estilosEtiqueta = null)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        Excel.Chart? chart = app.ActiveChart;

        if (chart == null)
            return (false, "Primero selecciona un gráfico en Excel.", new List<SerieConfig>());

        bool prevUpdating = app.ScreenUpdating;
        app.ScreenUpdating = false;
        try
        {
            var series = (seriesPersonalizadas != null && seriesPersonalizadas.Count > 0)
                ? seriesPersonalizadas
                : ChartReader.ConstruirConfiguracionPorArquetipo(chart, opciones.Arquetipo);

            ChartStyleApplier.Aplicar(chart, opciones, series,
                respetarTamanoActual: !opciones.AplicarDimensiones);

            // SIEMPRE invocar: la función limpia etiquetas/destacados previos al inicio.
            // Si las listas están vacías (ej. regla "Ninguna"), queda todo limpio.
            float fuenteEjes = ChartStyleApplier.FuenteEfectiva(chart, opciones);
            var nombresTotal = series
                .Where(x => x.Rol == RolSerie.TotalLineaMarcador || x.Rol == RolSerie.TotalDiamanteSinLinea)
                .Select(x => x.Nombre)
                .ToList();
            int etiquetadosCount = ChartStyleApplier.AplicarDestacadosYReglas(chart,
                reglasEtiquetado ?? new List<LabelingRule>(),
                puntosDestacados ?? new List<PointHighlight>(),
                opciones.PosicionEtiquetas,
                ChartStyleApplier.FuenteEtiquetas(fuenteEjes),
                estilosEtiqueta,
                nombresTotal);

            bool hayReglas = reglasEtiquetado != null && reglasEtiquetado.Count > 0;
            bool hayDestacados = puntosDestacados != null && puntosDestacados.Count > 0;
            string extra = (hayReglas || hayDestacados)
                ? $" · {etiquetadosCount} punto(s) etiquetado(s)"
                : "";
            return (true, $"Formato León aplicado a {series.Count} serie(s){extra}.", series);
        }
        finally
        {
            app.ScreenUpdating = prevUpdating;
        }
    }

    /// <summary>
    /// Lee las etiquetas del eje X de una serie específica del gráfico activo.
    /// Útil para la sección "Destacar puntos" que muestra un checklist con esas etiquetas.
    /// </summary>
    public static (List<string> Etiquetas, FrecuenciaSerie Frecuencia) LeerPuntosYFrecuenciaDeSerie(
        string nombreSerie)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var chart = app.ActiveChart;
        if (chart == null) return (new List<string>(), FrecuenciaSerie.Desconocida);

        var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
        for (int i = 1; i <= seriesCol.Count; i++)
        {
            var s = seriesCol.Item(i);
            string n = SafeCom.Read(() => s.Name, "");
            if (!string.Equals(n, nombreSerie, StringComparison.OrdinalIgnoreCase)) continue;

            var xValues = ChartReader.LeerXValues(s);
            var ctx = FrequencyDetector.Detectar(xValues);

            // XValues puede devolver más entradas que puntos reales del gráfico
            // (si la columna de origen tiene celdas vacías al final).
            // Limitamos al Points.Count real para mostrar solo los puntos que
            // efectivamente están en el gráfico.
            int puntosReales = SafeCom.Read(() => ((Excel.Points)s.Points()).Count, ctx.Etiquetas.Count);
            if (puntosReales < ctx.Etiquetas.Count)
            {
                ctx.Etiquetas.RemoveRange(puntosReales, ctx.Etiquetas.Count - puntosReales);
                ctx.Fechas.RemoveRange(puntosReales, ctx.Fechas.Count - puntosReales);
            }

            return (ctx.Etiquetas, ctx.Frecuencia);
        }
        return (new List<string>(), FrecuenciaSerie.Desconocida);
    }

    public static (bool Exito, string Mensaje) CopiarGraficoComoImagenImpresora()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        Excel.Chart? chart = app.ActiveChart;

        if (chart == null)
            return (false, "Selecciona un gráfico antes de copiarlo como imagen.");

        if (chart.Parent is Excel.ChartObject co)
        {
            co.CopyPicture(
                Excel.XlPictureAppearance.xlPrinter,
                Excel.XlCopyPictureFormat.xlPicture);
        }
        else
        {
            chart.CopyPicture(
                Excel.XlPictureAppearance.xlPrinter,
                Excel.XlCopyPictureFormat.xlPicture,
                Excel.XlPictureAppearance.xlPrinter);
        }

        return (true, "Imagen vectorial (como impresora) copiada. Pégala con Ctrl+V en PowerPoint o Word.");
    }

    /// <summary>
    /// Aplicación rápida del Formato León con opciones por defecto.
    /// Usada por el botón "Formato Rápido" del ribbon, sin pasar por el panel.
    /// Reemplaza la antigua clase ChartFormatter (ya eliminada).
    /// </summary>
    public static (bool Exito, string Mensaje) FormatoRapidoConDefaults()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        if (app.ActiveChart == null)
            return (false, "Primero haz clic sobre un gráfico.");

        var opciones = new OpcionesFormatoLeon();
        var (ok, msg, _) = AplicarFormatoLeonAGraficoActivo(opciones, null);
        return (ok, msg);
    }

    // Expuesto para el futuro panel refactorizado que necesita calcular series por arquetipo
    public static List<SerieConfig> ConstruirConfiguracionPorArquetipo(
        Excel.Chart chart, ArquetipoGrafico arquetipo)
        => ChartReader.ConstruirConfiguracionPorArquetipo(chart, arquetipo);

    /// <summary>
    /// Reconstruye los roles de las series del gráfico activo según el arquetipo dado.
    /// Lo usa el panel cuando el usuario cambia el ícono de arquetipo: así cada
    /// serie toma el ChartType correcto al pulsar Aplicar (línea → columna, etc.).
    /// No modifica el gráfico; solo devuelve la nueva config para que el panel
    /// la muestre en el grid y luego la pase a Aplicar.
    /// </summary>
    public static (bool Exito, string Mensaje, List<SerieConfig> Series) ReconstruirSeriesPorArquetipo(
        ArquetipoGrafico arquetipo)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var chart = app.ActiveChart;
        if (chart == null)
            return (false, "Elegí primero un gráfico activo del dropdown.", new List<SerieConfig>());

        var series = ChartReader.ConstruirConfiguracionPorArquetipo(chart, arquetipo);
        return (true, $"Roles reconfigurados ({series.Count} serie/s).", series);
    }
}
