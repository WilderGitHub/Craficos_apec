using System;
using System.Collections.Generic;
using System.Globalization;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace GraficosProAddIn;

/// <summary>
/// Lee información del gráfico activo de Excel y la convierte a
/// modelos propios (SerieConfig, etc.). No modifica nada del gráfico.
/// </summary>
public static class ChartReader
{
    /// <summary>
    /// true si la serie está oculta por el filtro de series de Excel (Series.IsFiltered, Excel 2013+).
    /// Se usa dynamic porque la API tipada de Interop no siempre la expone.
    /// </summary>
    internal static bool EstaFiltrada(Excel.Series s)
        => SafeCom.Read(() => (bool)((dynamic)s).IsFiltered, false);

    /// <summary>Oculta (true) o muestra (false) la serie en el gráfico.</summary>
    internal static void PonerFiltrada(Excel.Series s, bool filtrada)
    {
        SafeCom.Run(() =>
        {
            dynamic d = s;
            d.IsFiltered = filtrada;
        });
    }

    public static (bool Exito, string Mensaje, List<SerieConfig> Series) LeerSeriesGraficoActivo()
    {
        var lista = new List<SerieConfig>();
        var app = (Excel.Application)ExcelDnaUtil.Application;
        Excel.Chart? chart = app.ActiveChart;

        if (chart == null)
            return (false, "Haz clic sobre un gráfico para leer sus series.", lista);

        // Dedupear por nombre: una serie puede estar duplicada entre
        // SeriesCollection(Chart) y la de algún ChartGroup cuando el gráfico
        // combina tipos (columnas apiladas + línea, por ejemplo).
        var nombresVistos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void AgregarSerie(Excel.Series s, int indiceOriginal)
        {
            string nombre = SafeCom.Read(() => s.Name, $"Serie {indiceOriginal}");
            if (nombresVistos.Contains(nombre)) return;
            nombresVistos.Add(nombre);

            Excel.XlChartType tipo = SafeCom.Read(() => s.ChartType, Excel.XlChartType.xlLine);
            bool sec = SafeCom.Read(() => s.AxisGroup == Excel.XlAxisGroup.xlSecondary, false);

            RolSerie rol = DetectarRolDesdeSerie(s, tipo, nombre);
            int? colorOle = DetectarColorActualOle(s, rol);
            var match = LeonPalette.BuscarExactoPorOle(colorOle);

            int ordenVisual = lista.Count + 1;

            // Color default: para serie Total, siempre NEGRO (el usuario puede
            // cambiar desde el swatch). Para el resto, lo detectado del gráfico
            // o un color de paleta por índice.
            string nombreColor;
            if (rol == RolSerie.TotalLineaMarcador || rol == RolSerie.TotalDiamanteSinLinea)
                nombreColor = LeonPalette.Negro.Nombre;
            else
                nombreColor = match?.Nombre ?? LeonPalette.ObtenerPorIndice(ordenVisual - 1).Nombre;

            lista.Add(new SerieConfig
            {
                IndiceOriginal = indiceOriginal,
                Nombre = nombre,
                Rol = rol,
                ColorNombre = nombreColor,
                EjeSecundario = sec,
                OrdenVisual = ordenVisual,
                Oculta = EstaFiltrada(s)
            });
        }

        // Contadores de diagnóstico (ayudan a identificar cuál método captura qué).
        int cntSC = 0, cntFSC = 0, cntCG = 0;

        // 1. FullSeriesCollection (Excel 2013+) via dynamic.
        //    Captura series "ocultas" del filtro del gráfico que SeriesCollection
        //    normal omite. Usamos dynamic porque la typed API de Interop no la expone.
        try
        {
            dynamic chartDyn = chart;
            dynamic fsc = chartDyn.FullSeriesCollection();
            int fc = (int)fsc.Count;
            cntFSC = fc;
            for (int i = 1; i <= fc; i++)
            {
                try
                {
                    dynamic sDyn = fsc.Item(i);
                    Excel.Series s = (Excel.Series)sDyn;
                    AgregarSerie(s, i);
                }
                catch { }
            }
        }
        catch { /* FullSeriesCollection no disponible en esta versión */ }

        // 2. SeriesCollection directa (fallback / complemento)
        try
        {
            var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
            int total = SafeCom.Read(() => seriesCol.Count, 0);
            cntSC = total;
            for (int i = 1; i <= total; i++)
            {
                Excel.Series? s = SafeCom.Read<Excel.Series?>(() => seriesCol.Item(i), null);
                if (s != null) AgregarSerie(s, i);
            }
        }
        catch { }

        // 3. Fallback adicional: iterar por ChartGroups
        try
        {
            var grupos = (Excel.ChartGroups)chart.ChartGroups();
            int grpTotal = SafeCom.Read(() => grupos.Count, 0);
            for (int g = 1; g <= grpTotal; g++)
            {
                try
                {
                    var grp = (Excel.ChartGroup)chart.ChartGroups(g);
                    var seriesGrp = (Excel.SeriesCollection)grp.SeriesCollection();
                    int grpSeries = SafeCom.Read(() => seriesGrp.Count, 0);
                    cntCG += grpSeries;
                    for (int i = 1; i <= grpSeries; i++)
                    {
                        Excel.Series? s = SafeCom.Read<Excel.Series?>(() => seriesGrp.Item(i), null);
                        if (s != null) AgregarSerie(s, 1000 + lista.Count);
                    }
                }
                catch { }
            }
        }
        catch { }

        // Mensaje con diagnóstico para identificar qué método detecta qué.
        string diag = $" [SC={cntSC} · FSC={cntFSC} · CG={cntCG}]";
        return (true, $"Leídas {lista.Count} serie(s) del gráfico activo.{diag}", lista);
    }

    public static List<SerieConfig> ConstruirConfiguracionPorArquetipo(
        Excel.Chart chart, ArquetipoGrafico arquetipo)
    {
        // Primero leemos TODAS las series del gráfico (usando el método robusto
        // con fallback de ChartGroups, para capturar las que estén en grupos
        // separados como "Otros" en gráficos combinados apiladas+línea).
        var (_, _, todasSeries) = LeerSeriesGraficoActivo();
        if (todasSeries.Count == 0) return new List<SerieConfig>();

        // Reutilizamos la detección de "serie total" por nombre/suma, sobre la
        // SeriesCollection normal (que es la que usa índices consistentes con
        // Aplicar). Si el total está en otro grupo se detecta por nombre abajo.
        int indiceTotalSC = -1;
        string? nombreTotal = null;
        try
        {
            var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
            indiceTotalSC = DetectarIndiceSerieTotal(seriesCol);
            if (indiceTotalSC >= 1 && indiceTotalSC <= seriesCol.Count)
                nombreTotal = SafeCom.Read(() => seriesCol.Item(indiceTotalSC).Name, null);
        }
        catch { }

        // Si no se detectó por SeriesCollection directa, buscar por nombre en
        // la lista completa (p. ej. "Cuenta Corriente" o "Total" en cualquier grupo).
        if (string.IsNullOrEmpty(nombreTotal))
        {
            string[] claves = { "total", "saldo", "neto", "cuenta corriente", "resultado" };
            foreach (var s in todasSeries)
            {
                foreach (var k in claves)
                {
                    if (s.Nombre.IndexOf(k, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        nombreTotal = s.Nombre;
                        break;
                    }
                }
                if (!string.IsNullOrEmpty(nombreTotal)) break;
            }
        }

        int total = todasSeries.Count;
        var resultado = new List<SerieConfig>();

        for (int visualIdx = 0; visualIdx < total; visualIdx++)
        {
            var sOrig = todasSeries[visualIdx];
            string nombre = sOrig.Nombre;
            bool esElTotal = !string.IsNullOrEmpty(nombreTotal)
                             && string.Equals(nombre, nombreTotal, StringComparison.OrdinalIgnoreCase);
            bool esSecundario = sOrig.EjeSecundario
                                || nombre.IndexOf("eje der", StringComparison.OrdinalIgnoreCase) >= 0;

            RolSerie rol = arquetipo switch
            {
                ArquetipoGrafico.LineasTendencia => RolSerie.Linea,
                ArquetipoGrafico.LineasConMarcadores =>
                    nombre.IndexOf("bolivia", StringComparison.OrdinalIgnoreCase) >= 0 && total > 1
                        ? RolSerie.LineaPunteadaRef
                        : RolSerie.LineaMarcador,
                ArquetipoGrafico.PanelIndividual => RolSerie.LineaMarcador,
                ArquetipoGrafico.ColumnasAgrupadas => RolSerie.ColumnaAgrupada,
                ArquetipoGrafico.ColumnasApiladasMasTotal =>
                    esElTotal && total > 1
                        ? RolSerie.TotalLineaMarcador
                        : RolSerie.ColumnaApilada,
                ArquetipoGrafico.BarrasHorizontales => RolSerie.BarraHorizontal,
                ArquetipoGrafico.AreaMasLineas => (visualIdx == 0 && total > 1) ? RolSerie.Area : RolSerie.Linea,
                _ => RolSerie.Linea
            };

            // Color: por defecto por índice de paleta, salvo casos especiales:
            //  - Línea punteada de referencia → Verde Bolivia
            //  - Serie Total (línea/diamante) → Negro (resaltado sobre apiladas de colores)
            ColorInstitucional color;
            if (rol == RolSerie.LineaPunteadaRef)
                color = LeonPalette.VerdeBolivia;
            else if (rol == RolSerie.TotalLineaMarcador || rol == RolSerie.TotalDiamanteSinLinea)
                color = LeonPalette.Negro;
            else
                color = LeonPalette.ObtenerPorIndice(visualIdx);

            resultado.Add(new SerieConfig
            {
                IndiceOriginal = sOrig.IndiceOriginal,
                Nombre = nombre,
                Rol = rol,
                ColorNombre = color.Nombre,
                EjeSecundario = esSecundario && total > 1 && arquetipo != ArquetipoGrafico.BarrasHorizontales,
                OrdenVisual = visualIdx + 1,
                Oculta = sOrig.Oculta
            });
        }

        return resultado;
    }

    public static RolSerie DetectarRolDesdeSerie(Excel.Series s, Excel.XlChartType tipo, string nombre)
    {
        if (tipo == Excel.XlChartType.xlColumnStacked) return RolSerie.ColumnaApilada;
        if (tipo == Excel.XlChartType.xlColumnClustered) return RolSerie.ColumnaAgrupada;
        if (tipo == Excel.XlChartType.xlBarClustered || tipo == Excel.XlChartType.xlBarStacked)
            return RolSerie.BarraHorizontal;
        if (tipo == Excel.XlChartType.xlArea || tipo == Excel.XlChartType.xlAreaStacked)
            return RolSerie.Area;

        bool sinLinea = SafeCom.Read(() => s.Format.Line.Visible == Office.MsoTriState.msoFalse, false);
        if (sinLinea) return RolSerie.TotalDiamanteSinLinea;

        bool punteada = SafeCom.Read(() => s.Format.Line.DashStyle != Office.MsoLineDashStyle.msoLineSolid, false);
        if (punteada) return RolSerie.LineaPunteadaRef;

        bool conMarcador = tipo == Excel.XlChartType.xlLineMarkers
                           || tipo == Excel.XlChartType.xlLineMarkersStacked
                           || SafeCom.Read(() => s.MarkerStyle != Excel.XlMarkerStyle.xlMarkerStyleNone, false);

        // IMPORTANTE: NO detectamos automáticamente como "Total" por nombre.
        // El usuario marca explícitamente con el checkbox "T" en la fila de la serie.
        // Así no hay falsos positivos ni dependencia de que la serie se llame
        // de una forma concreta.

        return conMarcador ? RolSerie.LineaMarcador : RolSerie.Linea;
    }

    public static int? DetectarColorActualOle(Excel.Series s, RolSerie rol)
    {
        bool usaRelleno = rol is RolSerie.ColumnaAgrupada or RolSerie.ColumnaApilada
                                 or RolSerie.BarraHorizontal or RolSerie.Area;
        if (usaRelleno)
        {
            return SafeCom.Read<int?>(() =>
                Convert.ToInt32((object?)s.Format.Fill.ForeColor.RGB, CultureInfo.InvariantCulture), null);
        }
        return SafeCom.Read<int?>(() =>
            Convert.ToInt32((object?)s.Format.Line.ForeColor.RGB, CultureInfo.InvariantCulture), null);
    }

    public static int DetectarIndiceSerieTotal(Excel.SeriesCollection seriesCol)
    {
        int total = seriesCol.Count;
        if (total < 2) return -1;

        string[] claves = { "total", "saldo", "neto", "cuenta corriente", "resultado" };
        for (int i = 1; i <= total; i++)
        {
            string nombre = SafeCom.Read(() => seriesCol.Item(i).Name, "");
            foreach (var k in claves)
                if (nombre.IndexOf(k, StringComparison.OrdinalIgnoreCase) >= 0)
                    return i;
        }

        var vectores = new List<double[]?>();
        for (int i = 1; i <= total; i++)
            vectores.Add(LeerVectorNumerico(seriesCol.Item(i)));

        int len = int.MaxValue;
        foreach (var v in vectores)
            if (v != null && v.Length < len) len = v.Length;
        if (len == int.MaxValue || len == 0) return total;

        for (int candidato = 0; candidato < total; candidato++)
        {
            var vecCand = vectores[candidato];
            if (vecCand == null) continue;

            bool coincide = true;
            for (int p = 0; p < len; p++)
            {
                double sumaOtros = 0;
                for (int j = 0; j < total; j++)
                {
                    if (j == candidato || vectores[j] == null) continue;
                    sumaOtros += vectores[j]![p];
                }
                double tol = Math.Max(0.05, Math.Abs(vecCand[p]) * 0.01);
                if (Math.Abs(vecCand[p] - sumaOtros) > tol)
                {
                    coincide = false;
                    break;
                }
            }
            if (coincide) return candidato + 1;
        }

        return total;
    }

    public static double[]? LeerVectorNumerico(Excel.Series s)
    {
        object? raw = SafeCom.Read<object?>(() => s.Values, null);
        if (raw is not Array arr || arr.Length == 0) return null;

        var lista = new List<double>(arr.Length);
        foreach (var item in arr)
        {
            if (item is double d) lista.Add(d);
            else if (item is int n) lista.Add(n);
            else if (item == null) lista.Add(0);
            else return null;
        }
        return lista.ToArray();
    }

    /// <summary>
    /// Lee las categorías del eje X de una serie (XValues) como array raw,
    /// listo para pasárselo al FrequencyDetector.
    /// </summary>
    public static object? LeerXValues(Excel.Series s)
        => SafeCom.Read<object?>(() => s.XValues, null);
}
