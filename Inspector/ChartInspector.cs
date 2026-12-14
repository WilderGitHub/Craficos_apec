using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace GraficosProAddIn;

public sealed class ResultadoInspeccion
{
    public bool Exito { get; set; }
    public string Resumen { get; set; } = string.Empty;
    public string ReporteTexto { get; set; } = string.Empty;
    public int GraficosAnalizados { get; set; }
    public List<string> Alertas { get; } = new();
}

public static class ChartInspector
{
    private const double PuntosPorCm = 72.0 / 2.54;
    private const int MaxPuntosParaDetalle = 180;
    private static readonly CultureInfo CulturaEs = new("es-ES");
    private static readonly Regex RegexPareceFecha = new(
        @"^(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2})$",
        RegexOptions.Compiled);

    public static ResultadoInspeccion InspeccionarGraficoActivo()
    {
        var res = new ResultadoInspeccion();
        var app = (Excel.Application)ExcelDnaUtil.Application;
        Excel.Chart? chart = app.ActiveChart;

        if (chart == null)
        {
            res.Exito = false;
            res.Resumen = "No hay ningún gráfico seleccionado.";
            res.ReporteTexto = "Haz clic sobre un gráfico en Excel y vuelve a pulsar 'Leer gráfico seleccionado'.";
            return res;
        }

        var sb = new StringBuilder();
        string nombreHoja = LeerSeguro<string>(() => ((Excel.Worksheet)app.ActiveSheet).Name, "Hoja activa");
        string resumenCorto = InspeccionarGrafico(chart, sb, res.Alertas, nombreHoja, 1);

        res.Exito = true;
        res.GraficosAnalizados = 1;
        res.Resumen = resumenCorto;
        res.ReporteTexto = sb.ToString();
        return res;
    }

    public static ResultadoInspeccion InspeccionarLibroActivo()
    {
        var res = new ResultadoInspeccion();
        var app = (Excel.Application)ExcelDnaUtil.Application;
        Excel.Workbook? wb = app.ActiveWorkbook;

        if (wb == null)
        {
            res.Exito = false;
            res.Resumen = "No hay ningún libro abierto.";
            res.ReporteTexto = "Abre tu libro consolidado de modelos antes de exportar.";
            return res;
        }

        var sb = new StringBuilder();
        string nombreLibro = LeerSeguro<string>(() => wb.Name, "Libro activo");
        sb.AppendLine("============================================================");
        sb.AppendLine($"CATÁLOGO DE GRÁFICOS MODELO - LIBRO: {nombreLibro}");
        sb.AppendLine($"Generado: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        sb.AppendLine("============================================================");
        sb.AppendLine();

        int contadorGlobal = 0;
        int hojasConGraficos = 0;

        // 1. Gráficos incrustados en cada pestaña (Worksheet)
        foreach (object hojaObj in wb.Worksheets)
        {
            if (hojaObj is not Excel.Worksheet ws) continue;
            string nombreHoja = LeerSeguro<string>(() => ws.Name, "SinNombre");
            var chartObjects = LeerSeguro<Excel.ChartObjects?>(() => (Excel.ChartObjects)ws.ChartObjects(), null);
            int cantidad = chartObjects == null ? 0 : LeerSeguro<int>(() => chartObjects.Count, 0);

            if (cantidad == 0) continue;
            hojasConGraficos++;

            for (int i = 1; i <= cantidad; i++)
            {
                var co = LeerSeguro<Excel.ChartObject?>(() => (Excel.ChartObject)chartObjects!.Item(i), null);
                if (co == null) continue;

                Excel.Chart? ch = LeerSeguro<Excel.Chart?>(() => co.Chart, null);
                if (ch == null) continue;

                contadorGlobal++;
                var alertasLocales = new List<string>();
                InspeccionarGrafico(ch, sb, alertasLocales, nombreHoja, contadorGlobal);
                foreach (var a in alertasLocales)
                {
                    res.Alertas.Add($"[{nombreHoja} / Gráfico #{contadorGlobal}] {a}");
                }
                sb.AppendLine();
            }
        }

        // 2. Hojas que son gráficos de página completa (Chart Sheets)
        foreach (object chartSheetObj in wb.Charts)
        {
            if (chartSheetObj is not Excel.Chart ch) continue;
            contadorGlobal++;
            hojasConGraficos++;
            string nombreHoja = LeerSeguro<string>(() => ch.Name, $"HojaGrafico_{contadorGlobal}");
            var alertasLocales = new List<string>();
            InspeccionarGrafico(ch, sb, alertasLocales, $"{nombreHoja} (Hoja de gráfico)", contadorGlobal);
            foreach (var a in alertasLocales)
            {
                res.Alertas.Add($"[{nombreHoja} / Gráfico #{contadorGlobal}] {a}");
            }
            sb.AppendLine();
        }

        if (contadorGlobal == 0)
        {
            res.Exito = false;
            res.Resumen = "No se encontraron gráficos en el libro activo.";
            res.ReporteTexto = "El libro abierto no contiene gráficos incrustados ni hojas de gráfico.";
            return res;
        }

        sb.AppendLine("============================================================");
        sb.AppendLine($"TOTAL EXPORTADO: {contadorGlobal} gráfico(s) en {hojasConGraficos} pestaña(s).");
        sb.AppendLine($"TOTAL ALERTAS DE DATOS: {res.Alertas.Count}");
        sb.AppendLine("============================================================");

        res.Exito = true;
        res.GraficosAnalizados = contadorGlobal;
        res.Resumen = $"Exportados {contadorGlobal} gráfico(s) de {hojasConGraficos} pestaña(s) | Alertas: {res.Alertas.Count}";
        res.ReporteTexto = sb.ToString();
        return res;
    }

    private static string InspeccionarGrafico(
        Excel.Chart chart,
        StringBuilder sb,
        List<string> alertas,
        string nombreHoja,
        int numeroGrafico)
    {
        sb.AppendLine($"=== GRÁFICO #{numeroGrafico} | PESTAÑA: {nombreHoja} ===");

        // 1. Datos generales y dimensiones
        string nombre = LeerSeguro<string>(() => chart.Name, "N/D");
        string tipoGeneral = LeerSeguro<string>(() => chart.ChartType.ToString(), "N/D");
        double anchoPts = 0, altoPts = 0;

        object? padre = LeerSeguro<object?>(() => chart.Parent, null);
        if (padre is Excel.ChartObject co)
        {
            nombre = LeerSeguro<string>(() => co.Name, nombre);
            anchoPts = LeerSeguro<double>(() => co.Width, 0.0);
            altoPts = LeerSeguro<double>(() => co.Height, 0.0);
        }
        else
        {
            anchoPts = LeerSeguro<double>(() => chart.ChartArea.Width, 0.0);
            altoPts = LeerSeguro<double>(() => chart.ChartArea.Height, 0.0);
        }

        sb.AppendLine($"Nombre objeto: {nombre}");
        sb.AppendLine($"Tipo general: {tipoGeneral}");
        sb.AppendLine($"Dimensiones: {anchoPts / PuntosPorCm:F2} cm (ancho) x {altoPts / PuntosPorCm:F2} cm (alto) [{anchoPts:F1} x {altoPts:F1} pt]");

        // 2. Áreas y tipografía base
        sb.AppendLine("--- ÁREAS Y TIPOGRAFÍA BASE ---");
        string fuenteFallback = LeerSeguro<string>(() => Convert.ToString((object?)chart.ChartArea.Font.Name) ?? "N/D", "N/D");
        string fuenteBase = LeerSeguro<string>(() => chart.ChartArea.Format.TextFrame2.TextRange.Font.Name, fuenteFallback);

        string tamanoFallback = LeerSeguro<string>(() => Convert.ToString((object?)chart.ChartArea.Font.Size) ?? "N/D", "N/D");
        string tamanoBase = LeerSeguro<string>(() => chart.ChartArea.Format.TextFrame2.TextRange.Font.Size.ToString("0.#", CultureInfo.InvariantCulture), tamanoFallback);

        sb.AppendLine($"Fuente ChartArea: {fuenteBase}, {tamanoBase} pt");
        sb.AppendLine($"Borde ChartArea: {DescribirLinea(LeerSeguro<Excel.LineFormat?>(() => chart.ChartArea.Format.Line, null))}");
        sb.AppendLine($"Relleno ChartArea: {DescribirRelleno(LeerSeguro<Excel.FillFormat?>(() => chart.ChartArea.Format.Fill, null))}");
        sb.AppendLine($"Borde PlotArea: {DescribirLinea(LeerSeguro<Excel.LineFormat?>(() => chart.PlotArea.Format.Line, null))}");
        sb.AppendLine($"Relleno PlotArea: {DescribirRelleno(LeerSeguro<Excel.FillFormat?>(() => chart.PlotArea.Format.Fill, null))}");

        // 3. Título y Leyenda
        sb.AppendLine("--- TÍTULO Y LEYENDA ---");
        bool tieneTitulo = LeerSeguro<bool>(() => chart.HasTitle, false);
        if (tieneTitulo)
        {
            string txtTitulo = LeerSeguro<string>(() => chart.ChartTitle.Text, "").Replace("\r", " ").Replace("\n", " / ");
            string fTitulo = LeerSeguro<string>(() => Convert.ToString((object?)chart.ChartTitle.Font.Name) ?? "N/D", "N/D");
            string tTitulo = LeerSeguro<string>(() => Convert.ToString((object?)chart.ChartTitle.Font.Size) ?? "N/D", "N/D");
            bool negritaTitulo = LeerSeguro<bool>(() => Convert.ToBoolean((object?)chart.ChartTitle.Font.Bold), false);
            string cTitulo = ConvertirColor(LeerSeguro<object?>(() => chart.ChartTitle.Font.Color, null));
            sb.AppendLine($"Título: \"{txtTitulo}\" | Fuente: {fTitulo} {tTitulo} pt, Negrita={negritaTitulo}, Color={cTitulo}");
        }
        else
        {
            sb.AppendLine("Título: No");
        }

        bool tieneLeyenda = LeerSeguro<bool>(() => chart.HasLegend, false);
        if (tieneLeyenda)
        {
            string posLeyenda = LeerSeguro<string>(() => chart.Legend.Position.ToString(), "N/D");
            string fLeyenda = LeerSeguro<string>(() => Convert.ToString((object?)chart.Legend.Font.Name) ?? "N/D", "N/D");
            string tLeyenda = LeerSeguro<string>(() => Convert.ToString((object?)chart.Legend.Font.Size) ?? "N/D", "N/D");
            string cLeyenda = ConvertirColor(LeerSeguro<object?>(() => chart.Legend.Font.Color, null));
            sb.AppendLine($"Leyenda: Sí | Posición={posLeyenda} | Fuente={fLeyenda} {tLeyenda} pt, Color={cLeyenda}");
        }
        else
        {
            sb.AppendLine("Leyenda: No");
        }

        // 4. Grupos de gráficos (GapWidth / Overlap)
        sb.AppendLine("--- GRUPOS DE GRÁFICO (BARRAS/COLUMNAS) ---");
        int totalGrupos = LeerSeguro<int>(() => ((Excel.ChartGroups)chart.ChartGroups()).Count, 0);
        for (int g = 1; g <= totalGrupos; g++)
        {
            var grupo = LeerSeguro<Excel.ChartGroup?>(() => (Excel.ChartGroup)chart.ChartGroups(g), null);
            if (grupo == null) continue;
            string gap = LeerSeguro<string>(() => $"{grupo.GapWidth}%", "N/A");
            string overlap = LeerSeguro<string>(() => $"{grupo.Overlap}%", "N/A");
            string vary = LeerSeguro<string>(() => grupo.VaryByCategories.ToString(), "N/A");
            sb.AppendLine($"Grupo {g}: GapWidth={gap}, Overlap={overlap}, VaryByCategories={vary}");
        }

        // 5. Ejes
        sb.AppendLine("--- EJES ---");
        InspeccionarEje(sb, chart, Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary, "Eje X (Primario)");
        InspeccionarEje(sb, chart, Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlPrimary, "Eje Y (Primario)");
        InspeccionarEje(sb, chart, Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlSecondary, "Eje X (Secundario)");
        InspeccionarEje(sb, chart, Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlSecondary, "Eje Y (Secundario)");

        // 6. Series y análisis de puntos resaltados
        sb.AppendLine("--- SERIES ---");
        var seriesCol = LeerSeguro<Excel.SeriesCollection?>(() => (Excel.SeriesCollection)chart.SeriesCollection(), null);
        int totalSeries = seriesCol == null ? 0 : LeerSeguro<int>(() => seriesCol.Count, 0);
        string resumenTemporal = "No detectado";
        List<string> etiquetasEjeX = new();

        for (int i = 1; i <= totalSeries; i++)
        {
            Excel.Series? s = LeerSeguro<Excel.Series?>(() => seriesCol!.Item(i), null);
            if (s == null) continue;

            string sNombre = LeerSeguro<string>(() => s.Name, $"Serie {i}");
            string sTipo = LeerSeguro<string>(() => s.ChartType.ToString(), "N/D");
            string sEje = LeerSeguro<string>(() => s.AxisGroup.ToString(), "N/D");
            string sFormula = LeerSeguro<string>(() => s.Formula, "N/D");
            int sOrden = LeerSeguro<int>(() => s.PlotOrder, i);

            Excel.FillFormat? fillSerie = LeerSeguro<Excel.FillFormat?>(() => s.Format.Fill, null);
            Excel.LineFormat? lineSerie = LeerSeguro<Excel.LineFormat?>(() => s.Format.Line, null);

            sb.AppendLine($"[Serie {i}] Nombre: \"{sNombre}\" | PlotOrder: {sOrden}");
            sb.AppendLine($"  Tipo: {sTipo} | Eje: {sEje}");
            sb.AppendLine($"  Fórmula: {sFormula}");
            sb.AppendLine($"  Relleno: {DescribirRelleno(fillSerie)}");
            sb.AppendLine($"  Línea: {DescribirLinea(lineSerie)}");

            string marcador = LeerSeguro<string>(() => $"{s.MarkerStyle} (tamaño {s.MarkerSize})", "N/A");
            sb.AppendLine($"  Marcador: {marcador}");

            if (i == 1)
            {
                resumenTemporal = AnalizarCategorias(s, alertas, etiquetasEjeX);
            }

            // Etiquetas globales de la serie
            bool etiquetasSerie = LeerSeguro<bool>(() => s.HasDataLabels, false);
            if (etiquetasSerie)
            {
                var dls = LeerSeguro<Excel.DataLabels?>(() => (Excel.DataLabels)s.DataLabels(), null);
                string posEtiq = dls == null ? "N/D" : LeerSeguro<string>(() => dls.Position.ToString(), "N/D");
                string numEtiq = dls == null ? "N/D" : LeerSeguro<string>(() => Convert.ToString((object?)dls.NumberFormat) ?? "N/D", "N/D");
                string fEtiq = dls == null ? "N/D" : LeerSeguro<string>(() => Convert.ToString((object?)dls.Font.Name) ?? "N/D", "N/D");
                string tEtiq = dls == null ? "N/D" : LeerSeguro<string>(() => Convert.ToString((object?)dls.Font.Size) ?? "N/D", "N/D");
                string cEtiq = dls == null ? "N/D" : ConvertirColor(LeerSeguro<object?>(() => dls.Font.Color, null));
                sb.AppendLine($"  Etiquetas serie: Sí | Pos={posEtiq}, Formato=\"{numEtiq}\", Fuente={fEtiq} {tEtiq} pt, Color={cEtiq}");
            }
            else
            {
                sb.AppendLine("  Etiquetas serie: No (revisando puntos individuales)");
            }

            // Puntos con formato o etiquetas individuales (ej. barras de junio pintadas distinto)
            string detallePuntos = AnalizarPuntosDestacados(s, fillSerie, lineSerie, etiquetasSerie, etiquetasEjeX);
            if (!string.IsNullOrEmpty(detallePuntos))
            {
                sb.AppendLine($"  Puntos destacados: {detallePuntos}");
            }

            ValidarValoresSerie(s, sNombre, alertas);
        }

        sb.AppendLine("--- EJE TEMPORAL Y CALIDAD DE DATOS ---");
        sb.AppendLine($"Rango y frecuencia: {resumenTemporal}");

        if (alertas.Count == 0)
        {
            sb.AppendLine("Alertas de datos: Ninguna anomalía detectada.");
        }
        else
        {
            sb.AppendLine($"Alertas de datos ({alertas.Count}):");
            foreach (var alerta in alertas)
            {
                sb.AppendLine($"  * {alerta}");
            }
        }

        return $"{totalSeries} serie(s) | {resumenTemporal} | Alertas: {alertas.Count}";
    }

    private static void InspeccionarEje(StringBuilder sb, Excel.Chart chart, Excel.XlAxisType tipo, Excel.XlAxisGroup grupo, string etiqueta)
    {
        Excel.Axis? eje = LeerSeguro<Excel.Axis?>(() => (Excel.Axis)chart.Axes(tipo, grupo), null);
        if (eje == null) return;

        // Verificar que el eje esté activo (los ejes secundarios inexistentes fallan al leer propiedades)
        string tickPos = LeerSeguro<string>(() => eje.TickLabelPosition.ToString(), "");
        if (string.IsNullOrEmpty(tickPos)) return;

        bool tieneTitulo = LeerSeguro<bool>(() => eje.HasTitle, false);
        string numFmt = LeerSeguro<string>(() => Convert.ToString((object?)eje.TickLabels.NumberFormat) ?? "N/D", "N/D");
        string fuente = LeerSeguro<string>(() => Convert.ToString((object?)eje.TickLabels.Font.Name) ?? "N/D", "N/D");
        string tamano = LeerSeguro<string>(() => Convert.ToString((object?)eje.TickLabels.Font.Size) ?? "N/D", "N/D");
        string colorFuente = ConvertirColor(LeerSeguro<object?>(() => eje.TickLabels.Font.Color, null));
        string lineaEje = DescribirLinea(LeerSeguro<Excel.LineFormat?>(() => eje.Format.Line, null));
        bool gridMayor = LeerSeguro<bool>(() => eje.HasMajorGridlines, false);
        string lineaGrid = gridMayor
            ? DescribirLinea(LeerSeguro<Excel.LineFormat?>(() => eje.MajorGridlines.Format.Line, null))
            : "No";
        string majorTick = LeerSeguro<string>(() => eje.MajorTickMark.ToString(), "N/D");

        sb.AppendLine($"[{etiqueta}]");
        sb.AppendLine($"  Línea eje: {lineaEje} | Gridlines mayores: {lineaGrid}");
        sb.AppendLine($"  Etiquetas: Fuente={fuente} {tamano} pt, Color={colorFuente}, Formato=\"{numFmt}\", Pos={tickPos}, Marcas={majorTick}");

        if (tipo == Excel.XlAxisType.xlCategory)
        {
            string tipoCat = LeerSeguro<string>(() => eje.CategoryType.ToString(), "N/A");
            string salto = LeerSeguro<string>(() => eje.TickLabelSpacingIsAuto ? "Auto" : eje.TickLabelSpacing.ToString(CultureInfo.InvariantCulture), "N/A");
            sb.AppendLine($"  Categoría: Tipo={tipoCat}, IntervaloEtiquetas={salto}");
        }
        else if (tipo == Excel.XlAxisType.xlValue)
        {
            string min = LeerSeguro<string>(() => eje.MinimumScaleIsAuto ? "Auto" : eje.MinimumScale.ToString(CultureInfo.InvariantCulture), "N/D");
            string max = LeerSeguro<string>(() => eje.MaximumScaleIsAuto ? "Auto" : eje.MaximumScale.ToString(CultureInfo.InvariantCulture), "N/D");
            string unidad = LeerSeguro<string>(() => eje.MajorUnitIsAuto ? "Auto" : eje.MajorUnit.ToString(CultureInfo.InvariantCulture), "N/D");
            sb.AppendLine($"  Escala: Min={min}, Max={max}, UnidadMayor={unidad}");
        }

        if (tieneTitulo)
        {
            string txt = LeerSeguro<string>(() => eje.AxisTitle.Text, "").Replace("\r", " ").Replace("\n", " / ");
            sb.AppendLine($"  Título eje: \"{txt}\"");
        }
    }

    private static string AnalizarPuntosDestacados(
        Excel.Series s,
        Excel.FillFormat? fillSerie,
        Excel.LineFormat? lineSerie,
        bool etiquetasGlobales,
        List<string> etiquetasEjeX)
    {
        var puntos = LeerSeguro<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return "no verificado";

        int total = LeerSeguro<int>(() => puntos.Count, 0);
        if (total == 0) return "0 puntos";
        if (total > MaxPuntosParaDetalle)
            return $"{total} puntos (revisión punto a punto omitida por superar {MaxPuntosParaDetalle})";

        int? colorFillSerie = ObtenerColorOleRelleno(fillSerie);
        int? colorLineSerie = ObtenerColorOleLinea(lineSerie);
        var destacados = new List<string>();

        for (int p = 1; p <= total; p++)
        {
            Excel.Point? pt = LeerSeguro<Excel.Point?>(() => puntos.Item(p), null);
            if (pt == null) continue;

            var marcas = new List<string>();

            // 1. Etiqueta individual (cuando la serie no tiene etiquetas globales)
            if (!etiquetasGlobales)
            {
                bool tieneEtiq = LeerSeguro<bool>(() => pt.HasDataLabel, false);
                if (tieneEtiq)
                {
                    string cEtiq = ConvertirColor(LeerSeguro<object?>(() => pt.DataLabel.Font.Color, null));
                    bool negrita = LeerSeguro<bool>(() => Convert.ToBoolean((object?)pt.DataLabel.Font.Bold), false);
                    marcas.Add(negrita ? $"Etiqueta(Negrita, {cEtiq})" : $"Etiqueta({cEtiq})");
                }
            }

            // 2. Color de relleno distinto al de la serie (ej. barra de junio resaltada)
            if (colorFillSerie.HasValue)
            {
                int? ptFill = ObtenerColorOleRelleno(LeerSeguro<Excel.FillFormat?>(() => pt.Format.Fill, null));
                if (ptFill.HasValue && ptFill.Value != colorFillSerie.Value)
                {
                    marcas.Add($"Relleno={ConvertirColor(ptFill.Value)}");
                }
            }
            // 3. Color de línea distinto (en gráficos de líneas sin relleno)
            else if (colorLineSerie.HasValue)
            {
                int? ptLine = ObtenerColorOleLinea(LeerSeguro<Excel.LineFormat?>(() => pt.Format.Line, null));
                if (ptLine.HasValue && ptLine.Value != colorLineSerie.Value)
                {
                    marcas.Add($"Línea={ConvertirColor(ptLine.Value)}");
                }
            }

            if (marcas.Count > 0)
            {
                string cat = (p - 1 < etiquetasEjeX.Count) ? etiquetasEjeX[p - 1] : $"#{p}";
                destacados.Add($"pos {p} (\"{cat}\"): {string.Join(", ", marcas)}");
            }
        }

        if (destacados.Count == 0)
            return $"Ninguno (todos uniformes en {total} puntos)";

        if (destacados.Count <= 12)
            return $"{destacados.Count}/{total} -> " + string.Join(" | ", destacados);

        return $"{destacados.Count}/{total} (primeros 12) -> " + string.Join(" | ", destacados.Take(12));
    }

    private static string AnalizarCategorias(Excel.Series s, List<string> alertas, List<string> etiquetasSalida)
    {
        object? rawX = LeerSeguro<object?>(() => s.XValues, null);
        if (rawX is not Array arr) return "Sin categorías XValues";

        var valores = new List<object?>();
        foreach (var item in arr) valores.Add(item);
        if (valores.Count == 0) return "Sin categorías XValues";

        var fechas = new List<DateTime>();
        int textos = 0;

        for (int idx = 0; idx < valores.Count; idx++)
        {
            var v = valores[idx];
            if (v == null)
            {
                etiquetasSalida.Add("(vacío)");
                alertas.Add($"Categoría en posición {idx + 1} está vacía.");
                continue;
            }

            if (v is DateTime dt)
            {
                fechas.Add(dt);
                etiquetasSalida.Add(dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
            }
            else if (v is double d && d >= 20000 && d <= 73050)
            {
                var dtSerial = DateTime.FromOADate(d);
                fechas.Add(dtSerial);
                etiquetasSalida.Add(dtSerial.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
            }
            else
            {
                string txt = Convert.ToString(v)?.Trim() ?? "";
                etiquetasSalida.Add(txt);
                if (IntentarParsearFecha(txt, out DateTime parsed))
                {
                    fechas.Add(parsed);
                }
                else
                {
                    textos++;
                    if (RegexPareceFecha.IsMatch(txt))
                    {
                        alertas.Add($"Posible fecha inválida en posición {idx + 1}: \"{txt}\" (guardada como texto).");
                    }
                }
            }
        }

        if (fechas.Count > 0 && textos > 0)
        {
            alertas.Add($"Mezcla de fechas ({fechas.Count}) y textos no reconocidos ({textos}) en el eje X.");
        }

        if (fechas.Count >= 2)
        {
            string frecuencia = DetectarFrecuencia(fechas);
            return $"Desde {fechas.First():yyyy-MM-dd} hasta {fechas.Last():yyyy-MM-dd} ({valores.Count} puntos, Frecuencia: {frecuencia})";
        }

        string primero = etiquetasSalida.FirstOrDefault() ?? "";
        string ultimo = etiquetasSalida.LastOrDefault() ?? "";
        return $"Categórico: \"{primero}\" a \"{ultimo}\" ({valores.Count} puntos)";
    }

    private static void ValidarValoresSerie(Excel.Series s, string nombreSerie, List<string> alertas)
    {
        object? rawY = LeerSeguro<object?>(() => s.Values, null);
        if (rawY is not Array arr) return;

        int idx = 0;
        foreach (var item in arr)
        {
            idx++;
            if (item is int errCode && errCode <= -2146826200)
            {
                alertas.Add($"Serie \"{nombreSerie}\", punto {idx}: error de fórmula Excel (código {errCode}).");
            }
            else if (item is string str && !string.IsNullOrWhiteSpace(str))
            {
                alertas.Add($"Serie \"{nombreSerie}\", punto {idx}: contiene texto \"{str}\" en lugar de número.");
            }
        }
    }

    private static bool IntentarParsearFecha(string txt, out DateTime fecha)
    {
        string[] formatos =
        {
            "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "dd-MM-yyyy",
            "MMM-yy", "MMM-yyyy", "MM/yyyy", "yyyy-MM"
        };

        return DateTime.TryParseExact(txt, formatos, CulturaEs, DateTimeStyles.None, out fecha)
            || DateTime.TryParseExact(txt, formatos, CultureInfo.InvariantCulture, DateTimeStyles.None, out fecha);
    }

    private static string DetectarFrecuencia(List<DateTime> fechas)
    {
        var diffs = new List<double>();
        for (int i = 1; i < fechas.Count; i++)
        {
            double d = (fechas[i] - fechas[i - 1]).TotalDays;
            if (d > 0) diffs.Add(d);
        }

        if (diffs.Count == 0) return "Indeterminada";
        diffs.Sort();
        double mediana = diffs[diffs.Count / 2];

        if (mediana <= 1.5) return "Diaria";
        if (mediana >= 5 && mediana <= 9) return "Semanal";
        if (mediana >= 13 && mediana <= 17) return "Quincenal";
        if (mediana >= 27 && mediana <= 32) return "Mensual";
        if (mediana >= 85 && mediana <= 95) return "Trimestral";
        if (mediana >= 175 && mediana <= 188) return "Semestral";
        if (mediana >= 355 && mediana <= 370) return "Anual";
        return $"Irregular (~{mediana:F1} días)";
    }

    private static int? ObtenerColorOleRelleno(Excel.FillFormat? relleno)
    {
        if (relleno == null) return null;
        bool visible = LeerSeguro<bool>(() => relleno.Visible == Office.MsoTriState.msoTrue, false);
        if (!visible) return null;
        return LeerSeguro<int?>(() => Convert.ToInt32((object?)relleno.ForeColor.RGB, CultureInfo.InvariantCulture), null);
    }

    private static int? ObtenerColorOleLinea(Excel.LineFormat? linea)
    {
        if (linea == null) return null;
        bool visible = LeerSeguro<bool>(() => linea.Visible == Office.MsoTriState.msoTrue, false);
        if (!visible) return null;
        return LeerSeguro<int?>(() => Convert.ToInt32((object?)linea.ForeColor.RGB, CultureInfo.InvariantCulture), null);
    }

    private static string DescribirLinea(Excel.LineFormat? linea)
    {
        if (linea == null) return "N/A";
        bool visible = LeerSeguro<bool>(() => linea.Visible == Office.MsoTriState.msoTrue, false);
        if (!visible) return "Sin línea";

        string color = ConvertirColor(LeerSeguro<object?>(() => linea.ForeColor.RGB, null));
        string grosor = LeerSeguro<string>(() => $"{linea.Weight:0.##} pt", "N/D");
        string estilo = LeerSeguro<string>(() => linea.DashStyle.ToString(), "N/D");
        return $"{color}, {grosor}, {estilo}";
    }

    private static string DescribirRelleno(Excel.FillFormat? relleno)
    {
        if (relleno == null) return "N/A";
        bool visible = LeerSeguro<bool>(() => relleno.Visible == Office.MsoTriState.msoTrue, false);
        if (!visible) return "Sin relleno";

        string color = ConvertirColor(LeerSeguro<object?>(() => relleno.ForeColor.RGB, null));
        float transparencia = LeerSeguro<float>(() => relleno.Transparency, 0f);
        return transparencia > 0.01f
            ? $"{color} (Transparencia {transparencia * 100:0}%)"
            : color;
    }

    private static string ConvertirColor(object? oleObj)
    {
        if (oleObj == null) return "N/D";
        try
        {
            int ole = Convert.ToInt32(oleObj, CultureInfo.InvariantCulture);
            Color c = ColorTranslator.FromOle(ole);
            return $"RGB({c.R},{c.G},{c.B}) #{c.R:X2}{c.G:X2}{c.B:X2}";
        }
        catch
        {
            return "N/D";
        }
    }

    private static T LeerSeguro<T>(Func<T> accion, T valorPorDefecto)
    {
        try
        {
            return accion();
        }
        catch
        {
            return valorPorDefecto;
        }
    }
}