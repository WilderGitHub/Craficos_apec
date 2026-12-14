using System;
using System.Collections.Generic;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace GraficosProAddIn;

/// <summary>
/// Aplica el Formato León sobre un Excel.Chart dado, en base a OpcionesFormatoLeon
/// y la lista de SerieConfig. No lee datos del gráfico (eso lo hace ChartReader):
/// solo escribe estilos.
/// </summary>
public static class ChartStyleApplier
{
    public const double PuntosPorCm = 72.0 / 2.54;

    public static void Aplicar(
        Excel.Chart chart,
        OpcionesFormatoLeon opciones,
        List<SerieConfig> seriesCfg,
        bool respetarTamanoActual)
    {
        AplicarDimensiones(chart, opciones, respetarTamanoActual);

        // Tamaño de fuente: automático (proporcional al tamaño del gráfico) o el manual.
        // Se calcula DESPUÉS de aplicar dimensiones para usar el tamaño final.
        float fuente = FuenteEfectiva(chart, opciones);
        float fuenteEtiquetas = FuenteEtiquetas(fuente);

        AplicarFondoYTipografia(chart, opciones, fuente);

        // Series ocultas: no se formatean ni cuentan para las decisiones de diseño del gráfico.
        var visibles = seriesCfg.Where(x => !x.Oculta).ToList();

        // Primero se vuelven a mostrar las series que el usuario ya no tiene ocultas: así
        // forman parte de SeriesCollection y se formatean como el resto.
        MostrarSeriesNoOcultas(chart, seriesCfg);

        bool todoBarrasHoriz = visibles.Count > 0 && visibles.All(x => x.Rol == RolSerie.BarraHorizontal);
        if (todoBarrasHoriz)
            chart.ChartType = Excel.XlChartType.xlBarClustered;

        var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
        int totalSeries = seriesCol.Count;

        var mapaSeriesPorIndice = new Dictionary<int, Excel.Series>();
        var mapaSeriesPorNombre = new Dictionary<string, Excel.Series>(StringComparer.OrdinalIgnoreCase);
        for (int i = 1; i <= totalSeries; i++)
        {
            var s = seriesCol.Item(i);
            mapaSeriesPorIndice[i] = s;
            string nom = SafeCom.Read(() => s.Name, "");
            if (!string.IsNullOrEmpty(nom)) mapaSeriesPorNombre[nom] = s;
        }

        // Añadir series desde FullSeriesCollection (Excel 2013+) usando dynamic
        // (la typed API de Interop no la expone, pero COM la resuelve en runtime).
        // El índice de FullSeriesCollection es el que guarda SerieConfig.IndiceOriginal; difiere
        // del de SeriesCollection cuando hay series ocultas, por eso el mapa por índice se
        // reemplaza por este si está disponible.
        var mapaPorIndiceFsc = new Dictionary<int, Excel.Series>();
        SafeCom.Run(() =>
        {
            dynamic chartDyn = chart;
            dynamic fsc = chartDyn.FullSeriesCollection();
            int fc = (int)fsc.Count;
            for (int i = 1; i <= fc; i++)
            {
                SafeCom.Run(() =>
                {
                    dynamic sDyn = fsc.Item(i);
                    Excel.Series s = (Excel.Series)sDyn;
                    mapaPorIndiceFsc[i] = s;
                    string nom = SafeCom.Read(() => s.Name, "");
                    if (!string.IsNullOrEmpty(nom) && !mapaSeriesPorNombre.ContainsKey(nom))
                        mapaSeriesPorNombre[nom] = s;
                });
            }
        });
        if (mapaPorIndiceFsc.Count > 0) mapaSeriesPorIndice = mapaPorIndiceFsc;

        // Fallback adicional: iterar ChartGroups por si algo queda fuera.
        SafeCom.Run(() =>
        {
            var grupos = (Excel.ChartGroups)chart.ChartGroups();
            int grpTotal = SafeCom.Read(() => grupos.Count, 0);
            for (int g = 1; g <= grpTotal; g++)
            {
                SafeCom.Run(() =>
                {
                    var grp = (Excel.ChartGroup)chart.ChartGroups(g);
                    var seriesGrp = (Excel.SeriesCollection)grp.SeriesCollection();
                    int grpSeries = SafeCom.Read(() => seriesGrp.Count, 0);
                    for (int i = 1; i <= grpSeries; i++)
                    {
                        SafeCom.Run(() =>
                        {
                            var s = seriesGrp.Item(i);
                            string nom = SafeCom.Read(() => s.Name, "");
                            if (!string.IsNullOrEmpty(nom) && !mapaSeriesPorNombre.ContainsKey(nom))
                                mapaSeriesPorNombre[nom] = s;
                        });
                    }
                });
            }
        });

        Excel.Series? BuscarSerie(SerieConfig cfg)
        {
            if (mapaSeriesPorIndice.TryGetValue(cfg.IndiceOriginal, out var s1)) return s1;
            if (!string.IsNullOrEmpty(cfg.Nombre)
                && mapaSeriesPorNombre.TryGetValue(cfg.Nombre, out var s2)) return s2;
            return null;
        }

        // Primera pasada: tipos y ejes
        foreach (var cfg in visibles)
        {
            var s = BuscarSerie(cfg);
            if (s == null) continue;
            if (todoBarrasHoriz) continue;

            SafeCom.Run(() => s.ChartType = RolATipoExcel(cfg.Rol));
            if (totalSeries > 1)
            {
                SafeCom.Run(() => s.AxisGroup = cfg.EjeSecundario
                    ? Excel.XlAxisGroup.xlSecondary
                    : Excel.XlAxisGroup.xlPrimary);
            }
        }

        // Ocultar las series marcadas (ya con su tipo y eje definidos) y recontar las visibles
        // para que ejes y leyenda se calculen sobre lo que realmente se ve.
        foreach (var cfgOculta in seriesCfg.Where(x => x.Oculta))
        {
            var sOculta = BuscarSerie(cfgOculta);
            if (sOculta != null) ChartReader.PonerFiltrada(sOculta, true);
        }
        totalSeries = SafeCom.Read(() => ((Excel.SeriesCollection)chart.SeriesCollection()).Count, totalSeries);

        // Segunda pasada: PlotOrder y estilos
        var ordenadas = visibles.OrderBy(c => c.OrdenVisual).ToList();
        var contadorPorGrupo = new Dictionary<string, int>();

        foreach (var cfg in ordenadas)
        {
            var s = BuscarSerie(cfg);
            if (s == null) continue;

            string claveGrupo = $"{RolAGrupoOrden(cfg.Rol)}_{(cfg.EjeSecundario ? "S" : "P")}";
            contadorPorGrupo.TryGetValue(claveGrupo, out int ordenGrupo);
            ordenGrupo++;
            contadorPorGrupo[claveGrupo] = ordenGrupo;

            SafeCom.Run(() => s.PlotOrder = ordenGrupo);

            var colorObj = LeonPalette.BuscarPorNombre(cfg.ColorNombre) ?? LeonPalette.Bronce;
            AplicarEstiloASerie(s, cfg.Rol, colorObj.Ole, cfg.TramaDestacada, fuenteEtiquetas);
        }

        AjustarGapWidthOverlap(chart, visibles);
        FormatearEjes(chart, opciones, visibles, totalSeries, fuente);
        AplicarTitulo(chart, opciones);
        AplicarLeyenda(chart, opciones, totalSeries, fuente);

        // Tercera pasada: re-aplicar el color de las líneas. Los cambios posteriores
        // (marcadores, orden, eje secundario, leyenda) pueden devolver la línea al
        // color automático; así queda siempre el color elegido en el panel.
        foreach (var cfg in ordenadas)
        {
            if (!EsRolDeLinea(cfg.Rol)) continue;
            var sLinea = BuscarSerie(cfg);
            if (sLinea == null) continue;
            var col = LeonPalette.BuscarPorNombre(cfg.ColorNombre) ?? LeonPalette.Bronce;
            var (peso, trazo) = EstiloLineaDeRol(cfg.Rol);
            AplicarLineaSerie(sLinea, col.Ole, peso, trazo);
        }

        // Etiquetas del eje X (siempre horizontales o verticales) y área de trazado
        // por encima de la leyenda (sin solapamientos).
        bool leyendaVisible = SafeCom.Read(() => chart.HasLegend, false);
        AjustarEjeXYLeyenda(chart, fuente, leyendaVisible, todoBarrasHoriz, opciones);
    }

    /// <summary>
    /// Vuelve a mostrar las series filtradas (ocultas) cuya configuración ya no está marcada
    /// como oculta. Las series se identifican por nombre en FullSeriesCollection.
    /// </summary>
    private static void MostrarSeriesNoOcultas(Excel.Chart chart, List<SerieConfig> seriesCfg)
    {
        if (!seriesCfg.Any(c => !c.Oculta)) return;

        SafeCom.Run(() =>
        {
            dynamic chartDyn = chart;
            dynamic fsc = chartDyn.FullSeriesCollection();
            int fc = (int)fsc.Count;
            for (int i = 1; i <= fc; i++)
            {
                SafeCom.Run(() =>
                {
                    dynamic sDyn = fsc.Item(i);
                    Excel.Series s = (Excel.Series)sDyn;
                    if (!ChartReader.EstaFiltrada(s)) return;

                    string nom = SafeCom.Read(() => s.Name, "");
                    var cfg = seriesCfg.FirstOrDefault(c =>
                        string.Equals(c.Nombre, nom, StringComparison.OrdinalIgnoreCase));
                    if (cfg != null && !cfg.Oculta)
                        ChartReader.PonerFiltrada(s, false);
                });
            }
        });
    }

    // =============== EJE X Y LEYENDA SIN SOLAPAMIENTOS ===============
    private const double FactorAnchoCaracter = 0.64;     // ancho medio de un carácter Verdana ≈ 0,64 × tamaño de fuente
    private const double SeparacionEtiquetaH = 0.9;      // hueco mínimo entre etiquetas horizontales (× fuente)
    private const double AnchoEtiquetaVertical = 1.4;    // ancho que ocupa una etiqueta vertical (× fuente)
    private const int MinEtiquetasHorizontalesFechas = 5; // en ejes de fechas, horizontal si quedan al menos tantas etiquetas

    private static void AjustarEjeXYLeyenda(Excel.Chart chart, float fuente, bool leyendaVisible,
        bool todoBarrasHoriz, OpcionesFormatoLeon opciones)
    {
        // 1) Descartar cualquier layout manual previo del área de trazado
        //    (-4105 = xlChartElementPositionAutomatic)
        SafeCom.Run(() => { dynamic pa = chart.PlotArea; pa.Position = -4105; });

        // 2) Etiquetas del eje X: orientación 0° o 90° (nunca inclinadas) e intervalo
        //    calculado para que no se solapen.
        if (!todoBarrasHoriz)
            AjustarEtiquetasEjeX(chart, fuente, opciones.OrientacionEtiquetasX, opciones.FormatoFechaEjeX);

        // 3) Con leyenda: el área de trazado (incluye las etiquetas del eje X) termina
        //    siempre por encima de la leyenda.
        if (leyendaVisible) UbicarAreaTrazadoSobreLeyenda(chart, fuente);
    }

    /// <summary>Paso candidato de un eje de fechas: cada <see cref="Unidad"/> días/meses/años.</summary>
    private sealed class PasoFecha
    {
        public int Escala { get; }     // 0 = días, 1 = meses, 2 = años (XlTimeUnit)
        public int Unidad { get; }
        public double Dias { get; }    // duración aproximada en días
        public PasoFecha(int escala, int unidad, double dias) { Escala = escala; Unidad = unidad; Dias = dias; }
    }

    private static List<PasoFecha> PasosFecha(bool permiteDias, bool permiteMeses, int unidadBase)
    {
        // Solo se ofrecen unidades que el formato de la etiqueta distingue (si el formato
        // es "mmm-yyyy", pasos en días repetirían la misma etiqueta varias veces) y que no
        // sean menores que la unidad base del eje.
        var lista = new List<PasoFecha>();
        if (permiteDias && unidadBase <= 0)
            foreach (int u in new[] { 1, 2, 3, 5, 7, 10, 14 })
                lista.Add(new PasoFecha(0, u, u));
        if ((permiteDias || permiteMeses) && unidadBase <= 1)
            foreach (int u in new[] { 1, 2, 3, 6 })
                lista.Add(new PasoFecha(1, u, u * 30.4375));
        foreach (int u in new[] { 1, 2, 5, 10, 20, 50 })
            lista.Add(new PasoFecha(2, u, u * 365.25));
        return lista;
    }

    /// <summary>
    /// Estima cuántos caracteres ocupa una fecha con el formato dado y qué unidades
    /// (día / mes) distingue. Formato vacío o "General" → se asume dd/mm/yyyy.
    /// </summary>
    private static (int Largo, bool TieneDia, bool TieneMes) AnalizarFormatoFecha(string formato)
    {
        if (string.IsNullOrWhiteSpace(formato)
            || formato.Equals("General", StringComparison.OrdinalIgnoreCase))
            return (10, true, true);

        int largo = 0;
        bool dia = false, mes = false, anio = false;
        int i = 0;
        while (i < formato.Length)
        {
            char c = char.ToLowerInvariant(formato[i]);
            if (c == 'y' || c == 'm' || c == 'd')
            {
                int j = i;
                while (j < formato.Length && char.ToLowerInvariant(formato[j]) == c) j++;
                int k = j - i;
                if (c == 'y') { anio = true; largo += k >= 3 ? 4 : 2; }
                else if (c == 'm') { mes = true; largo += k >= 4 ? 9 : (k == 3 ? 3 : 2); }
                else { dia = true; largo += k >= 4 ? 9 : (k == 3 ? 3 : 2); }
                i = j;
            }
            else if (c == '"')
            {
                int j = formato.IndexOf('"', i + 1);
                if (j < 0) j = formato.Length - 1;
                largo += Math.Max(0, j - i - 1);
                i = j + 1;
            }
            else if (c == '\\') { largo += 1; i += 2; }
            else if (c == '[')
            {
                int j = formato.IndexOf(']', i);
                i = j < 0 ? formato.Length : j + 1;
            }
            else if (c == ';') break;     // solo la primera sección del formato
            else { largo++; i++; }
        }

        if (!dia && !mes && !anio) return (10, true, true);   // no es un formato de fecha
        return (Math.Max(largo, 1), dia, mes);
    }

    private static void PonerOrientacionEjeX(Excel.Axis ejeX, bool horizontal)
    {
        // 0° = horizontal; 90° = vertical (texto de abajo hacia arriba)
        SafeCom.Run(() => { dynamic tl = ejeX.TickLabels; tl.Orientation = horizontal ? 0 : 90; });
    }

    /// <summary>
    /// Decide orientación (0° / 90°) e intervalo de las etiquetas del eje X según el
    /// ancho disponible y el tamaño del texto, de modo que nunca se solapen:
    ///  · Eje de fechas: unidad principal en días / meses / años (p. ej. cada 3 meses).
    ///  · Eje de categorías: una etiqueta cada N categorías.
    /// Orientación Automática = horizontal si queda legible; si no, vertical.
    /// </summary>
    private static void AjustarEtiquetasEjeX(Excel.Chart chart, float fuente,
        OrientacionEjeX orientacion, string? formatoSolicitado)
    {
        var inv = System.Globalization.CultureInfo.InvariantCulture;

        Excel.Axis? ejeX = SafeCom.Read<Excel.Axis?>(
            () => (Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary), null);
        if (ejeX == null) return;

        // --- 1) Qué hay en el eje X ---
        int n = 0;
        int largoTexto = 1;
        bool fechasReales = false;
        double minFecha = 0, maxFecha = 0;

        SafeCom.Run(() =>
        {
            var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
            if (seriesCol.Count < 1) return;
            var s1 = seriesCol.Item(1);
            if (ChartReader.LeerXValues(s1) is not Array arr || arr.Length == 0) return;

            n = arr.Length;
            bool todasFechas = true;
            double mn = double.MaxValue, mx = double.MinValue;
            foreach (var v in arr)
            {
                if (v == null) continue;
                if (v is DateTime dt)
                {
                    double d = dt.ToOADate();
                    mn = Math.Min(mn, d); mx = Math.Max(mx, d);
                }
                else if (v is double dbl && dbl >= 20000 && dbl <= 73050)
                {
                    mn = Math.Min(mn, dbl); mx = Math.Max(mx, dbl);
                }
                else
                {
                    todasFechas = false;
                    string txt = Convert.ToString(v, inv) ?? "";
                    if (txt.Length > largoTexto) largoTexto = txt.Length;
                }
            }
            fechasReales = todasFechas && mx > mn;
            minFecha = mn;
            maxFecha = mx;
        });

        if (n == 0)
        {
            if (orientacion != OrientacionEjeX.Automatica)
                PonerOrientacionEjeX(ejeX, orientacion == OrientacionEjeX.Horizontal);
            return;
        }

        dynamic ax = ejeX;
        int tipoCategoria = SafeCom.Read(() => Convert.ToInt32((object)ax.CategoryType, inv), -4105);
        bool ejeTiempo = fechasReales && tipoCategoria != 2;     // 2 = xlCategoryScale (eje de texto)

        // --- 2) Largo de cada etiqueta (en caracteres) ---
        int largo = largoTexto;
        bool permiteDias = true, permiteMeses = true;
        if (fechasReales)
        {
            string formato = !string.IsNullOrWhiteSpace(formatoSolicitado)
                ? formatoSolicitado!
                : SafeCom.Read(() => Convert.ToString((object)ax.TickLabels.NumberFormat, inv) ?? "", "");
            var info = AnalizarFormatoFecha(formato);
            largo = info.Largo;
            permiteDias = info.TieneDia;
            permiteMeses = info.TieneMes;
        }

        // --- 3) Cuántas etiquetas caben en el ancho del área de trazado ---
        double anchoPlot = SafeCom.Read(() => Convert.ToDouble((object)chart.PlotArea.InsideWidth, inv), 0.0);
        if (anchoPlot <= 0)
            anchoPlot = SafeCom.Read(() => Convert.ToDouble((object)chart.ChartArea.Width, inv), 0.0) * 0.85;
        if (anchoPlot <= 0)
        {
            if (orientacion != OrientacionEjeX.Automatica)
                PonerOrientacionEjeX(ejeX, orientacion == OrientacionEjeX.Horizontal);
            return;
        }

        double anchoH = largo * fuente * FactorAnchoCaracter + fuente * SeparacionEtiquetaH;
        double anchoV = fuente * AnchoEtiquetaVertical;
        int capH = Math.Max(1, (int)Math.Floor(anchoPlot / anchoH));
        int capV = Math.Max(1, (int)Math.Floor(anchoPlot / anchoV));

        // --- 4a) Eje de fechas (escala de tiempo): unidad principal en días / meses / años ---
        if (ejeTiempo)
        {
            double span = Math.Max(1.0, maxFecha - minFecha);
            int unidadBase = SafeCom.Read(() => Convert.ToInt32((object)ax.BaseUnit, inv), 0);
            var pasos = PasosFecha(permiteDias, permiteMeses, unidadBase);

            int Cuenta(PasoFecha p) => (int)Math.Floor(span / p.Dias) + 1;
            PasoFecha Elegir(int capacidad) =>
                pasos.FirstOrDefault(p => Cuenta(p) <= capacidad) ?? pasos[pasos.Count - 1];

            PasoFecha pasoH = Elegir(capH);
            PasoFecha pasoV = Elegir(capV);
            int cuentaH = Cuenta(pasoH), cuentaV = Cuenta(pasoV);

            bool horizontalT = orientacion switch
            {
                OrientacionEjeX.Horizontal => true,
                OrientacionEjeX.Vertical => false,
                _ => cuentaH >= Math.Min(MinEtiquetasHorizontalesFechas, cuentaV) || cuentaH * 2 >= cuentaV
            };
            PasoFecha paso = horizontalT ? pasoH : pasoV;

            bool aplicado = SafeCom.Read(() =>
            {
                ax.MajorUnitScale = paso.Escala;
                ax.MajorUnit = (double)paso.Unidad;
                return Convert.ToInt32((object)ax.MajorUnitScale, inv) == paso.Escala;
            }, false);

            if (aplicado)
            {
                PonerOrientacionEjeX(ejeX, horizontalT);
                return;
            }
            // Si Excel no trata el eje como escala de tiempo, se sigue con el método por categorías.
        }

        // --- 4b) Eje de categorías: una etiqueta cada N categorías ---
        int pasoCatH = Math.Max(1, (int)Math.Ceiling(n / (double)capH));
        int pasoCatV = Math.Max(1, (int)Math.Ceiling(n / (double)capV));
        int cH = (int)Math.Ceiling(n / (double)pasoCatH);
        int cV = (int)Math.Ceiling(n / (double)pasoCatV);

        bool horizontal = orientacion switch
        {
            OrientacionEjeX.Horizontal => true,
            OrientacionEjeX.Vertical => false,
            // fechas como categorías: saltar etiquetas es normal; texto: solo horizontal si caben todas
            _ => fechasReales
                ? cH >= Math.Min(MinEtiquetasHorizontalesFechas, cV) || cH * 2 >= cV
                : pasoCatH == 1
        };
        int pasoCat = horizontal ? pasoCatH : pasoCatV;

        PonerOrientacionEjeX(ejeX, horizontal);
        SafeCom.Run(() => { ax.TickLabelSpacing = pasoCat; });
        SafeCom.Run(() => { ax.TickMarkSpacing = pasoCat; });
    }

    private static void UbicarAreaTrazadoSobreLeyenda(Excel.Chart chart, float fuente)
    {
        SafeCom.Run(() =>
        {
            chart.Refresh();
            var inv = System.Globalization.CultureInfo.InvariantCulture;
            double alto = Convert.ToDouble((object)chart.ChartArea.Height, inv);
            double legTop = Convert.ToDouble((object)chart.Legend.Top, inv);
            if (alto <= 0 || legTop <= 0) return;

            double margen = Math.Max(4.0, fuente * 0.4);
            double top = margen;
            double altoPlot = legTop - margen - top;       // termina un margen antes de la leyenda
            if (altoPlot < alto * 0.35) return;            // gráfico muy pequeño: dejar el layout automático

            var pa = chart.PlotArea;
            pa.Top = top;
            pa.Height = altoPlot;
        });
    }

    // =============== TAMAÑO DE FUENTE PROPORCIONAL ===============
    // Tamaño de fuente de ejes/leyenda = menor entre:
    //   · FuenteRatioAlto  × alto del gráfico   (4,3 %  → 14 pt en 11,5 cm de alto)
    //   · FuenteRatioAncho × ancho del gráfico  (3,1 %  → 14 pt en 16 cm de ancho)
    // limitado a [FuenteMinPt, FuenteMaxPt]. Las etiquetas de datos usan 80 % de ese tamaño.
    public const double FuenteRatioAlto = 0.043;
    public const double FuenteRatioAncho = 0.031;
    public const float FuenteMinPt = 7f;
    public const float FuenteMaxPt = 18f;
    public const double FuenteRatioEtiquetas = 0.8;

    public static float CalcularFuenteAuto(Excel.Chart chart)
    {
        double alto = 0, ancho = 0;
        SafeCom.Run(() =>
        {
            if (chart.Parent is Excel.ChartObject co)
            {
                alto = Convert.ToDouble((object)co.Height, System.Globalization.CultureInfo.InvariantCulture);
                ancho = Convert.ToDouble((object)co.Width, System.Globalization.CultureInfo.InvariantCulture);
            }
        });
        if (alto <= 0 || ancho <= 0)
        {
            SafeCom.Run(() =>
            {
                alto = Convert.ToDouble((object)chart.ChartArea.Height, System.Globalization.CultureInfo.InvariantCulture);
                ancho = Convert.ToDouble((object)chart.ChartArea.Width, System.Globalization.CultureInfo.InvariantCulture);
            });
        }
        if (alto <= 0 || ancho <= 0) return 14f;

        double t = Math.Min(alto * FuenteRatioAlto, ancho * FuenteRatioAncho);
        t = Math.Round(t);
        return (float)Math.Max(FuenteMinPt, Math.Min(FuenteMaxPt, t));
    }

    public static float FuenteEfectiva(Excel.Chart chart, OpcionesFormatoLeon o)
        => o.FuenteAutomatica ? CalcularFuenteAuto(chart) : o.TamanoFuenteEjes;

    public static float FuenteEtiquetas(float fuenteEjes)
        => (float)Math.Max(FuenteMinPt, Math.Round(fuenteEjes * FuenteRatioEtiquetas));

    // =============== BLOQUES ===============

    private static void AplicarDimensiones(Excel.Chart chart, OpcionesFormatoLeon o, bool respetar)
    {
        if (!respetar && chart.Parent is Excel.ChartObject co)
        {
            co.Width = o.AnchoCm * PuntosPorCm;
            co.Height = o.AltoCm * PuntosPorCm;
        }
    }

    private static void AplicarFondoYTipografia(Excel.Chart chart, OpcionesFormatoLeon o, float fuente)
    {
        chart.ChartArea.Format.Line.Visible = Office.MsoTriState.msoFalse;

        TipoFondo tf = o.Fondo ?? (o.FondoBlanco ? TipoFondo.Blanco : TipoFondo.PiedraClara);
        if (tf == TipoFondo.Transparente)
        {
            chart.ChartArea.Format.Fill.Visible = Office.MsoTriState.msoFalse;
        }
        else
        {
            int colorFondo = tf == TipoFondo.Blanco
                ? LeonPalette.Blanco.Ole
                : LeonPalette.PiedraClara.Ole;
            chart.ChartArea.Format.Fill.Visible = Office.MsoTriState.msoTrue;
            chart.ChartArea.Format.Fill.Solid();
            chart.ChartArea.Format.Fill.ForeColor.RGB = colorFondo;
        }

        SafeCom.Run(() =>
        {
            chart.PlotArea.Format.Line.Visible = Office.MsoTriState.msoFalse;
            chart.PlotArea.Format.Fill.Visible = Office.MsoTriState.msoFalse;
        });

        SafeCom.Run(() =>
        {
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Name = "Verdana";
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Size = fuente;
        });
    }

    private static void AplicarEstiloASerie(Excel.Series s, RolSerie rol, int colorOle, bool trama,
        float tamanoEtiqueta = 10f)
    {
        switch (rol)
        {
            case RolSerie.Linea:
                // Primero los marcadores y DESPUÉS la línea: cambiar el estilo de marcador
                // puede devolver la línea al color automático en algunas versiones de Excel.
                SafeCom.Run(() => s.MarkerStyle = Excel.XlMarkerStyle.xlMarkerStyleNone);
                AplicarLineaSerie(s, colorOle, 2.25f, Office.MsoLineDashStyle.msoLineSolid);
                break;

            case RolSerie.LineaMarcador:
                SafeCom.Run(() => s.MarkerStyle = Excel.XlMarkerStyle.xlMarkerStyleCircle);
                SafeCom.Run(() => s.MarkerSize = 8);
                SafeCom.Run(() => s.MarkerForegroundColor = colorOle);
                SafeCom.Run(() => s.MarkerBackgroundColor = colorOle);
                AplicarLineaSerie(s, colorOle, 2.25f, Office.MsoLineDashStyle.msoLineSolid);
                break;

            case RolSerie.TotalLineaMarcador:
                // Total: línea del color elegido + marcador circular con
                // RELLENO BLANCO y BORDE del color (destaca sobre barras apiladas).
                // Etiquetas de datos activadas automáticamente en negro.
                SafeCom.Run(() => s.MarkerStyle = Excel.XlMarkerStyle.xlMarkerStyleCircle);
                SafeCom.Run(() => s.MarkerSize = 9);
                SafeCom.Run(() => s.MarkerForegroundColor = colorOle);               // borde del marcador
                SafeCom.Run(() => s.MarkerBackgroundColor = LeonPalette.Blanco.Ole);  // relleno blanco
                AplicarLineaSerie(s, colorOle, 1.75f, Office.MsoLineDashStyle.msoLineSolid);
                SafeCom.Run(() => s.HasDataLabels = true);
                AplicarDataLabelsTotal(s, tamanoEtiqueta);
                break;

            case RolSerie.LineaPunteadaRef:
                SafeCom.Run(() => s.MarkerStyle = Excel.XlMarkerStyle.xlMarkerStyleCircle);
                SafeCom.Run(() => s.MarkerSize = 8);
                SafeCom.Run(() => s.MarkerForegroundColor = colorOle);
                SafeCom.Run(() => s.MarkerBackgroundColor = colorOle);
                AplicarLineaSerie(s, colorOle, 2.25f, Office.MsoLineDashStyle.msoLineSysDash);
                break;

            case RolSerie.TotalDiamanteSinLinea:
                // Total sin línea: solo marcador diamante (relleno blanco, borde del color).
                s.Format.Line.Visible = Office.MsoTriState.msoFalse;
                SafeCom.Run(() =>
                {
                    s.MarkerStyle = Excel.XlMarkerStyle.xlMarkerStyleDiamond;
                    s.MarkerSize = 10;
                    s.MarkerForegroundColor = colorOle;
                    s.MarkerBackgroundColor = LeonPalette.Blanco.Ole;
                });
                SafeCom.Run(() => s.HasDataLabels = true);
                AplicarDataLabelsTotal(s, tamanoEtiqueta);
                break;

            case RolSerie.ColumnaAgrupada:
            case RolSerie.ColumnaApilada:
            case RolSerie.BarraHorizontal:
            case RolSerie.Area:
                s.Format.Fill.Visible = Office.MsoTriState.msoTrue;
                if (trama)
                {
                    SafeCom.Run(() =>
                    {
                        s.Format.Fill.Patterned(Office.MsoPatternType.msoPatternWideDownwardDiagonal);
                        s.Format.Fill.ForeColor.RGB = colorOle;
                        s.Format.Fill.BackColor.RGB = LeonPalette.PiedraClara.Ole;
                    });
                }
                else
                {
                    s.Format.Fill.Solid();
                    s.Format.Fill.ForeColor.RGB = colorOle;
                }
                s.Format.Line.Visible = Office.MsoTriState.msoFalse;
                break;
        }
    }

    /// <summary>
    /// Aplica color, grosor y trazo a la línea de una serie. Cada propiedad va aislada
    /// (una falla no bloquea las demás) y se verifica el color leyéndolo de vuelta:
    /// si Format.Line no lo tomó, se reintenta con la API clásica (Series.Border).
    /// </summary>
    private static void AplicarLineaSerie(Excel.Series s, int colorOle, float peso,
        Office.MsoLineDashStyle dash)
    {
        SafeCom.Run(() => s.Format.Line.Visible = Office.MsoTriState.msoTrue);
        SafeCom.Run(() => s.Format.Line.ForeColor.RGB = colorOle);
        SafeCom.Run(() => s.Format.Line.Weight = peso);
        SafeCom.Run(() => s.Format.Line.DashStyle = dash);

        int actual = SafeCom.Read<int>(() => Convert.ToInt32((object?)s.Format.Line.ForeColor.RGB,
            System.Globalization.CultureInfo.InvariantCulture), -1);
        if (actual != colorOle)
        {
            SafeCom.Run(() => s.Border.Color = colorOle);
            SafeCom.Run(() => s.Format.Line.ForeColor.RGB = colorOle);
        }
    }

    private static bool EsRolDeLinea(RolSerie rol) => rol is RolSerie.Linea or RolSerie.LineaMarcador
        or RolSerie.LineaPunteadaRef or RolSerie.TotalLineaMarcador;

    private static (float Peso, Office.MsoLineDashStyle Trazo) EstiloLineaDeRol(RolSerie rol) => rol switch
    {
        RolSerie.TotalLineaMarcador => (1.75f, Office.MsoLineDashStyle.msoLineSolid),
        RolSerie.LineaPunteadaRef => (2.25f, Office.MsoLineDashStyle.msoLineSysDash),
        _ => (2.25f, Office.MsoLineDashStyle.msoLineSolid)
    };

    private static void AjustarGapWidthOverlap(Excel.Chart chart, List<SerieConfig> seriesCfg)
    {
        SafeCom.Run(() =>
        {
            var grupos = (Excel.ChartGroups)chart.ChartGroups();
            for (int g = 1; g <= grupos.Count; g++)
            {
                var grp = (Excel.ChartGroup)chart.ChartGroups(g);
                bool tieneApiladas = seriesCfg.Any(x => x.Rol == RolSerie.ColumnaApilada);
                SafeCom.Run(() =>
                {
                    grp.GapWidth = tieneApiladas ? 40 : 45;
                    if (tieneApiladas) grp.Overlap = 100;
                });
            }
        });
    }

    private static void FormatearEjes(Excel.Chart chart, OpcionesFormatoLeon o,
        List<SerieConfig> seriesCfg, int totalSeries, float fuente)
    {
        FormatearEje(chart, Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary,
            fuente, esValor: false, esSecundario: false);
        FormatearEje(chart, Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlPrimary,
            fuente, esValor: true, esSecundario: false);
        if (seriesCfg.Any(s => s.EjeSecundario) && totalSeries > 1)
        {
            FormatearEje(chart, Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlSecondary,
                fuente, esValor: true, esSecundario: true);
        }

        // Formato personalizado del eje X (categoría) si se especificó
        if (!string.IsNullOrEmpty(o.FormatoFechaEjeX))
        {
            SafeCom.Run(() =>
            {
                var ejeX = (Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory,
                    Excel.XlAxisGroup.xlPrimary);
                ejeX.TickLabels.NumberFormat = o.FormatoFechaEjeX!;
            });
        }
    }

    private static void FormatearEje(
        Excel.Chart chart, Excel.XlAxisType tipo, Excel.XlAxisGroup grupo,
        float tamanoFuente, bool esValor, bool esSecundario)
    {
        Excel.Axis? eje = SafeCom.Read<Excel.Axis?>(() => (Excel.Axis)chart.Axes(tipo, grupo), null);
        if (eje == null) return;

        SafeCom.Run(() =>
        {
            eje.Format.Line.Visible = Office.MsoTriState.msoTrue;
            eje.Format.Line.ForeColor.RGB = LeonPalette.Negro.Ole;
            eje.Format.Line.Weight = 0.75f;
            eje.MajorTickMark = Excel.XlTickMark.xlTickMarkOutside;

            eje.TickLabels.Font.Name = "Verdana";
            eje.TickLabels.Font.Size = tamanoFuente;
            eje.TickLabels.Font.Color = LeonPalette.Negro.Ole;

            // Para el eje X (categorías): pegar las etiquetas al BORDE INFERIOR
            // del plot area, no al eje físico. Esto evita que caigan al medio
            // del gráfico cuando hay valores negativos.
            if (tipo == Excel.XlAxisType.xlCategory)
            {
                eje.TickLabelPosition = Excel.XlTickLabelPosition.xlTickLabelPositionLow;
            }

            if (esValor && !esSecundario)
            {
                eje.HasMajorGridlines = true;
                eje.MajorGridlines.Format.Line.Visible = Office.MsoTriState.msoTrue;
                eje.MajorGridlines.Format.Line.ForeColor.RGB = LeonPalette.GridGris.Ole;
                eje.MajorGridlines.Format.Line.Weight = 0.75f;
            }
            else if (esSecundario)
            {
                eje.HasMajorGridlines = false;
            }
        });
    }

    private static void AplicarTitulo(Excel.Chart chart, OpcionesFormatoLeon o)
    {
        if (o.AplicarTituloYUnidad && !string.IsNullOrWhiteSpace(o.Titulo))
        {
            chart.HasTitle = true;
            string l1 = o.Titulo.Trim().ToUpperInvariant();
            string l2 = o.Unidad.Trim();

            SafeCom.Run(() =>
            {
                var tr = chart.ChartTitle.Format.TextFrame2.TextRange;
                tr.Text = string.IsNullOrEmpty(l2) ? l1 : $"{l1}\r{l2}";

                var p1 = tr.Paragraphs[1, 1];
                p1.Font.Name = "Verdana";
                p1.Font.Size = 24f;
                p1.Font.Bold = Office.MsoTriState.msoTrue;
                p1.Font.Fill.Visible = Office.MsoTriState.msoTrue;
                p1.Font.Fill.Solid();
                p1.Font.Fill.ForeColor.RGB = LeonPalette.MarronOscuro.Ole;

                if (!string.IsNullOrEmpty(l2))
                {
                    var p2 = tr.Paragraphs[2, 1];
                    p2.Font.Name = "Verdana";
                    p2.Font.Size = 14f;
                    p2.Font.Bold = Office.MsoTriState.msoFalse;
                    p2.Font.Fill.Visible = Office.MsoTriState.msoTrue;
                    p2.Font.Fill.Solid();
                    p2.Font.Fill.ForeColor.RGB = LeonPalette.MarronOscuro.Ole;
                }
            });
        }
        else if (o.AplicarTituloYUnidad && string.IsNullOrWhiteSpace(o.Titulo))
        {
            chart.HasTitle = false;
        }
    }

    private static void AplicarLeyenda(Excel.Chart chart, OpcionesFormatoLeon o, int totalSeries, float fuente)
    {
        bool mostrar = o.MostrarLeyenda
                       && o.Arquetipo != ArquetipoGrafico.PanelIndividual
                       && totalSeries > 1;
        chart.HasLegend = mostrar;
        if (mostrar)
        {
            SafeCom.Run(() =>
            {
                chart.Legend.Position = Excel.XlLegendPosition.xlLegendPositionBottom;
                chart.Legend.IncludeInLayout = true;
                chart.Legend.Font.Name = "Verdana";
                chart.Legend.Font.Size = fuente;
                chart.Legend.Font.Color = LeonPalette.Negro.Ole;
                chart.Legend.Format.Line.Visible = Office.MsoTriState.msoFalse;
                chart.Legend.Format.Fill.Visible = Office.MsoTriState.msoFalse;
            });
        }
    }

    // =============== HELPERS ===============

    public static Excel.XlChartType TipoBaseDeArquetipo(ArquetipoGrafico arq) => arq switch
    {
        ArquetipoGrafico.LineasTendencia => Excel.XlChartType.xlLine,
        ArquetipoGrafico.LineasConMarcadores => Excel.XlChartType.xlLineMarkers,
        ArquetipoGrafico.PanelIndividual => Excel.XlChartType.xlLineMarkers,
        ArquetipoGrafico.ColumnasAgrupadas => Excel.XlChartType.xlColumnClustered,
        ArquetipoGrafico.ColumnasApiladasMasTotal => Excel.XlChartType.xlColumnStacked,
        ArquetipoGrafico.BarrasHorizontales => Excel.XlChartType.xlBarClustered,
        ArquetipoGrafico.AreaMasLineas => Excel.XlChartType.xlLine,
        _ => Excel.XlChartType.xlLine
    };

    private static Excel.XlChartType RolATipoExcel(RolSerie rol) => rol switch
    {
        RolSerie.Linea => Excel.XlChartType.xlLine,
        RolSerie.LineaMarcador => Excel.XlChartType.xlLineMarkers,
        RolSerie.LineaPunteadaRef => Excel.XlChartType.xlLineMarkers,
        RolSerie.ColumnaAgrupada => Excel.XlChartType.xlColumnClustered,
        RolSerie.ColumnaApilada => Excel.XlChartType.xlColumnStacked,
        RolSerie.TotalLineaMarcador => Excel.XlChartType.xlLineMarkers,
        RolSerie.TotalDiamanteSinLinea => Excel.XlChartType.xlLineMarkers,
        RolSerie.BarraHorizontal => Excel.XlChartType.xlBarClustered,
        RolSerie.Area => Excel.XlChartType.xlArea,
        _ => Excel.XlChartType.xlLine
    };

    private static string RolAGrupoOrden(RolSerie rol) => rol switch
    {
        RolSerie.ColumnaAgrupada => "ColCluster",
        RolSerie.ColumnaApilada => "ColStack",
        RolSerie.BarraHorizontal => "BarHoriz",
        RolSerie.Area => "Area",
        _ => "Line"
    };

    // =====================================================================
    // PASO 3 + 4: APLICAR DESTACADOS Y REGLAS DE ETIQUETADO
    // =====================================================================

    /// <summary>
    /// Aplica las reglas de etiquetado (último, primer y último, cada enero, etc.)
    /// y los puntos destacados (trama/color/etiqueta individual) sobre el gráfico.
    /// Debe llamarse DESPUÉS de Aplicar() para que las series ya tengan su estilo base.
    /// </summary>
    /// <summary>
    /// Aplica reglas y destacados. Retorna el número total de puntos etiquetados
    /// (útil como feedback para el usuario).
    /// </summary>
    public static int AplicarDestacadosYReglas(
        Excel.Chart chart,
        List<LabelingRule> reglas,
        List<PointHighlight> destacados,
        PosicionEtiqueta posEtiq = PosicionEtiqueta.Arriba,
        float tamanoFuenteEtiquetas = 11f,
        Dictionary<string, EstiloEtiqueta>? estilos = null,
        IReadOnlyCollection<string>? seriesTotal = null)
    {
        int totalEtiquetados = 0;

        // Estilo de etiquetas de una serie: el propio, o el base ("*" = todas), o el por defecto.
        EstiloEtiqueta EstiloDe(string nombreSerie)
        {
            if (estilos != null)
            {
                if (estilos.TryGetValue(nombreSerie, out var propio)) return propio;
                if (estilos.TryGetValue("*", out var baseEst)) return baseEst;
            }
            return new EstiloEtiqueta();
        }

        var seriesCol = (Excel.SeriesCollection)chart.SeriesCollection();
        int totalSeries = seriesCol.Count;

        var mapaSeries = new Dictionary<string, Excel.Series>(StringComparer.OrdinalIgnoreCase);
        for (int i = 1; i <= totalSeries; i++)
        {
            var s = seriesCol.Item(i);
            string nombre = SafeCom.Read(() => s.Name, $"Serie {i}");
            if (!mapaSeries.ContainsKey(nombre)) mapaSeries[nombre] = s;
        }

        // Añadir series desde FullSeriesCollection (Excel 2013+) usando dynamic
        SafeCom.Run(() =>
        {
            dynamic chartDyn = chart;
            dynamic fsc = chartDyn.FullSeriesCollection();
            int fc = (int)fsc.Count;
            for (int i = 1; i <= fc; i++)
            {
                SafeCom.Run(() =>
                {
                    dynamic sDyn = fsc.Item(i);
                    Excel.Series s = (Excel.Series)sDyn;
                    string nom = SafeCom.Read(() => s.Name, "");
                    if (!string.IsNullOrEmpty(nom) && !mapaSeries.ContainsKey(nom))
                        mapaSeries[nom] = s;
                });
            }
        });

        // Una serie Total conserva sus etiquetas propias (en todos los puntos) salvo que el
        // usuario haya elegido una regla de etiquetado que la afecte: en ese caso mandan las reglas.
        bool ReglaAfectaA(string nombreSerie) =>
            reglas != null && reglas.Any(r =>
                r.Tipo != TipoReglaEtiquetado.Ninguna
                && r.Tipo != TipoReglaEtiquetado.Todos      // el Total ya muestra todas sus etiquetas
                && (string.IsNullOrEmpty(r.SerieObjetivo)
                    || string.Equals(r.SerieObjetivo, nombreSerie, StringComparison.OrdinalIgnoreCase)));

        bool EsTotalConEtiquetasPropias(string nombreSerie) =>
            seriesTotal != null
            && seriesTotal.Contains(nombreSerie, StringComparer.OrdinalIgnoreCase)
            && !ReglaAfectaA(nombreSerie);

        // Las series ocultas (filtradas) no se etiquetan ni se destacan.
        var ocultas = new HashSet<string>(
            mapaSeries.Where(kv => ChartReader.EstaFiltrada(kv.Value)).Select(kv => kv.Key),
            StringComparer.OrdinalIgnoreCase);

        // 1. Limpiar etiquetas y destacados previos de todas las series
        foreach (var kv in mapaSeries)
        {
            if (ocultas.Contains(kv.Key)) continue;
            if (EsTotalConEtiquetasPropias(kv.Key)) continue;
            var s = kv.Value;
            SafeCom.Run(() => s.HasDataLabels = false);
            LimpiarPuntosIndividuales(s);
        }

        // 2. Aplicar reglas de etiquetado
        if (reglas != null)
        {
            foreach (var regla in reglas)
            {
                if (regla.Tipo == TipoReglaEtiquetado.Ninguna) continue;

                var seriesAfectadas = string.IsNullOrEmpty(regla.SerieObjetivo)
                    ? mapaSeries.Where(kv => !ocultas.Contains(kv.Key)).Select(kv => kv.Value).ToList()
                    : (mapaSeries.TryGetValue(regla.SerieObjetivo!, out var sObj) && !ocultas.Contains(regla.SerieObjetivo!)
                        ? new List<Excel.Series> { sObj }
                        : new List<Excel.Series>());

                foreach (var s in seriesAfectadas)
                {
                    if (regla.Tipo == TipoReglaEtiquetado.Todos)
                    {
                        // Todos los puntos: etiquetas a nivel de serie (una sola operación en
                        // Excel, mucho más rápido que punto por punto en series diarias).
                        string nombreTodos = SafeCom.Read(() => s.Name, "");
                        if (seriesTotal != null
                            && seriesTotal.Contains(nombreTodos, StringComparer.OrdinalIgnoreCase))
                            continue;      // la serie Total conserva sus propias etiquetas
                        totalEtiquetados += AplicarEtiquetasATodaLaSerie(s, posEtiq,
                            tamanoFuenteEtiquetas, EstiloDe(nombreTodos));
                        continue;
                    }

                    var xValues = SafeCom.Read<object?>(() => s.XValues, null);
                    var contexto = FrequencyDetector.Detectar(xValues);
                    var valoresY = ChartReader.LeerVectorNumerico(s);

                    var indices = LabelingRuleEngine.ResolverIndices(regla, contexto, valoresY);
                    string nombreS = SafeCom.Read(() => s.Name, "");
                    AplicarEtiquetasAPuntos(s, indices, posEtiq, tamanoFuenteEtiquetas, EstiloDe(nombreS));
                    totalEtiquetados += indices.Count;
                }
            }
        }

        // 3. Aplicar destacados puntuales
        if (destacados != null)
        {
            foreach (var dest in destacados)
            {
                if (!mapaSeries.TryGetValue(dest.SerieNombre, out var s)) continue;
                if (ocultas.Contains(dest.SerieNombre)) continue;
                AplicarDestacadoAPuntos(s, dest, tamanoFuenteEtiquetas, EstiloDe(dest.SerieNombre));
                if (dest.MostrarEtiqueta) totalEtiquetados += dest.IndicesPuntos.Count;
            }
        }

        // 4. Última palabra: las series Total que conservan sus etiquetas mantienen su formato
        //    numérico (enteros) pase lo que pase con los pasos anteriores.
        if (seriesTotal != null)
        {
            foreach (var kv in mapaSeries)
            {
                if (ocultas.Contains(kv.Key)) continue;
                if (!seriesTotal.Contains(kv.Key, StringComparer.OrdinalIgnoreCase)) continue;
                if (!EsTotalConEtiquetasPropias(kv.Key)) continue;

                var sTotal = kv.Value;
                if (!SafeCom.Read(() => sTotal.HasDataLabels, false)) continue;
                var dlsTotal = SafeCom.Read<Excel.DataLabels?>(
                    () => (Excel.DataLabels)sTotal.DataLabels(), null);
                if (dlsTotal != null)
                    AplicarFormatoNumeroEtiquetas(sTotal, dlsTotal, FormatoNumeroTotal);
            }
        }

        return totalEtiquetados;
    }

    private static void LimpiarPuntosIndividuales(Excel.Series s)
    {
        var puntos = SafeCom.Read<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return;

        int total = SafeCom.Read(() => puntos.Count, 0);
        for (int i = 1; i <= total; i++)
        {
            var pt = SafeCom.Read<Excel.Point?>(() => puntos.Item(i), null);
            if (pt == null) continue;
            SafeCom.Run(() => pt.HasDataLabel = false);
        }
    }

    /// <summary>
    /// Etiqueta todos los puntos de la serie con el mismo aspecto que las etiquetas por regla.
    /// Devuelve la cantidad de puntos de la serie.
    /// </summary>
    private static int AplicarEtiquetasATodaLaSerie(Excel.Series s, PosicionEtiqueta posicion,
        float tamano, EstiloEtiqueta estilo)
    {
        // Las etiquetas de toda la serie no toman el formato numérico igual que las de un punto
        // suelto (Excel las vincula a la primera celda de la serie y pueden salir con muchos
        // decimales). Se lee el formato que usaría la etiqueta del último punto y se aplica a todas.
        string? formatoNumero = LeerFormatoNumeroEtiquetaUltimoPunto(s);

        SafeCom.Run(() => s.HasDataLabels = true);
        Excel.DataLabels? dls = SafeCom.Read<Excel.DataLabels?>(
            () => (Excel.DataLabels)s.DataLabels(), null);
        if (dls == null) return 0;

        int colorTexto = ColorTextoEtiqueta(s, estilo);
        var posExcel = PosicionAExcel(posicion);

        SafeCom.Run(() => dls.Position = posExcel);
        SafeCom.Run(() => dls.Font.Name = "Verdana");
        SafeCom.Run(() => dls.Font.Size = tamano);
        SafeCom.Run(() => dls.Font.Bold = true);
        SafeCom.Run(() => dls.Font.Color = colorTexto);
        SafeCom.Run(() => dls.Format.Line.Visible = Office.MsoTriState.msoFalse);
        AplicarFondoEtiqueta(() => dls.Format.Fill, estilo.ConFondo);

        // Formato numérico al final (después del relleno, que puede devolverlo al vinculado)
        if (!string.IsNullOrEmpty(formatoNumero))
            AplicarFormatoNumeroEtiquetas(s, dls, formatoNumero!);
        else
            SafeCom.Run(() => dls.NumberFormatLinked = true);

        return SafeCom.Read(() => ((Excel.Points)s.Points()).Count, 0);
    }

    /// <summary>
    /// Formato numérico que muestra la etiqueta del último punto de la serie (el formato de su
    /// celda de origen). null si no se pudo leer o es "General".
    /// </summary>
    private static string? LeerFormatoNumeroEtiquetaUltimoPunto(Excel.Series s)
    {
        var puntos = SafeCom.Read<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return null;
        int n = SafeCom.Read(() => puntos.Count, 0);
        if (n < 1) return null;

        var pt = SafeCom.Read<Excel.Point?>(() => puntos.Item(n), null);
        if (pt == null) return null;

        bool teniaEtiqueta = SafeCom.Read(() => pt.HasDataLabel, false);
        if (!teniaEtiqueta) SafeCom.Run(() => pt.HasDataLabel = true);

        string? formato = SafeCom.Read<string?>(
            () => Convert.ToString((object?)pt.DataLabel.NumberFormat, System.Globalization.CultureInfo.InvariantCulture),
            null);

        if (!teniaEtiqueta) SafeCom.Run(() => pt.HasDataLabel = false);

        if (string.IsNullOrWhiteSpace(formato)
            || string.Equals(formato, "General", StringComparison.OrdinalIgnoreCase))
            return null;
        return formato;
    }

    private static void AplicarEtiquetasAPuntos(Excel.Series s, List<int> indices,
        PosicionEtiqueta posicion, float tamano, EstiloEtiqueta estilo)
    {
        var puntos = SafeCom.Read<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return;

        int colorTexto = ColorTextoEtiqueta(s, estilo);

        var posExcel = PosicionAExcel(posicion);
        int total = SafeCom.Read(() => puntos.Count, 0);
        foreach (int idx0 in indices)
        {
            int idx1 = idx0 + 1;
            if (idx1 < 1 || idx1 > total) continue;

            var pt = SafeCom.Read<Excel.Point?>(() => puntos.Item(idx1), null);
            if (pt == null) continue;

            SafeCom.Run(() =>
            {
                pt.HasDataLabel = true;
                pt.DataLabel.Position = posExcel;
                pt.DataLabel.Font.Name = "Verdana";
                pt.DataLabel.Font.Size = tamano;
                pt.DataLabel.Font.Bold = true;
                pt.DataLabel.Font.Color = colorTexto;
                pt.DataLabel.Format.Line.Visible = Office.MsoTriState.msoFalse;
            });
            // Fondo: degradado radial blanco (igual que Format Data Label > Gradient fill > Radial)
            // o sin fondo, según el estilo de la serie.
            AplicarFondoEtiqueta(() => pt.DataLabel.Format.Fill, estilo.ConFondo);
        }
    }

    /// <summary>
    /// Aplica estilo de etiquetas de la serie Total: Verdana 10 pt negrita negro,
    /// posición al pie del punto, fondo blanco semi-transparente. Cada propiedad
    /// en un SafeCom.Run separado para que una falla no bloquee a las demás.
    /// </summary>
    private static void AplicarDataLabelsTotal(Excel.Series s, float tamano)
    {
        Excel.DataLabels? dls = SafeCom.Read<Excel.DataLabels?>(
            () => (Excel.DataLabels)s.DataLabels(), null);
        if (dls == null) return;

        SafeCom.Run(() => dls.Font.Name = "Verdana");
        SafeCom.Run(() => dls.Font.Size = tamano);
        SafeCom.Run(() => dls.Font.Bold = true);
        SafeCom.Run(() => dls.Font.Color = LeonPalette.Negro.Ole);
        SafeCom.Run(() => dls.Position = Excel.XlDataLabelPosition.xlLabelPositionBelow);

        // Fondo: degradado radial blanco con transparencia
        AplicarFondoEtiqueta(() => dls.Format.Fill, true);
        SafeCom.Run(() => dls.Format.Line.Visible = Office.MsoTriState.msoFalse);

        // El formato numérico va AL FINAL: cambiar el relleno de las etiquetas puede devolverlas
        // al formato vinculado a la celda (en datos con decimales, salen con todos sus decimales).
        AplicarFormatoNumeroEtiquetas(s, dls, FormatoNumeroTotal);
    }

    /// <summary>Formato de las etiquetas de la serie Total: enteros con separador de miles.</summary>
    private const string FormatoNumeroTotal = "#,##0;-#,##0";

    /// <summary>
    /// Fija el formato numérico de las etiquetas de una serie y lo comprueba: si Excel no lo
    /// conserva a nivel de serie, se aplica punto por punto.
    /// </summary>
    private static void AplicarFormatoNumeroEtiquetas(Excel.Series s, Excel.DataLabels dls, string formato)
    {
        SafeCom.Run(() => dls.NumberFormatLinked = false);
        SafeCom.Run(() => dls.NumberFormat = formato);

        string? leido = SafeCom.Read<string?>(
            () => Convert.ToString((object?)dls.NumberFormat, System.Globalization.CultureInfo.InvariantCulture),
            null);
        if (string.Equals(leido, formato, StringComparison.Ordinal)) return;

        // Respaldo: punto por punto
        var puntos = SafeCom.Read<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return;
        int n = SafeCom.Read(() => puntos.Count, 0);
        for (int i = 1; i <= n; i++)
        {
            var pt = SafeCom.Read<Excel.Point?>(() => puntos.Item(i), null);
            if (pt == null) continue;
            if (!SafeCom.Read(() => pt.HasDataLabel, false)) continue;
            SafeCom.Run(() => pt.DataLabel.NumberFormatLinked = false);
            SafeCom.Run(() => pt.DataLabel.NumberFormat = formato);
        }
    }

    // =====================================================================
    // FONDO DE ETIQUETAS: degradado radial blanco
    // Equivale a: Format Data Label > Fill > Gradient fill > Type: Radial,
    // 3 stops (0 %, 50 %, 100 %) en blanco con transparencia creciente hacia
    // los bordes. Ajustar estas 3 constantes cambia el aspecto en todo el add-in.
    // =====================================================================
    private const float EtiqTranspCentro = 0.0f;   // stop al 0 %   (centro de la etiqueta)
    private const float EtiqTranspMedio = 0.5f;    // stop al 50 %
    private const float EtiqTranspBorde = 1.0f;    // stop al 100 % (borde de la etiqueta)

    private static void AplicarFondoEtiqueta(Func<object?> obtenerFill, bool conFondo)
    {
        object? fillObj = SafeCom.Read<object?>(obtenerFill, null);
        if (fillObj == null) return;

        // 'dynamic' porque Format.Fill devuelve Excel.FillFormat (no Office.FillFormat)
        // según la versión de interop, y así evitamos depender del tipo exacto.
        dynamic fill = fillObj;

        if (!conFondo)
        {
            SafeCom.Run(() => fill.Visible = 0);   // msoFalse → etiqueta sin fondo
            return;
        }

        bool degradadoOk = false;
        try
        {
            fill.Visible = -1;                                  // msoTrue
            fill.ForeColor.RGB = LeonPalette.Blanco.Ole;
            fill.BackColor.RGB = LeonPalette.Blanco.Ole;
            fill.TwoColorGradient(7, 1);                        // msoGradientFromCenter (radial), variante 1

            dynamic stops = fill.GradientStops;
            // TwoColorGradient deja 2 stops (0 % y 100 %): añadimos el del 50 %.
            SafeCom.Run(() => stops.Insert(LeonPalette.Blanco.Ole, 0.5f, EtiqTranspMedio, 2));

            int n = (int)stops.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic st = stops.Item(i);
                float pos = (float)st.Position;
                float transp = pos < 0.25f ? EtiqTranspCentro
                             : pos < 0.75f ? EtiqTranspMedio
                             : EtiqTranspBorde;
                SafeCom.Run(() => st.Color.RGB = LeonPalette.Blanco.Ole);
                SafeCom.Run(() => st.Transparency = transp);
            }
            degradadoOk = true;
        }
        catch
        {
            degradadoOk = false;
        }

        if (!degradadoOk)
        {
            // Respaldo: blanco sólido semitransparente
            SafeCom.Run(() => fill.Visible = -1);
            SafeCom.Run(() => fill.Solid());
            SafeCom.Run(() => fill.ForeColor.RGB = LeonPalette.Blanco.Ole);
            SafeCom.Run(() => fill.Transparency = 0.25f);
        }
    }

    /// <summary>
    /// Color del número de la etiqueta: el de la serie (si el estilo lo pide) o marrón oscuro.
    /// </summary>
    private static int ColorTextoEtiqueta(Excel.Series s, EstiloEtiqueta estilo)
        => estilo.ColorDeSerie ? ColorDeSerieOle(s) : LeonPalette.MarronOscuro.Ole;

    /// <summary>
    /// Lee el color visible de la serie: línea para series de línea/dispersión,
    /// relleno para columnas, barras y áreas.
    /// </summary>
    private static int ColorDeSerieOle(Excel.Series s)
    {
        bool esLinea = SafeCom.Read(() =>
        {
            string t = s.ChartType.ToString();
            return t.StartsWith("xlLine", StringComparison.Ordinal)
                   || t.StartsWith("xlXYScatter", StringComparison.Ordinal);
        }, false);

        return SafeCom.Read<int>(() => esLinea
            ? Convert.ToInt32((object?)s.Format.Line.ForeColor.RGB,
                System.Globalization.CultureInfo.InvariantCulture)
            : Convert.ToInt32((object?)s.Format.Fill.ForeColor.RGB,
                System.Globalization.CultureInfo.InvariantCulture),
            LeonPalette.MarronOscuro.Ole);
    }

    private static Excel.XlDataLabelPosition PosicionAExcel(PosicionEtiqueta p) => p switch
    {
        PosicionEtiqueta.Arriba => Excel.XlDataLabelPosition.xlLabelPositionAbove,
        PosicionEtiqueta.Centro => Excel.XlDataLabelPosition.xlLabelPositionCenter,
        PosicionEtiqueta.Abajo => Excel.XlDataLabelPosition.xlLabelPositionBelow,
        _ => Excel.XlDataLabelPosition.xlLabelPositionAbove
    };

    private static void AplicarDestacadoAPuntos(Excel.Series s, PointHighlight dest,
        float tamanoEtiqueta, EstiloEtiqueta estilo)
    {
        var puntos = SafeCom.Read<Excel.Points?>(() => (Excel.Points)s.Points(), null);
        if (puntos == null) return;

        int colorTextoEtiqueta = ColorTextoEtiqueta(s, estilo);

        int total = SafeCom.Read(() => puntos.Count, 0);

        ColorInstitucional? colorDest = string.IsNullOrEmpty(dest.ColorNombre)
            ? null
            : LeonPalette.BuscarPorNombre(dest.ColorNombre!);

        foreach (int idx0 in dest.IndicesPuntos)
        {
            int idx1 = idx0 + 1;
            if (idx1 < 1 || idx1 > total) continue;

            var pt = SafeCom.Read<Excel.Point?>(() => puntos.Item(idx1), null);
            if (pt == null) continue;

            // Etiqueta individual
            if (dest.MostrarEtiqueta)
            {
                SafeCom.Run(() =>
                {
                    pt.HasDataLabel = true;
                    pt.DataLabel.Font.Name = "Verdana";
                    pt.DataLabel.Font.Size = tamanoEtiqueta;
                    pt.DataLabel.Font.Bold = true;
                    pt.DataLabel.Font.Color = colorTextoEtiqueta;
                    pt.DataLabel.Format.Line.Visible = Office.MsoTriState.msoFalse;
                });
                AplicarFondoEtiqueta(() => pt.DataLabel.Format.Fill, estilo.ConFondo);
            }

            // Color por defecto: el de la propia serie (lee del gráfico).
            // Si el usuario eligió un color específico en el checkbox Color,
            // ese tiene prioridad.
            int colorBaseOle;
            if (colorDest != null)
            {
                colorBaseOle = colorDest.Ole;
            }
            else
            {
                // Leer color actual del fill (o línea) de la serie
                colorBaseOle = SafeCom.Read<int>(() =>
                    Convert.ToInt32((object?)s.Format.Fill.ForeColor.RGB,
                        System.Globalization.CultureInfo.InvariantCulture),
                    LeonPalette.Bronce.Ole);
            }

            // Trama diagonal
            if (dest.AplicarTrama)
            {
                SafeCom.Run(() =>
                {
                    pt.Format.Fill.Patterned(Office.MsoPatternType.msoPatternWideDownwardDiagonal);
                    pt.Format.Fill.ForeColor.RGB = colorBaseOle;
                    pt.Format.Fill.BackColor.RGB = LeonPalette.PiedraClara.Ole;
                });
            }
            // Color sólido individual (solo cuando el usuario explícitamente marcó Color)
            else if (dest.CambiarColor && colorDest != null)
            {
                SafeCom.Run(() =>
                {
                    pt.Format.Fill.Visible = Office.MsoTriState.msoTrue;
                    pt.Format.Fill.Solid();
                    pt.Format.Fill.ForeColor.RGB = colorDest.Ole;
                });
            }
        }
    }
}
