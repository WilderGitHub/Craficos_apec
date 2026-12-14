using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace GraficosProAddIn;

/// <summary>
/// Coordina el ribbon (que no tiene estado propio) con los paneles abiertos
/// (uno por ventana de Excel).
///
/// Guarda el arquetipo seleccionado (el que el ribbon muestra resaltado) y
/// enruta dos acciones del ribbon:
///   · Seleccionar arquetipo → se resalta; si hay un gráfico seleccionado en
///     Excel, además se re-aplica sobre él.
///   · Crear gráfico → crea un gráfico desde el rango seleccionado con el
///     arquetipo resaltado.
/// </summary>
public static class ChartPanelHub
{
    private static readonly List<ChartPanelControl> _paneles = new();

    /// <summary>Arquetipo actualmente seleccionado (resaltado en el ribbon).</summary>
    public static ArquetipoGrafico ArquetipoActual { get; private set; } = ArquetipoGrafico.LineasTendencia;

    public static void Registrar(ChartPanelControl panel)
    {
        if (!_paneles.Contains(panel))
            _paneles.Add(panel);
    }

    public static void Desregistrar(ChartPanelControl panel)
    {
        _paneles.Remove(panel);
    }

    /// <summary>
    /// Fija el arquetipo actual y refresca el resaltado del ribbon.
    /// No dispara ninguna acción sobre gráficos.
    /// </summary>
    public static void FijarArquetipo(ArquetipoGrafico tipo)
    {
        ArquetipoActual = tipo;
        RibbonController.InvalidarEstadoArquetipos();
    }

    /// <summary>
    /// Invocado por el ribbon al pulsar un arquetipo.
    /// </summary>
    public static void SeleccionarArquetipo(ArquetipoGrafico tipo)
    {
        FijarArquetipo(tipo);   // siempre queda resaltado

        // Con un rango seleccionado (sin gráfico activo) solo se marca el arquetipo
        // para el botón "Crear gráfico". Con un gráfico seleccionado también se aplica.
        if (!HayGraficoSeleccionado()) return;

        var panel = TaskPaneManager.PanelDeVentanaActiva();
        if (panel != null)
        {
            try { panel.SeleccionarArquetipoDesdeExterno(tipo); }
            catch { /* panel en estado inválido, ignorar */ }
            return;
        }

        // Sin panel abierto: reconvertir el gráfico seleccionado con opciones por defecto
        var res = ChartEngine.ReconstruirSeriesPorArquetipo(tipo);
        if (res.Exito)
            ChartEngine.AplicarFormatoLeonAGraficoActivo(
                new OpcionesFormatoLeon { Arquetipo = tipo }, res.Series);
    }

    /// <summary>
    /// Invocado por el ribbon al pulsar "Crear gráfico".
    /// </summary>
    public static void CrearGraficoDesdeSeleccion()
    {
        var panel = TaskPaneManager.PanelDeVentanaActiva();
        if (panel != null)
        {
            // El panel usa sus opciones actuales (fondo, fuente, leyenda...) y se refresca solo.
            panel.CrearGraficoDesdeRibbon();
            return;
        }

        var res = ChartEngine.CrearGraficoDesdeSeleccion(
            new OpcionesFormatoLeon { Arquetipo = ArquetipoActual });
        if (!res.Exito)
        {
            MessageBox.Show(
                res.Mensaje + "\n\nTip: haz clic primero en una celda de tu rango de datos " +
                "y luego pulsa 'Crear gráfico'.",
                "Gráficos APEC — No se pudo crear el gráfico",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private static bool HayGraficoSeleccionado()
    {
        try
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            return app.ActiveChart != null;
        }
        catch
        {
            return false;
        }
    }
}
