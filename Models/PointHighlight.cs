using System.Collections.Generic;

namespace GraficosProAddIn;

/// <summary>
/// Puntos destacados dentro de una serie. Permite desde el panel
/// (sin clickear el gráfico) seleccionar una serie por nombre y una
/// lista de puntos por índice, y aplicar trama/etiqueta/color distinto.
/// </summary>
public sealed class PointHighlight
{
    public string SerieNombre { get; set; } = string.Empty;

    /// <summary>Índices 0-based de los puntos destacados.</summary>
    public List<int> IndicesPuntos { get; } = new();

    public bool AplicarTrama { get; set; }
    public bool MostrarEtiqueta { get; set; }
    public bool CambiarColor { get; set; }
    public string? ColorNombre { get; set; }

    public PointHighlight Clonar()
    {
        var copia = new PointHighlight
        {
            SerieNombre = SerieNombre,
            AplicarTrama = AplicarTrama,
            MostrarEtiqueta = MostrarEtiqueta,
            CambiarColor = CambiarColor,
            ColorNombre = ColorNombre
        };
        copia.IndicesPuntos.AddRange(IndicesPuntos);
        return copia;
    }
}
