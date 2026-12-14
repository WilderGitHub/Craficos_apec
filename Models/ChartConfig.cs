using System.Collections.Generic;

namespace GraficosProAddIn;

/// <summary>
/// Configuración completa de un gráfico que se puede serializar como preset.
/// Incluye opciones base, series, reglas de etiquetado y puntos destacados.
/// </summary>
public sealed class ChartConfig
{
    public OpcionesFormatoLeon Opciones { get; set; } = new();
    public List<SerieConfig> Series { get; set; } = new();
    public List<LabelingRule> ReglasEtiquetado { get; set; } = new();
    public List<PointHighlight> PuntosDestacados { get; set; } = new();
}
