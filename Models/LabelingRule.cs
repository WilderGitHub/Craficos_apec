using System;
using System.Collections.Generic;

namespace GraficosProAddIn;

/// <summary>
/// Regla declarativa de etiquetado. Se resuelve a una lista concreta de
/// índices de puntos vía LabelingRuleEngine, teniendo en cuenta la
/// frecuencia detectada de la serie.
/// </summary>
public sealed class LabelingRule
{
    public TipoReglaEtiquetado Tipo { get; set; } = TipoReglaEtiquetado.Ninguna;

    /// <summary>Meses objetivo (1..12). Para TipoReglaEtiquetado.PorMes.</summary>
    public List<int> MesesObjetivo { get; } = new();

    /// <summary>Trimestres objetivo (1..4). Para TipoReglaEtiquetado.PorTrimestre.</summary>
    public List<int> TrimestresObjetivo { get; } = new();

    /// <summary>Umbral numérico. Para TipoReglaEtiquetado.Umbral*.</summary>
    public double? UmbralValor { get; set; }

    /// <summary>Cantidad N. Para TipoReglaEtiquetado.UltimosN.</summary>
    public int CantidadUltimosN { get; set; } = 3;

    /// <summary>Días de la semana objetivo. Para TipoReglaEtiquetado.PorDiaSemana.</summary>
    public List<DayOfWeek> DiasSemanaObjetivo { get; } = new();

    /// <summary>Día del mes objetivo (1-31). Para TipoReglaEtiquetado.PorDiaDelMes.</summary>
    public int? DiaDelMesObjetivo { get; set; }

    /// <summary>Lista explícita de índices (0-based). Para TipoReglaEtiquetado.Personalizado.</summary>
    public List<int> IndicesPersonalizados { get; } = new();

    /// <summary>
    /// Nombre exacto de la serie a la que aplica, o null = todas las series del gráfico.
    /// </summary>
    public string? SerieObjetivo { get; set; }

    public LabelingRule Clonar()
    {
        var copia = new LabelingRule
        {
            Tipo = Tipo,
            UmbralValor = UmbralValor,
            CantidadUltimosN = CantidadUltimosN,
            DiaDelMesObjetivo = DiaDelMesObjetivo,
            SerieObjetivo = SerieObjetivo
        };
        copia.MesesObjetivo.AddRange(MesesObjetivo);
        copia.TrimestresObjetivo.AddRange(TrimestresObjetivo);
        copia.DiasSemanaObjetivo.AddRange(DiasSemanaObjetivo);
        copia.IndicesPersonalizados.AddRange(IndicesPersonalizados);
        return copia;
    }
}
