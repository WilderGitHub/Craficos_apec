using System.Collections.Generic;

namespace GraficosProAddIn;

/// <summary>
/// Estado de la sección "Reglas de etiquetado" del panel (para Deshacer).
/// </summary>
public sealed class EstadoReglasEtiquetado
{
    /// <summary>Regla seleccionada (TipoReglaEtiquetado.Ninguna si no hay).</summary>
    public LabelingRule Regla { get; set; } = new();

    /// <summary>Serie elegida en el combo de la sección; null = "(Todas las series)".</summary>
    public string? SerieSeleccionada { get; set; }

    /// <summary>Aspecto de las etiquetas por serie ("*" = base para todas).</summary>
    public Dictionary<string, EstiloEtiqueta> Estilos { get; set; } = new();

    public EstadoReglasEtiquetado Clonar()
    {
        var copia = new EstadoReglasEtiquetado
        {
            Regla = Regla.Clonar(),
            SerieSeleccionada = SerieSeleccionada
        };
        foreach (var kv in Estilos) copia.Estilos[kv.Key] = kv.Value.Clonar();
        return copia;
    }

    public string Firma()
    {
        var sb = new System.Text.StringBuilder();
        sb.Append(Regla.Tipo).Append(':')
          .Append(string.Join(",", Regla.MesesObjetivo)).Append(':')
          .Append(string.Join(",", Regla.TrimestresObjetivo)).Append(':')
          .Append(string.Join(",", Regla.DiasSemanaObjetivo)).Append(':')
          .Append(Regla.CantidadUltimosN).Append(':')
          .Append(Regla.DiaDelMesObjetivo).Append(':')
          .Append(Regla.UmbralValor).Append(':')
          .Append(string.Join(",", Regla.IndicesPersonalizados)).Append(':')
          .Append(Regla.SerieObjetivo).Append(':')
          .Append(SerieSeleccionada).Append('|');
        foreach (var kv in new SortedDictionary<string, EstiloEtiqueta>(Estilos))
            sb.Append(kv.Key).Append('=').Append(kv.Value.ConFondo).Append(kv.Value.ColorDeSerie).Append(';');
        return sb.ToString();
    }
}

/// <summary>
/// Estado de la sección "Destacar puntos" del panel (para Deshacer).
/// </summary>
public sealed class EstadoDestacarPuntos
{
    public string? Serie { get; set; }
    public List<int> IndicesMarcados { get; } = new();
    public bool Trama { get; set; }
    public bool Etiqueta { get; set; }
    public bool CambiarColor { get; set; }
    public string? ColorNombre { get; set; }

    public EstadoDestacarPuntos Clonar()
    {
        var copia = new EstadoDestacarPuntos
        {
            Serie = Serie,
            Trama = Trama,
            Etiqueta = Etiqueta,
            CambiarColor = CambiarColor,
            ColorNombre = ColorNombre
        };
        copia.IndicesMarcados.AddRange(IndicesMarcados);
        return copia;
    }

    public string Firma() =>
        $"{Serie}|{string.Join(",", IndicesMarcados)}|{Trama}{Etiqueta}{CambiarColor}|{ColorNombre}";
}
