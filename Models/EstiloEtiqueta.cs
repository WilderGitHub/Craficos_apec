namespace GraficosProAddIn;

/// <summary>
/// Aspecto de las etiquetas de datos de una serie (reglas de etiquetado y puntos destacados).
/// </summary>
public sealed class EstiloEtiqueta
{
    /// <summary>true = fondo blanco con degradado radial; false = sin fondo.</summary>
    public bool ConFondo { get; set; } = true;

    /// <summary>true = el número de la etiqueta toma el color de la serie; false = marrón oscuro.</summary>
    public bool ColorDeSerie { get; set; }

    public EstiloEtiqueta Clonar() => new()
    {
        ConFondo = ConFondo,
        ColorDeSerie = ColorDeSerie
    };
}
