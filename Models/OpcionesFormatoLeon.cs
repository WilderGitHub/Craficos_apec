namespace GraficosProAddIn;

public sealed class OpcionesFormatoLeon
{
    public ArquetipoGrafico Arquetipo { get; set; } = ArquetipoGrafico.LineasTendencia;

    /// <summary>Compat: cuando Fondo no se setea, FondoBlanco decide (false=piedra, true=blanco).</summary>
    public bool FondoBlanco { get; set; }

    /// <summary>Fondo del área del gráfico. Si distinto de PiedraClara, prevalece sobre FondoBlanco.</summary>
    public TipoFondo? Fondo { get; set; }

    public bool AplicarTituloYUnidad { get; set; }
    public string Titulo { get; set; } = string.Empty;
    public string Unidad { get; set; } = string.Empty;
    public bool MostrarLeyenda { get; set; } = true;
    public bool AplicarDimensiones { get; set; }
    public double AnchoCm { get; set; } = 21.5;
    public double AltoCm { get; set; } = 11.5;
    public float TamanoFuenteEjes { get; set; } = 14f;

    /// <summary>
    /// true = el tamaño de ejes, leyenda y etiquetas se calcula como proporción del
    /// tamaño del gráfico (ver ChartStyleApplier.CalcularFuenteAuto) e ignora TamanoFuenteEjes.
    /// </summary>
    public bool FuenteAutomatica { get; set; } = true;

    /// <summary>Formato de las etiquetas del eje X (null = no modificar). Ej: "mm-yyyy", "mmm-yy", "dd/mm/yyyy".</summary>
    public string? FormatoFechaEjeX { get; set; }

    /// <summary>
    /// Orientación de las etiquetas del eje X (0° o 90°). En cualquier caso el intervalo
    /// entre etiquetas se ajusta para que no se solapen.
    /// </summary>
    public OrientacionEjeX OrientacionEtiquetasX { get; set; } = OrientacionEjeX.Automatica;

    /// <summary>Dónde colocar las etiquetas de datos cuando se activan por regla o destacado.</summary>
    public PosicionEtiqueta PosicionEtiquetas { get; set; } = PosicionEtiqueta.Arriba;
}
