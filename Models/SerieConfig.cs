namespace GraficosProAddIn;

public sealed class SerieConfig
{
    public int IndiceOriginal { get; set; }
    public string Nombre { get; set; } = string.Empty;
    public RolSerie Rol { get; set; } = RolSerie.Linea;
    public string ColorNombre { get; set; } = LeonPalette.Bronce.Nombre;
    public bool EjeSecundario { get; set; }
    public int OrdenVisual { get; set; }

    /// <summary>
    /// Si true, el relleno se dibuja con trama diagonal (msoPatternWideDownwardDiagonal)
    /// usando ColorNombre como primer plano y PiedraClara como fondo.
    /// Solo aplica a roles con relleno (Columna, Barra, Área).
    /// Reservado para el Paso 3 — la UI aún no lo expone.
    /// </summary>
    public bool TramaDestacada { get; set; }

    /// <summary>
    /// true = la serie está oculta en el gráfico (filtro de series de Excel: desaparece del
    /// gráfico y de la leyenda, pero sus datos siguen en la hoja y puede volver a mostrarse).
    /// </summary>
    public bool Oculta { get; set; }
}
