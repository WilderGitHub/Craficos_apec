using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace GraficosProAddIn;

public sealed class ColorInstitucional
{
    public string Clave { get; }
    public string Nombre { get; }
    public Color Color { get; }
    public int Ole => ColorTranslator.ToOle(Color);

    /// <summary>Clave numérica del color (R,G,B): dos colores con el mismo RGB son el mismo color aunque tengan distinto nombre.</summary>
    public int Rgb => (Color.R << 16) | (Color.G << 8) | Color.B;

    public ColorInstitucional(string clave, string nombre, int r, int g, int b)
    {
        Clave = clave;
        Nombre = nombre;
        Color = Color.FromArgb(r, g, b);
    }

    public override string ToString() => Nombre;
}

public static class LeonPalette
{
    // Fondos y neutros (Formato León)
    public static readonly ColorInstitucional PiedraClara = new("piedra_clara", "Piedra clara (#F3F1EA)", 243, 241, 234);
    public static readonly ColorInstitucional Blanco = new("blanco", "Blanco (#FFFFFF)", 255, 255, 255);
    public static readonly ColorInstitucional Negro = new("negro", "Negro (#000000)", 0, 0, 0);
    public static readonly ColorInstitucional GridGris = new("grid_gris", "Cuadrícula (#D9D9D9)", 217, 217, 217);

    // Paleta principal multi-serie (en orden oficial de prioridad)
    public static readonly ColorInstitucional Bronce = new("bronce", "1. Bronce institucional", 140, 109, 63);
    public static readonly ColorInstitucional RojoAtardecer = new("rojo", "2. Rojo atardecer", 199, 52, 46);
    public static readonly ColorInstitucional AnilVioleta = new("violeta", "3. Añil violeta oscuro", 59, 30, 110);
    public static readonly ColorInstitucional DoradoVivo = new("dorado", "4. Dorado vivo", 240, 180, 41);
    public static readonly ColorInstitucional VerdeTierras = new("verde_oliva", "5. Verde tierras bajas", 110, 139, 90);
    public static readonly ColorInstitucional MarronOscuro = new("marron", "6. Marrón oscuro", 62, 44, 30);
    public static readonly ColorInstitucional PlataPiedra = new("plata", "7. Plata / piedra", 166, 162, 150);

    // Referencia institucional adicional (presente en comparativos de Bolivia)
    public static readonly ColorInstitucional VerdeBolivia = new("verde_bolivia", "Ref. Verde Bolivia", 0, 138, 62);

    // Paleta de tramos históricos
    public static readonly ColorInstitucional RosadoElectrico = new("hist_rosado", "Hist. Rosado eléctrico", 255, 0, 128);
    public static readonly ColorInstitucional AzulUltramar = new("hist_azul", "Hist. Azul ultramar", 0, 102, 255);
    public static readonly ColorInstitucional VerdePuro = new("hist_verde", "Hist. Verde", 0, 255, 0);
    public static readonly ColorInstitucional NegroIntenso = new("hist_negro", "Hist. Negro intenso", 0, 0, 0);

    public static readonly IReadOnlyList<ColorInstitucional> MultiSerie = new[]
    {
        Bronce,
        RojoAtardecer,
        AnilVioleta,
        DoradoVivo,
        VerdeTierras,
        MarronOscuro,
        PlataPiedra
    };

    public static readonly IReadOnlyList<ColorInstitucional> CatalogoSelector = new[]
    {
        Bronce,
        RojoAtardecer,
        AnilVioleta,
        DoradoVivo,
        VerdeTierras,
        MarronOscuro,
        PlataPiedra,
        VerdeBolivia,
        NegroIntenso,
        AzulUltramar,
        RosadoElectrico,
        VerdePuro
    };

    public static ColorInstitucional ObtenerPorIndice(int indiceBaseCero)
        => MultiSerie[indiceBaseCero % MultiSerie.Count];

    // Colores que se pueden resolver por nombre aunque no aparezcan en el selector
    // (p. ej. Negro, usado para la serie Total; fondos y neutros).
    private static readonly IReadOnlyList<ColorInstitucional> TodosPorNombre = new[]
    {
        Bronce, RojoAtardecer, AnilVioleta, DoradoVivo, VerdeTierras, MarronOscuro, PlataPiedra,
        VerdeBolivia, NegroIntenso, AzulUltramar, RosadoElectrico, VerdePuro,
        Negro, Blanco, PiedraClara, GridGris
    };

    public static ColorInstitucional? BuscarPorNombre(string nombre)
        => TodosPorNombre.FirstOrDefault(c => string.Equals(c.Nombre, nombre, StringComparison.OrdinalIgnoreCase));

    public static ColorInstitucional? BuscarExactoPorOle(int? ole)
    {
        if (!ole.HasValue) return null;
        Color c = ColorTranslator.FromOle(ole.Value);
        return CatalogoSelector.FirstOrDefault(p =>
            p.Color.R == c.R && p.Color.G == c.G && p.Color.B == c.B);
    }
}
