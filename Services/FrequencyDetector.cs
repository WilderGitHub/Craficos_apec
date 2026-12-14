using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace GraficosProAddIn;

/// <summary>
/// Detecta la frecuencia temporal de las categorías del eje X de una serie,
/// y provee listas dinámicas de opciones de etiquetado según esa frecuencia.
/// </summary>
public static class FrequencyDetector
{
    private static readonly CultureInfo CulturaEs = new("es-ES");

    public sealed class Resultado
    {
        public FrecuenciaSerie Frecuencia { get; set; } = FrecuenciaSerie.Desconocida;
        public List<DateTime?> Fechas { get; } = new();
        public List<string> Etiquetas { get; } = new();

        public bool EsTemporal =>
            Frecuencia != FrecuenciaSerie.Desconocida
            && Frecuencia != FrecuenciaSerie.Categorica;
    }

    public static Resultado Detectar(object? xValues)
    {
        var res = new Resultado();
        if (xValues is not Array arr || arr.Length == 0)
            return res;

        foreach (var v in arr)
        {
            DateTime? fecha = ParsearComoFecha(v);
            res.Fechas.Add(fecha);
            res.Etiquetas.Add(FormatearEtiqueta(v, fecha));
        }

        var fechasReales = res.Fechas.Where(d => d.HasValue).Select(d => d!.Value).ToList();
        if (fechasReales.Count < 2)
        {
            res.Frecuencia = FrecuenciaSerie.Categorica;
            return res;
        }

        res.Frecuencia = InferirFrecuencia(fechasReales);
        return res;
    }

    private static DateTime? ParsearComoFecha(object? v)
    {
        if (v == null) return null;
        if (v is DateTime dt) return dt;
        if (v is double d && d >= 20000 && d <= 73050) return DateTime.FromOADate(d);

        string txt = Convert.ToString(v, CultureInfo.InvariantCulture)?.Trim() ?? "";
        if (string.IsNullOrEmpty(txt)) return null;

        string[] formatos =
        {
            "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "dd-MM-yyyy",
            "MMM-yy", "MMM-yyyy", "MM/yyyy", "yyyy-MM",
            // Formatos de Excel en español ("1-ene-25", "15-feb-2026", etc.)
            "d-MMM-yy", "dd-MMM-yy", "d-MMM-yyyy", "dd-MMM-yyyy",
            "d/MMM/yy", "dd/MMM/yy", "d/MMM/yyyy", "dd/MMM/yyyy"
        };

        if (DateTime.TryParseExact(txt, formatos, CulturaEs, DateTimeStyles.None, out DateTime f1))
            return f1;
        if (DateTime.TryParseExact(txt, formatos, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime f2))
            return f2;
        return null;
    }

    private static string FormatearEtiqueta(object? v, DateTime? fecha)
    {
        if (fecha.HasValue)
            return fecha.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return Convert.ToString(v, CultureInfo.InvariantCulture)?.Trim() ?? "(vacío)";
    }

    private static FrecuenciaSerie InferirFrecuencia(List<DateTime> fechas)
    {
        var diffs = new List<double>();
        for (int i = 1; i < fechas.Count; i++)
        {
            double d = (fechas[i] - fechas[i - 1]).TotalDays;
            if (d > 0) diffs.Add(d);
        }
        if (diffs.Count == 0) return FrecuenciaSerie.Desconocida;

        diffs.Sort();
        double mediana = diffs[diffs.Count / 2];

        if (mediana <= 1.5) return FrecuenciaSerie.Diaria;
        if (mediana >= 5 && mediana <= 9) return FrecuenciaSerie.Semanal;
        if (mediana >= 13 && mediana <= 17) return FrecuenciaSerie.Quincenal;
        if (mediana >= 27 && mediana <= 32) return FrecuenciaSerie.Mensual;
        if (mediana >= 85 && mediana <= 95) return FrecuenciaSerie.Trimestral;
        if (mediana >= 175 && mediana <= 188) return FrecuenciaSerie.Semestral;
        if (mediana >= 355 && mediana <= 370) return FrecuenciaSerie.Anual;
        return FrecuenciaSerie.Desconocida;
    }

    // ============== Opciones dinámicas de etiquetado ==============
    // Según la frecuencia, el panel muestra uno u otro set de reglas.

    private static readonly string[] NombresMeses =
    {
        "enero", "febrero", "marzo", "abril", "mayo", "junio",
        "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
    };

    /// <summary>
    /// Devuelve opciones tipo "Cada enero", "Cada febrero"... cuando la frecuencia
    /// es mensual (en diaria sobrecargaría el gráfico con muchos puntos).
    /// </summary>
    public static IReadOnlyList<(int Mes, string Etiqueta)> OpcionesPorMes(FrecuenciaSerie f)
    {
        // Solo mensual/quincenal: en esas frecuencias "cada enero" marca
        // 1 (o 2) puntos por año. En diaria marcaría 30+, sobrecarga el gráfico.
        bool aplica = f == FrecuenciaSerie.Quincenal
                      || f == FrecuenciaSerie.Mensual;
        if (!aplica) return Array.Empty<(int, string)>();

        var lista = new List<(int, string)>();
        for (int m = 1; m <= 12; m++)
            lista.Add((m, $"Cada {NombresMeses[m - 1]}"));
        return lista;
    }

    /// <summary>
    /// Devuelve opciones por día de la semana. Solo aplica a frecuencia diaria.
    /// Ej: "Cada lunes", "Cada viernes", etc.
    /// </summary>
    public static IReadOnlyList<(DayOfWeek Dia, string Etiqueta)> OpcionesPorDiaSemana(FrecuenciaSerie f)
    {
        if (f != FrecuenciaSerie.Diaria) return Array.Empty<(DayOfWeek, string)>();

        return new[]
        {
            (DayOfWeek.Monday,    "Cada lunes"),
            (DayOfWeek.Tuesday,   "Cada martes"),
            (DayOfWeek.Wednesday, "Cada miércoles"),
            (DayOfWeek.Thursday,  "Cada jueves"),
            (DayOfWeek.Friday,    "Cada viernes"),
            (DayOfWeek.Saturday,  "Cada sábado"),
            (DayOfWeek.Sunday,    "Cada domingo")
        };
    }

    /// <summary>True si la frecuencia soporta la regla "Día N de cada mes".</summary>
    public static bool PermiteDiaDelMes(FrecuenciaSerie f) => f == FrecuenciaSerie.Diaria;

    /// <summary>
    /// Devuelve opciones tipo "Cada Q1", "Cada Q2"... cuando la frecuencia
    /// es mensual o trimestral. Vacío para los demás casos.
    /// </summary>
    public static IReadOnlyList<(int Trimestre, string Etiqueta)> OpcionesPorTrimestre(FrecuenciaSerie f)
    {
        bool aplica = f == FrecuenciaSerie.Mensual
                      || f == FrecuenciaSerie.Trimestral;
        if (!aplica) return Array.Empty<(int, string)>();

        return new[]
        {
            (1, "Cada Q1 (ene-feb-mar)"),
            (2, "Cada Q2 (abr-may-jun)"),
            (3, "Cada Q3 (jul-ago-sep)"),
            (4, "Cada Q4 (oct-nov-dic)")
        };
    }

    public static string NombreFrecuencia(FrecuenciaSerie f) => f switch
    {
        FrecuenciaSerie.Diaria => "Diaria",
        FrecuenciaSerie.Semanal => "Semanal",
        FrecuenciaSerie.Quincenal => "Quincenal",
        FrecuenciaSerie.Mensual => "Mensual",
        FrecuenciaSerie.Trimestral => "Trimestral",
        FrecuenciaSerie.Semestral => "Semestral",
        FrecuenciaSerie.Anual => "Anual",
        FrecuenciaSerie.Categorica => "Categórica",
        _ => "Indeterminada"
    };
}
