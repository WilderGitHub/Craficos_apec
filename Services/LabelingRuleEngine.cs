using System.Collections.Generic;
using System.Linq;

namespace GraficosProAddIn;

/// <summary>
/// Resuelve una LabelingRule a una lista concreta de índices (0-based)
/// de puntos que deben etiquetarse, dado el contexto temporal y los
/// valores Y de la serie.
/// </summary>
public static class LabelingRuleEngine
{
    public static List<int> ResolverIndices(
        LabelingRule regla,
        FrequencyDetector.Resultado contexto,
        double[]? valoresY = null)
    {
        var resultado = new List<int>();
        int n = contexto.Etiquetas.Count;
        if (n == 0) return resultado;

        switch (regla.Tipo)
        {
            case TipoReglaEtiquetado.Ninguna:
                break;

            case TipoReglaEtiquetado.Todos:
                for (int i = 0; i < n; i++)
                    resultado.Add(i);
                break;

            case TipoReglaEtiquetado.UltimoPunto:
                resultado.Add(n - 1);
                break;

            case TipoReglaEtiquetado.PrimerYUltimo:
                resultado.Add(0);
                if (n > 1) resultado.Add(n - 1);
                break;

            case TipoReglaEtiquetado.UltimosN:
                int cuantos = regla.CantidadUltimosN < 1 ? 1 : regla.CantidadUltimosN;
                if (cuantos > n) cuantos = n;
                for (int i = n - cuantos; i < n; i++)
                    resultado.Add(i);
                break;

            case TipoReglaEtiquetado.MaximoYMinimo:
                AgregarMaximoYMinimo(valoresY, resultado);
                break;

            case TipoReglaEtiquetado.PorDiaSemana:
                for (int i = 0; i < n; i++)
                {
                    var f = contexto.Fechas[i];
                    if (f.HasValue && regla.DiasSemanaObjetivo.Contains(f.Value.DayOfWeek))
                        resultado.Add(i);
                }
                break;

            case TipoReglaEtiquetado.PorDiaDelMes:
                if (regla.DiaDelMesObjetivo.HasValue)
                {
                    int diaObj = regla.DiaDelMesObjetivo.Value;
                    for (int i = 0; i < n; i++)
                    {
                        var f = contexto.Fechas[i];
                        if (f.HasValue && f.Value.Day == diaObj)
                            resultado.Add(i);
                    }
                }
                break;

            case TipoReglaEtiquetado.PrimerDiaDisponibleDelMes:
            {
                // Primer dato de cada (año, mes) → útil para datos diarios de días hábiles
                var vistos = new HashSet<(int, int)>();
                for (int i = 0; i < n; i++)
                {
                    var f = contexto.Fechas[i];
                    if (!f.HasValue) continue;
                    var key = (f.Value.Year, f.Value.Month);
                    if (vistos.Add(key)) resultado.Add(i);
                }
                break;
            }

            case TipoReglaEtiquetado.UltimoDiaDisponibleDelMes:
            {
                // Último dato de cada (año, mes)
                var ultimoPorMes = new Dictionary<(int, int), int>();
                for (int i = 0; i < n; i++)
                {
                    var f = contexto.Fechas[i];
                    if (!f.HasValue) continue;
                    ultimoPorMes[(f.Value.Year, f.Value.Month)] = i;
                }
                foreach (var idx in ultimoPorMes.Values)
                    resultado.Add(idx);
                break;
            }

            case TipoReglaEtiquetado.PorMes:
                for (int i = 0; i < n; i++)
                {
                    var f = contexto.Fechas[i];
                    if (f.HasValue && regla.MesesObjetivo.Contains(f.Value.Month))
                        resultado.Add(i);
                }
                break;

            case TipoReglaEtiquetado.PorTrimestre:
                for (int i = 0; i < n; i++)
                {
                    var f = contexto.Fechas[i];
                    if (!f.HasValue) continue;
                    int q = (f.Value.Month - 1) / 3 + 1;
                    if (regla.TrimestresObjetivo.Contains(q))
                        resultado.Add(i);
                }
                break;

            case TipoReglaEtiquetado.UmbralMayorQue:
                if (valoresY != null && regla.UmbralValor.HasValue)
                {
                    for (int i = 0; i < valoresY.Length; i++)
                        if (valoresY[i] > regla.UmbralValor.Value) resultado.Add(i);
                }
                break;

            case TipoReglaEtiquetado.UmbralMenorQue:
                if (valoresY != null && regla.UmbralValor.HasValue)
                {
                    for (int i = 0; i < valoresY.Length; i++)
                        if (valoresY[i] < regla.UmbralValor.Value) resultado.Add(i);
                }
                break;

            case TipoReglaEtiquetado.Personalizado:
                foreach (int idx in regla.IndicesPersonalizados)
                    if (idx >= 0 && idx < n) resultado.Add(idx);
                break;
        }

        return resultado.Distinct().OrderBy(x => x).ToList();
    }

    private static void AgregarMaximoYMinimo(double[]? valoresY, List<int> destino)
    {
        if (valoresY == null || valoresY.Length == 0) return;
        int maxIdx = 0, minIdx = 0;
        for (int i = 1; i < valoresY.Length; i++)
        {
            if (valoresY[i] > valoresY[maxIdx]) maxIdx = i;
            if (valoresY[i] < valoresY[minIdx]) minIdx = i;
        }
        destino.Add(maxIdx);
        if (maxIdx != minIdx) destino.Add(minIdx);
    }
}
