namespace GraficosProAddIn;

public enum ArquetipoGrafico
{
    LineasTendencia,
    LineasConMarcadores,
    PanelIndividual,
    ColumnasAgrupadas,
    ColumnasApiladasMasTotal,
    BarrasHorizontales,
    AreaMasLineas
}

/// <summary>
/// Orientación de las etiquetas del eje X. Siempre es 0° o 90°, nunca inclinada.
/// Automática = horizontal si caben bien; si no, vertical.
/// </summary>
public enum OrientacionEjeX
{
    Automatica,
    Horizontal,
    Vertical
}

public enum RolSerie
{
    Linea,
    LineaMarcador,
    LineaPunteadaRef,
    ColumnaAgrupada,
    ColumnaApilada,
    TotalLineaMarcador,
    TotalDiamanteSinLinea,
    BarraHorizontal,
    Area
}

/// <summary>
/// Frecuencia detectada en el eje X. Decide qué reglas de etiquetado
/// mostrar al usuario (mensual → "cada enero", trimestral → "cada Q1", etc.).
/// </summary>
public enum FrecuenciaSerie
{
    Desconocida,
    Diaria,
    Semanal,
    Quincenal,
    Mensual,
    Trimestral,
    Semestral,
    Anual,
    Categorica
}

/// <summary>
/// Tipos de regla para etiquetar puntos automáticamente.
/// Las opciones concretas (qué meses, qué trimestres) viven dentro de LabelingRule.
/// </summary>
public enum TipoReglaEtiquetado
{
    Ninguna,
    UltimoPunto,
    PrimerYUltimo,
    UltimosN,
    MaximoYMinimo,
    PorDiaSemana,              // cada lunes/martes/etc (solo diaria)
    PorDiaDelMes,              // día X exacto de cada mes (solo diaria)
    PrimerDiaDisponibleDelMes, // primer día con dato de cada mes (solo diaria)
    UltimoDiaDisponibleDelMes, // último día con dato de cada mes (solo diaria)
    PorMes,
    PorTrimestre,
    UmbralMayorQue,
    UmbralMenorQue,
    Personalizado,
    Todos                      // etiqueta todos los puntos de la serie
}

/// <summary>Dónde colocar la etiqueta respecto al punto.</summary>
public enum PosicionEtiqueta
{
    Arriba,
    Centro,
    Abajo
}

/// <summary>Tipo de fondo del área del gráfico.</summary>
public enum TipoFondo
{
    PiedraClara,
    Blanco,
    Transparente
}
