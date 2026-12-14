using System.Collections.Generic;
using System.Text;

namespace GraficosProAddIn;

/// <summary>
/// Historial de estados del panel para "Deshacer". Cada snapshot guarda TODO lo que el
/// panel aplica al gráfico: opciones, series, regla de etiquetado, aspecto de etiquetas
/// y puntos destacados. Mantiene hasta N niveles.
///
/// Uso correcto: se guarda el estado ANTERIOR a cada aplicación (el que el usuario veía
/// antes de cambiar algo), no el nuevo. Así Deshacer vuelve realmente un paso atrás.
/// </summary>
public sealed class UndoHistory
{
    public sealed class Snapshot
    {
        public OpcionesFormatoLeon Opciones { get; set; } = new();
        public List<SerieConfig> Series { get; set; } = new();
        public EstadoReglasEtiquetado Reglas { get; set; } = new();
        public EstadoDestacarPuntos Destacar { get; set; } = new();

        /// <summary>Texto que identifica el contenido del snapshot (para detectar estados iguales).</summary>
        public string Firma()
        {
            var o = Opciones;
            var sb = new StringBuilder();
            sb.Append(o.Arquetipo).Append('|').Append(o.Fondo).Append('|').Append(o.FondoBlanco).Append('|')
              .Append(o.MostrarLeyenda).Append('|').Append(o.AplicarDimensiones).Append('|')
              .Append(o.AnchoCm).Append('x').Append(o.AltoCm).Append('|')
              .Append(o.TamanoFuenteEjes).Append('|').Append(o.FuenteAutomatica).Append('|')
              .Append(o.FormatoFechaEjeX).Append('|').Append(o.OrientacionEtiquetasX).Append('|')
              .Append(o.PosicionEtiquetas).Append("||");
            foreach (var s in Series)
                sb.Append(s.IndiceOriginal).Append(',').Append(s.Nombre).Append(',').Append(s.Rol).Append(',')
                  .Append(s.ColorNombre).Append(',').Append(s.EjeSecundario).Append(',')
                  .Append(s.OrdenVisual).Append(',').Append(s.TramaDestacada).Append(',').Append(s.Oculta).Append(';');
            sb.Append("||").Append(Reglas.Firma()).Append("||").Append(Destacar.Firma());
            return sb.ToString();
        }
    }

    private readonly LinkedList<Snapshot> _pila = new();
    private readonly int _maxNiveles;

    public UndoHistory(int maxNiveles = 10)
    {
        _maxNiveles = maxNiveles < 1 ? 1 : maxNiveles;
    }

    public int Count => _pila.Count;

    /// <summary>Crea un snapshot con copias independientes de todo lo recibido.</summary>
    public static Snapshot Capturar(OpcionesFormatoLeon opciones, List<SerieConfig> series,
        EstadoReglasEtiquetado reglas, EstadoDestacarPuntos destacar) => new()
    {
        Opciones = ClonarOpciones(opciones),
        Series = series.ConvertAll(ClonarSerie),
        Reglas = reglas.Clonar(),
        Destacar = destacar.Clonar()
    };

    public void Guardar(Snapshot snap)
    {
        _pila.AddLast(snap);
        while (_pila.Count > _maxNiveles)
            _pila.RemoveFirst();
    }

    public Snapshot? Pop()
    {
        if (_pila.Count == 0) return null;
        var last = _pila.Last!.Value;
        _pila.RemoveLast();
        return last;
    }

    public void Limpiar() => _pila.Clear();

    private static OpcionesFormatoLeon ClonarOpciones(OpcionesFormatoLeon o) => new()
    {
        Arquetipo = o.Arquetipo,
        FondoBlanco = o.FondoBlanco,
        Fondo = o.Fondo,
        AplicarTituloYUnidad = o.AplicarTituloYUnidad,
        Titulo = o.Titulo,
        Unidad = o.Unidad,
        MostrarLeyenda = o.MostrarLeyenda,
        AplicarDimensiones = o.AplicarDimensiones,
        AnchoCm = o.AnchoCm,
        AltoCm = o.AltoCm,
        TamanoFuenteEjes = o.TamanoFuenteEjes,
        FuenteAutomatica = o.FuenteAutomatica,
        FormatoFechaEjeX = o.FormatoFechaEjeX,
        OrientacionEtiquetasX = o.OrientacionEtiquetasX,
        PosicionEtiquetas = o.PosicionEtiquetas
    };

    private static SerieConfig ClonarSerie(SerieConfig s) => new()
    {
        IndiceOriginal = s.IndiceOriginal,
        Nombre = s.Nombre,
        Rol = s.Rol,
        ColorNombre = s.ColorNombre,
        EjeSecundario = s.EjeSecundario,
        OrdenVisual = s.OrdenVisual,
        TramaDestacada = s.TramaDestacada,
        Oculta = s.Oculta
    };
}
