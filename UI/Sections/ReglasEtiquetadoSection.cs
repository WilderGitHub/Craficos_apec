using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Sección "Reglas de etiquetado" — expone reglas que se aplican a las series
/// y marcan automáticamente los puntos indicados.
///
/// Las reglas disponibles son DINÁMICAS: dependen de la frecuencia detectada
/// en la serie objetivo.
///  - Datos diarios  → "Cada lunes/martes/.../domingo" + "Día N de cada mes"
///  - Mensuales      → "Cada enero/febrero/..." + "Cada Q1/Q2/.."
///  - Trimestrales   → "Cada Q1/Q2/.."
///  - Anuales        → solo las reglas base (último, primero y último, máx/mín)
///  - Categóricas    → solo las reglas base
/// </summary>
public class ReglasEtiquetadoSection : CollapsibleSection
{
    private const string OPCION_TODAS = "(Todas las series)";
    private const string CLAVE_TODAS = "*";   // clave del estilo base (aplica a series sin ajuste propio)

    private readonly ComboBox _cmbSerie;
    private readonly Panel _panelOpciones;
    private readonly Label _lblFrecuencia;

    private List<SerieConfig> _seriesDisponibles = new();
    private FrecuenciaSerie _frecuenciaActual = FrecuenciaSerie.Desconocida;

    private LabelingRule _reglaSeleccionada = new() { Tipo = TipoReglaEtiquetado.Ninguna };

    private NumericUpDown? _numUltimosN;
    private NumericUpDown? _numDiaMes;

    // Aspecto de las etiquetas: por serie ("*" = todas las series sin ajuste propio)
    private readonly Dictionary<string, EstiloEtiqueta> _estilos = new()
    {
        [CLAVE_TODAS] = new EstiloEtiqueta()
    };
    private readonly CheckBox _chkFondo;
    private readonly CheckBox _chkColorSerie;
    private bool _cargandoEstilo;

    /// <summary>Callback invocado cuando el usuario cambia algo (para vista previa en vivo).</summary>
    public Action? OnCambio { get; set; }

    public ReglasEtiquetadoSection() : base("Reglas de etiquetado", 376)
    {
        Dock = DockStyle.Top;

        var lblSerie = new Label
        {
            Text = "Serie:",
            AutoSize = true,
            Location = new Point(2, 4),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };

        _cmbSerie = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Location = new Point(44, 2),
            Width = 260,
            Font = new Font("Segoe UI", 8.5f),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _cmbSerie.SelectedIndexChanged += OnSerieCambiada;

        _lblFrecuencia = new Label
        {
            Text = "Frecuencia: —",
            Font = new Font("Segoe UI", 7.5f, FontStyle.Italic),
            ForeColor = PanelTheme.TextoSecundario,
            AutoSize = true,
            Location = new Point(2, 28)
        };

        // Aspecto de las etiquetas de la serie seleccionada en el combo
        var lblAspecto = new Label
        {
            Text = "Aspecto:",
            AutoSize = true,
            Location = new Point(2, 49),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _chkFondo = new CheckBox
        {
            Text = "Con fondo",
            Checked = true,
            AutoSize = true,
            Location = new Point(56, 47),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _chkColorSerie = new CheckBox
        {
            Text = "Texto del color de la serie",
            Checked = false,
            AutoSize = true,
            Location = new Point(136, 47),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _chkFondo.CheckedChanged += (s, e) => AlCambiarEstilo();
        _chkColorSerie.CheckedChanged += (s, e) => AlCambiarEstilo();

        _panelOpciones = new Panel
        {
            Location = new Point(2, 74),
            Width = 304,
            Height = 276,
            AutoScroll = true,
            BackColor = PanelTheme.CuerpoSeccion,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom
        };

        Contenido.Controls.AddRange(new Control[]
        {
            lblSerie, _cmbSerie,
            _lblFrecuencia,
            lblAspecto, _chkFondo, _chkColorSerie,
            _panelOpciones
        });

        RenderizarOpcionesSegunFrecuencia(FrecuenciaSerie.Categorica);
    }

    public void ActualizarSeries(List<SerieConfig> series)
    {
        _seriesDisponibles = series;

        // Descartar ajustes de estilo de series que ya no existen (p. ej. otro gráfico)
        var nombres = new HashSet<string>(series.Select(x => x.Nombre), StringComparer.OrdinalIgnoreCase);
        var obsoletas = _estilos.Keys.Where(clave => clave != CLAVE_TODAS && !nombres.Contains(clave)).ToList();
        foreach (var clave in obsoletas)
            _estilos.Remove(clave);

        _cmbSerie.Items.Clear();
        _cmbSerie.Items.Add(OPCION_TODAS);
        foreach (var s in series)
            _cmbSerie.Items.Add(s.Nombre);

        if (_cmbSerie.Items.Count > 0)
            _cmbSerie.SelectedIndex = 0;

        CargarEstiloDeSerieActual();
    }

    // =====================================================================
    // ASPECTO DE LAS ETIQUETAS (por serie)
    // =====================================================================
    private string ClaveEstiloActual()
    {
        string? nombre = _cmbSerie.SelectedItem?.ToString();
        return string.IsNullOrEmpty(nombre) || nombre == OPCION_TODAS ? CLAVE_TODAS : nombre!;
    }

    private void CargarEstiloDeSerieActual()
    {
        var est = _estilos.TryGetValue(ClaveEstiloActual(), out var propio)
            ? propio
            : _estilos[CLAVE_TODAS];

        _cargandoEstilo = true;
        try
        {
            _chkFondo.Checked = est.ConFondo;
            _chkColorSerie.Checked = est.ColorDeSerie;
        }
        finally { _cargandoEstilo = false; }
    }

    private void AlCambiarEstilo()
    {
        if (_cargandoEstilo) return;

        var nuevo = new EstiloEtiqueta
        {
            ConFondo = _chkFondo.Checked,
            ColorDeSerie = _chkColorSerie.Checked
        };

        string clave = ClaveEstiloActual();
        if (clave == CLAVE_TODAS)
        {
            // "(Todas las series)": fija el estilo base y descarta los ajustes individuales
            _estilos.Clear();
            _estilos[CLAVE_TODAS] = nuevo;
        }
        else
        {
            _estilos[clave] = nuevo;
        }
        OnCambio?.Invoke();
    }

    /// <summary>
    /// Estilos de etiqueta por nombre de serie. La clave "*" es el estilo base
    /// para las series sin ajuste propio.
    /// </summary>
    public Dictionary<string, EstiloEtiqueta> ObtenerEstilosEtiqueta()
        => _estilos.ToDictionary(kv => kv.Key, kv => kv.Value.Clonar());

    private void OnSerieCambiada(object? sender, EventArgs e)
    {
        string? nombre = _cmbSerie.SelectedItem?.ToString();
        if (string.IsNullOrEmpty(nombre) || nombre == OPCION_TODAS)
        {
            if (_seriesDisponibles.Count > 0)
            {
                try
                {
                    var (_, freq) = ChartEngine.LeerPuntosYFrecuenciaDeSerie(_seriesDisponibles[0].Nombre);
                    _frecuenciaActual = freq;
                }
                catch { _frecuenciaActual = FrecuenciaSerie.Desconocida; }
            }
            else
            {
                _frecuenciaActual = FrecuenciaSerie.Desconocida;
            }
        }
        else
        {
            try
            {
                var (_, freq) = ChartEngine.LeerPuntosYFrecuenciaDeSerie(nombre!);
                _frecuenciaActual = freq;
            }
            catch { _frecuenciaActual = FrecuenciaSerie.Desconocida; }
        }

        _lblFrecuencia.Text = $"Frecuencia: {FrequencyDetector.NombreFrecuencia(_frecuenciaActual)}";
        RenderizarOpcionesSegunFrecuencia(_frecuenciaActual);
        CargarEstiloDeSerieActual();

        // Si había una regla activa, re-aplicarla a la nueva serie
        if (_reglaSeleccionada.Tipo != TipoReglaEtiquetado.Ninguna)
            OnCambio?.Invoke();
    }

    private void RenderizarOpcionesSegunFrecuencia(FrecuenciaSerie frecuencia)
    {
        _panelOpciones.SuspendLayout();
        _panelOpciones.Controls.Clear();

        int y = 2;
        void AddRadio(string texto, LabelingRule reglaAsociada, bool checkedInicial = false)
        {
            var rb = new RadioButton
            {
                Text = texto,
                AutoSize = true,
                Location = new Point(2, y),
                Font = new Font("Segoe UI", 8.25f),
                ForeColor = LeonPalette.MarronOscuro.Color,
                // Se marca si es la regla activa: así el panel muestra la regla que de verdad se
                // aplicará aunque las opciones se vuelvan a dibujar (cambio de serie o de gráfico).
                Checked = checkedInicial || MismaRegla(reglaAsociada, _reglaSeleccionada)
            };
            rb.CheckedChanged += (s, e) =>
            {
                if (rb.Checked)
                {
                    _reglaSeleccionada = reglaAsociada.Clonar();
                    OnCambio?.Invoke();
                }
            };
            _panelOpciones.Controls.Add(rb);
            y += 22;
        }

        void AddSeparador(string texto)
        {
            var lbl = new Label
            {
                Text = texto,
                Font = new Font("Segoe UI", 7.5f, FontStyle.Italic),
                ForeColor = PanelTheme.TextoSecundario,
                AutoSize = true,
                Location = new Point(2, y + 4)
            };
            _panelOpciones.Controls.Add(lbl);
            y += 20;
        }

        // ========== Base siempre presente ==========
        AddRadio("Ninguna",
            new LabelingRule { Tipo = TipoReglaEtiquetado.Ninguna },
            checkedInicial: _reglaSeleccionada.Tipo == TipoReglaEtiquetado.Ninguna);

        AddRadio("Mostrar todas",
            new LabelingRule { Tipo = TipoReglaEtiquetado.Todos });

        AddRadio("Último punto de cada serie",
            new LabelingRule { Tipo = TipoReglaEtiquetado.UltimoPunto });

        AddRadio("Primer y último punto",
            new LabelingRule { Tipo = TipoReglaEtiquetado.PrimerYUltimo });

        AddRadio("Máximos y mínimos",
            new LabelingRule { Tipo = TipoReglaEtiquetado.MaximoYMinimo });

        // ========== Últimos N (siempre) ==========
        var reglaUltN = new LabelingRule { Tipo = TipoReglaEtiquetado.UltimosN, CantidadUltimosN = 3 };
        var rbUltN = new RadioButton
        {
            Text = "Los últimos",
            AutoSize = true,
            Location = new Point(2, y),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color,
            Checked = _reglaSeleccionada.Tipo == TipoReglaEtiquetado.UltimosN
        };
        _numUltimosN = new NumericUpDown
        {
            Minimum = 1, Maximum = 60,
            Value = _reglaSeleccionada.Tipo == TipoReglaEtiquetado.UltimosN
                ? Math.Max(1, _reglaSeleccionada.CantidadUltimosN) : 3,
            Location = new Point(96, y - 2),
            Width = 48,
            Font = new Font("Segoe UI", 8.25f)
        };
        var lblDatos = new Label
        {
            Text = "datos", AutoSize = true, Location = new Point(148, y),
            Font = new Font("Segoe UI", 8.25f), ForeColor = LeonPalette.MarronOscuro.Color
        };

        rbUltN.CheckedChanged += (s, e) =>
        {
            if (rbUltN.Checked)
            {
                var r = reglaUltN.Clonar();
                r.CantidadUltimosN = (int)_numUltimosN!.Value;
                _reglaSeleccionada = r;
                OnCambio?.Invoke();
            }
        };
        _numUltimosN.ValueChanged += (s, e) =>
        {
            if (rbUltN.Checked)
            {
                var r = reglaUltN.Clonar();
                r.CantidadUltimosN = (int)_numUltimosN.Value;
                _reglaSeleccionada = r;
                OnCambio?.Invoke();
            }
        };

        _panelOpciones.Controls.Add(rbUltN);
        _panelOpciones.Controls.Add(_numUltimosN);
        _panelOpciones.Controls.Add(lblDatos);
        y += 24;

        // ========== Opciones para DATOS DIARIOS: día de semana (combobox) ==========
        var opcionesDS = FrequencyDetector.OpcionesPorDiaSemana(frecuencia);
        if (opcionesDS.Count > 0)
        {
            AddSeparador("— por día de la semana —");

            var reglaDS = new LabelingRule { Tipo = TipoReglaEtiquetado.PorDiaSemana };
            reglaDS.DiasSemanaObjetivo.Add(opcionesDS[0].Dia);

            var rbDS = new RadioButton
            {
                Text = "Cada",
                AutoSize = true,
                Location = new Point(2, y),
                Font = new Font("Segoe UI", 8.25f),
                ForeColor = LeonPalette.MarronOscuro.Color,
                Checked = _reglaSeleccionada.Tipo == TipoReglaEtiquetado.PorDiaSemana
            };

            var cmbDia = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(52, y - 2),
                Width = 112,
                Font = new Font("Segoe UI", 8.25f)
            };
            foreach (var (dia, etiqueta) in opcionesDS)
                cmbDia.Items.Add(etiqueta.Replace("Cada ", ""));
            cmbDia.SelectedIndex = 0;
            // Restaurar selección si la regla actual ya era un día de semana
            if (_reglaSeleccionada.Tipo == TipoReglaEtiquetado.PorDiaSemana
                && _reglaSeleccionada.DiasSemanaObjetivo.Count > 0)
            {
                var diaActual = _reglaSeleccionada.DiasSemanaObjetivo[0];
                for (int k = 0; k < opcionesDS.Count; k++)
                    if (opcionesDS[k].Dia == diaActual) { cmbDia.SelectedIndex = k; break; }
            }

            void ActualizarReglaDS()
            {
                if (!rbDS.Checked) return;
                var r = new LabelingRule { Tipo = TipoReglaEtiquetado.PorDiaSemana };
                r.DiasSemanaObjetivo.Add(opcionesDS[cmbDia.SelectedIndex].Dia);
                _reglaSeleccionada = r;
                OnCambio?.Invoke();
            }
            rbDS.CheckedChanged += (s, e) => ActualizarReglaDS();
            cmbDia.SelectedIndexChanged += (s, e) => ActualizarReglaDS();

            _panelOpciones.Controls.Add(rbDS);
            _panelOpciones.Controls.Add(cmbDia);
            y += 26;
        }

        if (FrequencyDetector.PermiteDiaDelMes(frecuencia))
        {
            AddSeparador("— por día del mes —");

            // Primer día DISPONIBLE del mes (útil si faltan fin de semana / feriados)
            AddRadio("Primer día disponible del mes",
                new LabelingRule { Tipo = TipoReglaEtiquetado.PrimerDiaDisponibleDelMes });

            AddRadio("Último día disponible del mes",
                new LabelingRule { Tipo = TipoReglaEtiquetado.UltimoDiaDisponibleDelMes });

            // Día X EXACTO (si no cae en día hábil, no etiqueta)
            var reglaDM = new LabelingRule { Tipo = TipoReglaEtiquetado.PorDiaDelMes, DiaDelMesObjetivo = 1 };
            var rbDM = new RadioButton
            {
                Text = "Día",
                AutoSize = true,
                Location = new Point(2, y),
                Font = new Font("Segoe UI", 8.25f),
                ForeColor = LeonPalette.MarronOscuro.Color,
                Checked = _reglaSeleccionada.Tipo == TipoReglaEtiquetado.PorDiaDelMes
            };
            _numDiaMes = new NumericUpDown
            {
                Minimum = 1, Maximum = 31,
                Value = _reglaSeleccionada.Tipo == TipoReglaEtiquetado.PorDiaDelMes
                    ? Math.Max(1, _reglaSeleccionada.DiaDelMesObjetivo ?? 1) : 1,
                Location = new Point(52, y - 2),
                Width = 48,
                Font = new Font("Segoe UI", 8.25f)
            };
            var lblCadaMes = new Label
            {
                Text = "exacto de cada mes", AutoSize = true, Location = new Point(104, y),
                Font = new Font("Segoe UI", 8.25f), ForeColor = LeonPalette.MarronOscuro.Color
            };
            rbDM.CheckedChanged += (s, e) =>
            {
                if (rbDM.Checked)
                {
                    var r = reglaDM.Clonar();
                    r.DiaDelMesObjetivo = (int)_numDiaMes!.Value;
                    _reglaSeleccionada = r;
                    OnCambio?.Invoke();
                }
            };
            _numDiaMes.ValueChanged += (s, e) =>
            {
                if (rbDM.Checked)
                {
                    var r = reglaDM.Clonar();
                    r.DiaDelMesObjetivo = (int)_numDiaMes.Value;
                    _reglaSeleccionada = r;
                    OnCambio?.Invoke();
                }
            };

            _panelOpciones.Controls.Add(rbDM);
            _panelOpciones.Controls.Add(_numDiaMes);
            _panelOpciones.Controls.Add(lblCadaMes);
            y += 24;
        }

        // ========== Opciones por mes (solo quincenal/mensual) ==========
        var opcionesMes = FrequencyDetector.OpcionesPorMes(frecuencia);
        if (opcionesMes.Count > 0)
        {
            AddSeparador("— por mes —");
            foreach (var (mes, etiqueta) in opcionesMes)
            {
                var regla = new LabelingRule { Tipo = TipoReglaEtiquetado.PorMes };
                regla.MesesObjetivo.Add(mes);
                AddRadio(etiqueta, regla);
            }
        }

        // ========== Opciones por trimestre (mensual y trimestral) ==========
        var opcionesTri = FrequencyDetector.OpcionesPorTrimestre(frecuencia);
        if (opcionesTri.Count > 0)
        {
            AddSeparador("— por trimestre —");
            foreach (var (tri, etiqueta) in opcionesTri)
            {
                var regla = new LabelingRule { Tipo = TipoReglaEtiquetado.PorTrimestre };
                regla.TrimestresObjetivo.Add(tri);
                AddRadio(etiqueta, regla);
            }
        }

        _panelOpciones.ResumeLayout();
    }

    /// <summary>Reglas de la lista de radiobuttons: mismo tipo y mismos meses / trimestres.</summary>
    private static bool MismaRegla(LabelingRule a, LabelingRule b) =>
        a.Tipo == b.Tipo
        && a.MesesObjetivo.SequenceEqual(b.MesesObjetivo)
        && a.TrimestresObjetivo.SequenceEqual(b.TrimestresObjetivo);

    /// <summary>Estado completo de la sección (regla, serie elegida y aspecto), para Deshacer.</summary>
    public EstadoReglasEtiquetado ObtenerEstado()
    {
        string? nombre = _cmbSerie.SelectedItem?.ToString();
        return new EstadoReglasEtiquetado
        {
            Regla = _reglaSeleccionada.Clonar(),
            SerieSeleccionada = string.IsNullOrEmpty(nombre) || nombre == OPCION_TODAS ? null : nombre,
            Estilos = ObtenerEstilosEtiqueta()
        };
    }

    /// <summary>
    /// Devuelve la sección al estado indicado. El llamador debe bloquear la vista previa
    /// en vivo mientras tanto (los controles disparan OnCambio al cambiar).
    /// </summary>
    public void RestaurarEstado(EstadoReglasEtiquetado estado)
    {
        _estilos.Clear();
        foreach (var kv in estado.Estilos) _estilos[kv.Key] = kv.Value.Clonar();
        if (!_estilos.ContainsKey(CLAVE_TODAS)) _estilos[CLAVE_TODAS] = new EstiloEtiqueta();

        _reglaSeleccionada = estado.Regla.Clonar();

        if (_cmbSerie.Items.Count == 0) return;

        int idx = 0;   // 0 = "(Todas las series)"
        if (estado.SerieSeleccionada != null)
        {
            int k = _cmbSerie.Items.IndexOf(estado.SerieSeleccionada);
            if (k >= 0) idx = k;
        }

        if (_cmbSerie.SelectedIndex != idx)
        {
            _cmbSerie.SelectedIndex = idx;     // OnSerieCambiada vuelve a dibujar las opciones y el estilo
        }
        else
        {
            RenderizarOpcionesSegunFrecuencia(_frecuenciaActual);
            CargarEstiloDeSerieActual();
        }
    }

    public List<LabelingRule> ObtenerReglas()
    {
        var lista = new List<LabelingRule>();
        if (_reglaSeleccionada.Tipo == TipoReglaEtiquetado.Ninguna) return lista;

        var copia = _reglaSeleccionada.Clonar();
        string? nombre = _cmbSerie.SelectedItem?.ToString();
        if (!string.IsNullOrEmpty(nombre) && nombre != OPCION_TODAS)
            copia.SerieObjetivo = nombre;

        lista.Add(copia);
        return lista;
    }
}
