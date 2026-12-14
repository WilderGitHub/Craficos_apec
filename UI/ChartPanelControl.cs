using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Panel lateral principal. Reescrito en Paso 2 con flujo "panel-first":
/// dropdown del gráfico activo arriba, galería de arquetipos con iconos,
/// tabla de series con swatches circulares y toggles, y secciones
/// colapsables en vez de pestañas rígidas.
/// </summary>
[ComVisible(true)]
public class ChartPanelControl : UserControl
{
    // ============ Servicios ============
    private readonly ChartContextService _contexto = new();

    // ============ Estado ============
    private List<SerieConfig> _seriesActuales = new();

    // ============ Toolbar superior ============
    private ComboBox _cmbGraficoActivo = null!;
    private Button _btnRefreshGraficos = null!;

    // ============ Arquetipo (se maneja desde el ribbon) ============
    // El estado vive en ChartPanelHub para que el ribbon pueda resaltar el
    // arquetipo seleccionado aunque el panel esté cerrado.
    private ArquetipoGrafico _arquetipoSeleccionado
    {
        get => ChartPanelHub.ArquetipoActual;
        set => ChartPanelHub.FijarArquetipo(value);
    }

    // ============ Sección Series ============
    private Panel _panelSeriesContenedor = null!;
    private CollapsibleSection _seccionSeries = null!;

    // ============ Secciones nuevas Paso 3 y 4 ============
    private DestacarPuntosSection _seccionDestacar = null!;
    private ReglasEtiquetadoSection _seccionReglas = null!;

    // ============ Sección Tamaño y fondo ============
    private RadioButton _rbPiedra = null!;
    private RadioButton _rbBlanco = null!;
    private RadioButton _rbTransparente = null!;
    private ComboBox _cmbTamano = null!;
    private NumericUpDown _numFuente = null!;
    private CheckBox _chkFuenteAuto = null!;
    private bool _actualizandoFuente;   // true mientras el panel escribe el valor calculado en _numFuente
    private CheckBox _chkLeyenda = null!;
    private ComboBox _cmbFormatoEjeX = null!;
    // Texto del eje X (grupo de radiobuttons) y posición de las etiquetas de datos (otro grupo)
    private RadioButton _rbOriAuto = null!;
    private RadioButton _rbOriHoriz = null!;
    private RadioButton _rbOriVert = null!;
    private RadioButton _rbPosArriba = null!;
    private RadioButton _rbPosCentro = null!;
    private RadioButton _rbPosAbajo = null!;
    private CollapsibleSection _seccionTamano = null!;

    // ============ Historial Deshacer (Paso 5) ============
    private readonly UndoHistory _undoHistory = new(10);
    // Estado del panel en la última aplicación (o al cargar el gráfico): es el que Deshacer
    // restaurará la próxima vez que se aplique un cambio.
    private UndoHistory.Snapshot? _estadoAplicado;

    // ============ Vista previa en vivo (debouncing) ============
    private readonly System.Windows.Forms.Timer _timerAutoAplicar = new() { Interval = 400 };
    private bool _enRestauracion;

    // ============ Sincronización con el gráfico seleccionado en Excel ============
    // Excel no avisa cuando se selecciona un gráfico, así que se consulta periódicamente.
    private readonly System.Windows.Forms.Timer _timerSyncGrafico = new() { Interval = 500 };
    private bool _omitirActivacion;          // true = no re-seleccionar el gráfico en Excel (ya está seleccionado)
    private string? _claveGraficoActual;     // "hoja|nombre" del gráfico que muestra el panel

    // ============ Scroll global (forwarder de rueda) ============
    private WheelScrollForwarder? _wheelFilter;

    // ============ Toolbar inferior ============
    private Button _btnAplicar = null!;
    private Button _btnDeshacer = null!;
    private Button _btnCopiarImagen = null!;
    private Button _btnInspector = null!;

    // ============ Container de secciones ============
    private Panel _contenedorScroll = null!;

    public ChartPanelControl()
    {
        Dock = DockStyle.Fill;
        BackColor = PanelTheme.FondoPanel;
        Font = new Font("Segoe UI", 8.5f);
        MinimumSize = new Size(340, 500);

        // Registrar en el hub para recibir cambios de arquetipo desde el ribbon
        ChartPanelHub.Registrar(this);
        this.HandleDestroyed += (s, e) =>
        {
            _timerSyncGrafico.Stop();
            ChartPanelHub.Desregistrar(this);
        };

        // Vista previa en vivo: timer con debouncing de 400ms
        _timerAutoAplicar.Tick += (s, e) =>
        {
            _timerAutoAplicar.Stop();
            EjecutarAplicar(mostrarMessageBoxEnError: false);
        };

        // ============ ORDEN DE CONSTRUCCIÓN ============
        // WinForms acopla los controles del ÚLTIMO añadido al PRIMERO:
        //  · el último Dock=Top añadido queda MÁS ARRIBA;
        //  · el último Dock=Bottom añadido queda MÁS ABAJO;
        //  · el Dock=Fill DEBE añadirse PRIMERO: así se acopla al final y ocupa solo lo
        //    que sobra. Si se añade después de la barra inferior, se extiende por debajo
        //    de ella y la barra tapa el final del contenido (el último acordeón).
        //
        //  [ToolbarSuperior]   ← arriba → añadir ÚLTIMO
        //  [ContenedorScroll]  ← centro (Fill) → añadir PRIMERO
        //  [ToolbarInferior]   ← abajo

        ConstruirContenedorScroll();  // Fill PRIMERO
        ConstruirToolbarInferior();   // Bottom
        ConstruirToolbarSuperior();   // Top ÚLTIMO → queda en el borde superior

        RefrescarListaGraficos();

        // Seguir al gráfico que el usuario selecciona en Excel
        _timerSyncGrafico.Tick += (s, e) => SincronizarConGraficoActivo();
        _timerSyncGrafico.Start();
    }

    // =====================================================================
    // TOOLBAR SUPERIOR
    // =====================================================================
    private void ConstruirToolbarSuperior()
    {
        var panel = new Panel
        {
            Dock = DockStyle.Top,
            Height = 42,
            BackColor = PanelTheme.BarraHerramientas,
            Padding = new Padding(10, 8, 10, 8)
        };

        // "Crear gráfico desde selección" vive ahora en el ribbon (según el arquetipo resaltado).
        var fila = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Height = 26,
            ColumnCount = 3,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = new Padding(0, 4, 0, 0)
        };
        fila.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 82));
        fila.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        fila.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 32));

        var lblGraficoActivo = new Label
        {
            Text = "Gráfico activo:",
            Font = new Font("Segoe UI", 8.5f),
            ForeColor = LeonPalette.MarronOscuro.Color,
            TextAlign = ContentAlignment.MiddleLeft,
            Dock = DockStyle.Fill,
            Margin = new Padding(0)
        };

        _cmbGraficoActivo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = new Font("Segoe UI", 8.5f),
            Dock = DockStyle.Fill,
            Margin = new Padding(0)
        };
        _cmbGraficoActivo.SelectedIndexChanged += OnGraficoActivoCambiado;

        _btnRefreshGraficos = new Button
        {
            Text = "↻",
            Dock = DockStyle.Fill,
            FlatStyle = FlatStyle.Standard,
            Font = new Font("Segoe UI", 10f, FontStyle.Bold),
            BackColor = SystemColors.Control,
            ForeColor = SystemColors.ControlText,
            UseVisualStyleBackColor = true,
            Cursor = Cursors.Hand,
            Margin = new Padding(2, 0, 0, 0)
        };
        _btnRefreshGraficos.Click += (s, e) =>
        {
            RefrescarListaGraficos();
            InformarEstado("Lista de gráficos actualizada.", true);
        };

        fila.Controls.Add(lblGraficoActivo, 0, 0);
        fila.Controls.Add(_cmbGraficoActivo, 1, 0);
        fila.Controls.Add(_btnRefreshGraficos, 2, 0);

        panel.Controls.Add(fila);
        Controls.Add(panel);
    }

    // =====================================================================
    // TOOLBAR INFERIOR
    // =====================================================================
    private void ConstruirToolbarInferior()
    {
        var panel = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 108,
            BackColor = PanelTheme.BarraHerramientas,
            Padding = new Padding(10, 8, 10, 8)
        };

        // Fila 1 (arriba): Aplicar (Top → añadir último)
        // Hay vista previa en vivo, pero el botón se mantiene como atajo para
        // forzar re-aplicar sin esperar el debouncing.
        _btnAplicar = CrearBotonPrincipal("Aplicar Formato",
            LeonPalette.RojoAtardecer.Color);
        _btnAplicar.Dock = DockStyle.Top;
        _btnAplicar.Height = 30;
        _btnAplicar.Click += OnAplicarClick;

        // Fila 2 (centro): Deshacer | Copiar imagen (añadir antes de Aplicar)
        var filaCentro = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 26,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = new Padding(0, 4, 0, 0)
        };
        filaCentro.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42));
        filaCentro.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58));

        _btnDeshacer = CrearBotonPrincipal("↶ Deshacer", Color.FromArgb(120, 100, 85));
        _btnDeshacer.Dock = DockStyle.Fill;
        _btnDeshacer.Margin = new Padding(0, 0, 3, 0);
        _btnDeshacer.Enabled = false;
        _btnDeshacer.Click += OnDeshacerClick;

        _btnCopiarImagen = CrearBotonPrincipal("Copiar como imagen", LeonPalette.AnilVioleta.Color);
        _btnCopiarImagen.Dock = DockStyle.Fill;
        _btnCopiarImagen.Margin = new Padding(3, 0, 0, 0);
        _btnCopiarImagen.Click += OnCopiarImagenClick;

        filaCentro.Controls.Add(_btnDeshacer, 0, 0);
        filaCentro.Controls.Add(_btnCopiarImagen, 1, 0);

        // Fila 3 (abajo): Inspector (Bottom → añadir primero)
        _btnInspector = CrearBotonPrincipal("Inspector de gráfico", Color.FromArgb(90, 90, 90));
        _btnInspector.Dock = DockStyle.Bottom;
        _btnInspector.Height = 26;
        _btnInspector.Margin = new Padding(0, 4, 0, 0);
        _btnInspector.Click += OnInspectorClick;

        // Orden de inserción (ÚLTIMO Top = arriba, ÚLTIMO Bottom = abajo):
        panel.Controls.Add(_btnInspector);     // Bottom primero → MÁS abajo
        panel.Controls.Add(filaCentro);         // Top primero → abajo de Aplicar
        panel.Controls.Add(_btnAplicar);        // Top último → ARRIBA
        Controls.Add(panel);
    }

    // =====================================================================
    // CONTENEDOR DE SECCIONES (scroll vertical)
    // =====================================================================
    private void ConstruirContenedorScroll()
    {
        // Panel común con AutoScroll. Las secciones van con Dock=Top.
        // Con Dock=Top el ancho se ajusta automáticamente al parent (restando scrollbar).
        _contenedorScroll = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            BackColor = PanelTheme.FondoPanel,
            Padding = new Padding(10, 6, 10, 6)
        };
        // El scroll se maneja con WheelScrollForwarder (IMessageFilter global)
        // registrado al final del constructor. No hace falta forzar foco aquí.

        // Orden de inserción: PRIMER Dock=Top añadido queda ARRIBA.
        // Orden visual deseado: Arquetipo → Series → Título → Tamaño.
        _seccionSeries = ConstruirSeccionSeries();
        _seccionDestacar = new DestacarPuntosSection();
        _seccionReglas = new ReglasEtiquetadoSection();
        _seccionTamano = ConstruirSeccionTamanoFondo();

        // Conectar callbacks de vista previa en vivo
        _seccionDestacar.OnCambio = DispararAutoAplicar;
        _seccionReglas.OnCambio = DispararAutoAplicar;

        // Orden visual (de arriba a abajo):
        //   Series → Reglas de etiquetado → Tamaño/fondo → Destacar puntos (al final)
        // Con Dock=Top, el ÚLTIMO añadido queda ARRIBA → inserción inversa.
        _contenedorScroll.Controls.Add(_seccionDestacar);  // último visual = añadir primero
        _contenedorScroll.Controls.Add(_seccionTamano);
        _contenedorScroll.Controls.Add(_seccionReglas);
        _contenedorScroll.Controls.Add(_seccionSeries);     // primero visual = añadir último

        _seccionDestacar.Expandido = false;
        _seccionReglas.Expandido = false;
        _seccionTamano.Expandido = false;

        Controls.Add(_contenedorScroll);

        // Scroll global: registramos un IMessageFilter que intercepta WM_MOUSEWHEEL
        // y lo redirige al contenedor cuando el cursor está sobre el panel.
        _wheelFilter = new WheelScrollForwarder(_contenedorScroll);
        Application.AddMessageFilter(_wheelFilter);
        this.HandleDestroyed += (s, e) =>
        {
            if (_wheelFilter != null)
            {
                Application.RemoveMessageFilter(_wheelFilter);
                _wheelFilter = null;
            }
        };
    }

    private CollapsibleSection ConstruirSeccionSeries()
    {
        var sec = new CollapsibleSection("Series (0)", 60)
        {
            Dock = DockStyle.Top
        };

        _panelSeriesContenedor = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = false,
            BackColor = PanelTheme.CuerpoSeccion
        };

        var lblAyuda = new Label
        {
            Text = "Las series aparecerán aquí al elegir un gráfico.",
            Font = new Font("Segoe UI", 8f, FontStyle.Italic),
            ForeColor = PanelTheme.TextoSecundario,
            Dock = DockStyle.Top,
            Height = 20,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(2, 2, 2, 0)
        };
        _panelSeriesContenedor.Controls.Add(lblAyuda);

        sec.Contenido.Controls.Add(_panelSeriesContenedor);
        return sec;
    }

    private CollapsibleSection ConstruirSeccionTamanoFondo()
    {
        var sec = new CollapsibleSection("Tamaño, fondo y leyenda", 184)
        {
            Dock = DockStyle.Top
        };

        // Fila 1: Fondo (3 opciones)
        var lblFondo = new Label
        {
            Text = "Fondo:", AutoSize = true, Location = new Point(2, 4),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _rbPiedra = new RadioButton { Text = "Piedra", Checked = true, AutoSize = true, Location = new Point(0, 2) };
        _rbBlanco = new RadioButton { Text = "Blanco", AutoSize = true, Location = new Point(66, 2) };
        _rbTransparente = new RadioButton { Text = "Transparente", AutoSize = true, Location = new Point(136, 2) };
        var grupoFondo = GrupoRadios(new Point(44, 0), new Size(250, 24), _rbPiedra, _rbBlanco, _rbTransparente);
        _rbPiedra.CheckedChanged += (s, e) => { if (_rbPiedra.Checked) DispararAutoAplicar(); };
        _rbBlanco.CheckedChanged += (s, e) => { if (_rbBlanco.Checked) DispararAutoAplicar(); };
        _rbTransparente.CheckedChanged += (s, e) => { if (_rbTransparente.Checked) DispararAutoAplicar(); };

        // Fila 2: Tamaño
        var lblTamano = new Label
        {
            Text = "Tamaño:", AutoSize = true, Location = new Point(2, 32),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _cmbTamano = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Location = new Point(58, 30), Width = 234,
            Font = new Font("Segoe UI", 8.5f),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _cmbTamano.Items.AddRange(new object[]
        {
            "Mantener tamaño actual",
            "Estándar (21,5 × 11,5 cm)",
            "Grande (25,0 × 14,0 cm)",
            "Panel (16,0 × 11,5 cm)"
        });
        _cmbTamano.SelectedIndex = 0;
        _cmbTamano.SelectedIndexChanged += (s, e) => DispararAutoAplicar();

        // Fila 3: Fuente (Auto / manual) + Leyenda
        var lblFuente = new Label
        {
            Text = "Fuente (pt):", AutoSize = true, Location = new Point(2, 62),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _numFuente = new NumericUpDown
        {
            Minimum = 7, Maximum = 24, Value = 14,
            Location = new Point(68, 60), Width = 46,
            Font = new Font("Segoe UI", 8.5f)
        };
        _numFuente.ValueChanged += (s, e) =>
        {
            if (_actualizandoFuente) return;
            // Cambiar el número = fijar el tamaño a mano: se desmarca Auto
            if (_chkFuenteAuto.Checked) _chkFuenteAuto.Checked = false;
            DispararAutoAplicar();
        };

        _chkFuenteAuto = new CheckBox
        {
            Text = "Auto", Checked = true, AutoSize = true,
            Location = new Point(118, 61),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        new ToolTip().SetToolTip(_chkFuenteAuto,
            "Auto: el tamaño de ejes, leyenda y etiquetas se ajusta al tamaño del gráfico " +
            "(≈ 4,3 % del alto: 14 pt en 11,5 cm).\nEn Auto el número muestra el tamaño calculado; " +
            "al cambiarlo se fija a mano y Auto se desmarca.");
        _chkFuenteAuto.CheckedChanged += (s, e) => DispararAutoAplicar();

        _chkLeyenda = new CheckBox
        {
            Text = "Mostrar leyenda", Checked = true, AutoSize = true,
            Location = new Point(172, 61),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _chkLeyenda.CheckedChanged += (s, e) => DispararAutoAplicar();

        // Fila 4: Formato fecha eje X
        var lblFmt = new Label
        {
            Text = "Formato eje X:", AutoSize = true, Location = new Point(2, 92),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _cmbFormatoEjeX = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDown,  // permite escribir formato custom
            Location = new Point(90, 90), Width = 202,
            Font = new Font("Segoe UI", 8.5f),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _cmbFormatoEjeX.Items.AddRange(new object[]
        {
            "(Mantener)", "mmm-yy", "mmm-yyyy", "mm-yyyy",
            "dd-mm-yyyy", "dd/mm/yyyy", "yyyy", "yyyy-mm", "yyyy-mm-dd"
        });
        _cmbFormatoEjeX.SelectedIndex = 0;
        _cmbFormatoEjeX.SelectedIndexChanged += (s, e) => DispararAutoAplicar();
        _cmbFormatoEjeX.TextUpdate += (s, e) => DispararAutoAplicar();

        // Fila 5: Orientación de las etiquetas del eje X (siempre 0° o 90°)
        var lblOri = new Label
        {
            Text = "Texto eje X:", AutoSize = true, Location = new Point(2, 124),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _rbOriAuto = new RadioButton { Text = "Auto", Checked = true, AutoSize = true, Location = new Point(0, 2) };
        _rbOriHoriz = new RadioButton { Text = "Horizontal", AutoSize = true, Location = new Point(48, 2) };
        _rbOriVert = new RadioButton { Text = "Vertical", AutoSize = true, Location = new Point(130, 2) };
        var grupoOri = GrupoRadios(new Point(72, 120), new Size(222, 24), _rbOriAuto, _rbOriHoriz, _rbOriVert);
        foreach (var rb in new[] { _rbOriAuto, _rbOriHoriz, _rbOriVert })
            rb.CheckedChanged += (s, e) => { if (((RadioButton)s!).Checked) DispararAutoAplicar(); };

        var ttOri = new ToolTip();
        ttOri.SetToolTip(_rbOriAuto, "Horizontal si las etiquetas caben bien; si no, vertical.");
        ttOri.SetToolTip(_rbOriHoriz, "Etiquetas siempre horizontales (si no caben todas, se muestran menos).");
        ttOri.SetToolTip(_rbOriVert, "Etiquetas siempre verticales.");

        // Fila 6: Posición de las etiquetas de datos
        var lblPos = new Label
        {
            Text = "Pos. etiquetas:", AutoSize = true, Location = new Point(2, 154),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };
        _rbPosArriba = new RadioButton { Text = "Arriba", Checked = true, AutoSize = true, Location = new Point(0, 2) };
        _rbPosCentro = new RadioButton { Text = "Centro", AutoSize = true, Location = new Point(62, 2) };
        _rbPosAbajo = new RadioButton { Text = "Abajo", AutoSize = true, Location = new Point(126, 2) };
        var grupoPos = GrupoRadios(new Point(84, 150), new Size(210, 24), _rbPosArriba, _rbPosCentro, _rbPosAbajo);
        foreach (var rb in new[] { _rbPosArriba, _rbPosCentro, _rbPosAbajo })
            rb.CheckedChanged += (s, e) => { if (((RadioButton)s!).Checked) DispararAutoAplicar(); };

        sec.Contenido.Controls.AddRange(new Control[]
        {
            lblFondo, grupoFondo,
            lblTamano, _cmbTamano,
            lblFuente, _numFuente, _chkFuenteAuto, _chkLeyenda,
            lblFmt, _cmbFormatoEjeX,
            lblOri, grupoOri,
            lblPos, grupoPos
        });
        return sec;
    }

    /// <summary>
    /// Agrupa radiobuttons en su propio contenedor. En WinForms los radiobuttons de un mismo
    /// contenedor son mutuamente excluyentes, así que cada fila necesita el suyo.
    /// </summary>
    private static Panel GrupoRadios(Point ubicacion, Size tamano, params RadioButton[] radios)
    {
        var grupo = new Panel { Location = ubicacion, Size = tamano };
        foreach (var rb in radios) grupo.Controls.Add(rb);
        return grupo;
    }

    private OrientacionEjeX ObtenerOrientacionEjeX() =>
        _rbOriHoriz.Checked ? OrientacionEjeX.Horizontal
        : _rbOriVert.Checked ? OrientacionEjeX.Vertical
        : OrientacionEjeX.Automatica;

    private void FijarOrientacionEjeX(OrientacionEjeX o)
    {
        switch (o)
        {
            case OrientacionEjeX.Horizontal: _rbOriHoriz.Checked = true; break;
            case OrientacionEjeX.Vertical: _rbOriVert.Checked = true; break;
            default: _rbOriAuto.Checked = true; break;
        }
    }

    // =====================================================================
    // EVENTOS
    // =====================================================================
    /// <summary>
    /// Invocado por ChartPanelHub cuando el usuario pulsa "Crear gráfico" en el ribbon.
    /// Usa el arquetipo resaltado y las opciones actuales del panel (fondo, fuente, leyenda...).
    /// </summary>
    public void CrearGraficoDesdeRibbon()
    {
        EjecutarConEstado(() =>
        {
            var res = ChartEngine.CrearGraficoDesdeSeleccion(ConstruirOpciones());
            InformarEstado(res.Mensaje, res.Exito);
            if (res.Exito)
            {
                // Seleccionar en el dropdown el gráfico recién creado (el último de la hoja)
                RefrescarListaGraficos(seleccionarUltimo: true);
                RecargarSeriesEnGrid();
            }
            else
            {
                MessageBox.Show(
                    res.Mensaje + "\n\nTip: haz clic primero en una celda de tu rango de datos " +
                    "en la hoja (no en el panel) y luego pulsa 'Crear gráfico' en la pestaña Gráficos APEC.",
                    "Gráficos APEC — No se pudo crear el gráfico",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        });
    }

    private void OnGraficoActivoCambiado(object? sender, EventArgs e)
    {
        if (_cmbGraficoActivo.SelectedItem is not ChartContextService.GraficoItem item) return;

        EjecutarConEstado(() =>
        {
            // Una aplicación pendiente era para el gráfico anterior: se descarta.
            _timerAutoAplicar.Stop();

            // Si el gráfico ya está seleccionado en Excel (cambio detectado por sincronización)
            // no se vuelve a seleccionar: así no se pierde la selección de un elemento interno.
            if (!_omitirActivacion)
            {
                var chart = _contexto.ActivarGrafico(item);
                if (chart == null)
                {
                    InformarEstado("No se pudo activar ese gráfico.", false);
                    return;
                }
            }

            _claveGraficoActual = $"{item.NombreHoja}|{item.Nombre}";

            // El historial de Deshacer pertenece al gráfico anterior
            _undoHistory.Limpiar();
            ActualizarBotonDeshacer();

            // Cargar el gráfico en el panel solo LEE: no debe cambiar su aspecto. El formato
            // se aplica únicamente cuando el usuario toca un control o pulsa Aplicar.
            RecargarSeriesEnGrid();
            SincronizarOpcionesDesdeGrafico();     // leyenda, fondo, orientación del eje X y fuente reales

            // Línea base de Deshacer: lo que el panel muestra para este gráfico
            _estadoAplicado = CapturarEstadoPanel();
            InformarEstado($"Editando: {item.Nombre}", true);
        });
    }

    /// <summary>
    /// Si el usuario seleccionó otro gráfico en Excel, el panel pasa a mostrar ese gráfico
    /// (dropdown, series y opciones) sin tener que elegirlo en "Gráfico activo".
    /// </summary>
    private void SincronizarConGraficoActivo()
    {
        try
        {
            if (_enRestauracion || _timerAutoAplicar.Enabled) return;      // hay una aplicación en curso
            if (!IsHandleCreated || !Visible) return;
            if (!VentanaPrimerPlano.ExcelEnPrimerPlano()) return;          // otra aplicación al frente: no consultar a Excel
            if (TaskPaneManager.PanelDeVentanaActiva() != this) return;    // solo el panel de la ventana activa

            var activo = _contexto.ObtenerGraficoActivoIncrustado();
            if (activo == null) return;   // hay celdas seleccionadas: se conserva el último gráfico

            string clave = $"{activo.Value.Hoja}|{activo.Value.Nombre}";
            if (clave == _claveGraficoActual) return;

            var items = _contexto.ListarGraficosHojaActiva();
            int idx = items.FindIndex(i => i.Nombre == activo.Value.Nombre
                                           && i.NombreHoja == activo.Value.Hoja);
            if (idx < 0) return;

            _omitirActivacion = true;
            try
            {
                _cmbGraficoActivo.Items.Clear();
                foreach (var item in items) _cmbGraficoActivo.Items.Add(item);
                _cmbGraficoActivo.SelectedIndex = idx;    // dispara OnGraficoActivoCambiado
            }
            finally { _omitirActivacion = false; }
        }
        catch
        {
            // Excel ocupado (edición de celda, diálogo...): se reintenta en el siguiente ciclo
        }
    }

    /// <summary>
    /// Refleja en el panel las opciones básicas del gráfico (leyenda, fondo, orientación del
    /// eje X) para que la vista previa en vivo no las sobrescriba al tocar otra opción.
    /// </summary>
    private void SincronizarOpcionesDesdeGrafico()
    {
        var (leyenda, fondo, orientacion) = ChartEngine.LeerOpcionesBasicasGraficoActivo();

        bool previo = _enRestauracion;
        _enRestauracion = true;    // evita disparar la vista previa al cambiar los controles
        try
        {
            if (leyenda.HasValue) _chkLeyenda.Checked = leyenda.Value;
            switch (fondo)
            {
                case TipoFondo.Transparente: _rbTransparente.Checked = true; break;
                case TipoFondo.Blanco: _rbBlanco.Checked = true; break;
                case TipoFondo.PiedraClara: _rbPiedra.Checked = true; break;
            }
            if (orientacion.HasValue)
                FijarOrientacionEjeX(orientacion.Value);
            SincronizarFuenteDesdeGrafico();
        }
        finally { _enRestauracion = previo; }
    }

    /// <summary>
    /// Muestra el tamaño de fuente REAL del gráfico seleccionado. "Auto" solo queda marcado si
    /// coincide con el tamaño automático; si no, queda desmarcado con el tamaño real, para que
    /// tocar otro control no cambie la fuente del gráfico sin que el usuario lo pida.
    /// </summary>
    private void SincronizarFuenteDesdeGrafico()
    {
        float? real = ChartEngine.LeerFuenteEjesGraficoActivo();
        if (!real.HasValue) return;

        float? auto = ChartEngine.CalcularFuenteAutoGraficoActivo();
        bool esAuto = auto.HasValue && Math.Abs(real.Value - auto.Value) < 0.75f;

        _actualizandoFuente = true;     // el valor lo escribe el panel, no el usuario
        try
        {
            _chkFuenteAuto.Checked = esAuto;
            decimal v = (decimal)Math.Round(esAuto ? auto!.Value : real.Value);
            _numFuente.Value = Math.Max(_numFuente.Minimum, Math.Min(_numFuente.Maximum, v));
        }
        finally { _actualizandoFuente = false; }
    }

    /// <summary>
    /// Invocado por ChartPanelHub cuando el usuario clickea un arquetipo en el ribbon.
    /// Reconstruye los roles de las series según el nuevo arquetipo y refresca el grid.
    /// </summary>
    public void SeleccionarArquetipoDesdeExterno(ArquetipoGrafico tipo)
    {
        _arquetipoSeleccionado = tipo;
        EjecutarConEstado(() =>
        {
            var res = ChartEngine.ReconstruirSeriesPorArquetipo(_arquetipoSeleccionado);
            if (res.Exito)
            {
                // Las series ocultas desde el panel siguen ocultas al cambiar de arquetipo
                var ocultasEnPanel = new HashSet<string>(
                    _seriesActuales.Where(x => x.Oculta).Select(x => x.Nombre),
                    StringComparer.OrdinalIgnoreCase);
                foreach (var nueva in res.Series)
                    if (ocultasEnPanel.Contains(nueva.Nombre)) nueva.Oculta = true;

                _seriesActuales = res.Series;
                RefrescarGridSeries();
                InformarEstado($"Arquetipo: {NombreCortoArquetipo(tipo)}", true);
                DispararAutoAplicar();  // Vista previa en vivo también desde ribbon
            }
            else
            {
                InformarEstado($"Arquetipo: {NombreCortoArquetipo(tipo)}. {res.Mensaje}", true);
            }
        });
    }

    private void OnAplicarClick(object? sender, EventArgs e)
    {
        EjecutarAplicar(mostrarMessageBoxEnError: true);
    }

    /// <summary>
    /// Dispara auto-aplicar con debouncing (400 ms sin cambios → ejecuta).
    /// Lo llaman los callbacks OnCambio de las secciones.
    /// </summary>
    private void DispararAutoAplicar()
    {
        if (_enRestauracion) return;  // evita loop durante Deshacer
        _timerAutoAplicar.Stop();
        _timerAutoAplicar.Start();
    }

    /// <summary>
    /// Copia independiente de TODO lo que el panel aplica al gráfico (opciones, series,
    /// regla y aspecto de etiquetas, puntos destacados).
    /// </summary>
    private UndoHistory.Snapshot CapturarEstadoPanel() =>
        UndoHistory.Capturar(ConstruirOpciones(), _seriesActuales,
            _seccionReglas.ObtenerEstado(), _seccionDestacar.ObtenerEstado());

    /// <summary>
    /// Aplica al gráfico activo lo que muestra el panel y refresca la tabla de series.
    /// </summary>
    private (bool Exito, string Mensaje) AplicarPanelAlGrafico()
    {
        var seriesParam = _seriesActuales.Count > 0 ? _seriesActuales : null;
        var res = ChartEngine.AplicarFormatoLeonAGraficoActivo(
            ConstruirOpciones(), seriesParam,
            _seccionReglas.ObtenerReglas(),
            _seccionDestacar.ObtenerDestacados(),
            _seccionReglas.ObtenerEstilosEtiqueta());

        if (res.Exito)
        {
            _seriesActuales = res.Series;
            RefrescarGridSeries();
            if (_chkFuenteAuto.Checked) MostrarFuenteAutoCalculada();
        }
        return (res.Exito, res.Mensaje);
    }

    private void EjecutarAplicar(bool mostrarMessageBoxEnError)
    {
        EjecutarConEstado(() =>
        {
            // El panel ya tiene los valores NUEVOS: lo que Deshacer debe restaurar es el estado
            // anterior, guardado en la aplicación previa (o al cargar el gráfico).
            var anterior = _estadoAplicado;

            var res = AplicarPanelAlGrafico();

            if (res.Exito)
            {
                var actual = CapturarEstadoPanel();
                // No se apilan estados idénticos (p. ej. pulsar "Aplicar Formato" sin cambiar nada)
                if (anterior != null && anterior.Firma() != actual.Firma())
                    _undoHistory.Guardar(anterior);
                _estadoAplicado = actual;
                ActualizarBotonDeshacer();
            }
            else if (mostrarMessageBoxEnError)
            {
                MessageBox.Show(
                    res.Mensaje + "\n\nTip: elegí un gráfico del dropdown 'Gráfico activo' antes de aplicar.",
                    "Gráficos APEC — No se pudo aplicar",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            InformarEstado(res.Mensaje, res.Exito);
        });
    }

    /// <summary>
    /// En modo Auto, muestra en el cuadro de fuente el tamaño que se calculó para el gráfico activo.
    /// </summary>
    private void MostrarFuenteAutoCalculada()
    {
        var f = ChartEngine.CalcularFuenteAutoGraficoActivo();
        if (f == null) return;

        _actualizandoFuente = true;
        try
        {
            decimal v = (decimal)f.Value;
            _numFuente.Value = Math.Max(_numFuente.Minimum, Math.Min(_numFuente.Maximum, v));
        }
        finally { _actualizandoFuente = false; }
    }

    private void OnDeshacerClick(object? sender, EventArgs e)
    {
        EjecutarConEstado(() =>
        {
            _timerAutoAplicar.Stop();     // un cambio pendiente no debe aplicarse sobre el estado restaurado

            var snap = _undoHistory.Pop();
            ActualizarBotonDeshacer();

            if (snap == null)
            {
                InformarEstado("Nada que deshacer en el panel.", false);
                return;
            }

            // Marcar restauración para que los eventos de cambio no disparen autoapply
            bool previo = _enRestauracion;
            _enRestauracion = true;
            try
            {
                RestaurarEstadoEnPanel(snap);
                var res = AplicarPanelAlGrafico();
                if (res.Exito) _estadoAplicado = CapturarEstadoPanel();
                InformarEstado(res.Exito
                    ? $"Deshacer aplicado. Niveles restantes: {_undoHistory.Count}"
                    : "Deshacer: " + res.Mensaje, res.Exito);
            }
            finally
            {
                _enRestauracion = previo;
            }
        });
    }

    private void ActualizarBotonDeshacer()
    {
        _btnDeshacer.Enabled = _undoHistory.Count > 0;
        _btnDeshacer.Text = "↶ Deshacer";
    }

    /// <summary>
    /// Devuelve el panel completo al estado del snapshot: opciones, series, regla y aspecto
    /// de etiquetas, y puntos destacados. Debe llamarse con _enRestauracion = true.
    /// </summary>
    private void RestaurarEstadoEnPanel(UndoHistory.Snapshot snap)
    {
        RestaurarOpcionesEnPanel(snap.Opciones);

        _seriesActuales = snap.Series;
        RefrescarGridSeries();

        _seccionReglas.RestaurarEstado(snap.Reglas);
        _seccionDestacar.RestaurarEstado(snap.Destacar);
    }

    private void RestaurarOpcionesEnPanel(OpcionesFormatoLeon op)
    {
        _arquetipoSeleccionado = op.Arquetipo;

        // Fondo
        TipoFondo fondo = op.Fondo ?? (op.FondoBlanco ? TipoFondo.Blanco : TipoFondo.PiedraClara);
        switch (fondo)
        {
            case TipoFondo.Transparente: _rbTransparente.Checked = true; break;
            case TipoFondo.Blanco: _rbBlanco.Checked = true; break;
            default: _rbPiedra.Checked = true; break;
        }

        _chkLeyenda.Checked = op.MostrarLeyenda;

        // Tamaño
        int idxTamano = 0;
        if (op.AplicarDimensiones)
        {
            if (Math.Abs(op.AnchoCm - 21.5) < 0.01 && Math.Abs(op.AltoCm - 11.5) < 0.01) idxTamano = 1;
            else if (Math.Abs(op.AnchoCm - 25.0) < 0.01 && Math.Abs(op.AltoCm - 14.0) < 0.01) idxTamano = 2;
            else if (Math.Abs(op.AnchoCm - 16.0) < 0.01 && Math.Abs(op.AltoCm - 11.5) < 0.01) idxTamano = 3;
        }
        _cmbTamano.SelectedIndex = idxTamano;

        // Formato y orientación del eje X, posición de las etiquetas
        if (string.IsNullOrWhiteSpace(op.FormatoFechaEjeX)) _cmbFormatoEjeX.SelectedIndex = 0;
        else _cmbFormatoEjeX.Text = op.FormatoFechaEjeX;
        FijarOrientacionEjeX(op.OrientacionEtiquetasX);
        switch (op.PosicionEtiquetas)
        {
            case PosicionEtiqueta.Centro: _rbPosCentro.Checked = true; break;
            case PosicionEtiqueta.Abajo: _rbPosAbajo.Checked = true; break;
            default: _rbPosArriba.Checked = true; break;
        }

        // Fuente
        _chkFuenteAuto.Checked = op.FuenteAutomatica;
        _actualizandoFuente = true;
        try
        {
            decimal v = (decimal)op.TamanoFuenteEjes;
            _numFuente.Value = Math.Max(_numFuente.Minimum, Math.Min(_numFuente.Maximum, v));
        }
        finally { _actualizandoFuente = false; }
    }

    // Interceptar Ctrl+Z en el panel (solo cuando el panel tiene foco).
    // Si el foco está en Excel, su propio Ctrl+Z se dispara normalmente.
    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == (Keys.Control | Keys.Z))
        {
            OnDeshacerClick(null, EventArgs.Empty);
            return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void OnCopiarImagenClick(object? sender, EventArgs e)
    {
        EjecutarConEstado(() =>
        {
            var res = ChartEngine.CopiarGraficoComoImagenImpresora();
            InformarEstado(res.Mensaje, res.Exito);
        });
    }

    private void OnInspectorClick(object? sender, EventArgs e)
    {
        try
        {
            using var dlg = new InspectorDialog();
            dlg.ShowDialog(this);
        }
        catch (Exception ex)
        {
            InformarEstado("Error al abrir inspector: " + ex.Message, false);
        }
    }

    // =====================================================================
    // DROPDOWN DE GRÁFICOS Y SERIES
    // =====================================================================
    private void RefrescarListaGraficos(bool seleccionarUltimo = false)
    {
        var items = _contexto.ListarGraficosHojaActiva();
        _cmbGraficoActivo.Items.Clear();
        foreach (var item in items)
            _cmbGraficoActivo.Items.Add(item);

        if (items.Count > 0)
        {
            int idx = seleccionarUltimo ? items.Count - 1 : 0;
            bool yaSeleccionadoEnExcel = false;

            // Si hay un gráfico seleccionado en Excel, el panel arranca con ese
            if (!seleccionarUltimo)
            {
                var activo = _contexto.ObtenerGraficoActivoIncrustado();
                if (activo != null)
                {
                    int k = items.FindIndex(i => i.Nombre == activo.Value.Nombre
                                                 && i.NombreHoja == activo.Value.Hoja);
                    if (k >= 0) { idx = k; yaSeleccionadoEnExcel = true; }
                }
            }

            _omitirActivacion = yaSeleccionadoEnExcel;
            try { _cmbGraficoActivo.SelectedIndex = idx; }
            finally { _omitirActivacion = false; }
        }
        else
        {
            InformarEstado("No hay gráficos en la hoja activa. Selecciona datos y pulsá 'Crear'.", true);
        }
    }

    private void RecargarSeriesEnGrid()
    {
        // Las secciones Destacar y Reglas disparan OnCambio al cargar sus listas
        // (SelectedIndex = 0). Eso NO es una acción del usuario: se bloquea la vista previa
        // en vivo mientras se cargan, para no reformatear el gráfico al seleccionarlo.
        bool previo = _enRestauracion;
        _enRestauracion = true;
        try
        {
            var res = ChartEngine.LeerSeriesGraficoActivo();
            _seriesActuales = res.Series;
            RefrescarGridSeries();
            // Propagar las series a las secciones Destacar y Reglas
            _seccionDestacar?.ActualizarSeries(_seriesActuales);
            _seccionReglas?.ActualizarSeries(_seriesActuales);
            if (!res.Exito) InformarEstado(res.Mensaje, false);
        }
        finally { _enRestauracion = previo; }
    }

    private void RefrescarGridSeries()
    {
        _panelSeriesContenedor.SuspendLayout();
        _panelSeriesContenedor.Controls.Clear();

        if (_seriesActuales.Count == 0)
        {
            var lblAyuda = new Label
            {
                Text = "Sin series. Elegí un gráfico del dropdown.",
                Font = new Font("Segoe UI", 8f, FontStyle.Italic),
                ForeColor = PanelTheme.TextoSecundario,
                Dock = DockStyle.Top,
                Height = 30,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(2, 2, 2, 0)
            };
            _panelSeriesContenedor.Controls.Add(lblAyuda);
            _seccionSeries.Titulo = "Series (0)";
            _seccionSeries.SetAlturaContenido(60);
            _panelSeriesContenedor.ResumeLayout();
            // Asegurar scroll al tope para que se vea Arquetipo
            _contenedorScroll.AutoScrollPosition = new Point(0, 0);
            return;
        }

        _seccionSeries.Titulo = $"Series ({_seriesActuales.Count})";

        // Con Dock=Top, el ÚLTIMO control añadido queda ARRIBA.
        // Para que el orden visual sea: header | fila 0 | fila 1 | ... | fila N,
        // añadir en orden inverso: fila N primero, fila 0 después, header AL FINAL.
        for (int i = _seriesActuales.Count - 1; i >= 0; i--)
        {
            _panelSeriesContenedor.Controls.Add(ConstruirFilaSerie(i));
        }

        // Header de columnas AL FINAL → queda arriba
        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 22,
            BackColor = PanelTheme.CabeceraTabla
        };
        header.Controls.Add(NuevoHeaderLabel("Serie",   28,  84));
        header.Controls.Add(NuevoHeaderLabel("Rol",    116,  72));
        header.Controls.Add(NuevoHeaderLabel("T",      192,  20));
        header.Controls.Add(NuevoHeaderLabel("Eje",    216,  28));
        header.Controls.Add(NuevoHeaderLabel("Ver",    250,  28));
        _panelSeriesContenedor.Controls.Add(header);

        int alturaCalc = 22 + _seriesActuales.Count * 28 + 8;
        _seccionSeries.SetAlturaContenido(Math.Min(alturaCalc, 320));

        _panelSeriesContenedor.ResumeLayout();

        // Forzar scroll al tope
        _contenedorScroll.AutoScrollPosition = new Point(0, 0);
    }

    private Label NuevoHeaderLabel(string texto, int x, int w)
    {
        return new Label
        {
            Text = texto,
            Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color,
            Location = new Point(x, 4),
            Width = w,
            Height = 16
        };
    }

    private Panel ConstruirFilaSerie(int indice)
    {
        var cfg = _seriesActuales[indice];
        var fila = new Panel
        {
            Dock = DockStyle.Top,
            Height = 28,
            BackColor = (indice % 2 == 0) ? PanelTheme.FilaSerieA : PanelTheme.FilaSerieB
        };

        var swatch = new SwatchCircleControl
        {
            Location = new Point(4, 4),
            Size = new Size(20, 20)
        };
        var color = LeonPalette.BuscarPorNombre(cfg.ColorNombre) ?? LeonPalette.Bronce;
        swatch.SetColor(color);
        swatch.ClickSwatch += (s, e) =>
        {
            // Solo se ofrecen los colores que no usan otras series visibles
            ColorPickerPopup.Mostrar(swatch, (nuevoColor) =>
            {
                cfg.ColorNombre = nuevoColor.Nombre;
                swatch.SetColor(nuevoColor);
                DispararAutoAplicar();
            }, ColoresEnUsoPorOtrasSeries(cfg), LeonPalette.BuscarPorNombre(cfg.ColorNombre));
        };

        var lblNombre = new Label
        {
            Text = cfg.Nombre,
            Font = new Font("Segoe UI", 8.5f),
            ForeColor = LeonPalette.MarronOscuro.Color,
            Location = new Point(28, 7),
            Width = 84,
            Height = 18,
            AutoEllipsis = true
        };
        var tt = new ToolTip();
        tt.SetToolTip(lblNombre, cfg.Nombre);

        var cmbRol = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Location = new Point(116, 4),
            Width = 72,
            Font = new Font("Segoe UI", 7.5f)
        };
        cmbRol.Items.AddRange(ChartEngine.NombresRoles);
        cmbRol.SelectedItem = ChartEngine.RolATexto(cfg.Rol);

        // Checkbox "T" (Total): marca la serie como total con formato especial
        bool esTotalInicial = cfg.Rol == RolSerie.TotalLineaMarcador
                              || cfg.Rol == RolSerie.TotalDiamanteSinLinea;
        var chkTotal = new CheckBox
        {
            Text = "T",
            Checked = esTotalInicial,
            Appearance = Appearance.Button,
            FlatStyle = FlatStyle.Flat,
            Location = new Point(192, 4),
            Size = new Size(20, 22),
            Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleCenter,
            BackColor = esTotalInicial ? LeonPalette.Negro.Color : PanelTheme.BotonInactivo,
            ForeColor = esTotalInicial ? Color.White : LeonPalette.MarronOscuro.Color
        };
        chkTotal.FlatAppearance.BorderColor = PanelTheme.BordeBoton;
        var ttTotal = new ToolTip();
        ttTotal.SetToolTip(chkTotal, "Marcar como serie Total (línea negra + marcador blanco + etiquetas)");

        // Flag local (closure) para evitar loops entre chkTotal y cmbRol cuando
        // uno modifica al otro.
        bool sincronizandoFila = false;

        int indiceCaptura = indice;
        chkTotal.CheckedChanged += (s, e) =>
        {
            if (sincronizandoFila) return;
            sincronizandoFila = true;
            try
            {
                if (chkTotal.Checked)
                {
                    cfg.Rol = RolSerie.TotalLineaMarcador;
                    cfg.ColorNombre = LeonPalette.Negro.Nombre;
                    swatch.SetColor(LeonPalette.Negro);
                    chkTotal.BackColor = LeonPalette.Negro.Color;
                    chkTotal.ForeColor = Color.White;
                }
                else
                {
                    cfg.Rol = RolSerie.LineaMarcador;
                    var colorDefault = PrimerColorLibre(cfg, indiceCaptura);
                    cfg.ColorNombre = colorDefault.Nombre;
                    swatch.SetColor(colorDefault);
                    chkTotal.BackColor = PanelTheme.BotonInactivo;
                    chkTotal.ForeColor = LeonPalette.MarronOscuro.Color;
                }
                cmbRol.SelectedItem = ChartEngine.RolATexto(cfg.Rol);
            }
            finally { sincronizandoFila = false; }
            DispararAutoAplicar();
        };

        cmbRol.SelectedIndexChanged += (s, e) =>
        {
            if (sincronizandoFila) return;
            sincronizandoFila = true;
            try
            {
                cfg.Rol = ChartEngine.TextoARol(cmbRol.SelectedItem?.ToString());
                bool esT = cfg.Rol == RolSerie.TotalLineaMarcador
                           || cfg.Rol == RolSerie.TotalDiamanteSinLinea;
                if (chkTotal.Checked != esT)
                {
                    chkTotal.Checked = esT;
                    // Al tocar chkTotal.Checked se dispara CheckedChanged pero
                    // sincronizandoFila está en true, así que no hace nada.
                    // Reajustamos color y swatch manualmente aquí:
                    if (esT)
                    {
                        cfg.ColorNombre = LeonPalette.Negro.Nombre;
                        swatch.SetColor(LeonPalette.Negro);
                        chkTotal.BackColor = LeonPalette.Negro.Color;
                        chkTotal.ForeColor = Color.White;
                    }
                    else
                    {
                        var colorDefault = PrimerColorLibre(cfg, indiceCaptura);
                        cfg.ColorNombre = colorDefault.Nombre;
                        swatch.SetColor(colorDefault);
                        chkTotal.BackColor = PanelTheme.BotonInactivo;
                        chkTotal.ForeColor = LeonPalette.MarronOscuro.Color;
                    }
                }
            }
            finally { sincronizandoFila = false; }
            DispararAutoAplicar();
        };

        var chkEje = new CheckBox
        {
            Text = "2°",
            Checked = cfg.EjeSecundario,
            Appearance = Appearance.Button,
            FlatStyle = FlatStyle.Flat,
            Location = new Point(216, 4),
            Size = new Size(28, 22),
            Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleCenter,
            BackColor = cfg.EjeSecundario ? LeonPalette.Bronce.Color : PanelTheme.BotonInactivo,
            ForeColor = cfg.EjeSecundario ? Color.White : LeonPalette.MarronOscuro.Color
        };
        chkEje.FlatAppearance.BorderColor = PanelTheme.BordeBoton;
        chkEje.CheckedChanged += (s, e) =>
        {
            cfg.EjeSecundario = chkEje.Checked;
            chkEje.BackColor = chkEje.Checked ? LeonPalette.Bronce.Color : PanelTheme.BotonInactivo;
            chkEje.ForeColor = chkEje.Checked ? Color.White : LeonPalette.MarronOscuro.Color;
            DispararAutoAplicar();
        };
        var ttEje = new ToolTip();
        ttEje.SetToolTip(chkEje, "Alternar eje primario / secundario");

        // "Ver": marcado = la serie se muestra; desmarcado = oculta en el gráfico y en la leyenda
        // (los datos siguen en la hoja y la serie puede volver a mostrarse).
        var chkVer = new CheckBox
        {
            Checked = !cfg.Oculta,
            AutoSize = false,
            Size = new Size(20, 22),
            Location = new Point(252, 4),
            CheckAlign = ContentAlignment.MiddleCenter
        };
        void AplicarAspectoOculta()
        {
            lblNombre.ForeColor = cfg.Oculta ? PanelTheme.TextoSecundario : LeonPalette.MarronOscuro.Color;
            lblNombre.Font = new Font("Segoe UI", 8.5f, cfg.Oculta ? FontStyle.Strikeout : FontStyle.Regular);
        }
        AplicarAspectoOculta();
        chkVer.CheckedChanged += (s, e) =>
        {
            cfg.Oculta = !chkVer.Checked;
            AplicarAspectoOculta();
            DispararAutoAplicar();
        };
        var ttVer = new ToolTip();
        ttVer.SetToolTip(chkVer, "Mostrar / ocultar esta serie en el gráfico");

        fila.Controls.AddRange(new Control[] { swatch, lblNombre, cmbRol, chkTotal, chkEje, chkVer });
        return fila;
    }

    /// <summary>
    /// Colores (clave RGB) que usan las demás series visibles. Las series ocultas no reservan color.
    /// </summary>
    private HashSet<int> ColoresEnUsoPorOtrasSeries(SerieConfig excepto)
    {
        var usados = new HashSet<int>();
        foreach (var otra in _seriesActuales)
        {
            if (ReferenceEquals(otra, excepto) || otra.Oculta) continue;
            var col = LeonPalette.BuscarPorNombre(otra.ColorNombre);
            if (col != null) usados.Add(col.Rgb);
        }
        return usados;
    }

    /// <summary>
    /// Color por defecto de una serie: el de la paleta que le corresponde por posición si nadie
    /// más lo usa; si no, el primero de la paleta principal que esté libre.
    /// </summary>
    private ColorInstitucional PrimerColorLibre(SerieConfig cfg, int indicePreferido)
    {
        var usados = ColoresEnUsoPorOtrasSeries(cfg);
        var preferido = LeonPalette.ObtenerPorIndice(indicePreferido);
        if (!usados.Contains(preferido.Rgb)) return preferido;

        foreach (var c in LeonPalette.MultiSerie)
            if (!usados.Contains(c.Rgb)) return c;
        return preferido;
    }

    // =====================================================================
    // CONSTRUCCIÓN DE OPCIONES
    // =====================================================================
    private OpcionesFormatoLeon ConstruirOpciones()
    {
        TipoFondo fondo = _rbTransparente.Checked ? TipoFondo.Transparente
                        : _rbBlanco.Checked ? TipoFondo.Blanco
                        : TipoFondo.PiedraClara;

        PosicionEtiqueta pos = _rbPosCentro.Checked ? PosicionEtiqueta.Centro
                             : _rbPosAbajo.Checked ? PosicionEtiqueta.Abajo
                             : PosicionEtiqueta.Arriba;

        string? formatoEjeX = null;
        if (_cmbFormatoEjeX.SelectedIndex > 0)  // 0 = "(Mantener)"
            formatoEjeX = _cmbFormatoEjeX.Text;
        else if (_cmbFormatoEjeX.SelectedIndex == -1
                 && !string.IsNullOrWhiteSpace(_cmbFormatoEjeX.Text)
                 && _cmbFormatoEjeX.Text != "(Mantener)")
            formatoEjeX = _cmbFormatoEjeX.Text;

        var op = new OpcionesFormatoLeon
        {
            Arquetipo = _arquetipoSeleccionado,
            Fondo = fondo,
            FondoBlanco = _rbBlanco.Checked,
            TamanoFuenteEjes = (float)_numFuente.Value,
            FuenteAutomatica = _chkFuenteAuto.Checked,
            MostrarLeyenda = _chkLeyenda.Checked,
            AplicarTituloYUnidad = false,
            Titulo = string.Empty,
            Unidad = string.Empty,
            AplicarDimensiones = _cmbTamano.SelectedIndex > 0,
            FormatoFechaEjeX = formatoEjeX,
            OrientacionEtiquetasX = ObtenerOrientacionEjeX(),
            PosicionEtiquetas = pos
        };

        switch (_cmbTamano.SelectedIndex)
        {
            case 1: op.AnchoCm = 21.5; op.AltoCm = 11.5; break;
            case 2: op.AnchoCm = 25.0; op.AltoCm = 14.0; break;
            case 3: op.AnchoCm = 16.0; op.AltoCm = 11.5; break;
        }
        return op;
    }

    // =====================================================================
    // HELPERS
    // =====================================================================
    private static string NombreCortoArquetipo(ArquetipoGrafico t) => t switch
    {
        ArquetipoGrafico.LineasTendencia => "Líneas de tendencia",
        ArquetipoGrafico.LineasConMarcadores => "Líneas con marcadores",
        ArquetipoGrafico.PanelIndividual => "Panel individual (1 serie)",
        ArquetipoGrafico.ColumnasAgrupadas => "Columnas agrupadas",
        ArquetipoGrafico.ColumnasApiladasMasTotal => "Columnas apiladas + Total",
        ArquetipoGrafico.BarrasHorizontales => "Barras horizontales",
        ArquetipoGrafico.AreaMasLineas => "Área + Líneas",
        _ => t.ToString()
    };

    private static Button CrearBotonPrincipal(string texto, Color fondo)
    {
        // Botón estándar de Windows (gris nativo, con relieve y hover).
        // El parámetro 'fondo' se conserva por compatibilidad pero ya no se usa:
        // todos los botones del panel van en el gris clásico de Windows.
        var btn = new Button
        {
            Text = texto,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            BackColor = SystemColors.Control,
            ForeColor = SystemColors.ControlText,
            FlatStyle = FlatStyle.Standard,
            UseVisualStyleBackColor = true,
            Cursor = Cursors.Hand,
            TextAlign = ContentAlignment.MiddleCenter
        };
        return btn;
    }

    private void EjecutarConEstado(Action accion)
    {
        try
        {
            Cursor = Cursors.WaitCursor;
            accion();
        }
        catch (Exception ex)
        {
            InformarEstado("Error: " + ex.Message, false);
            MessageBox.Show(ex.Message, "Gráficos APEC", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            Cursor = Cursors.Default;
        }
    }

    private void InformarEstado(string mensaje, bool ok)
    {
        // La cabecera con el estado se eliminó del panel: los mensajes solo van
        // a la salida de depuración. Los errores relevantes siguen mostrándose
        // con MessageBox en las acciones manuales.
        System.Diagnostics.Debug.WriteLine($"[GraficosPro] {(ok ? "OK" : "ERR")}: {mensaje}");
    }
}
