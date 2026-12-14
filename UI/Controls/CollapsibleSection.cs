using System;
using System.Drawing;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Sección colapsable (acordeón) con header clickeable y un panel de contenido.
/// Se expande/colapsa al clickear en el header. Pensado para apilarse dentro de
/// un FlowLayoutPanel vertical.
/// </summary>
public class CollapsibleSection : UserControl
{
    private const int AlturaHeader = 26;

    private readonly Panel _headerPanel;
    private readonly Label _tituloLabel;
    private readonly Label _flechaLabel;
    private readonly Panel _contenidoPanel;

    private bool _expandido = true;
    private int _alturaContenido;

    public string Titulo
    {
        get => _tituloLabel.Text;
        set => _tituloLabel.Text = value;
    }

    /// <summary>
    /// Panel donde se añaden los controles internos de la sección.
    /// </summary>
    public Panel Contenido => _contenidoPanel;

    public bool Expandido
    {
        get => _expandido;
        set { if (_expandido != value) Toggle(); }
    }

    public event EventHandler? ExpansionCambiada;

    public CollapsibleSection(string titulo, int alturaContenido)
    {
        _alturaContenido = alturaContenido;
        Width = 360;
        Margin = new Padding(0, 0, 0, 4);
        BackColor = PanelTheme.CuerpoSeccion;

        _headerPanel = new Panel
        {
            Dock = DockStyle.Top,
            Height = AlturaHeader,
            BackColor = PanelTheme.EncabezadoSeccion,
            Cursor = Cursors.Hand,
            Padding = new Padding(8, 3, 8, 0)
        };

        _flechaLabel = new Label
        {
            Text = "▼",
            AutoSize = true,
            Font = new Font("Segoe UI", 7.5f),
            ForeColor = PanelTheme.FlechaEncabezado,
            Location = new Point(8, 6),
            Cursor = Cursors.Hand
        };

        _tituloLabel = new Label
        {
            Text = titulo,
            AutoSize = true,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            ForeColor = PanelTheme.TextoEncabezado,
            Location = new Point(22, 5),
            Cursor = Cursors.Hand
        };

        _headerPanel.Controls.Add(_tituloLabel);
        _headerPanel.Controls.Add(_flechaLabel);
        _headerPanel.Click += (s, e) => Toggle();
        _tituloLabel.Click += (s, e) => Toggle();
        _flechaLabel.Click += (s, e) => Toggle();

        _contenidoPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = PanelTheme.CuerpoSeccion,
            Padding = new Padding(10, 6, 10, 8)
        };

        Controls.Add(_contenidoPanel);
        Controls.Add(_headerPanel);

        Height = AlturaHeader + _alturaContenido;
    }

    /// <summary>
    /// Ajusta la altura del contenido cuando sus controles internos cambian.
    /// Llamar desde los setup de cada sección si la altura no es fija.
    /// </summary>
    public void SetAlturaContenido(int nuevaAltura)
    {
        _alturaContenido = nuevaAltura;
        Height = _expandido ? AlturaHeader + _alturaContenido : AlturaHeader;
    }

    public void Toggle()
    {
        _expandido = !_expandido;
        _contenidoPanel.Visible = _expandido;
        Height = _expandido ? AlturaHeader + _alturaContenido : AlturaHeader;
        _flechaLabel.Text = _expandido ? "▼" : "▶";
        ExpansionCambiada?.Invoke(this, EventArgs.Empty);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        // Línea sutil debajo del header para separar del contenido
        using var pen = new Pen(Color.FromArgb(235, 230, 220), 1);
        e.Graphics.DrawLine(pen, 0, AlturaHeader - 1, Width, AlturaHeader - 1);
    }
}
