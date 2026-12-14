using System;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Diálogo modal que aloja al ChartInspector. Antes era una pestaña dentro
/// del panel lateral; ahora se abre en una ventana aparte para liberar
/// espacio del panel (que debe ser compacto).
/// </summary>
public class InspectorDialog : Form
{
    private readonly TextBox _txtReporte;
    private readonly Label _lblEstado;
    private readonly Button _btnInspeccionar;
    private readonly Button _btnCopiar;
    private readonly Button _btnExportar;

    public InspectorDialog()
    {
        Text = "Inspector de Gráfico · Gráficos APEC";
        Size = new Size(780, 560);
        MinimumSize = new Size(600, 400);
        StartPosition = FormStartPosition.CenterParent;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 8.75f);
        ShowInTaskbar = false;
        FormBorderStyle = FormBorderStyle.Sizable;
        Icon = null;

        // Header con título
        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 42,
            BackColor = LeonPalette.MarronOscuro.Color,
            Padding = new Padding(14, 8, 14, 0)
        };
        var lblTitulo = new Label
        {
            Text = "INSPECTOR DE GRÁFICO",
            Font = new Font("Verdana", 10f, FontStyle.Bold),
            ForeColor = LeonPalette.PiedraClara.Color,
            AutoSize = true,
            Location = new Point(14, 10)
        };
        header.Controls.Add(lblTitulo);

        // Toolbar superior
        var toolbar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 42,
            BackColor = Color.FromArgb(248, 245, 238),
            Padding = new Padding(10, 7, 10, 7)
        };
        _btnInspeccionar = CrearBoton("Inspeccionar gráfico seleccionado", 230, LeonPalette.Bronce.Color);
        _btnInspeccionar.Location = new Point(10, 7);
        _btnCopiar = CrearBoton("Copiar al portapapeles", 170, Color.FromArgb(90, 90, 90));
        _btnCopiar.Location = new Point(246, 7);
        _btnCopiar.Enabled = false;
        _btnExportar = CrearBoton("Exportar todo el libro (.txt)", 200, LeonPalette.AnilVioleta.Color);
        _btnExportar.Location = new Point(422, 7);

        toolbar.Controls.AddRange(new Control[] { _btnInspeccionar, _btnCopiar, _btnExportar });

        // Texto del reporte
        _txtReporte = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = false,
            Font = new Font("Consolas", 9f),
            BackColor = Color.FromArgb(252, 252, 250),
            BorderStyle = BorderStyle.None
        };

        // Status bar
        var statusBar = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 24,
            BackColor = Color.FromArgb(240, 237, 230),
            Padding = new Padding(10, 4, 10, 4)
        };
        _lblEstado = new Label
        {
            Text = "Listo. Haz clic en 'Inspeccionar' sobre un gráfico activo.",
            Font = new Font("Segoe UI", 8f),
            ForeColor = LeonPalette.MarronOscuro.Color,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft
        };
        statusBar.Controls.Add(_lblEstado);

        Controls.Add(_txtReporte);
        Controls.Add(statusBar);
        Controls.Add(toolbar);
        Controls.Add(header);

        _btnInspeccionar.Click += OnInspeccionar;
        _btnCopiar.Click += OnCopiar;
        _btnExportar.Click += OnExportar;

        // Al abrir, auto-inspeccionar si hay gráfico activo
        Load += (s, e) => OnInspeccionar(null, EventArgs.Empty);
    }

    private static Button CrearBoton(string texto, int ancho, Color color)
    {
        var btn = new Button
        {
            Text = texto,
            Width = ancho,
            Height = 28,
            BackColor = color,
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            Cursor = Cursors.Hand
        };
        btn.FlatAppearance.BorderSize = 0;
        return btn;
    }

    private void OnInspeccionar(object? sender, EventArgs e)
    {
        try
        {
            var res = ChartInspector.InspeccionarGraficoActivo();
            _txtReporte.Text = res.ReporteTexto;
            _btnCopiar.Enabled = res.Exito && !string.IsNullOrWhiteSpace(res.ReporteTexto);
            _lblEstado.Text = res.Resumen;
            _lblEstado.ForeColor = res.Exito && res.Alertas.Count == 0
                ? LeonPalette.MarronOscuro.Color
                : LeonPalette.RojoAtardecer.Color;
        }
        catch (Exception ex)
        {
            _lblEstado.Text = "Error: " + ex.Message;
            _lblEstado.ForeColor = LeonPalette.RojoAtardecer.Color;
        }
    }

    private void OnCopiar(object? sender, EventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_txtReporte.Text))
        {
            Clipboard.SetText(_txtReporte.Text);
            _lblEstado.Text = "Especificaciones copiadas al portapapeles.";
            _lblEstado.ForeColor = LeonPalette.VerdeTierras.Color;
        }
    }

    private void OnExportar(object? sender, EventArgs e)
    {
        try
        {
            using var dialogo = new SaveFileDialog
            {
                Title = "Guardar especificaciones del libro",
                Filter = "Archivo de texto (*.txt)|*.txt",
                FileName = "especificaciones_modelos.txt"
            };
            if (dialogo.ShowDialog(this) != DialogResult.OK) return;

            var resultado = ChartInspector.InspeccionarLibroActivo();
            _txtReporte.Text = resultado.ReporteTexto;
            _btnCopiar.Enabled = resultado.Exito;

            if (!resultado.Exito)
            {
                _lblEstado.Text = resultado.Resumen;
                _lblEstado.ForeColor = LeonPalette.RojoAtardecer.Color;
                return;
            }

            File.WriteAllText(dialogo.FileName, resultado.ReporteTexto, Encoding.UTF8);
            _lblEstado.Text = $"{resultado.Resumen} → Guardado.";
            _lblEstado.ForeColor = LeonPalette.VerdeTierras.Color;
        }
        catch (Exception ex)
        {
            _lblEstado.Text = "Error: " + ex.Message;
            _lblEstado.ForeColor = LeonPalette.RojoAtardecer.Color;
        }
    }
}
