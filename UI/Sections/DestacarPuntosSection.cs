using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Sección "Destacar puntos" — permite marcar puntos individuales de una serie
/// con trama diagonal, etiqueta o color distinto, SIN hacer click sobre el gráfico.
///
/// Flujo del usuario:
///   1. Elige una serie del dropdown.
///   2. Aparece un checklist con los puntos de esa serie (ene-25, feb-25... o Argentina, Bolivia...).
///   3. Marca los puntos que quiere destacar.
///   4. Elige qué aplicar: trama / etiqueta / color.
///   5. Pulsa Aplicar (botón principal del panel).
/// </summary>
public class DestacarPuntosSection : CollapsibleSection
{
    private readonly ComboBox _cmbSerie;
    private readonly CheckedListBox _lstPuntos;
    private readonly CheckBox _chkTrama;
    private readonly CheckBox _chkEtiqueta;
    private readonly CheckBox _chkColor;
    private readonly SwatchCircleControl _swatchColor;
    private readonly Label _lblAyuda;

    private List<SerieConfig> _seriesDisponibles = new();

    /// <summary>Callback invocado cuando el usuario cambia algo (para vista previa en vivo).</summary>
    public Action? OnCambio { get; set; }

    public DestacarPuntosSection() : base("Destacar puntos (sin tocar el gráfico)", 222)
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

        var lblPuntos = new Label
        {
            Text = "Puntos a destacar:",
            AutoSize = true,
            Location = new Point(2, 32),
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = LeonPalette.MarronOscuro.Color
        };

        _lstPuntos = new CheckedListBox
        {
            Location = new Point(2, 50),
            Width = 302,
            Height = 110,
            Font = new Font("Segoe UI", 8.25f),
            BackColor = Color.White,
            CheckOnClick = true,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };

        _chkTrama = new CheckBox
        {
            Text = "Trama",
            Checked = true,
            AutoSize = true,
            Location = new Point(2, 168),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };

        _chkEtiqueta = new CheckBox
        {
            Text = "Etiqueta",
            Checked = true,
            AutoSize = true,
            Location = new Point(74, 168),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };

        _chkColor = new CheckBox
        {
            Text = "Color:",
            Checked = false,
            AutoSize = true,
            Location = new Point(158, 168),
            Font = new Font("Segoe UI", 8.25f),
            ForeColor = LeonPalette.MarronOscuro.Color
        };

        _swatchColor = new SwatchCircleControl
        {
            Location = new Point(210, 167),
            Size = new Size(18, 18)
        };
        _swatchColor.SetColor(LeonPalette.RojoAtardecer);
        _swatchColor.ClickSwatch += (s, e) =>
            ColorPickerPopup.Mostrar(_swatchColor, c =>
            {
                _swatchColor.SetColor(c);
                OnCambio?.Invoke();
            });

        _chkTrama.CheckedChanged += (s, e) => OnCambio?.Invoke();
        _chkEtiqueta.CheckedChanged += (s, e) => OnCambio?.Invoke();
        _chkColor.CheckedChanged += (s, e) => OnCambio?.Invoke();
        _lstPuntos.ItemCheck += (s, e) => OnCambio?.Invoke();

        _lblAyuda = new Label
        {
            Text = "Elegí una serie para ver sus puntos.",
            Font = new Font("Segoe UI", 7.5f, FontStyle.Italic),
            ForeColor = PanelTheme.TextoSecundario,
            AutoSize = true,
            Location = new Point(2, 194)
        };

        Contenido.Controls.AddRange(new Control[]
        {
            lblSerie, _cmbSerie,
            lblPuntos, _lstPuntos,
            _chkTrama, _chkEtiqueta, _chkColor, _swatchColor,
            _lblAyuda
        });
    }

    /// <summary>
    /// Actualiza la lista de series disponibles (se llama cuando el panel carga un gráfico).
    /// </summary>
    public void ActualizarSeries(List<SerieConfig> series)
    {
        _seriesDisponibles = series;
        _cmbSerie.Items.Clear();
        foreach (var s in series)
            _cmbSerie.Items.Add(s.Nombre);

        _lstPuntos.Items.Clear();
        if (series.Count > 0)
        {
            _cmbSerie.SelectedIndex = 0;  // dispara OnSerieCambiada que carga puntos
        }
        else
        {
            _lblAyuda.Text = "Sin series. Elegí un gráfico primero.";
        }
    }

    private void OnSerieCambiada(object? sender, EventArgs e)
    {
        _lstPuntos.Items.Clear();
        string? nombre = _cmbSerie.SelectedItem?.ToString();
        if (string.IsNullOrEmpty(nombre)) return;

        try
        {
            var (etiquetas, frecuencia) = ChartEngine.LeerPuntosYFrecuenciaDeSerie(nombre!);
            foreach (var et in etiquetas)
                _lstPuntos.Items.Add(et, false);

            string freqNombre = FrequencyDetector.NombreFrecuencia(frecuencia);
            _lblAyuda.Text = $"{etiquetas.Count} punto(s) · Frecuencia: {freqNombre}";

            // El swatch de color default se sincroniza con el color de la serie
            // seleccionada, para que si el usuario marca "Color" aplique el mismo
            // color que ya tiene la serie.
            var serie = _seriesDisponibles.Find(s => s.Nombre == nombre);
            if (serie != null)
            {
                var colorSerie = LeonPalette.BuscarPorNombre(serie.ColorNombre);
                if (colorSerie != null) _swatchColor.SetColor(colorSerie);
            }
        }
        catch (Exception ex)
        {
            _lblAyuda.Text = "Error: " + ex.Message;
        }

        // Re-aplicar para limpiar destacados previos aplicados a otra serie
        OnCambio?.Invoke();
    }

    /// <summary>Estado completo de la sección (serie, puntos marcados y opciones), para Deshacer.</summary>
    public EstadoDestacarPuntos ObtenerEstado()
    {
        var estado = new EstadoDestacarPuntos
        {
            Serie = _cmbSerie.SelectedItem?.ToString(),
            Trama = _chkTrama.Checked,
            Etiqueta = _chkEtiqueta.Checked,
            CambiarColor = _chkColor.Checked,
            ColorNombre = _swatchColor.ColorObj?.Nombre
        };
        foreach (int idx in _lstPuntos.CheckedIndices)
            estado.IndicesMarcados.Add(idx);
        return estado;
    }

    /// <summary>
    /// Devuelve la sección al estado indicado. El llamador debe bloquear la vista previa
    /// en vivo mientras tanto (los controles disparan OnCambio al cambiar).
    /// </summary>
    public void RestaurarEstado(EstadoDestacarPuntos estado)
    {
        int k = string.IsNullOrEmpty(estado.Serie) ? -1 : _cmbSerie.Items.IndexOf(estado.Serie);
        if (k >= 0 && _cmbSerie.SelectedIndex != k)
        {
            _cmbSerie.SelectedIndex = k;    // recarga la lista de puntos (todos desmarcados)
        }
        else
        {
            for (int i = 0; i < _lstPuntos.Items.Count; i++)
                _lstPuntos.SetItemChecked(i, false);
        }

        foreach (int idx in estado.IndicesMarcados)
            if (idx >= 0 && idx < _lstPuntos.Items.Count)
                _lstPuntos.SetItemChecked(idx, true);

        _chkTrama.Checked = estado.Trama;
        _chkEtiqueta.Checked = estado.Etiqueta;
        _chkColor.Checked = estado.CambiarColor;

        if (!string.IsNullOrEmpty(estado.ColorNombre))
        {
            var color = LeonPalette.BuscarPorNombre(estado.ColorNombre!);
            if (color != null) _swatchColor.SetColor(color);
        }
    }

    /// <summary>
    /// Devuelve la lista de PointHighlight a aplicar al pulsar Aplicar global.
    /// </summary>
    public List<PointHighlight> ObtenerDestacados()
    {
        var resultado = new List<PointHighlight>();
        string? nombreSerie = _cmbSerie.SelectedItem?.ToString();
        if (string.IsNullOrEmpty(nombreSerie)) return resultado;
        if (_lstPuntos.CheckedIndices.Count == 0) return resultado;

        var dest = new PointHighlight
        {
            SerieNombre = nombreSerie!,
            AplicarTrama = _chkTrama.Checked,
            MostrarEtiqueta = _chkEtiqueta.Checked,
            CambiarColor = _chkColor.Checked,
            ColorNombre = _chkColor.Checked ? _swatchColor.ColorObj?.Nombre : null
        };
        foreach (int idx in _lstPuntos.CheckedIndices)
            dest.IndicesPuntos.Add(idx);

        resultado.Add(dest);
        return resultado;
    }
}
