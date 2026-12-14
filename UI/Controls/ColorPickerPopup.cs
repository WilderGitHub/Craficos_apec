using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Pequeño popup (ToolStripDropDown) que muestra los colores institucionales
/// como círculos clickeables. Se abre al hacer click en un swatch.
/// </summary>
public static class ColorPickerPopup
{
    /// <param name="rgbEnUso">
    /// Colores (clave RGB) que ya usan otras series: no se ofrecen, para que dos series no
    /// compartan color. null = se ofrecen todos.
    /// </param>
    /// <param name="actual">Color actual de la serie: siempre se muestra, aunque esté "en uso".</param>
    public static void Mostrar(Control anchor, Action<ColorInstitucional> onSeleccionado,
        IReadOnlyCollection<int>? rgbEnUso = null, ColorInstitucional? actual = null)
    {
        var dropDown = new ToolStripDropDown
        {
            AutoSize = false,
            Padding = new Padding(8),
            BackColor = Color.White
        };

        var panel = new Panel
        {
            BackColor = Color.White,
            Width = 220,
            Height = 160
        };

        int colsPorFila = 6;
        int tamSwatch = 24;
        int sep = 6;
        var colores = LeonPalette.CatalogoSelector.ToList();
        bool hayFiltro = false;
        if (rgbEnUso != null && rgbEnUso.Count > 0)
        {
            var disponibles = colores
                .Where(c => !rgbEnUso.Contains(c.Rgb) || (actual != null && c.Rgb == actual.Rgb))
                .ToList();
            // Si no queda ninguno libre (más series que colores) se muestran todos.
            if (disponibles.Count > 0 && disponibles.Count < colores.Count)
            {
                colores = disponibles;
                hayFiltro = true;
            }
        }

        for (int i = 0; i < colores.Count; i++)
        {
            var c = colores[i];
            int fila = i / colsPorFila;
            int col = i % colsPorFila;

            var swatch = new SwatchCircleControl
            {
                Size = new Size(tamSwatch, tamSwatch),
                Location = new Point(8 + col * (tamSwatch + sep), 8 + fila * (tamSwatch + sep + 4))
            };
            swatch.SetColor(c);

            var tooltip = new ToolTip();
            tooltip.SetToolTip(swatch, c.Nombre);

            // Capturo el color localmente para el closure
            var colorCapturado = c;
            swatch.ClickSwatch += (s, e) =>
            {
                onSeleccionado(colorCapturado);
                dropDown.Close();
            };

            panel.Controls.Add(swatch);
        }

        // Ajustar altura al número real de filas
        int filas = (colores.Count + colsPorFila - 1) / colsPorFila;
        panel.Height = 16 + filas * (tamSwatch + sep + 4);

        if (hayFiltro)
        {
            var nota = new Label
            {
                Text = "Solo colores no usados por otras series",
                Font = new Font("Segoe UI", 7.5f, FontStyle.Italic),
                ForeColor = PanelTheme.TextoSecundario,
                AutoSize = false,
                Width = panel.Width - 8,
                Height = 16,
                Location = new Point(8, panel.Height)
            };
            panel.Controls.Add(nota);
            panel.Height += 20;
        }

        var host = new ToolStripControlHost(panel)
        {
            AutoSize = false,
            Size = panel.Size,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };

        dropDown.Size = new Size(panel.Width + 16, panel.Height + 16);
        dropDown.Items.Add(host);
        dropDown.Show(anchor, new Point(0, anchor.Height));
    }
}
