using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Botón con icono vectorial dibujado en código que representa un
/// ArquetipoGrafico. Reemplaza al antiguo ComboBox de texto.
/// </summary>
public class ArquetipoIconControl : Control
{
    public ArquetipoGrafico Tipo { get; private set; }

    private bool _seleccionado;
    public bool Seleccionado
    {
        get => _seleccionado;
        set { _seleccionado = value; Invalidate(); }
    }

    private bool _hover;
    public event EventHandler? Seleccionado_Click;

    public ArquetipoIconControl(ArquetipoGrafico tipo)
    {
        Tipo = tipo;
        Size = new Size(40, 30);
        Cursor = Cursors.Hand;
        SetStyle(ControlStyles.AllPaintingInWmPaint
               | ControlStyles.UserPaint
               | ControlStyles.OptimizedDoubleBuffer
               | ControlStyles.ResizeRedraw, true);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        // Fondo + borde según estado
        Color fondo = _seleccionado
            ? Color.FromArgb(255, 246, 233)
            : (_hover ? Color.FromArgb(235, 228, 209) : Color.FromArgb(245, 245, 245));
        Color borde = _seleccionado
            ? LeonPalette.Bronce.Color
            : Color.FromArgb(180, 180, 180);
        float grosorBorde = _seleccionado ? 1.8f : 1f;

        var rectCuerpo = new Rectangle(0, 0, Width - 1, Height - 1);
        using (var brush = new SolidBrush(fondo))
            g.FillRectangle(brush, rectCuerpo);
        using (var pen = new Pen(borde, grosorBorde))
            g.DrawRectangle(pen, rectCuerpo);

        DibujarArquetipo(g, Tipo);
    }

    private void DibujarArquetipo(Graphics g, ArquetipoGrafico tipo)
    {
        // Paleta mini usada en los iconos (3-4 colores de la paleta León)
        var cBronce = new Pen(LeonPalette.Bronce.Color, 1.6f) { LineJoin = LineJoin.Round };
        var cRojo = new Pen(LeonPalette.RojoAtardecer.Color, 1.6f) { LineJoin = LineJoin.Round };
        var brBronce = new SolidBrush(LeonPalette.Bronce.Color);
        var brRojo = new SolidBrush(LeonPalette.RojoAtardecer.Color);
        var brVioleta = new SolidBrush(LeonPalette.AnilVioleta.Color);
        var brDorado = new SolidBrush(LeonPalette.DoradoVivo.Color);

        try
        {
            int xOff = 6, yOff = 5, w = Width - 12, h = Height - 10;

            switch (tipo)
            {
                case ArquetipoGrafico.LineasTendencia:
                    // Una línea de tendencia ascendente
                    g.DrawLines(cBronce, new[]
                    {
                        new PointF(xOff, yOff + h - 2),
                        new PointF(xOff + w * 0.33f, yOff + h * 0.55f),
                        new PointF(xOff + w * 0.66f, yOff + h * 0.65f),
                        new PointF(xOff + w, yOff + 2)
                    });
                    break;

                case ArquetipoGrafico.LineasConMarcadores:
                    g.DrawLines(cBronce, new[]
                    {
                        new PointF(xOff, yOff + h - 2),
                        new PointF(xOff + w * 0.33f, yOff + h * 0.5f),
                        new PointF(xOff + w * 0.66f, yOff + h * 0.7f),
                        new PointF(xOff + w, yOff + 2)
                    });
                    foreach (var p in new[]
                    {
                        new PointF(xOff, yOff + h - 2),
                        new PointF(xOff + w * 0.33f, yOff + h * 0.5f),
                        new PointF(xOff + w * 0.66f, yOff + h * 0.7f),
                        new PointF(xOff + w, yOff + 2)
                    })
                    {
                        g.FillEllipse(brBronce, p.X - 1.8f, p.Y - 1.8f, 3.6f, 3.6f);
                    }
                    break;

                case ArquetipoGrafico.PanelIndividual:
                    // Una sola línea gruesa
                    using (var pGruesa = new Pen(LeonPalette.Bronce.Color, 2.3f) { LineJoin = LineJoin.Round })
                    {
                        g.DrawLines(pGruesa, new[]
                        {
                            new PointF(xOff, yOff + h - 3),
                            new PointF(xOff + w * 0.4f, yOff + h * 0.45f),
                            new PointF(xOff + w * 0.75f, yOff + h * 0.3f),
                            new PointF(xOff + w, yOff + 3)
                        });
                    }
                    break;

                case ArquetipoGrafico.ColumnasAgrupadas:
                    DibujarColumnas(g, xOff, yOff, w, h, new[] { brBronce, brRojo, brVioleta, brDorado },
                        new[] { 0.35f, 0.75f, 0.45f, 0.9f });
                    break;

                case ArquetipoGrafico.ColumnasApiladasMasTotal:
                    // 2 pares de columnas apiladas
                    DibujarColumnaApilada(g, xOff + 2, yOff, 8, h, new[] { brBronce, brRojo }, new[] { 0.5f, 0.3f });
                    DibujarColumnaApilada(g, xOff + 14, yOff, 8, h, new[] { brBronce, brRojo }, new[] { 0.35f, 0.4f });
                    DibujarColumnaApilada(g, xOff + 26, yOff, 8, h, new[] { brBronce, brRojo }, new[] { 0.6f, 0.2f });
                    // Marcador total
                    g.FillEllipse(brVioleta, xOff + 4, yOff + 1, 3.5f, 3.5f);
                    g.FillEllipse(brVioleta, xOff + 16, yOff + 3, 3.5f, 3.5f);
                    g.FillEllipse(brVioleta, xOff + 28, yOff - 1, 3.5f, 3.5f);
                    break;

                case ArquetipoGrafico.BarrasHorizontales:
                    g.FillRectangle(brBronce, xOff, yOff, w * 0.85f, 3);
                    g.FillRectangle(brRojo, xOff, yOff + 7, w * 0.6f, 3);
                    g.FillRectangle(brVioleta, xOff, yOff + 14, w * 0.95f, 3);
                    break;

                case ArquetipoGrafico.AreaMasLineas:
                    // Área
                    using (var pathArea = new GraphicsPath())
                    {
                        pathArea.AddPolygon(new[]
                        {
                            new PointF(xOff, yOff + h - 2),
                            new PointF(xOff + w * 0.33f, yOff + h * 0.55f),
                            new PointF(xOff + w * 0.66f, yOff + h * 0.65f),
                            new PointF(xOff + w, yOff + h * 0.4f),
                            new PointF(xOff + w, yOff + h - 2),
                        });
                        using var brAreaAlpha = new SolidBrush(Color.FromArgb(90, LeonPalette.Bronce.Color));
                        g.FillPath(brAreaAlpha, pathArea);
                    }
                    g.DrawLines(cRojo, new[]
                    {
                        new PointF(xOff, yOff + h * 0.3f),
                        new PointF(xOff + w * 0.33f, yOff + h * 0.15f),
                        new PointF(xOff + w * 0.66f, yOff + h * 0.4f),
                        new PointF(xOff + w, yOff + h * 0.2f)
                    });
                    break;
            }
        }
        finally
        {
            cBronce.Dispose();
            cRojo.Dispose();
            brBronce.Dispose();
            brRojo.Dispose();
            brVioleta.Dispose();
            brDorado.Dispose();
        }
    }

    private static void DibujarColumnas(Graphics g, int x, int y, int w, int h, Brush[] colores, float[] alturas)
    {
        float anchoCol = (w - (colores.Length + 1) * 1f) / colores.Length;
        for (int i = 0; i < colores.Length; i++)
        {
            float altura = h * alturas[i];
            float xx = x + i * (anchoCol + 1);
            float yy = y + h - altura;
            g.FillRectangle(colores[i], xx, yy, anchoCol, altura);
        }
    }

    private static void DibujarColumnaApilada(Graphics g, int x, int y, int ancho, int h, Brush[] colores, float[] fracciones)
    {
        float yy = y + h;
        for (int i = 0; i < colores.Length; i++)
        {
            float altura = h * fracciones[i];
            yy -= altura;
            g.FillRectangle(colores[i], x, yy, ancho, altura);
        }
    }

    protected override void OnMouseEnter(EventArgs e)
    {
        _hover = true;
        Invalidate();
        base.OnMouseEnter(e);
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        _hover = false;
        Invalidate();
        base.OnMouseLeave(e);
    }

    protected override void OnClick(EventArgs e)
    {
        Seleccionado_Click?.Invoke(this, e);
        base.OnClick(e);
    }
}
