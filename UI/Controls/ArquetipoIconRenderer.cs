using System.Drawing;
using System.Drawing.Drawing2D;

namespace GraficosProAddIn;

/// <summary>
/// Renderiza iconos de arquetipos como Bitmap. Usado por el Ribbon (getImage
/// callback) y por los controles del panel. Garantiza que los iconos se vean
/// correctamente en cualquier versión de Excel, sin depender de imageMso.
/// </summary>
public static class ArquetipoIconRenderer
{
    public static Bitmap Generar(ArquetipoGrafico tipo, int tamanoPx = 32)
    {
        var bmp = new Bitmap(tamanoPx, tamanoPx);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Color.Transparent);

        // Margen interno (dejar borde libre)
        int margen = tamanoPx / 8;
        int w = tamanoPx - 2 * margen;
        int h = tamanoPx - 2 * margen;
        int x = margen;
        int y = margen;

        DibujarArquetipo(g, tipo, x, y, w, h);
        return bmp;
    }

    /// <summary>
    /// Icono del botón "Crear gráfico": mini columnas de fondo y un signo + en
    /// un círculo bronce institucional.
    /// </summary>
    public static Bitmap GenerarCrear(int tamanoPx = 32)
    {
        var bmp = new Bitmap(tamanoPx, tamanoPx);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Color.Transparent);

        float u = tamanoPx / 32f;

        // Mini columnas (fondo)
        using (var brPlata = new SolidBrush(LeonPalette.PlataPiedra.Color))
        using (var brVerde = new SolidBrush(LeonPalette.VerdeTierras.Color))
        using (var brRojo = new SolidBrush(LeonPalette.RojoAtardecer.Color))
        {
            g.FillRectangle(brPlata, 3 * u, 16 * u, 6 * u, 13 * u);
            g.FillRectangle(brVerde, 11 * u, 10 * u, 6 * u, 19 * u);
            g.FillRectangle(brRojo, 19 * u, 20 * u, 6 * u, 9 * u);
        }

        // Círculo bronce con signo +
        float d = 15 * u;
        float cx = tamanoPx - d - 1 * u;
        float cy = 1 * u;
        using (var brBronce = new SolidBrush(LeonPalette.Bronce.Color))
            g.FillEllipse(brBronce, cx, cy, d, d);
        using (var pen = new Pen(Color.White, 2f * u) { StartCap = LineCap.Round, EndCap = LineCap.Round })
        {
            float mx = cx + d / 2f;
            float my = cy + d / 2f;
            float r = d * 0.26f;
            g.DrawLine(pen, mx - r, my, mx + r, my);
            g.DrawLine(pen, mx, my - r, mx, my + r);
        }
        return bmp;
    }

    public static void DibujarArquetipo(Graphics g, ArquetipoGrafico tipo,
        int x, int y, int w, int h)
    {
        var cBronce = new Pen(LeonPalette.Bronce.Color, 1.8f) { LineJoin = LineJoin.Round };
        var cRojo = new Pen(LeonPalette.RojoAtardecer.Color, 1.8f) { LineJoin = LineJoin.Round };
        var brBronce = new SolidBrush(LeonPalette.Bronce.Color);
        var brRojo = new SolidBrush(LeonPalette.RojoAtardecer.Color);
        var brVioleta = new SolidBrush(LeonPalette.AnilVioleta.Color);
        var brDorado = new SolidBrush(LeonPalette.DoradoVivo.Color);

        try
        {
            switch (tipo)
            {
                case ArquetipoGrafico.LineasTendencia:
                    g.DrawLines(cBronce, new[]
                    {
                        new PointF(x, y + h - 2),
                        new PointF(x + w * 0.33f, y + h * 0.55f),
                        new PointF(x + w * 0.66f, y + h * 0.65f),
                        new PointF(x + w, y + 2)
                    });
                    break;

                case ArquetipoGrafico.LineasConMarcadores:
                    var puntos = new[]
                    {
                        new PointF(x, y + h - 2),
                        new PointF(x + w * 0.33f, y + h * 0.5f),
                        new PointF(x + w * 0.66f, y + h * 0.7f),
                        new PointF(x + w, y + 2)
                    };
                    g.DrawLines(cBronce, puntos);
                    foreach (var p in puntos)
                        g.FillEllipse(brBronce, p.X - 2.2f, p.Y - 2.2f, 4.4f, 4.4f);
                    break;

                case ArquetipoGrafico.PanelIndividual:
                    using (var pGruesa = new Pen(LeonPalette.Bronce.Color, 2.8f) { LineJoin = LineJoin.Round })
                    {
                        g.DrawLines(pGruesa, new[]
                        {
                            new PointF(x, y + h - 3),
                            new PointF(x + w * 0.4f, y + h * 0.45f),
                            new PointF(x + w * 0.75f, y + h * 0.3f),
                            new PointF(x + w, y + 3)
                        });
                    }
                    break;

                case ArquetipoGrafico.ColumnasAgrupadas:
                    DibujarColumnas(g, x, y, w, h,
                        new[] { brBronce, brRojo, brVioleta, brDorado },
                        new[] { 0.35f, 0.75f, 0.45f, 0.9f });
                    break;

                case ArquetipoGrafico.ColumnasApiladasMasTotal:
                    int anchoCol = w / 4;
                    DibujarColumnaApilada(g, x + 1, y, anchoCol, h,
                        new[] { brBronce, brRojo }, new[] { 0.5f, 0.3f });
                    DibujarColumnaApilada(g, x + anchoCol + 3, y, anchoCol, h,
                        new[] { brBronce, brRojo }, new[] { 0.35f, 0.4f });
                    DibujarColumnaApilada(g, x + 2 * anchoCol + 5, y, anchoCol, h,
                        new[] { brBronce, brRojo }, new[] { 0.6f, 0.2f });
                    g.FillEllipse(brVioleta, x + anchoCol / 2, y + 1, 4.5f, 4.5f);
                    g.FillEllipse(brVioleta, x + anchoCol + 3 + anchoCol / 2, y + 4, 4.5f, 4.5f);
                    g.FillEllipse(brVioleta, x + 2 * anchoCol + 5 + anchoCol / 2, y - 1, 4.5f, 4.5f);
                    break;

                case ArquetipoGrafico.BarrasHorizontales:
                    int altoBarra = h / 4;
                    g.FillRectangle(brBronce, x, y + altoBarra * 0, (int)(w * 0.85f), altoBarra - 1);
                    g.FillRectangle(brRojo, x, y + altoBarra * 1, (int)(w * 0.60f), altoBarra - 1);
                    g.FillRectangle(brVioleta, x, y + altoBarra * 2, (int)(w * 0.95f), altoBarra - 1);
                    g.FillRectangle(brDorado, x, y + altoBarra * 3, (int)(w * 0.70f), altoBarra - 1);
                    break;

                case ArquetipoGrafico.AreaMasLineas:
                    using (var pathArea = new GraphicsPath())
                    {
                        pathArea.AddPolygon(new[]
                        {
                            new PointF(x, y + h - 2),
                            new PointF(x + w * 0.33f, y + h * 0.55f),
                            new PointF(x + w * 0.66f, y + h * 0.65f),
                            new PointF(x + w, y + h * 0.4f),
                            new PointF(x + w, y + h - 2),
                        });
                        using var brArea = new SolidBrush(Color.FromArgb(100, LeonPalette.Bronce.Color));
                        g.FillPath(brArea, pathArea);
                    }
                    g.DrawLines(cRojo, new[]
                    {
                        new PointF(x, y + h * 0.3f),
                        new PointF(x + w * 0.33f, y + h * 0.15f),
                        new PointF(x + w * 0.66f, y + h * 0.4f),
                        new PointF(x + w, y + h * 0.2f)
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

    private static void DibujarColumnas(Graphics g, int x, int y, int w, int h,
        Brush[] colores, float[] alturas)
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

    private static void DibujarColumnaApilada(Graphics g, int x, int y, int ancho, int h,
        Brush[] colores, float[] fracciones)
    {
        float yy = y + h;
        for (int i = 0; i < colores.Length; i++)
        {
            float altura = h * fracciones[i];
            yy -= altura;
            g.FillRectangle(colores[i], x, yy, ancho, altura);
        }
    }
}
