using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Swatch circular clickeable que muestra un color institucional.
/// Al hacer click emite el evento para abrir un selector de paleta.
/// </summary>
public class SwatchCircleControl : Control
{
    private Color _color = LeonPalette.Bronce.Color;
    private bool _hover;

    public ColorInstitucional? ColorObj { get; private set; }

    public event EventHandler? ClickSwatch;

    public SwatchCircleControl()
    {
        Size = new Size(20, 20);
        Cursor = Cursors.Hand;
        SetStyle(ControlStyles.AllPaintingInWmPaint
               | ControlStyles.UserPaint
               | ControlStyles.OptimizedDoubleBuffer
               | ControlStyles.ResizeRedraw
               | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent;
    }

    public void SetColor(ColorInstitucional color)
    {
        ColorObj = color;
        _color = color.Color;
        Invalidate();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        var rect = new Rectangle(1, 1, Width - 3, Height - 3);
        using (var brush = new SolidBrush(_color))
            g.FillEllipse(brush, rect);

        var bordeColor = _hover
            ? LeonPalette.MarronOscuro.Color
            : Color.FromArgb(150, 120, 120, 120);
        using (var pen = new Pen(bordeColor, _hover ? 1.5f : 1f))
            g.DrawEllipse(pen, rect);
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
        ClickSwatch?.Invoke(this, e);
        base.OnClick(e);
    }
}
