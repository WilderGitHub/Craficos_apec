using System;
using System.Drawing;
using System.Windows.Forms;

namespace GraficosProAddIn;

/// <summary>
/// Intercepta mensajes WM_MOUSEWHEEL antes de que lleguen al control con foco.
/// Si el cursor está sobre el panel objetivo, hace scroll en ese panel aunque
/// el foco esté en otro control (ComboBox, TextBox, etc.).
///
/// En WinForms la rueda del mouse va al control CON FOCO, no al que está BAJO
/// EL CURSOR (al revés que en web). Esta clase reproduce el comportamiento web.
/// </summary>
public sealed class WheelScrollForwarder : IMessageFilter
{
    private const int WM_MOUSEWHEEL = 0x020A;
    private readonly Panel _target;

    public WheelScrollForwarder(Panel target)
    {
        _target = target ?? throw new ArgumentNullException(nameof(target));
    }

    public bool PreFilterMessage(ref Message m)
    {
        if (m.Msg != WM_MOUSEWHEEL) return false;
        if (_target.IsDisposed || !_target.IsHandleCreated) return false;

        Point ptPantalla = Cursor.Position;
        Point ptLocal;
        try { ptLocal = _target.PointToClient(ptPantalla); }
        catch { return false; }

        if (!_target.ClientRectangle.Contains(ptLocal)) return false;

        int delta = (short)((m.WParam.ToInt64() >> 16) & 0xFFFF);
        int scrollLines = SystemInformation.MouseWheelScrollLines;
        if (scrollLines <= 0) scrollLines = 3;
        int scrollAmount = -(delta / 120) * scrollLines * 20;

        var pos = _target.AutoScrollPosition;
        _target.AutoScrollPosition = new Point(-pos.X, -pos.Y + scrollAmount);
        return true;  // consume: el control con foco no recibe el wheel
    }
}
