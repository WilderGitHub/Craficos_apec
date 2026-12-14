using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace GraficosProAddIn;

/// <summary>
/// Indica si la ventana en primer plano de Windows pertenece a Excel (este mismo proceso).
/// No usa COM, así que es barato: el panel lo consulta antes de preguntarle nada a Excel.
/// </summary>
internal static class VentanaPrimerPlano
{
    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    private static readonly uint _pidExcel = (uint)Process.GetCurrentProcess().Id;

    public static bool ExcelEnPrimerPlano()
    {
        try
        {
            IntPtr hwnd = GetForegroundWindow();
            if (hwnd == IntPtr.Zero) return false;     // sin ventana al frente (p. ej. pantalla bloqueada)
            GetWindowThreadProcessId(hwnd, out uint pid);
            return pid == _pidExcel;
        }
        catch
        {
            return true;    // ante la duda no se bloquea la sincronización
        }
    }
}
