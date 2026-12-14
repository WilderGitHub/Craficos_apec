using System.Drawing;

namespace GraficosProAddIn;

/// <summary>
/// Colores del panel derecho (Gráficos APEC). Para cambiar la apariencia del panel basta
/// editar este archivo: ningún otro lugar define colores del panel.
///
/// Idea: gama "piedra y marrón institucional", la misma familia del Formato León.
///   · Marco (detrás de los acordeones y barras): piedra media, más oscura que el cuerpo.
///   · Cuerpo de los acordeones: Piedra clara (#F3F1EA), igual que el fondo del gráfico.
///   · Título de cada acordeón: Marrón oscuro institucional con texto claro (alto contraste).
///   · Cuadros de entrada (combos, números, listas): blancos, para que destaquen sobre el cuerpo.
/// </summary>
public static class PanelTheme
{
    // ----- Estructura -----
    public static readonly Color FondoPanel = Color.FromArgb(222, 216, 204);        // marco general   #DED8CC
    public static readonly Color BarraHerramientas = Color.FromArgb(222, 216, 204); // barras superior/inferior
    public static readonly Color CuerpoSeccion = Color.FromArgb(243, 241, 234);     // Piedra clara    #F3F1EA

    // ----- Título de acordeón -----
    public static readonly Color EncabezadoSeccion = Color.FromArgb(62, 44, 30);    // Marrón oscuro   #3E2C1E
    public static readonly Color TextoEncabezado = Color.FromArgb(247, 243, 234);   // crema           #F7F3EA
    public static readonly Color FlechaEncabezado = Color.FromArgb(214, 184, 130);  // bronce claro    #D6B882

    // ----- Texto -----
    public static readonly Color TextoSecundario = Color.FromArgb(115, 103, 89);    // notas, ayudas   #736759

    // ----- Tabla de series -----
    public static readonly Color CabeceraTabla = Color.FromArgb(226, 220, 207);     // fila de títulos
    public static readonly Color FilaSerieA = Color.FromArgb(250, 248, 243);
    public static readonly Color FilaSerieB = Color.FromArgb(238, 234, 224);

    // ----- Botones de estado (T / 2°) en reposo -----
    public static readonly Color BotonInactivo = Color.FromArgb(230, 225, 214);
    public static readonly Color BordeBoton = Color.FromArgb(186, 177, 160);
}
