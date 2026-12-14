using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;

namespace GraficosProAddIn;

[ComVisible(true)]
public class RibbonController : ExcelRibbon
{
    public override string GetCustomUI(string RibbonID)
    {
        return @"
        <customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>
          <ribbon>
            <tabs>
              <tab id='tabGraficosPro' label='Gráficos APEC'>
                <group id='grpPanel' label='Panel'>
                  <button id='btnPanel'
                          label='Panel Gráficos'
                          size='large'
                          imageMso='PropertySheet'
                          onAction='OnAlternarPanel' />
                  <button id='btnFormatear'
                          label='Formato Rápido'
                          size='large'
                          imageMso='ChartStylesGallery'
                          onAction='OnFormatoRapido' />
                </group>
                <group id='grpArquetipo' label='Arquetipo del gráfico'>
                  <toggleButton id='btnArq0' label='Líneas' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='0'
                          screentip='Líneas de tendencia'
                          supertip='Convierte las series del gráfico activo en líneas de tendencia.' />
                  <toggleButton id='btnArq1' label='Líneas+Marc' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='1'
                          screentip='Líneas con marcadores'
                          supertip='Líneas con marcadores circulares. Para comparativos de pocas series.' />
                  <toggleButton id='btnArq2' label='Panel' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='2'
                          screentip='Panel individual'
                          supertip='Una sola serie con marcadores, para series destacadas.' />
                  <toggleButton id='btnArq3' label='Columnas' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='3'
                          screentip='Columnas agrupadas'
                          supertip='Columnas verticales lado a lado por categoría.' />
                  <toggleButton id='btnArq4' label='Apiladas+Total' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='4'
                          screentip='Columnas apiladas + Total'
                          supertip='Columnas apiladas con línea de total superpuesta.' />
                  <toggleButton id='btnArq5' label='Barras' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='5'
                          screentip='Barras horizontales'
                          supertip='Barras horizontales (para ranking de categorías).' />
                  <toggleButton id='btnArq6' label='Área+Líneas' size='large'
                          getImage='OnGetArquetipoImage' getPressed='OnGetArquetipoPressed' onAction='OnArquetipoClick' tag='6'
                          screentip='Área + Líneas'
                          supertip='Un área base con líneas superpuestas.' />
                </group>
                <group id='grpCrear' label='Crear'>
                  <button id='btnCrearGrafico' label='Crear gráfico' size='large'
                          getImage='OnGetCrearImage' onAction='OnCrearGrafico'
                          screentip='Crear gráfico desde la selección'
                          getSupertip='OnGetCrearSupertip' />
                </group>
              </tab>
            </tabs>
          </ribbon>
        </customUI>";
    }

    public void OnAlternarPanel(IRibbonControl control)
    {
        try { TaskPaneManager.AlternarPanel(); }
        catch (Exception ex)
        {
            MessageBox.Show($"Error al abrir el panel:\n{ex.Message}",
                "Gráficos APEC", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnFormatoRapido(IRibbonControl control)
    {
        try
        {
            var (ok, msg) = ChartEngine.FormatoRapidoConDefaults();
            if (!ok)
                MessageBox.Show(msg, "Gráficos APEC",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error al formatear el gráfico:\n{ex.Message}",
                "Gráficos APEC", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>
    /// Callback getImage: renderiza en runtime el icono del arquetipo.
    /// Se ejecuta UNA VEZ por botón al cargar el ribbon y cada vez que
    /// se invalide la caché. Garantiza que el icono aparezca en cualquier Excel.
    /// </summary>
    public Bitmap OnGetArquetipoImage(IRibbonControl control)
    {
        int indice = int.Parse(control.Tag);
        var tipo = (ArquetipoGrafico)indice;
        // 32 px es el tamaño estándar que Excel pide para un botón size="large"
        return ArquetipoIconRenderer.Generar(tipo, 32);
    }

    /// <summary>Icono del botón "Crear gráfico".</summary>
    public Bitmap OnGetCrearImage(IRibbonControl control)
        => ArquetipoIconRenderer.GenerarCrear(32);

    /// <summary>Estado "resaltado" de cada botón de arquetipo.</summary>
    public bool OnGetArquetipoPressed(IRibbonControl control)
    {
        if (!int.TryParse(control.Tag, out int indice)) return false;
        return (int)ChartPanelHub.ArquetipoActual == indice;
    }

    /// <summary>Supertip dinámico: indica con qué arquetipo se creará el gráfico.</summary>
    public string OnGetCrearSupertip(IRibbonControl control)
    {
        int i = (int)ChartPanelHub.ArquetipoActual;
        var nombres = ChartEngine.NombresArquetipos;
        string nombre = (i >= 0 && i < nombres.Length) ? nombres[i] : ChartPanelHub.ArquetipoActual.ToString();
        return "Selecciona el rango de datos en la hoja y pulsa aquí. " +
               "Se crea con el arquetipo resaltado: " + nombre + ".";
    }

    public void OnArquetipoClick(IRibbonControl control, bool pressed)
    {
        try
        {
            int indice = int.Parse(control.Tag);
            var tipo = (ArquetipoGrafico)indice;
            // Siempre deja el arquetipo resaltado (aunque se haga clic en el ya activo).
            ChartPanelHub.SeleccionarArquetipo(tipo);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error: {ex.Message}", "Gráficos APEC",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnCrearGrafico(IRibbonControl control)
    {
        try
        {
            ChartPanelHub.CrearGraficoDesdeSeleccion();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Error al crear el gráfico:\n{ex.Message}",
                "Gráficos APEC", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // =====================================================================
    // Invalidación del ribbon (para refrescar el arquetipo resaltado)
    // =====================================================================
    private static IRibbonUI? _ribbon;

    public void OnRibbonLoad(IRibbonUI ribbon)
    {
        _ribbon = ribbon;
    }

    /// <summary>
    /// Pide a Excel que vuelva a consultar el estado "resaltado" de los
    /// arquetipos y el supertip de "Crear gráfico".
    /// </summary>
    public static void InvalidarEstadoArquetipos()
    {
        var r = _ribbon;
        if (r == null) return;
        try
        {
            for (int i = 0; i < 7; i++)
                r.InvalidateControl($"btnArq{i}");
            r.InvalidateControl("btnCrearGrafico");
        }
        catch { /* ribbon no disponible (Excel cerrándose) */ }
    }
}
