using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace Aerolineas
{
    /// <summary>
    /// Pinta la barra de título de Windows 11 con los colores corporativos
    /// (azul marino con texto blanco y borde dorado). En Windows 10 no hace nada.
    /// </summary>
    public static class EstiloVentana
    {
        private const int DWMWA_BORDER_COLOR = 34;
        private const int DWMWA_CAPTION_COLOR = 35;
        private const int DWMWA_TEXT_COLOR = 36;

        // Colores en formato COLORREF (0x00BBGGRR)
        private const int AzulMarino = 0x0045250B;
        private const int Blanco = 0x00FFFFFF;
        private const int Dorado = 0x0000A9F2;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int atributo, ref int valor, int tamano);

        public static void AplicarBarraDeTitulo(Window ventana)
        {
            ventana.SourceInitialized += (sender, e) =>
            {
                IntPtr hwnd = new WindowInteropHelper(ventana).Handle;
                int fondo = AzulMarino;
                int texto = Blanco;
                int borde = Dorado;

                DwmSetWindowAttribute(hwnd, DWMWA_CAPTION_COLOR, ref fondo, sizeof(int));
                DwmSetWindowAttribute(hwnd, DWMWA_TEXT_COLOR, ref texto, sizeof(int));
                DwmSetWindowAttribute(hwnd, DWMWA_BORDER_COLOR, ref borde, sizeof(int));
            };
        }
    }
}
