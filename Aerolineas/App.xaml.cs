using System.Windows;
using System.Windows.Threading;

namespace Aerolineas
{
    /// <summary>
    /// Punto de entrada de la aplicación.
    /// </summary>
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            DispatcherUnhandledException += ErrorInesperado;
            base.OnStartup(e);
        }

        /// <summary>
        /// Último recurso: si se escapa un error que nadie ha controlado, se enseña en vez de cerrar la aplicación.
        /// </summary>
        private void ErrorInesperado(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            MessageBox.Show(
                $"Ha ocurrido un error inesperado:\n\n{e.Exception.Message}",
                "Error", MessageBoxButton.OK, MessageBoxImage.Error);

            // Si ha fallado al arrancar no hay ninguna ventana, así que se deja que se cierre.
            e.Handled = MainWindow != null && MainWindow.IsLoaded;
        }
    }
}
