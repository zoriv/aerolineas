using System;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows.Input;
using AplicacionExcel = Microsoft.Office.Interop.Excel.Application;
using LibroExcel = Microsoft.Office.Interop.Excel.Workbook;
using Range = Microsoft.Office.Interop.Excel.Range;

namespace Aerolineas
{
    /// <summary>
    /// Abre el Excel de la base de datos, ejecuta una operación y lo cierra del todo,
    /// sin dejar procesos de Excel ocultos en segundo plano.
    /// </summary>
    public static class BaseDeDatosExcel
    {
        /// <summary>Formato de las fechas cuando van como texto.</summary>
        private const string FormatoFechaHora = "dd/MM/yyyy HH:mm";

        public static string FechaATexto(DateTime? fecha)
        {
            return fecha?.ToString(FormatoFechaHora, CultureInfo.InvariantCulture) ?? "";
        }

        public static bool TextoAFecha(string texto, out DateTime fecha)
        {
            return DateTime.TryParseExact(texto, FormatoFechaHora, CultureInfo.InvariantCulture, DateTimeStyles.None, out fecha);
        }

        /// <summary>
        /// Guarda la fecha como fecha de verdad y no como texto. Si se le pasa texto, Excel lo lee
        /// en formato americano y 05/01 (5 de enero) acaba siendo el 1 de mayo.
        /// </summary>
        public static void EscribirFecha(Range celda, DateTime fecha)
        {
            celda.NumberFormat = "dd/mm/yyyy hh:mm";
            celda.Value2 = fecha.ToOADate();
        }

        /// <summary>
        /// Guarda el valor como texto. Sirve para los teléfonos: si Excel los trata como números,
        /// se come los ceros del principio.
        /// </summary>
        public static void EscribirTexto(Range celda, string texto)
        {
            celda.NumberFormat = "@";
            celda.Value2 = texto;
        }

        public static T Usar<T>(Func<LibroExcel, T> operacion, bool guardar)
        {
            // Excel tarda un poco: con el cursor de espera se ve que la app está trabajando.
            Mouse.OverrideCursor = Cursors.Wait;

            try
            {
                return UsarInterno(operacion, guardar);
            }
            finally
            {
                // Libera todas las referencias COM (celdas, rangos, hojas...) para que Excel se cierre,
                // también cuando ha habido un error.
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

                Mouse.OverrideCursor = null;
            }
        }

        public static void Usar(Action<LibroExcel> operacion, bool guardar)
        {
            Usar<object>(libro => { operacion(libro); return null; }, guardar);
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static T UsarInterno<T>(Func<LibroExcel, T> operacion, bool guardar)
        {
            if (guardar)
            {
                // Copia de cómo estaba todo justo antes de este cambio, por si hay que volver atrás.
                File.Copy(VariablesGlobales.RutaArchivo, VariablesGlobales.RutaCopia, overwrite: true);
            }

            AplicacionExcel excel = new AplicacionExcel { DisplayAlerts = false };
            LibroExcel libro = null;

            try
            {
                libro = excel.Workbooks.Open(VariablesGlobales.RutaArchivo);

                // Si el Excel ya está abierto en otro sitio, solo deja leerlo y no se podría guardar.
                if (guardar && libro.ReadOnly)
                {
                    throw new InvalidOperationException("El Excel está abierto en otro programa o es de solo lectura. Ciérralo y vuelve a intentarlo.");
                }

                T resultado = operacion(libro);

                if (guardar)
                {
                    libro.Save();
                }

                return resultado;
            }
            finally
            {
                libro?.Close(false);
                excel.Quit();
            }
        }
    }
}
