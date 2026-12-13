using System;
using System.Runtime.CompilerServices;
using AplicacionExcel = Microsoft.Office.Interop.Excel.Application;
using LibroExcel = Microsoft.Office.Interop.Excel.Workbook;

namespace Aerolineas
{
    /// <summary>
    /// Abre el Excel de la base de datos, ejecuta una operación y lo cierra del todo,
    /// sin dejar procesos de Excel ocultos en segundo plano.
    /// </summary>
    public static class BaseDeDatosExcel
    {
        public static T Usar<T>(Func<LibroExcel, T> operacion, bool guardar)
        {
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
            }
        }

        public static void Usar(Action<LibroExcel> operacion, bool guardar)
        {
            Usar<object>(libro => { operacion(libro); return null; }, guardar);
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static T UsarInterno<T>(Func<LibroExcel, T> operacion, bool guardar)
        {
            AplicacionExcel excel = new AplicacionExcel { DisplayAlerts = false };
            LibroExcel libro = null;

            try
            {
                libro = excel.Workbooks.Open(VariablesGlobales.RutaArchivo);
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
