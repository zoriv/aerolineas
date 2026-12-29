using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

namespace Aerolineas
{
    /// <summary>
    /// Convierte la tabla de pasajeros en texto CSV, separado por punto y coma
    /// (que es como lo espera el Excel en español).
    /// </summary>
    public static class ExportadorCsv
    {
        private static readonly string[] Cabeceras =
        {
            "Id", "Compañía aérea", "País de origen", "País de destino", "Llegada", "Salida",
            "Nombre", "Email", "Teléfono", "Clase business"
        };

        /// <summary>
        /// Usa las filas de la vista, o sea, las que se ven con los filtros y en el mismo orden.
        /// </summary>
        public static string Crear(DataView vista)
        {
            List<string> lineas = new List<string> { string.Join(";", Cabeceras) };

            foreach (DataRowView fila in vista)
            {
                string[] valores =
                {
                    fila["id"].ToString(),
                    BuscarNombre(VariablesGlobales.DatosCompanias, fila["compania"]),
                    BuscarNombre(VariablesGlobales.DatosPaises, fila["paisOrigen"]),
                    BuscarNombre(VariablesGlobales.DatosPaises, fila["paisDestino"]),
                    BaseDeDatosExcel.FechaATexto(fila["fechaHoraLlegada"] as DateTime?),
                    BaseDeDatosExcel.FechaATexto(fila["fechaHoraSalida"] as DateTime?),
                    fila["nombre"].ToString(),
                    fila["emailContacto"].ToString(),
                    fila["telefonoContacto"].ToString(),
                    fila["claseBusiness"] is true ? "Sí" : "No"
                };

                lineas.Add(string.Join(";", valores.Select(Escapar)));
            }

            return string.Join("\r\n", lineas) + "\r\n";
        }

        private static string BuscarNombre(List<KeyValuePair<int, string>> lista, object id)
        {
            return lista?.FirstOrDefault(elemento => id.Equals(elemento.Key)).Value ?? id.ToString();
        }

        /// <summary>
        /// Si el texto lleva punto y coma, comillas o saltos de línea, va entre comillas para no romper las columnas.
        /// </summary>
        private static string Escapar(string texto)
        {
            return texto.IndexOfAny(new[] { ';', '"', '\r', '\n' }) >= 0
                ? "\"" + texto.Replace("\"", "\"\"") + "\""
                : texto;
        }
    }
}
