using System;
using System.Collections.Generic;
using System.IO;

namespace Aerolineas
{
    /// <summary>
    /// Datos compartidos entre las ventanas de la aplicación.
    /// </summary>
    public static class VariablesGlobales
    {
        private const string NombreArchivoBaseDeDatos = "basededatos.xlsx";

        /// <summary>
        /// Ruta completa del Excel que hace de base de datos.
        /// Se busca subiendo carpetas desde donde está el ejecutable,
        /// así funciona en cualquier PC sin tocar el código.
        /// </summary>
        public static readonly string RutaArchivo = BuscarBaseDeDatos();

        /// <summary>Copia de seguridad que se hace antes de cada cambio, en la misma carpeta.</summary>
        public static readonly string RutaCopia = Path.ChangeExtension(RutaArchivo, ".copia.xlsx");

        /// <summary>Compañías aéreas (Id, Nombre).</summary>
        public static List<KeyValuePair<int, string>> DatosCompanias;

        /// <summary>Países (Id, Nombre).</summary>
        public static List<KeyValuePair<int, string>> DatosPaises;

        private static string BuscarBaseDeDatos()
        {
            DirectoryInfo carpeta = new DirectoryInfo(AppContext.BaseDirectory);

            while (carpeta != null)
            {
                string candidato = Path.Combine(carpeta.FullName, NombreArchivoBaseDeDatos);
                if (File.Exists(candidato))
                {
                    return candidato;
                }
                carpeta = carpeta.Parent;
            }

            // Si no se encuentra, se usa junto al ejecutable (dará error claro al abrirlo).
            return Path.Combine(AppContext.BaseDirectory, NombreArchivoBaseDeDatos);
        }
    }
}
