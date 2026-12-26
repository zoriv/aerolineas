using System.Text.RegularExpressions;

namespace Aerolineas
{
    /// <summary>
    /// Comprobaciones de los datos de un pasajero.
    /// </summary>
    public static class Validaciones
    {
        /// <summary>
        /// Acepta teléfonos con prefijo (+34) y con espacios o guiones, de 7 a 15 cifras.
        /// </summary>
        public static bool EsTelefonoValido(string telefono)
        {
            string sinSeparadores = (telefono ?? "").Replace(" ", "").Replace("-", "");
            return Regex.IsMatch(sinSeparadores, @"^\+?[0-9]{7,15}\z");
        }
    }
}
