using System.Text.RegularExpressions;

namespace Aerolineas
{
    /// <summary>
    /// Comprobaciones de los datos de un pasajero.
    /// </summary>
    public static class Validaciones
    {
        /// <summary>
        /// Comprueba que tenga la forma algo@dominio.com, sin espacios, comas ni arrobas de más.
        /// </summary>
        public static bool EsEmailValido(string email)
        {
            return Regex.IsMatch((email ?? "").Trim(), @"^[^@\s,;]+@[^@\s,;.]+(\.[^@\s,;.]+)+\z");
        }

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
