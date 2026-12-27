using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using HojaExcel = Microsoft.Office.Interop.Excel.Worksheet;
using LibroExcel = Microsoft.Office.Interop.Excel.Workbook;
using Range = Microsoft.Office.Interop.Excel.Range;

namespace Aerolineas
{
    /// <summary>
    /// Ventana principal: formulario para dar de alta un pasajero.
    /// </summary>
    public partial class VentanaPrincipal : System.Windows.Window
    {
        // Hojas del Excel (índices empiezan en 1)
        private const int HojaClientes = 1;
        private const int HojaCompanias = 2;
        private const int HojaPaises = 3;

        private const string FormatoHora = "HH:mm";

        private VentanaPasajeros ventanaPasajeros;

        public VentanaPrincipal()
        {
            InitializeComponent();
            EstiloVentana.AplicarBarraDeTitulo(this);

            // Los días que ya han pasado no salen en los calendarios.
            FechaLlegadaDatePicker.DisplayDateStart = DateTime.Today;
            FechaSalidaDatePicker.DisplayDateStart = DateTime.Today;
        }

        private void Ventana_Cargada(object sender, RoutedEventArgs e)
        {
            try
            {
                // Las dos listas se leen de una vez, para no abrir y cerrar Excel dos veces.
                BaseDeDatosExcel.Usar(libro =>
                {
                    VariablesGlobales.DatosCompanias = LeerLista(libro, HojaCompanias);
                    VariablesGlobales.DatosPaises = LeerLista(libro, HojaPaises);
                }, guardar: false);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"No se pudo abrir la base de datos:\n{VariablesGlobales.RutaArchivo}\n\n{ex.Message}",
                    "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            ConfigurarComboBox(CompaniaComboBox, VariablesGlobales.DatosCompanias);
            ConfigurarComboBox(PaisOrigenComboBox, VariablesGlobales.DatosPaises);
            ConfigurarComboBox(PaisDestinoComboBox, VariablesGlobales.DatosPaises);
        }

        private static void ConfigurarComboBox(ComboBox comboBox, List<KeyValuePair<int, string>> datos)
        {
            comboBox.ItemsSource = datos;
            comboBox.DisplayMemberPath = "Value";
            comboBox.SelectedValuePath = "Key";
        }

        /// <summary>
        /// Lee una hoja con dos columnas (Id, Descripción) y la devuelve como lista.
        /// </summary>
        private static List<KeyValuePair<int, string>> LeerLista(LibroExcel libro, int numeroHoja)
        {
            HojaExcel hoja = libro.Sheets[numeroHoja];
            Range rango = hoja.UsedRange;

            List<KeyValuePair<int, string>> lista = new List<KeyValuePair<int, string>>();

            for (int fila = 2; fila <= rango.Rows.Count; fila++)
            {
                Range celdaId = rango.Cells[fila, 1] as Range;
                Range celdaNombre = rango.Cells[fila, 2] as Range;

                if (celdaId != null && celdaNombre != null)
                {
                    int id = Convert.ToInt32(celdaId.Value2);
                    string nombre = celdaNombre.Value2?.ToString();
                    if (!string.IsNullOrEmpty(nombre))
                    {
                        lista.Add(new KeyValuePair<int, string>(id, nombre));
                    }
                }
            }

            return lista;
        }

        private void Guardar_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidarCampos())
            {
                return;
            }

            try
            {
                BaseDeDatosExcel.Usar(libro =>
                {
                    HojaExcel hoja = libro.Sheets[HojaClientes];
                    InsertarNuevaFila(hoja, BuscarSiguienteFilaVacia(hoja));
                }, guardar: true);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"No se pudo guardar el pasajero:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            LimpiarFormulario();
            ventanaPasajeros?.RecargarSiNoHayCambios();
            MessageBox.Show("Datos guardados correctamente.", "Guardar", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        /// <summary>
        /// Deja el formulario vacío para el siguiente pasajero. El Id no se borra, para ver cuál se ha asignado.
        /// </summary>
        private void LimpiarFormulario()
        {
            CompaniaComboBox.SelectedIndex = -1;
            PaisOrigenComboBox.SelectedIndex = -1;
            PaisDestinoComboBox.SelectedIndex = -1;
            FechaLlegadaDatePicker.SelectedDate = null;
            FechaSalidaDatePicker.SelectedDate = null;
            HoraLlegadaTextBox.Text = "00:00";
            HoraSalidaTextBox.Text = "00:00";
            NombreTextBox.Clear();
            EmailContactoTextBox.Clear();
            TelefonoContactoTextBox.Clear();
            ClaseBusinessCheckBox.IsChecked = false;
        }

        private bool ValidarCampos()
        {
            if (CompaniaComboBox.SelectedItem == null)
            {
                MostrarErrorValidacion("Selecciona una compañía aérea.", CompaniaComboBox);
                return false;
            }

            if (PaisOrigenComboBox.SelectedItem == null)
            {
                MostrarErrorValidacion("Selecciona un país de origen.", PaisOrigenComboBox);
                return false;
            }

            if (PaisDestinoComboBox.SelectedItem == null)
            {
                MostrarErrorValidacion("Selecciona un país de destino.", PaisDestinoComboBox);
                return false;
            }

            if (string.IsNullOrWhiteSpace(NombreTextBox.Text))
            {
                MostrarErrorValidacion("El nombre no puede estar vacío.", NombreTextBox);
                return false;
            }

            if ((int)PaisOrigenComboBox.SelectedValue == (int)PaisDestinoComboBox.SelectedValue)
            {
                MostrarErrorValidacion("El país de origen y el de destino no pueden ser el mismo.", PaisDestinoComboBox);
                return false;
            }

            if (!Validaciones.EsEmailValido(EmailContactoTextBox.Text))
            {
                MostrarErrorValidacion("Introduce un email válido.", EmailContactoTextBox);
                return false;
            }

            if (!Validaciones.EsTelefonoValido(TelefonoContactoTextBox.Text))
            {
                MostrarErrorValidacion("Introduce un teléfono válido, por ejemplo 612 345 678 o +34 612 345 678.", TelefonoContactoTextBox);
                return false;
            }

            DateTime? llegada = LeerFechaHora(FechaLlegadaDatePicker, HoraLlegadaTextBox);
            if (llegada == null)
            {
                MostrarErrorValidacion("Introduce una fecha y hora de llegada válidas (hora como 18:30).", FechaLlegadaDatePicker);
                return false;
            }

            DateTime? salida = LeerFechaHora(FechaSalidaDatePicker, HoraSalidaTextBox);
            if (salida == null)
            {
                MostrarErrorValidacion("Introduce una fecha y hora de salida válidas (hora como 18:30).", FechaSalidaDatePicker);
                return false;
            }

            if (llegada < DateTime.Now)
            {
                MostrarErrorValidacion("La fecha de llegada está en el pasado.", FechaLlegadaDatePicker);
                return false;
            }

            // El pasajero primero llega al destino y luego sale de él.
            if (salida <= llegada)
            {
                MostrarErrorValidacion("La salida tiene que ser después de la llegada.", FechaSalidaDatePicker);
                return false;
            }

            return true;
        }

        /// <summary>
        /// Enseña el error y deja el cursor en el campo que hay que corregir.
        /// </summary>
        private static void MostrarErrorValidacion(string mensaje, UIElement campo)
        {
            MessageBox.Show(mensaje, "Error de validación", MessageBoxButton.OK, MessageBoxImage.Error);
            campo.Focus();
        }

        /// <summary>
        /// Junta la fecha del calendario con la hora escrita (HH:mm). Devuelve null si alguna no vale.
        /// </summary>
        private static DateTime? LeerFechaHora(DatePicker calendario, System.Windows.Controls.TextBox cajaHora)
        {
            if (calendario.SelectedDate == null ||
                !DateTime.TryParseExact(cajaHora.Text, FormatoHora, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime hora))
            {
                return null;
            }

            return calendario.SelectedDate.Value.Date + hora.TimeOfDay;
        }

        private static int BuscarSiguienteFilaVacia(HojaExcel hoja)
        {
            int fila = 1;

            while (hoja.Cells[fila, 1].Value != null)
            {
                fila++;
            }

            return fila;
        }

        private void InsertarNuevaFila(HojaExcel hoja, int fila)
        {
            // ValidarCampos ya ha comprobado que las dos fechas son correctas.
            DateTime fechaHoraLlegada = LeerFechaHora(FechaLlegadaDatePicker, HoraLlegadaTextBox).Value;
            DateTime fechaHoraSalida = LeerFechaHora(FechaSalidaDatePicker, HoraSalidaTextBox).Value;

            int nuevoId = GenerarNuevoId(hoja, fila - 1);

            hoja.Cells[fila, 1].Value = nuevoId;
            hoja.Cells[fila, 2].Value = CompaniaComboBox.SelectedValue.ToString();
            hoja.Cells[fila, 3].Value = PaisOrigenComboBox.SelectedValue.ToString();
            hoja.Cells[fila, 4].Value = PaisDestinoComboBox.SelectedValue.ToString();
            BaseDeDatosExcel.EscribirFecha(hoja.Cells[fila, 5] as Range, fechaHoraLlegada);
            BaseDeDatosExcel.EscribirFecha(hoja.Cells[fila, 6] as Range, fechaHoraSalida);
            hoja.Cells[fila, 7].Value = NombreTextBox.Text;
            hoja.Cells[fila, 8].Value = EmailContactoTextBox.Text.Trim();
            BaseDeDatosExcel.EscribirTexto(hoja.Cells[fila, 9] as Range, TelefonoContactoTextBox.Text.Trim());
            hoja.Cells[fila, 10].Value = ClaseBusinessCheckBox.IsChecked == true;

            IdTextBox.Text = nuevoId.ToString();
        }

        private static int GenerarNuevoId(HojaExcel hoja, int ultimaFila)
        {
            int.TryParse(hoja.Cells[ultimaFila, 1].Value?.ToString(), out int ultimoId);
            return ultimoId + 1;
        }

        private void FechaLlegada_Cambiada(object sender, SelectionChangedEventArgs e)
        {
            // La salida va después de la llegada, así que su calendario empieza ese mismo día.
            DateTime? llegada = FechaLlegadaDatePicker.SelectedDate;
            FechaSalidaDatePicker.DisplayDateStart = llegada > DateTime.Today ? llegada : DateTime.Today;
        }

        private void AbrirVentana_Click(object sender, RoutedEventArgs e)
        {
            // Si ya está abierta, se trae al frente en vez de abrir otra.
            if (ventanaPasajeros != null)
            {
                if (ventanaPasajeros.WindowState == WindowState.Minimized)
                {
                    ventanaPasajeros.WindowState = WindowState.Normal;
                }

                ventanaPasajeros.Activate();
                return;
            }

            ventanaPasajeros = new VentanaPasajeros();
            ventanaPasajeros.Closed += (s, args) => ventanaPasajeros = null;
            ventanaPasajeros.Show();
        }
    }
}
