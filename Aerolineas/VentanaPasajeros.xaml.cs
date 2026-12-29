using Microsoft.Office.Interop.Excel;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using HojaExcel = Microsoft.Office.Interop.Excel.Worksheet;
using Range = Microsoft.Office.Interop.Excel.Range;
using TablaDatos = System.Data.DataTable;

namespace Aerolineas
{
    /// <summary>
    /// Ventana con el listado de pasajeros: permite filtrar, editar y eliminar.
    /// </summary>
    public partial class VentanaPasajeros : System.Windows.Window
    {
        private const int HojaClientes = 1;
        private const int SinSeleccion = -1;

        // Nombres de las columnas (cabeceras de la hoja "clientes" del Excel)
        private const string ColId = "id";
        private const string ColCompania = "compania";
        private const string ColPaisOrigen = "paisOrigen";
        private const string ColPaisDestino = "paisDestino";
        private const string ColFechaHoraLlegada = "fechaHoraLlegada";
        private const string ColFechaHoraSalida = "fechaHoraSalida";
        private const string ColNombre = "nombre";
        private const string ColEmail = "emailContacto";
        private const string ColTelefono = "telefonoContacto";
        private const string ColClaseBusiness = "claseBusiness";

        private TablaDatos tabla = new TablaDatos();

        public VentanaPasajeros()
        {
            InitializeComponent();
            EstiloVentana.AplicarBarraDeTitulo(this);
        }

        /// <returns>true si se ha podido leer el Excel.</returns>
        private bool CargarTabla()
        {
            try
            {
                tabla = LeerArchivoExcel();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"No se pudo leer la base de datos:\n{VariablesGlobales.RutaArchivo}\n\n{ex.Message}",
                    "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }

            PasajerosDataGrid.ItemsSource = tabla.DefaultView;
            FiltrarDatos();
            return true;
        }

        /// <summary>
        /// La llama la ventana principal al dar de alta a alguien. Si hay cambios a medias
        /// no recarga, para no perderlos.
        /// </summary>
        public void RecargarSiNoHayCambios()
        {
            if (PasajerosDataGrid.CommitEdit(DataGridEditingUnit.Row, true) && tabla.GetChanges() == null)
            {
                CargarTabla();
            }
        }

        private static Type TipoDeColumna(string nombreColumna)
        {
            switch (nombreColumna)
            {
                case ColId:
                case ColCompania:
                case ColPaisOrigen:
                case ColPaisDestino:
                    return typeof(int);
                case ColFechaHoraLlegada:
                case ColFechaHoraSalida:
                    return typeof(DateTime);
                case ColClaseBusiness:
                    return typeof(bool);
                default:
                    return typeof(string);
            }
        }

        private static TablaDatos LeerArchivoExcel()
        {
            return BaseDeDatosExcel.Usar(libro =>
            {
                HojaExcel hoja = libro.Sheets[HojaClientes];

                // Pedir todas las celdas de golpe es mucho más rápido que ir una a una.
                // Ojo: en esta matriz las filas y columnas empiezan en 1, no en 0.
                object[,] celdas = (object[,])hoja.UsedRange.Value2;

                TablaDatos tablaDatos = new TablaDatos();

                // Cabeceras
                for (int col = 1; col <= celdas.GetLength(1); col++)
                {
                    string nombreColumna = celdas[1, col]?.ToString();
                    if (string.IsNullOrEmpty(nombreColumna))
                    {
                        nombreColumna = $"Columna{col}";
                    }

                    tablaDatos.Columns.Add(new DataColumn(nombreColumna, TipoDeColumna(nombreColumna)));
                }

                // Filas
                int fila = 2;
                while (fila <= celdas.GetLength(0) && celdas[fila, 1] != null)
                {
                    DataRow filaDatos = tablaDatos.NewRow();

                    for (int col = 1; col <= tablaDatos.Columns.Count; col++)
                    {
                        filaDatos[col - 1] = ConvertirValor(celdas[fila, col], tablaDatos.Columns[col - 1]);
                    }

                    tablaDatos.Rows.Add(filaDatos);
                    fila++;
                }

                // A partir de aquí, la tabla sabe qué filas se han tocado.
                tablaDatos.AcceptChanges();
                return tablaDatos;
            }, guardar: false);
        }

        private static object ConvertirValor(object valorCelda, DataColumn columna)
        {
            if (valorCelda == null)
            {
                return DBNull.Value;
            }

            if (EsColumnaDeFecha(columna))
            {
                if (valorCelda is double fechaOA)
                {
                    return DateTime.FromOADate(fechaOA);
                }
                if (valorCelda is DateTime fecha)
                {
                    return fecha;
                }
                return BaseDeDatosExcel.TextoAFecha(valorCelda.ToString(), out DateTime fechaEscrita) ? fechaEscrita : DBNull.Value;
            }

            if (columna.DataType == typeof(int))
            {
                return int.TryParse(Convert.ToString(valorCelda), out int numero) ? numero : DBNull.Value;
            }

            if (columna.DataType == typeof(bool))
            {
                if (valorCelda is bool valorBool)
                {
                    return valorBool;
                }
                return bool.TryParse(valorCelda.ToString(), out bool resultado) && resultado;
            }

            return valorCelda.ToString();
        }

        private void GuardarCambiosEnExcel()
        {
            BaseDeDatosExcel.Usar(libro =>
            {
                HojaExcel hoja = libro.Sheets[HojaClientes];
                Range rango = hoja.UsedRange;

                for (int fila = 2; fila <= tabla.Rows.Count + 1; fila++)
                {
                    DataRow filaDatos = tabla.Rows[fila - 2];

                    // Las filas que no se han tocado se dejan como están en el Excel.
                    if (filaDatos.RowState != DataRowState.Modified)
                    {
                        continue;
                    }

                    ComprobarQueEsElMismo(rango, fila, filaDatos);

                    for (int col = 1; col <= tabla.Columns.Count; col++)
                    {
                        object valor = filaDatos[col - 1];

                        if (valor is DateTime fecha)
                        {
                            BaseDeDatosExcel.EscribirFecha(rango.Cells[fila, col] as Range, fecha);
                        }
                        else if (tabla.Columns[col - 1].ColumnName == ColTelefono && valor is string telefono)
                        {
                            BaseDeDatosExcel.EscribirTexto(rango.Cells[fila, col] as Range, telefono);
                        }
                        else
                        {
                            rango.Cells[fila, col].Value2 = valor == DBNull.Value ? null : valor;
                        }
                    }
                }
            }, guardar: true);

            tabla.AcceptChanges();
        }

        /// <summary>
        /// Comprueba que en esa fila del Excel sigue estando el mismo pasajero que cuando se cargó la tabla.
        /// Si no, da error antes de guardar nada.
        /// </summary>
        private static void ComprobarQueEsElMismo(Range rango, int fila, DataRow filaDatos)
        {
            foreach (string nombreColumna in new[] { ColId, ColNombre })
            {
                int col = filaDatos.Table.Columns.IndexOf(nombreColumna) + 1;
                object enExcel = (rango.Cells[fila, col] as Range).Value2;
                object alCargar = filaDatos[nombreColumna, DataRowVersion.Original];

                if ((enExcel?.ToString() ?? "") != alCargar.ToString())
                {
                    throw new InvalidOperationException("El Excel ha cambiado desde que se cargó la tabla. Pulsa \"Actualizar tabla\" y vuelve a intentarlo.");
                }
            }
        }

        private void GuardarCambios_Click(object sender, RoutedEventArgs e)
        {
            // Cierra la celda que se esté editando; si no, ese último cambio se perdería.
            if (!PasajerosDataGrid.CommitEdit(DataGridEditingUnit.Row, true))
            {
                MessageBox.Show(
                    "La celda marcada en rojo no es válida. Las fechas van así: 31/12/2026 18:30",
                    "Error de validación", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (tabla.GetChanges() == null)
            {
                MessageBox.Show("No hay ningún cambio que guardar.", "Guardar cambios", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            if (!ValidarFechasDeLaTabla() || !ValidarFilasCambiadas())
            {
                return;
            }

            try
            {
                GuardarCambiosEnExcel();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"No se pudieron guardar los cambios:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            MessageBox.Show("¡Cambios guardados correctamente!", "Correcto", MessageBoxButton.OK);
        }

        private static bool EsColumnaDeFecha(DataColumn columna)
        {
            return columna.ColumnName == ColFechaHoraLlegada || columna.ColumnName == ColFechaHoraSalida;
        }

        private bool ValidarFechasDeLaTabla()
        {
            foreach (DataRow fila in tabla.Rows)
            {
                foreach (DataColumn columna in tabla.Columns)
                {
                    if (fila.RowState == DataRowState.Modified && EsColumnaDeFecha(columna) && fila[columna] == DBNull.Value)
                    {
                        MessageBox.Show(
                            $"El pasajero con Id {fila[ColId]} tiene una fecha vacía o mal escrita.\nTiene que ser así: 31/12/2026 18:30",
                            "Error de validación", MessageBoxButton.OK, MessageBoxImage.Error);
                        return false;
                    }
                }
            }

            return true;
        }

        /// <summary>
        /// Aplica las mismas reglas que el formulario, pero solo a las filas que se han tocado:
        /// así un dato antiguo mal puesto no impide guardar lo demás.
        /// </summary>
        private bool ValidarFilasCambiadas()
        {
            foreach (DataRow fila in tabla.Rows)
            {
                string error = fila.RowState == DataRowState.Modified ? BuscarError(fila) : null;
                if (error != null)
                {
                    MessageBox.Show($"Pasajero con Id {fila[ColId]}: {error}", "Error de validación", MessageBoxButton.OK, MessageBoxImage.Error);
                    return false;
                }
            }

            return true;
        }

        /// <returns>El primer error de la fila, o null si está todo bien.</returns>
        private static string BuscarError(DataRow fila)
        {
            if (string.IsNullOrWhiteSpace(fila[ColNombre].ToString()))
            {
                return "el nombre no puede estar vacío.";
            }

            if (fila[ColPaisOrigen].Equals(fila[ColPaisDestino]))
            {
                return "el país de origen y el de destino no pueden ser el mismo.";
            }

            if (!Validaciones.EsEmailValido(fila[ColEmail].ToString()))
            {
                return "el email no es válido.";
            }

            if (!Validaciones.EsTelefonoValido(fila[ColTelefono].ToString()))
            {
                return "el teléfono no es válido.";
            }

            if ((DateTime)fila[ColFechaHoraSalida] <= (DateTime)fila[ColFechaHoraLlegada])
            {
                return "la salida tiene que ser después de la llegada.";
            }

            return null;
        }

        /// <summary>
        /// Si hay cambios sin guardar, pregunta antes de seguir. Devuelve true si se puede continuar.
        /// </summary>
        private bool ConfirmarPerderCambios()
        {
            bool edicionCerrada = PasajerosDataGrid.CommitEdit(DataGridEditingUnit.Row, true);
            if (edicionCerrada && tabla.GetChanges() == null)
            {
                return true;
            }

            return MessageBox.Show(
                "Hay cambios sin guardar en la tabla y se van a perder. ¿Quieres continuar?",
                "Cambios sin guardar", MessageBoxButton.YesNo, MessageBoxImage.Warning) == MessageBoxResult.Yes;
        }

        private void Ventana_Cerrando(object sender, CancelEventArgs e)
        {
            e.Cancel = !ConfirmarPerderCambios();
        }

        private void FiltrarDatos()
        {
            if (PasajerosDataGrid.ItemsSource is not DataView vista)
            {
                return;
            }

            // Si hay una celda a medio editar, la cierra antes de cambiar las filas que se ven.
            PasajerosDataGrid.CommitEdit(DataGridEditingUnit.Row, true);

            string expresionFiltro = " 1=1 ";

            if (FiltroCompaniaComboBox.SelectedValue is int compania && compania != SinSeleccion)
            {
                expresionFiltro += $" AND {ColCompania} = {compania}";
            }

            if (FiltroPaisOrigenComboBox.SelectedValue is int paisOrigen && paisOrigen != SinSeleccion)
            {
                expresionFiltro += $" AND {ColPaisOrigen} = {paisOrigen}";
            }

            if (FiltroPaisDestinoComboBox.SelectedValue is int paisDestino && paisDestino != SinSeleccion)
            {
                expresionFiltro += $" AND {ColPaisDestino} = {paisDestino}";
            }

            string texto = FiltroTextoTextBox.Text.Trim();
            if (texto != "")
            {
                string patron = $"'%{EscaparParaLike(texto)}%'";
                expresionFiltro += $" AND ({ColNombre} LIKE {patron} OR {ColEmail} LIKE {patron})";
            }

            vista.RowFilter = expresionFiltro;
            ContadorTextBlock.Text = $"Mostrando {vista.Count} de {tabla.Rows.Count} pasajeros";
        }

        /// <summary>
        /// Prepara el texto para buscarlo tal cual: sin esto, escribir una comilla (O'Brien)
        /// o un símbolo como * o [ rompería el filtro.
        /// </summary>
        private static string EscaparParaLike(string texto)
        {
            StringBuilder resultado = new StringBuilder();

            foreach (char letra in texto)
            {
                switch (letra)
                {
                    case '\'':
                        resultado.Append("''");
                        break;
                    case '*':
                    case '%':
                    case '[':
                    case ']':
                        resultado.Append('[').Append(letra).Append(']');
                        break;
                    default:
                        resultado.Append(letra);
                        break;
                }
            }

            return resultado.ToString();
        }

        private void QuitarFiltros_Click(object sender, RoutedEventArgs e)
        {
            // La primera opción de cada lista es "(sin selección)".
            FiltroCompaniaComboBox.SelectedIndex = 0;
            FiltroPaisOrigenComboBox.SelectedIndex = 0;
            FiltroPaisDestinoComboBox.SelectedIndex = 0;
            FiltroTextoTextBox.Clear();
        }

        private void FiltroTexto_TextoCambiado(object sender, TextChangedEventArgs e)
        {
            FiltrarDatos();
        }

        private void Filtro_SeleccionCambiada(object sender, SelectionChangedEventArgs e)
        {
            FiltrarDatos();
        }

        private void EliminarPasajero_Click(object sender, RoutedEventArgs e)
        {
            if (PasajerosDataGrid.SelectedItem is DataRowView elementoSeleccionado)
            {
                if (!ConfirmarPerderCambios())
                {
                    return;
                }

                int idAEliminar = Convert.ToInt32(elementoSeleccionado.Row[ColId]);

                MessageBoxResult respuesta = MessageBox.Show(
                    $"¿Seguro que quieres eliminar a {elementoSeleccionado.Row[ColNombre]} (Id {idAEliminar})?\nNo se puede deshacer.",
                    "Eliminar pasajero", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (respuesta != MessageBoxResult.Yes)
                {
                    return;
                }

                try
                {
                    EliminarPasajero(idAEliminar, elementoSeleccionado.Row);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"No se pudo eliminar el pasajero:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                CargarTabla();
            }
            else
            {
                MessageBox.Show("Selecciona un pasajero de la lista.");
            }
        }

        private void ActualizarTabla_Click(object sender, RoutedEventArgs e)
        {
            if (ConfirmarPerderCambios() && CargarTabla())
            {
                MessageBox.Show("Tabla actualizada correctamente.", "Correcto", MessageBoxButton.OK);
            }
        }

        private void ExportarCsv_Click(object sender, RoutedEventArgs e)
        {
            PasajerosDataGrid.CommitEdit(DataGridEditingUnit.Row, true);

            if (PasajerosDataGrid.ItemsSource is not DataView vista || vista.Count == 0)
            {
                MessageBox.Show("No hay ningún pasajero que exportar.", "Exportar", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            SaveFileDialog dialogo = new SaveFileDialog { FileName = "pasajeros.csv", Filter = "Archivo CSV|*.csv" };
            if (dialogo.ShowDialog() != true)
            {
                return;
            }

            try
            {
                // UTF-8 con BOM: sin él, Excel enseña mal las tildes y las eñes.
                File.WriteAllText(dialogo.FileName, ExportadorCsv.Crear(vista), new UTF8Encoding(true));
            }
            catch (Exception ex)
            {
                MessageBox.Show($"No se pudo exportar:\n\n{ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            MessageBox.Show($"Pasajeros exportados: {vista.Count}.", "Exportar", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void Ventana_TeclaPulsada(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.F5)
            {
                e.Handled = true;
                ActualizarTabla_Click(sender, e);
            }
            else if (e.Key == Key.S && Keyboard.Modifiers == ModifierKeys.Control)
            {
                e.Handled = true;
                GuardarCambios_Click(sender, e);
            }
        }

        private static void EliminarPasajero(int idPasajero, DataRow filaDatos)
        {
            bool pasajeroEncontrado = BaseDeDatosExcel.Usar(libro =>
            {
                HojaExcel hoja = libro.Sheets[HojaClientes];
                Range rango = hoja.UsedRange;

                int fila = 2;
                while ((rango.Cells[fila, 1] as Range).Value2 != null)
                {
                    string valorCelda = Convert.ToString((rango.Cells[fila, 1] as Range).Value2);
                    if (int.TryParse(valorCelda, out int idActual) && idActual == idPasajero)
                    {
                        ComprobarQueEsElMismo(rango, fila, filaDatos);
                        hoja.Rows[fila].Delete();

                        // Renumerar los Id para que queden consecutivos
                        int filaActual = 2;
                        while ((rango.Cells[filaActual, 1] as Range).Value2 != null)
                        {
                            hoja.Cells[filaActual, 1].Value2 = filaActual - 1;
                            filaActual++;
                        }

                        return true;
                    }
                    fila++;
                }

                return false;
            }, guardar: true);

            if (pasajeroEncontrado)
            {
                MessageBox.Show("Pasajero eliminado y Id reorganizados correctamente.", "Correcto", MessageBoxButton.OK);
            }
            else
            {
                MessageBox.Show("No se ha encontrado ningún pasajero con ese Id.", "Pasajero no encontrado", MessageBoxButton.OK);
            }
        }

        /// <summary>
        /// Copia una lista y le añade la opción "sin selección" para los filtros.
        /// </summary>
        private static List<KeyValuePair<int, string>> ListaConSinSeleccion(List<KeyValuePair<int, string>> origen)
        {
            List<KeyValuePair<int, string>> lista = new List<KeyValuePair<int, string>>
            {
                new KeyValuePair<int, string>(SinSeleccion, "(sin selección)")
            };

            if (origen != null)
            {
                lista.AddRange(origen);
            }

            return lista;
        }

        private void Ventana_Cargada(object sender, RoutedEventArgs e)
        {
            FiltroCompaniaComboBox.ItemsSource = ListaConSinSeleccion(VariablesGlobales.DatosCompanias);
            FiltroPaisOrigenComboBox.ItemsSource = ListaConSinSeleccion(VariablesGlobales.DatosPaises);
            FiltroPaisDestinoComboBox.ItemsSource = ListaConSinSeleccion(VariablesGlobales.DatosPaises);

            ColumnaCompania.ItemsSource = VariablesGlobales.DatosCompanias;
            ColumnaCompania.SelectedValuePath = "Key";
            ColumnaCompania.DisplayMemberPath = "Value";

            ColumnaPaisOrigen.ItemsSource = VariablesGlobales.DatosPaises;
            ColumnaPaisOrigen.SelectedValuePath = "Key";
            ColumnaPaisOrigen.DisplayMemberPath = "Value";

            ColumnaPaisDestino.ItemsSource = VariablesGlobales.DatosPaises;
            ColumnaPaisDestino.SelectedValuePath = "Key";
            ColumnaPaisDestino.DisplayMemberPath = "Value";

            CargarTabla();
        }
    }
}
