using Data;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace LoginC
{
    public partial class Sales : Form
    {
        private string connectionString;

        // 1. Lista para guardar los productos de la venta
        private List<VentaItem> _itemsVendidos = new List<VentaItem>();

        PrintDocument pd = new PrintDocument();

        public int ID;
        public string name;

        public Sales(int userId, string username)
        {
            InitializeComponent();
            this.dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells;

            Connection conexionDB = new Connection();
            connectionString = conexionDB.cadena_conexion();

            ID = userId; name = username;
        }

        private void Sales_Load(object sender, EventArgs e)
        {

            // 1. Asegurar la selección de filas completas
            dataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            // 2. Opcional: Permitir solo una selección a la vez
            dataGridView1.MultiSelect = false;

            // 3. Opcional: Mostrar los encabezados de fila (los cuadros grises)
            dataGridView1.RowHeadersVisible = true;

            // Estilo por defecto para todas las celdas de datos
            dataGridView1.DefaultCellStyle.Font = new Font("Segoe UI", 10, FontStyle.Regular);
            dataGridView1.DefaultCellStyle.BackColor = Color.White;
            dataGridView1.DefaultCellStyle.ForeColor = Color.Black;

            // Opcional: Alternar colores de fila para mejor lectura
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.LightBlue;


            // --- ESTILO DEL ENCABEZADO (HEADER) ---

            // Estilo específico para las celdas del encabezado
            dataGridView1.ColumnHeadersDefaultCellStyle.Font = new Font("Tahoma", 11, FontStyle.Bold);

            // Color de fondo del encabezado
            dataGridView1.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(0, 30, 80);

            // Color de la fuente del encabezado
            dataGridView1.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;

            // Opcional: Asegurar que el estilo se aplique visualmente
            dataGridView1.EnableHeadersVisualStyles = false;

            // Opcional: Ajustar la altura del encabezado (en píxeles)
            dataGridView1.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
            dataGridView1.ColumnHeadersHeight = 30; // 30 píxeles de altura

            // Opcional: Ajustar el tamaño de las columnas automáticamente al contenido o a la vista
            dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

            // Opcional: Impedir que el usuario modifique los datos directamente
            dataGridView1.ReadOnly = true;

            // Opcional: No permitir añadir nuevas filas vacías al final
            dataGridView1.AllowUserToAddRows = false;

            // Llamar a la función de reinicio por si acaso
            ReiniciarVenta();

            listBox1.Items.Clear();

            // Añade porcentajes comunes o del 1 al 100
            for (int i = 0; i <= 100; i++)
            {
                listBox1.Items.Add(i.ToString());
            }

            // Opcional: Seleccionar 0% por defecto (sin descuento)
            // Asumiendo que 0 es el primer elemento (índice 0)
            listBox1.SelectedIndex = 0;

        }


        public class VentaItem
        {
            public string Clave { get; set; }
            public string Descripcion { get; set; }
            public int Cantidad { get; set; }
            public decimal PrecioUnitario { get; set; }
            public decimal PorcentajeDescuento { get; set; } // Propiedad que guardas (ej: 10 para 10%)
            public decimal SubTotalSinDescuento => Cantidad * PrecioUnitario;// Nuevo: El subtotal SIN descuento
            public decimal MontoDescuento => SubTotalSinDescuento * (PorcentajeDescuento / 100m);// Nuevo: Monto del descuento (ej: si son 100 y 10%, el descuento es 10)
            public decimal SubTotal => SubTotalSinDescuento - MontoDescuento;  // ESTA PROPIEDAD DEBE USARSE PARA EL TOTAL GENERAL
        }

        private VentaItem ObtenerProducto(string clave)
        {
            VentaItem producto = null;
            string query = "SELECT Description, Price FROM Suppliers WHERE Code_Supplier = @Clave";

            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    SqlCommand command = new SqlCommand(query, connection);
                    command.Parameters.AddWithValue("@Clave", clave);

                    connection.Open();
                    SqlDataReader reader = command.ExecuteReader();

                    if (reader.Read())
                    {
                        producto = new VentaItem
                        {
                            Clave = clave,
                            Descripcion = reader["Description"].ToString(),
                            PrecioUnitario = Convert.ToDecimal(reader["Price"])
                        };
                    }
                    reader.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error de Base de Datos: " + ex.Message, "Error SQL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            return producto;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //IMPRIMIR SIN VISTA PREVIA
            //pd.PrintPage -= new PrintPageEventHandler(pd_PrintPage);
            //pd.PrintPage += new PrintPageEventHandler(pd_PrintPage);
            ////// Configura el nombre de la impresora y luego llama a Print()
            ////pd.PrinterSettings.PrinterName = "Nombre de tu Impresora de Tickets";
            //pd.Print(); // Esto imprime directamente.


            ////imprimir con vista previa
            //// 1. Asigna el manejador de eventos PrintPage *primero*.
            ////    Esto le dice al PrintDocument (pd) qué dibujar.
            //pd.PrintPage -= new PrintPageEventHandler(pd_PrintPage); // Esto es buena práctica para evitar duplicados.
            //pd.PrintPage += new PrintPageEventHandler(pd_PrintPage);

            //// 2. Crea y configura el diálogo de vista previa.
            //PrintPreviewDialog ppd = new PrintPreviewDialog();
            //ppd.Document = pd;

            //// 3. Muestra el diálogo. Ahora tiene el contenido para dibujar.
            //ppd.ShowDialog();

            // Pregunta al usuario si desea continuar o finalizar la venta
            DialogResult resultado = MessageBox.Show(
                "¿Desea agregar más productos a la venta actual?",
                "Continuar Venta",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            // Si el usuario presiona "Sí" (quiere seguir agregando)
            if (resultado == DialogResult.Yes)
            {
                // Simplemente salimos del método, manteniendo los ítems en la lista.
                // Y el foco debería volver a los TextBoxes.
                txtClaveProducto.Focus();
                return;
            }

            // Si el usuario presiona "No" (quiere imprimir y finalizar)
            if (_itemsVendidos.Count == 0)
            {
                MessageBox.Show("No hay productos en el ticket para imprimir.", "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            //CALCULAR Y GUARDAR ANTES DE IMPRIMIR ---
            decimal totalGeneral = _itemsVendidos.Sum(item => item.SubTotal);
            decimal descuentoTotal = _itemsVendidos.Sum(item => item.MontoDescuento);

            //Guardar la venta en la base de datos
            int idVenta = GuardarVentaDB(totalGeneral, descuentoTotal);

            if (idVenta == -1)
            {
                // El método GuardarVentaDB ya mostró un error, pero salimos de la impresión.
                MessageBox.Show("Venta NO guardada. No se procederá a la impresión.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            // *** Opcional: Podrías querer pasar el ID de venta al método de impresión
            // para incluirlo en el ticket, pero para este ejemplo, seguimos con la impresión normal.

            // --- LÓGICA DE IMPRESIÓN (si la respuesta fue NO y se guardó) ---
            try
            {
                // 1. Asigna el manejador de eventos PrintPage.
                pd.PrintPage -= new PrintPageEventHandler(pd_PrintPage);
                pd.PrintPage += new PrintPageEventHandler(pd_PrintPage);

                // 2. Crea y configura el diálogo de vista previa.
                PrintPreviewDialog ppd = new PrintPreviewDialog();
                ppd.Document = pd;

                // 3. Muestra el diálogo.
                DialogResult printResult = ppd.ShowDialog();

                // 4. Reinicia la venta después de la impresión/vista previa exitosa
                if (printResult == DialogResult.OK || printResult == DialogResult.Cancel)
                {
                    ReiniciarVenta();
                    // Notificamos que se guardó y finalizó
                    MessageBox.Show($"Venta {idVenta} finalizada y lista de productos reiniciada.", "Venta Terminada", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al intentar imprimir: " + ex.Message, "Error de Impresión", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        

        //METODO PARA VER LOS PRODUCTOIS Y PRECIOS QUE SE VAN GENERANDO EN LA VENTA
        private void ActualizarVistaVenta()
        {
            dataGridView1.DataSource = null;
            dataGridView1.DataSource = _itemsVendidos;

            // EL CÁLCULO AHORA UTILIZA LA PROPIEDAD SubTotal (que ya incluye el descuento)
            decimal totalGeneral = _itemsVendidos.Sum(item => item.SubTotal);

            // Si quieres mostrar el descuento total aplicado, también puedes calcularlo:
            decimal descuentoTotal = _itemsVendidos.Sum(item => item.MontoDescuento);

            // Mostrar el total en la etiqueta
            lblTotalVenta.Text = $"TOTAL: {totalGeneral:C2}";
        }

        private void pd_PrintPage(object sender, PrintPageEventArgs ev)
        {
            //(Definición de Font, Graphics, yPos, leftMargin, etc.)
            Font printFont = new Font("Courier New", 10);
            Graphics graphics = ev.Graphics;
            float yPos = 0;
            int leftMargin = ev.MarginBounds.Left;
            decimal totalVenta = 0m; // Variable para sumar el total

            string Space = " ";
            graphics.DrawString(Space, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);
            // ******* 1. DIBUJAR LA IMAGEN (LOGOTIPO) *******
            // ... (Código de LOGO - ESTO SIGUE IGUAL) ...
            try
            {
                Image logo = Image.FromFile("C:\\Users\\Admin\\source\\repos\\POS\\Images\\LOGO.PNG");

                int imageWidth = 80;
                int imageHeight = 80;
                // Centrado en la página (ajusta el divisor según el ancho de tu ticket)
                int xPosImage = leftMargin + (ev.PageBounds.Width / 2) - (imageWidth / 2);

                graphics.DrawImage(logo, xPosImage, (int)yPos, imageWidth, imageHeight);
                yPos += imageHeight + 10;
            }
            catch (Exception)
            {
                // Si la imagen falla, solo avanza un poco la posición Y
                yPos += 20;
            }

            // ******* 2. Contenido del Ticket (Encabezado) *******

            string header = " --- Mafia's Bike --- ";
            graphics.DrawString(header, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // ** NUEVO: FECHA Y HORA DE LA VENTA **

            // Captura la fecha y hora actual para el ticket
            DateTime now = DateTime.Now;

            // Formato de Fecha: dd/MM/yyyy (ej: 10/12/2025)
            string fecha = $"FECHA: {now.ToString("dd/MM/yyyy")}";
            graphics.DrawString(fecha, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // Formato de Hora: HH:mm:ss (ej: 16:08:58)
            string hora = $"HORA:  {now.ToString("HH:mm:ss")}";
            graphics.DrawString(hora, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // FIN NUEVO
            string separator = "--------------------------------";
            graphics.DrawString(separator, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            //// ******* 3. Lista de Productos (DINÁMICO) *******

            // Encabezados de columna: QTY, DESCRIPCIÓN, TOTAL
            string columns = "QTY  DESCRIPCIÓN      UNITARIO TOTAL"; // Ajustamos los encabezados
            graphics.DrawString(columns, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);
            graphics.DrawString(separator, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // --- ACUMULADORES GLOBALES DE LA VENTA ---
            decimal subTotalBrutoGeneral = 0m;
            decimal descuentoTotalGeneral = 0m;
            // -----------------------------------------

            // Recorrer la lista de productos
            foreach (var item in _itemsVendidos)
            {
                // 1. DIBUJAR LA LÍNEA PRINCIPAL (con precio unitario original)
                string qty = item.Cantidad.ToString().PadRight(4);
                string desc = item.Descripcion.Length > 15 ? item.Descripcion.Substring(0, 15) : item.Descripcion.PadRight(15);
                string unitario = item.PrecioUnitario.ToString("N2").PadLeft(7);
                // Usamos el SubTotal (ya con descuento aplicado)
                string totalConDesc = item.SubTotal.ToString("N2").PadLeft(7);

                string itemLine = $"{qty}{desc} {unitario} {totalConDesc}";

                graphics.DrawString(itemLine, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
                yPos += printFont.GetHeight(graphics);

                // 2. DIBUJAR LA LÍNEA DE DESCUENTO (solo si hay descuento)
                if (item.PorcentajeDescuento > 0m)
                {
                    Font descFont = new Font("Courier New", 10, FontStyle.Italic);

                    // Texto del descuento
                    string descTexto = $"  ** {item.PorcentajeDescuento:N0}% Desc. aplicado";

                    // Dibujar el descuento 
                    graphics.DrawString(descTexto, descFont, Brushes.Black, leftMargin, yPos, new StringFormat());
                    yPos += descFont.GetHeight(graphics);
                }

                // ACUMULAR PARA LOS TOTALES DEL ENCABEZADO FINAL
                subTotalBrutoGeneral += item.SubTotalSinDescuento;
                descuentoTotalGeneral += item.MontoDescuento;
            }

            // ******* 4. CÁLCULO Y DIBUJO DE TOTALES (DETALLADO) *******

            decimal totalNeto = subTotalBrutoGeneral - descuentoTotalGeneral;

            yPos += printFont.GetHeight(graphics);
            graphics.DrawString(separator, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // --- 4.1 SUBTTOAL BRUTO (SIN DESCUENTO) ---
            // Etiqueta: SUBTOTA. BRUTO:
            string subTotalLabel = "SUBTOTA. BRUTO:".PadRight(22);
            string subTotalAmount = subTotalBrutoGeneral.ToString("N2").PadLeft(7);
            string subTotalLine = $"{subTotalLabel}{subTotalAmount}";
            graphics.DrawString(subTotalLine, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // --- 4.2 DESCUENTO TOTAL ---
            // Etiqueta: DESCUENTO:
            string descLabel = "DESCUENTO:".PadRight(22);
            string descAmount = ("-" + descuentoTotalGeneral.ToString("N2")).PadLeft(7);
            string descLine = $"{descLabel}{descAmount}";

            Font descTotalFont = new Font("Courier New", 12, FontStyle.Bold);
            graphics.DrawString(descLine, descTotalFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += descTotalFont.GetHeight(graphics);

            // --- 4.3 TOTAL NETO (FINAL) ---
            graphics.DrawString(separator, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += printFont.GetHeight(graphics);

            // Etiqueta: TOTAL:
            string totalLabel = "TOTAL:".PadRight(22);
            string totalAmount = totalNeto.ToString("N2").PadLeft(7);
            string totalLine = $"{totalLabel}{totalAmount}";

            Font totalFinalFont = new Font("Courier New", 12, FontStyle.Bold);
            graphics.DrawString(totalLine, totalFinalFont, Brushes.Black, leftMargin, yPos, new StringFormat());
            yPos += totalFinalFont.GetHeight(graphics);

            // ******* 5. Pie de página *******
            yPos += printFont.GetHeight(graphics);
            string footer = "GRACIAS POR SU COMPRA!";
            // Nota: Para centrar texto en un ticket, se puede calcular la posición X.
            // Ejemplo de centrado: graphics.DrawString(footer, printFont, Brushes.Black, leftMargin + (ev.PageBounds.Width / 2) - (graphics.MeasureString(footer, printFont).Width / 2), yPos);
            graphics.DrawString(footer, printFont, Brushes.Black, leftMargin, yPos, new StringFormat());

            ev.HasMorePages = false;
        }

        private void ReiniciarVenta()
        {
            // 1. Limpiar la lista de productos
            _itemsVendidos.Clear();

            // 2. Limpiar TextBoxes
            if (txtClaveProducto != null)
            {
                txtClaveProducto.Clear();
            }
            if (txtCantidad != null)
            {
                txtCantidad.Clear();
            }

            // 3. ** AÑADIDO: Limpiar la vista y el total **
            if (dataGridView1 != null)
            {
                dataGridView1.DataSource = null;
                // Si ya estaba enlazado, forzamos la actualización de la vista limpia
                ActualizarVistaVenta();
            }

            // 4. Reiniciar el foco
            if (txtClaveProducto != null)
            {
                txtClaveProducto.Focus();
            }

            // Si lblTotalVenta es nulo, lo ignoramos, pero si existe:
            if (lblTotalVenta != null)
            {
                lblTotalVenta.Text = "TOTAL: $0.00";
            }
        }

        private int ObtenerStockActual(string claveProducto)
        {
            // *** ¡ATENCIÓN! REVISA ESTA CONSULTA SQL ***
            // Asegúrate que la tabla (Products), la columna de stock (Quantity), 
            // y la columna de clave (Code_Product) sean las CORRECTAS en tu DB.
            string query = "SELECT Quantity FROM Suppliers WHERE Code_Supplier = @Clave";
            int stock = 0; // Se inicializa en 0

            // Asegúrate de que 'connectionString' esté accesible y sea correcto.
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    // Parámetro de seguridad (evita SQL Injection)
                    command.Parameters.AddWithValue("@Clave", claveProducto.Trim()); // Uso .Trim() por si acaso

                    try
                    {
                        connection.Open();
                        object result = command.ExecuteScalar(); // Ejecuta y devuelve el stock

                        if (result != null && result != DBNull.Value)
                        {
                            try
                            {
                                // 1. Convertir el resultado a decimal primero (más flexible con SQL Server)
                                decimal tempStock = Convert.ToDecimal(result);

                                // 2. Asignar a 'stock' como int (si la cantidad siempre es entera)
                                // Si el valor era decimal (ej. 10.5), Convert.ToInt32() lo truncará.
                                stock = Convert.ToInt32(tempStock);

                                // Si quieres asegurarte de que la cantidad es entera, puedes usar:
                                // stock = decimal.ToInt32(Math.Floor(tempStock)); 

                            }
                            catch (Exception ex) // Cambiamos a Exception para capturar Format y Overflow
                            {
                                // Esto captura FormatException si no es numérico.
                                MessageBox.Show($"Error de conversión de stock. El valor de Quantity para '{claveProducto}' no es un número válido o está fuera de rango: {ex.Message}", "Error de Datos", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                // Dejamos stock en 0.
                            }
                        }
                    }
                    catch (SqlException ex)
                    {
                        // Este bloque captura errores de conexión, errores de sintaxis SQL, etc.
                        MessageBox.Show($"Error de Base de Datos al verificar stock: {ex.Message} \n\nAsegúrese que la cadena de conexión y la consulta SQL sean correctas.", "Error Crítico de DB", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        // Si hay un error de DB, se mantiene en 0 y provocará la alerta de "Stock Insuficiente"
                    }
                    catch (InvalidOperationException)
                    {
                        // Captura si la cadena de conexión es incorrecta o nula.
                        MessageBox.Show("Error: La cadena de conexión no es válida o está ausente. No se pudo conectar a la base de datos.", "Error de Conexión", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            return stock;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            // Validaciones básicas
            if (string.IsNullOrWhiteSpace(txtClaveProducto.Text) || string.IsNullOrWhiteSpace(txtCantidad.Text))
            {
                MessageBox.Show("Ingrese Clave y Cantidad.", "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!int.TryParse(txtCantidad.Text, out int cantidad) || cantidad <= 0)
            {
                MessageBox.Show("Cantidad debe ser un número positivo.", "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // --- NUEVA LÓGICA DE DESCUENTO: Leer desde ListBox ---
            decimal porcentajeDescuento = 0m;

            // Verifica si hay algún elemento seleccionado en el ListBox
            if (listBox1.SelectedIndex != -1)
            {
                // Intenta obtener el valor seleccionado.
                // Asumo que el ListBox contiene strings que representan números (ej: "5", "10", "15").
                if (decimal.TryParse(listBox1.SelectedItem.ToString(), out decimal descuentoSeleccionado))
                {
                    // Validamos que el descuento sea un porcentaje válido (0-100).
                    if (descuentoSeleccionado >= 0m && descuentoSeleccionado <= 100m)
                    {
                        porcentajeDescuento = descuentoSeleccionado;
                    }
                    else
                    {
                        // Este caso es poco probable si el ListBox se llenó correctamente.
                        MessageBox.Show("El porcentaje seleccionado en la lista no es válido (Debe ser entre 0 y 100).", "Error de Descuento", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                // Si no se pudo parsear el elemento seleccionado, se mantiene en 0m.
            }
            // ⭐️ PASO 1: Obtener el stock actual del producto desde la DB
            string clave = txtClaveProducto.Text.Trim();

            // ⭐️ PASO 1: Obtener el stock actual del producto desde la DB
            int stockActual = ObtenerStockActual(clave);
            //MessageBox.Show($"Stock devuelto por la función: {stockActual}", "Debug Stock");
            // ⭐️ PASO 2: Verificar si la cantidad solicitada excede el stock
            if (stockActual < cantidad)
            {
                MessageBox.Show($"El producto '{clave}' solo tiene {stockActual} unidades en stock. No se puede agregar {cantidad}.",
                                "Stock Insuficiente",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Stop);
                return; // Detiene la ejecución si el stock no es suficiente

            }

            // Si la cantidad es suficiente, procede a obtener los detalles del producto
            VentaItem itemBase = ObtenerProducto(clave);

            if (itemBase != null)
            {
                // ... (Resto de la lógica para crear y agregar newItem)
                VentaItem newItem = new VentaItem
                {
                    Clave = itemBase.Clave,
                    Descripcion = itemBase.Descripcion,
                    PrecioUnitario = itemBase.PrecioUnitario,
                    Cantidad = cantidad,
                    PorcentajeDescuento = porcentajeDescuento
                };

                _itemsVendidos.Add(newItem);
                ActualizarStockDB(clave, cantidad);
                ActualizarVistaVenta();

                txtClaveProducto.Clear();
                txtCantidad.Clear();

                listBox1.SelectedIndex = -1;

                txtClaveProducto.Focus();

                MessageBox.Show($"Producto {newItem.Descripcion} ({newItem.Cantidad}x) agregado con {porcentajeDescuento:N0}% de descuento.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Clave de producto no encontrada.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //VALIDAR TEXTBOX PARA SOLO NUMEROS ENTEROS
        private void txtCantidad_KeyPress(object sender, KeyPressEventArgs e)
        {
            // Permitir dígitos (0-9) y la tecla de retroceso (backspace)
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true; // Ignorar la tecla presionada
            }
        }

        //boton eliminar un producto de la cuenta
        private void button3_Click(object sender, EventArgs e)
        {
            // 1. Verificar si hay alguna fila seleccionada en el DataGridView
            if (dataGridView1.SelectedRows.Count > 0)
            {
                // Obtenemos el índice de la primera fila seleccionada
                int rowIndex = dataGridView1.SelectedRows[0].Index;

                // Validar que el índice sea válido en la lista _itemsVendidos
                if (rowIndex < 0 || rowIndex >= _itemsVendidos.Count)
                {
                    MessageBox.Show("Error de selección: El índice de la fila no es válido.", "Error de Índice", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Acceder directamente al objeto VentaItem en la lista privada
                VentaItem itemAEliminar = _itemsVendidos[rowIndex];
                string descripcion = itemAEliminar.Descripcion;

                // **[NUEVO]** Capturar la clave y cantidad antes de eliminar
                string claveProducto = itemAEliminar.Clave;
                int cantidadVendida = itemAEliminar.Cantidad;
                // Pedir confirmación al usuario
                DialogResult result = MessageBox.Show($"¿Está seguro de que desea eliminar el producto '{descripcion}' de la lista?", "Confirmar Eliminación", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.Yes)
                {
                    try
                    {
                        // 2. Eliminar el producto de la lista original (_itemsVendidos)
                        // Ya que el DataGridView está enlazado a esta lista, los índices coinciden.
                        _itemsVendidos.RemoveAt(rowIndex);
                        DevolverStockDB(claveProducto, cantidadVendida); // <-- Llamada al nuevo método
                        // 3. Actualizar la vista del DataGridView y recalcular el TOTAL
                        ActualizarVistaVenta();

                        MessageBox.Show($"Producto '{descripcion}' eliminado correctamente.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error al intentar eliminar el producto: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            else
            {
                MessageBox.Show("Por favor, seleccione una fila para eliminar.", "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ActualizarStockDB(string claveProducto, int cantidadVendida)
        {
            //Código para actualizar el stock en la base de datos después de una venta
            string query = "UPDATE Suppliers SET Updated_At = @Updated_At , Quantity = Quantity - @CantidadVendida WHERE Code_Supplier = @Clave";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    // Parámetros
                    command.Parameters.AddWithValue("@CantidadVendida", cantidadVendida);
                    command.Parameters.AddWithValue("@Updated_At", DateTime.Now);
                    command.Parameters.AddWithValue("@Clave", claveProducto.Trim());

                    try
                    {
                        connection.Open();
                        int rowsAffected = command.ExecuteNonQuery(); // Ejecuta el UPDATE

                        if (rowsAffected == 0)
                        {
                            // Esto indica que la clave no se encontró, aunque ya la deberíamos haber verificado.
                            MessageBox.Show($"Advertencia: No se pudo actualizar el stock para la clave '{claveProducto}'. Producto no encontrado en DB.", "Advertencia de Stock", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                        // Nota: No se necesita un mensaje de éxito, ya que el proceso continúa.
                    }
                    catch (SqlException ex)
                    {
                        // Captura errores de base de datos durante la actualización.
                        MessageBox.Show($"Error de DB al actualizar stock: {ex.Message}", "Error Crítico de Stock", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Error desconocido al actualizar stock: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private int GuardarVentaDB(decimal totalGeneral, decimal descuentoTotal)
        {
            int idVentaGenerado = -1;
            decimal subTotalBrutoGeneral = totalGeneral + descuentoTotal;

            // Datos fijos o calculados
            int idUser = ID;
            int status = 1;
            DateTime fechaCreacion = DateTime.Now;

            // --- 1. INSERTAR EN LA TABLA SALES (Cabecera) ---
            string querySales = @"INSERT INTO Sales (Date_Sale, ID_User, TotalGeneral, DescuentoTotal, Status, Created_By, Created_At)
                OUTPUT INSERTED.ID_Sale  VALUES (@Date_Sale, @ID_User, @TotalGeneral, @DescuentoTotal, @Status, @Created_By, @Created_At)";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlTransaction transaction = connection.BeginTransaction(); // Usar transacción para seguridad

                try
                {
                    using (SqlCommand commandSales = new SqlCommand(querySales, connection, transaction))
                    {
                        // Parámetros
                        commandSales.Parameters.AddWithValue("@Date_Sale", fechaCreacion);
                        commandSales.Parameters.AddWithValue("@ID_User", idUser);
                        commandSales.Parameters.AddWithValue("@TotalGeneral", totalGeneral);
                        commandSales.Parameters.AddWithValue("@DescuentoTotal", descuentoTotal);
                        commandSales.Parameters.AddWithValue("@Status", status);
                        commandSales.Parameters.AddWithValue("@Created_By", idUser);
                        commandSales.Parameters.AddWithValue("@Created_At", fechaCreacion);

                        // Ejecutar y obtener el ID de la venta insertada
                        idVentaGenerado = (int)commandSales.ExecuteScalar();
                    }

                    // --- 2. INSERTAR EN LA TABLA DetalleVenta (Líneas de producto) ---
                    string queryDetalle = @"INSERT INTO DetalleVenta 
                        (ID_Sale, Code_Supplier, Id_Supplier, Sale_Quantity, Sold_Unit_Price, Discount_Percentage, SubTotal, Status, Created_By, Created_At)
                        VALUES (@ID_Sale, @Code_Supplier, @Id_Supplier, @Sale_Quantity, @Sold_Unit_Price, @Discount_Percentage, @SubTotal, @Status, @Created_By, @Created_At)";

                    foreach (var item in _itemsVendidos)
                    {
                        // ⚠️ CRÍTICO: NECESITAS OBTENER EL ID_SUPPLIER.
                        // Tu clase VentaItem solo tiene la Clave (Code_Supplier).
                        // Recomiendo modificar ObtenerProducto para que también devuelva el Id_Supplier,
                        // o hacer una consulta aquí (menos eficiente).
                        int idSupplier = ObtenerIdSupplierPorClave(item.Clave);

                        using (SqlCommand commandDetalle = new SqlCommand(queryDetalle, connection, transaction))
                        {
                            // Parámetros
                            commandDetalle.Parameters.AddWithValue("@ID_Sale", idVentaGenerado);
                            commandDetalle.Parameters.AddWithValue("@Code_Supplier", item.Clave);
                            commandDetalle.Parameters.AddWithValue("@Id_Supplier", idSupplier);
                            commandDetalle.Parameters.AddWithValue("@Sale_Quantity", item.Cantidad);
                            commandDetalle.Parameters.AddWithValue("@Sold_Unit_Price", item.PrecioUnitario);
                            commandDetalle.Parameters.AddWithValue("@Discount_Percentage", item.PorcentajeDescuento);
                            commandDetalle.Parameters.AddWithValue("@SubTotal", item.SubTotal);
                            commandDetalle.Parameters.AddWithValue("@Status", status);
                            commandDetalle.Parameters.AddWithValue("@Created_By", idUser);
                            commandDetalle.Parameters.AddWithValue("@Created_At", fechaCreacion);
                            commandDetalle.ExecuteNonQuery();
                        }
                    }

                    transaction.Commit(); // Si todo fue bien, guardamos los cambios.
                    return idVentaGenerado;
                }
                catch (Exception ex)
                {
                    transaction.Rollback(); // Si algo falla, deshacemos todos los cambios.
                    MessageBox.Show($"Error al guardar la venta: {ex.Message}. La transacción fue cancelada.",
                                    "Error de Base de Datos", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return -1; // Indica que falló
                }
            }
        }
        private int ObtenerIdSupplierPorClave(string clave)
        {
            // Consulta para obtener el Id_Supplier basado en la clave (Code_Supplier)
            string query = "SELECT Id_Supplier FROM Suppliers WHERE Code_Supplier = @Clave";
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@Clave", clave);
                    try
                    {
                        connection.Open();
                        object result = command.ExecuteScalar();
                        if (result != null && result != DBNull.Value)
                        {
                            return Convert.ToInt32(result);
                        }
                    }
                    catch (Exception ex)
                    {
                        // Solo un MessageBox de debug o registro en este caso. 
                        // El error principal se capturará en GuardarVentaDB.
                        Console.WriteLine($"Error al obtener Id_Supplier: {ex.Message}");
                    }
                }
            }
            return -1;
        }

        private void DevolverStockDB(string claveProducto, int cantidadADevolver)
        {
            // La consulta SQL ahora SUMA la cantidad.
            // Asegúrate de que la tabla (Suppliers) y las columnas (Quantity, Code_Supplier)
            // sean las correctas en tu base de datos.
            string query = "UPDATE Suppliers SET Updated_At = @Updated_At , Quantity = Quantity + @CantidadADevolver WHERE Code_Supplier = @Clave";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    // Parámetros
                    command.Parameters.AddWithValue("@CantidadADevolver", cantidadADevolver);
                    command.Parameters.AddWithValue("@Updated_At", DateTime.Now);
                    command.Parameters.AddWithValue("@Clave", claveProducto.Trim());

                    try
                    {
                        //Abrir conexión y ejecutar el UPDATE
                        connection.Open();
                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected == 0)
                        {
                            //Esto indica que la clave no se encontró.
                            MessageBox.Show($"Advertencia: No se pudo devolver el stock para la clave '{claveProducto}'. Producto no encontrado en DB.", "Advertencia de Stock", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                    catch (SqlException ex)
                    {
                        //Captura errores de base de datos durante la actualización.
                        MessageBox.Show($"Error de DB al devolver stock: {ex.Message}", "Error Crítico de Stock", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    catch (Exception ex)
                    {
                        //Captura cualquier otro error desconocido.
                        MessageBox.Show($"Error desconocido al devolver stock: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
        private void button2_MouseEnter(object sender, EventArgs e)
        {
            button2.BackColor = Color.FromArgb(0, 30, 80);
            button2.ForeColor = Color.White;
        }

        private void button2_MouseLeave(object sender, EventArgs e)
        {
            button2.BackColor = Color.FromArgb(0, 82, 138);
            button2.ForeColor = Color.White;
        }

        private void button1_MouseEnter(object sender, EventArgs e)
        {
            button1.BackColor = Color.FromArgb(0, 30, 80);
            button1.ForeColor = Color.White;
        }

        private void button1_MouseLeave(object sender, EventArgs e)
        {
            button1.BackColor = Color.FromArgb(0, 82, 138);
            button1.ForeColor = Color.White;
        }

        private void button3_MouseEnter(object sender, EventArgs e)
        {
            button3.BackColor = Color.FromArgb(0, 30, 80);
            button3.ForeColor = Color.White;
        }

        private void button3_MouseLeave(object sender, EventArgs e)
        {
            button3.BackColor = Color.FromArgb(0, 82, 138);
            button3.ForeColor = Color.White;
        }

        private void pictureBox4_Click(object sender, EventArgs e)
        {
            // Mostrar el siguiente formulario
            Dashboard F3 = new Dashboard(ID, name);
            F3.Show();
            this.Hide();
        }
    }
}
