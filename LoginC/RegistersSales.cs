using Data;
using Microsoft.VisualBasic.ApplicationServices;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient; // Contiene las clases de conexión a SQL Server
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Policy;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;


namespace LoginC
{
    public partial class RegistersSales : Form
    {
        //Variables Globales
        public int ID;//Variable del ID del usuario que accede al sistema 
        public string name;//Variable del nombre del usuario que accede al sitema
        private string connectionString;//Variable para la cadena de conexion hacia DB
        private string imagePath = null; // Variable global para almacenar la ruta

        private void dataGridView2_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            ApplyRowColorsToDataGridView2();
        }

        private void ApplyRowColorsToDataGridView2()
        {
            if (dataGridView2.DataSource == null) return;

            // Nombre de la columna que contiene el ID
            const string idColumnName = "Numero_Venta";

            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                try
                {
                    object val = row.Cells[idColumnName].Value;
                    if (val == null || val == DBNull.Value) continue;

                    // Intentar parsear a entero (si la columna es string/decimal, adaptarlo)
                    int id;
                    if (!int.TryParse(Convert.ToString(val, CultureInfo.InvariantCulture), out id))
                    {
                        // Si no se puede parsear, usar hash del string
                        id = val.GetHashCode();
                    }

                    Color back = ColorFromId(id);
                    Color fore = GetContrastingColor(back);

                    row.DefaultCellStyle.BackColor = back;
                    row.DefaultCellStyle.ForeColor = fore;
                }
                catch
                {
                    // No propagar excepciones de estilo: continuar con la siguiente fila
                    continue;
                }
            }
        }

        private Color ColorFromId(int id)
        {
            // Generador determinista a partir del ID -> colores variados
            unchecked
            {
                int r = Math.Abs(id * 97) % 256;
                int g = Math.Abs(id * 193) % 256;
                int b = Math.Abs(id * 149) % 256;
                return Color.FromArgb(r, g, b);
            }
        }

        private Color GetContrastingColor(Color bg)
        {
            // Calcula brillo percibido y elige negro o blanco según contraste
            double brightness = (0.299 * bg.R + 0.587 * bg.G + 0.114 * bg.B);
            return brightness < 140 ? Color.White : Color.Black;
        }
        public RegistersSales(int userId, string username)
        {
            InitializeComponent();
			this.Load += Products_Load;
            dataGridView1.CellFormatting += dataGridView1_CellFormatting_1;
            dataGridView1.DataError += dataGridView1_DataError;
            // 2. Captura el evento KeyPress en el TextBox.
            txtCode.KeyPress += txtCode_KeyPress;
            // Añadir en el constructor Products(...) después de las suscripciones existentes
            dataGridView2.DataBindingComplete += dataGridView2_DataBindingComplete;
            ID = userId; name=username;

        }

        private void txtCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            // 1. Detección de la tecla ENTER enviada por el escáner.
            if (e.KeyChar == (char)Keys.Return)
            {
                // 2. Evita que el sistema haga un sonido de error.
                e.Handled = true;

                // 3. Obtiene el código escaneado para procesarlo.
                string codigoEscaneado = txtCode.Text;

                // 4. Lógica de Procesamiento del Código (ejemplo: mostrar un mensaje)
                MessageBox.Show($"Código procesado: {codigoEscaneado}", "Escaneo Completado");

                // 5. ¡ACCIÓN CLAVE! Borra el contenido del TextBox.
                txtCode.Clear();

                // 6. Mantiene el foco en el TextBox, preparándolo para el siguiente escaneo.
                txtCode.Focus();
            }
        }


        private void Products_Load(object sender, EventArgs e)
        {
            // Asegura que el campo de texto esté listo para recibir la entrada del escáner al cargar el formulario.
            txtCode.Focus();

            // 1. Instanciar la clase Connection de la librería Data
            Connection conexionDB = new Connection();

            // 2. Llamar al método público para obtener la cadena de conexión
            connectionString = conexionDB.cadena_conexion();

            CargarDatosEnGrid();
            LoadSales();
        }

        private void button1_Click(object sender, EventArgs e)
        {

            // Consulta SQL con PARÁMETROS para seguridad (evitar inyección SQL)
            string query = "INSERT INTO Products (Code_Product,Description,Observation,Zone,Price,Quantity,Image,Status,Created_By,Created_At,Updated_By,Updated_At) VALUES(@Code_Product,@Description,@Observation,@Zone,@Price,@Quantity,@Image,@Status,@Created_By,@Created_At,@Updated_By,@Updated_At)";

            if (imagePath == null)
            {
                MessageBox.Show("Por favor, selecciona una imagen primero.");
                return;
            }

            // --- Variables de Configuración ---
            string nombreProducto = txtCode.Text; // Obtener de un TextBox
            string carpetaDestino = @"C:\"; // Asegúrate de que esta carpeta exista

            // 1. Generar un nombre de archivo único para evitar colisiones
            string fileName = Path.GetFileName(imagePath);
            string newFileName = Guid.NewGuid().ToString() + Path.GetExtension(imagePath);

            // 2. Definir la ruta completa donde se guardará el archivo
            string fullPathDestino = Path.Combine(carpetaDestino, newFileName);

            // 3. Ruta que se guardará en la base de datos (puede ser relativa o absoluta)
            string rutaADb = newFileName; // Guardamos solo el nombre del archivo si la carpeta es conocida
            // Uso de la sentencia 'using' para asegurar que los objetos de conexión se cierren y se liberen
            using (SqlConnection connection = new SqlConnection(connectionString))
            {

                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    // 1. Agregar Parámetros (¡Esto es vital para la seguridad!)
                    // Mapea las variables de C# a los placeholders SQL
                    command.Parameters.AddWithValue("@Code_Product", txtCode.Text);
                    command.Parameters.AddWithValue("@Description", txtDescription.Text);
                    command.Parameters.AddWithValue("@Observation", txtObservations.Text);
                    command.Parameters.AddWithValue("@Zone", txtZone.Text);
                    command.Parameters.AddWithValue("@Price", txtPrice.Text);
                    command.Parameters.AddWithValue("@Quantity", txtQuantity.Text);
                    command.Parameters.AddWithValue("@Image", fileName);
                    command.Parameters.AddWithValue("@Status", 1);
                    command.Parameters.AddWithValue("@Created_By", 1);
                    command.Parameters.AddWithValue("@Created_At", DateTime.Now);
                    command.Parameters.AddWithValue("@Updated_By", 1);
                    command.Parameters.AddWithValue("@Updated_At", DateTime.Now);

                    try
                    {
                        // 2. Abrir la conexión
                        connection.Open();

                        // 3. Ejecutar la consulta (ExecuteNonQuery se usa para INSERT, UPDATE o DELETE)
                        int rowsAffected = command.ExecuteNonQuery();
                        // Mostrar un mensaje de éxito
                        MessageBox.Show($"Datos guardados correctamente. Filas afectadas: {rowsAffected}");
                    }
                    catch (Exception ex)
                    {
                        // Manejo de errores de conexión o de consulta
                        MessageBox.Show("Error al guardar los datos: " + ex.Message);
                    }
                } // El SqlCommand se destruye aquí
            } // El SqlConnection se cierra y se destruye aquí
        }


        private void button2_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            // Filtros para asegurar que solo se seleccionen archivos de imagen
            openFileDialog.Filter = "Archivos de Imagen|*.jpg;*.jpeg;*.png;*.gif|Todos los archivos|*.*";
            openFileDialog.Title = "Seleccionar Imagen";

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                // Almacena la ruta del archivo seleccionado
                imagePath = openFileDialog.FileName;
                //Opcional: Mostrar la imagen en un PictureBox (supuesto: pbImagen)
                ptbxImage.Image = Image.FromFile(imagePath);

            }

        }

        private void button3_Click(object sender, EventArgs e)
        {
            // Llamar al método de búsqueda cuando se presiona el botón
            SearchProductByCode(txtCode.Text.Trim());
        }

        public DataTable ObtenerProductosConRutas()
        {
            DataTable dt = new DataTable();
            string query = "SELECT Id_Product, Code_Product, Description, Observation, Zone, Quantity, Image FROM Products";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    try
                    {
                        connection.Open();
                        SqlDataAdapter adapter = new SqlDataAdapter(command);
                        adapter.Fill(dt);
                    }
                    catch (Exception ex)
                    {
                        // Manejar errores de conexión o consulta
                        MessageBox.Show("Error al conectar o consultar la base de datos: " + ex.Message);
                    }
                }
            }
            return dt;
        }

        private void CargarDatosEnGrid()
        {
            // 1. Obtener la tabla de productos
            DataTable productos = ObtenerProductosConRutas();
            dataGridView1.Columns.Clear();
            // 2. Configurar el DataGridView
            dataGridView1.AutoGenerateColumns = false;

            // --- AÑADIR ESTE CÓDIGO PARA AUMENTAR EL TAMAÑO DE LAS FILAS ---
            dataGridView1.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None; // Desactivar autoajuste
            dataGridView1.RowTemplate.Height = 100; // <-- Define la altura de cada fila (Ejemplo: 200 píxeles)

            dataGridView1.Columns.Add("Id_Product", "ID");
            dataGridView1.Columns.Add("Code", "Código");
            dataGridView1.Columns.Add("Description", "Descripcción");
            dataGridView1.Columns.Add("Observation", "Observación");
            dataGridView1.Columns.Add("Zone", "Zona");
            dataGridView1.Columns.Add("Quantity", "Cantidad");

            dataGridView1.Columns["Id_Product"].DataPropertyName = "Id_Product";
            dataGridView1.Columns["Code"].DataPropertyName = "Code_Product";
            dataGridView1.Columns["Description"].DataPropertyName = "Description";
            dataGridView1.Columns["Observation"].DataPropertyName = "Observation";
            dataGridView1.Columns["Zone"].DataPropertyName = "Zone";
            dataGridView1.Columns["Quantity"].DataPropertyName = "Quantity";

            // Agregar la columna de imagen
            DataGridViewImageColumn imgColumna = new DataGridViewImageColumn();
            imgColumna.Name = "ProductImage";
            imgColumna.HeaderText = "Imagen";
            imgColumna.ImageLayout = DataGridViewImageCellLayout.Zoom; // Para que se ajuste
            dataGridView1.Columns.Add(imgColumna);
            dataGridView1.Columns["ProductImage"].Width = 100; // <-- Define el ancho de la columna de imagen

            // 3. Llenar el DataGridView y procesar las imágenes
            dataGridView1.DataSource = productos;

            // Recorrer las filas del DataTable y asignar la imagen procesada
            foreach (DataRow fila in productos.Rows)
            {
                Image img = ObtenerImagenParaFila(fila);

                // Buscar la fila correspondiente en el DataGridView
                // Asumiendo que el índice es el mismo después de asignar el DataSource
                int rowIndex = productos.Rows.IndexOf(fila);

                if (rowIndex >= 0 && rowIndex < dataGridView1.Rows.Count)
                {
                    // Asignar la imagen a la celda de la columna "ProductImage"
                    dataGridView1.Rows[rowIndex].Cells["ProductImage"].Value = img;
                }
            }
            // --- LÍNEA CLAVE PARA QUITAR LA FILA VACÍA ---
            dataGridView1.AllowUserToAddRows = false; // <-- Esto quita la última fila vacía
            dataGridView1.AutoGenerateColumns = false;
        }

        // Esta función procesa una fila y devuelve la imagen lista para mostrar
        public Image ObtenerImagenParaFila(DataRow fila)
        {
           string RutaBaseImagenes = @"C:\"; // Tu ruta base
           string nombreImagen = fila["Image"]?.ToString();

            // 1. Verifica si el campo 'Image' está vacío o nulo
            if (string.IsNullOrWhiteSpace(nombreImagen))
            {
                // Muestra "No imagen" si el campo está vacío
                return CrearImagenDeTexto("NO IMAGEN");
            }

            // 2. Construye la ruta completa del archivo
            string rutaCompleta = Path.Combine(RutaBaseImagenes, nombreImagen);

            // 3. Verifica si el archivo realmente existe en el disco
            if (File.Exists(rutaCompleta))
            {
                try
                {
                    // Carga la imagen de forma segura (copiándola a un MemoryStream)
                    // Esto es crucial para liberar el archivo original inmediatamente.
                    using (var stream = new MemoryStream(File.ReadAllBytes(rutaCompleta)))
                    {
                        return Image.FromStream(stream);
                    }
                }
                catch (Exception)
                {
                    // Muestra "Error al cargar" si el archivo existe pero no es válido (corrupto, formato incorrecto, etc.)
                    return CrearImagenDeTexto("ERROR AL CARGAR");
                }
            }
            else
            {
                // Muestra "No imagen" si el archivo no se encontró en la ruta especificada
                return CrearImagenDeTexto("NO IMAGEN");
            }
        }

        private Image CrearImagenDeTexto(string texto)
        {
            // Define un tamaño más grande para la imagen de sustitución (Ejemplo: 250x200 píxeles)
            Bitmap bmp = new Bitmap(250, 200); // <-- ¡CAMBIA ESTOS VALORES!
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.LightGray);
                Font font = new Font("Arial", 14, FontStyle.Bold); // También puedes hacer la fuente más grande
                StringFormat sf = new StringFormat();
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                Rectangle rect = new Rectangle(0, 0, 250, 200); // Coincidir con el tamaño del Bitmap
                g.DrawString(texto, font, Brushes.Black, rect, sf);
            }
            return bmp;
        }


        private void dataGridView1_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            // Revisamos que sea un error de formato en la columna 'Image'
            if (dataGridView1.Columns[e.ColumnIndex].Name == "Image")
            {
                // Silenciamos la excepción, ya que el CellFormatting se encargará de mostrarla correctamente
                e.ThrowException = false;
            }
            e.ThrowException = true;
        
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

        private void dataGridView1_CellFormatting_1(object sender, DataGridViewCellFormattingEventArgs e)
        {
            const string COLUMNA_VISUAL_FOTO = "ColumnaFoto";
            const string COLUMNA_DATOS_RUTA = "Image";

            // 1. Verificar si estamos en la columna de imagen y no en el encabezado
            if (dataGridView1.Columns[e.ColumnIndex].Name == COLUMNA_VISUAL_FOTO && e.RowIndex >= 0)
            {
                // 2. Obtener el valor de la celda de ruta (la columna oculta "Image" de SQL)
                object valorCeldaRuta = dataGridView1.Rows[e.RowIndex].Cells[COLUMNA_DATOS_RUTA].Value;

                // 3. Manejar campos NULOS o VACÍOS
                if (valorCeldaRuta != null && valorCeldaRuta != DBNull.Value && !string.IsNullOrWhiteSpace(valorCeldaRuta.ToString()))
                {
                    string nombreArchivo = valorCeldaRuta.ToString().Trim();
                    // 4. Crear la ruta completa combinando la base y el nombre del archivo
                    string rutaCompleta = Path.Combine(@"C:\", nombreArchivo);

                    // 5. Intentar cargar la imagen si el archivo existe
                    if (File.Exists(rutaCompleta))
                    {
                        try
                        {
                            // Usar Image.FromFile y luego crear un Bitmap para liberar el archivo inmediatamente
                            using (Image imgFromFile = Image.FromFile(rutaCompleta))
                            {
                                e.Value = new Bitmap(imgFromFile); // Asignar la imagen a la celda
                            }
                            e.FormattingApplied = true;
                        }
                        catch (Exception)
                        {
                            // En caso de error de lectura
                            e.Value = null;
                            e.FormattingApplied = true;
                        }
                    }
                    else
                    {
                        // El archivo no se encontró en C:\
                        e.Value = null;
                        e.FormattingApplied = true;
                    }
                }
                else
                {
                    // El campo de la base de datos está vacío (NULL o "")
                    e.Value = null;
                    e.FormattingApplied = true;
                }
            }
        }

        private void pictureBox4_Click(object sender, EventArgs e)
        {
            Dashboard F3 = new Dashboard(ID, name);
            F3.Show();
            this.Hide();
            // Mostrar el siguiente formulario
        }

        private void button4_Click(object sender, EventArgs e)
        {

        }

        // Este método es una versión adaptada de ObtenerImagenParaFila, pero
        // simplificado para cargar una única imagen en un control PictureBox.
        public Image ObtenerImagenParaControl(string nombreImagen, string RutaBaseImagenes)
        {
            // 1. Verifica si el campo 'Image' está vacío o nulo
            if (string.IsNullOrWhiteSpace(nombreImagen))
            {
                return CrearImagenDeTexto("NO IMAGEN");
            }

            // 2. Construye la ruta completa del archivo
            string rutaCompleta = Path.Combine(RutaBaseImagenes, nombreImagen);

            // 3. Verifica si el archivo realmente existe en el disco
            if (File.Exists(rutaCompleta))
            {
                try
                {
                    // Carga la imagen de forma segura usando un MemoryStream
                    using (var stream = new MemoryStream(File.ReadAllBytes(rutaCompleta)))
                    {
                        return Image.FromStream(stream);
                    }
                }
                catch (Exception)
                {
                    // Muestra "Error al cargar" si el archivo existe pero no es válido
                    return CrearImagenDeTexto("ERROR AL CARGAR");
                }
            }
            else
            {
                // Muestra "No imagen" si el archivo no se encontró en la ruta especificada
                return CrearImagenDeTexto("NO IMAGEN");
            }
        }

        private void SearchProductByCode(string productCode)
        {
            if (string.IsNullOrWhiteSpace(productCode))
            {
                MessageBox.Show("Por favor, ingrese un código de producto para buscar.", "Advertencia", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Consulta SQL con PARÁMETROS: Selecciona los campos necesarios y filtra por Code_Product
            string query = "SELECT Zone, Quantity, Price, Image FROM Products WHERE Code_Product = @Code_Product";

            // Ruta base para cargar la imagen
            string RutaBaseImagenes = @"C:\";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    // Parámetros para evitar inyección SQL
                    command.Parameters.AddWithValue("@Code_Product", productCode);

                    try
                    {
                        connection.Open();

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // 1. Producto Encontrado: Asignar valores a los TextBox
                                txtZone.Text = reader["Zone"].ToString();
                                txtQuantity.Text = reader["Quantity"].ToString();
                                txtPrice.Text = reader["Price"].ToString();

                                // 2. Cargar y mostrar la imagen
                                string nombreImagen = reader["Image"]?.ToString();

                                // Llamamos a tu función existente para manejar la carga segura de la imagen
                                Image img = ObtenerImagenParaControl(nombreImagen, RutaBaseImagenes);
                                ptbxImage.Image = img;

                                MessageBox.Show($"Producto con código '{productCode}' cargado correctamente.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                // Producto NO encontrado
                                MessageBox.Show($"No se encontró ningún producto con el código '{productCode}'.", "Búsqueda Fallida", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);

                                // Limpiar los campos si no se encuentra el producto
                                txtZone.Clear();
                                txtQuantity.Clear();
                                txtPrice.Clear();
                                ptbxImage.Image = null; // O establecer una imagen de "No encontrado"
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error al buscar el producto: " + ex.Message, "Error de Base de Datos", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void txtCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            // 1. Detección de la tecla ENTER enviada por el escáner.
            if (e.KeyChar == (char)Keys.Return)
            {
                e.Handled = true;

                string codigoEscaneado = txtCode.Text;

                // ⭐️ LLAMADA CLAVE: Ejecuta la búsqueda al presionar Enter
                SearchProductByCode(codigoEscaneado);

                // 5. Borra el contenido del TextBox para el siguiente escaneo (Opcional, pero recomendado)
                // txtCode.Clear(); 

                // 6. Mantiene el foco en el TextBox.
                txtCode.Focus();
            }
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void LoadSales()
        {
            //Consulta SQL para seleccionar los datos que quieres mostrar
            string sqlQuery = "SELECT DV.ID_Sale AS Numero_Venta,\r\nSP.Name_Supplier AS Proveedor," +
                "\r\n(SELECT DESCRIPTION FROM Suppliers WHERE Code_Supplier = DV.Code_Supplier) AS Producto, \r\nDV.Sale_Quantity AS Cantidad,\r\nDV.Sold_Unit_Price AS Precio_Unitario,\r\nDV.Discount_Percentage AS Descuento_Porcentaje,\r\nDV.Subtotal,\r\nS.TotalGeneral,\r\nS.Date_Sale AS Fecha\r\nFROM DetalleVenta AS DV \r\nINNER JOIN SALES AS S ON DV.ID_Sale = S.ID_Sale\r\nINNER JOIN Suppliers AS SP ON DV.Id_Supplier = SP.Id_Supplier";

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(sqlQuery, connection))
                {
                    try
                    {
                        connection.Open();

                        // Usamos un SqlDataAdapter para llenar un DataTable
                        SqlDataAdapter adapter = new SqlDataAdapter(command);
                        DataTable dtUsers = new DataTable();
                        adapter.Fill(dtUsers);

                        //Asignar los datos
                        dataGridView2.DataSource = dtUsers;

                        //Cambiar los nombres de los encabezados manualmente
                        dataGridView2.Columns["Numero_Venta"].HeaderText = "Num Venta";
                        dataGridView2.Columns["Proveedor"].HeaderText = "Proveedor";
                        dataGridView2.Columns["Producto"].HeaderText = "Producto";
                        dataGridView2.Columns["Cantidad"].HeaderText = "Cantidad";
                        dataGridView2.Columns["Precio_Unitario"].HeaderText = "Precio Unitario";
                        dataGridView2.Columns["Descuento_Porcentaje"].HeaderText = "Descuento %";
                        dataGridView2.Columns["Subtotal"].HeaderText = "Subtotal";
                        dataGridView2.Columns["TotalGeneral"].HeaderText = "Total General";
                        dataGridView2.Columns["Fecha"].HeaderText = "Fecha";




                        //// Opcional: Ocultar columnas que no quieres que el usuario vea (como la contraseña)
                        //if (dataGridView2.Columns.Contains("Password"))
                        //{
                        //    dataGridView2.Columns["Password"].Visible = false;
                        //}

                        // Asignar el DataTable como fuente de datos del DataGridView
                        dataGridView2.DataSource = dtUsers;

                        // Opcional: Ajustar el estilo de las columnas
                        dataGridView2.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);

                    }
                    catch (SqlException ex)
                    {
                        // Manejo de errores de la base de datos
                        MessageBox.Show($"Error al cargar los datos: {ex.Message}", "Error de Conexión", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    catch (Exception ex)
                    {
                        // Manejo de otros errores
                        MessageBox.Show($"Error inesperado: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);

                    }
                }
            }
        }
    }
}
