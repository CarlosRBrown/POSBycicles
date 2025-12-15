using Data;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.ToolBar;

namespace LoginC
{
    public partial class Suppliers : Form
    {
        //Variables Globales
        public int ID;//Variable del ID del usuario que accede al sistema 
        public string name;//Variable del nombre del usuario que accede al sitema
        private string connectionString;//Variable para la cadena de conexion hacia DB
        private const string PlaceholderText = "🔍 Buscar..."; // Usamos el símbolo de la lupa directamente
        private DataTable dataTable = new DataTable();
        private string imagePath = null;// Variable global para almacenar la ruta
        private bool isPlaceholderActive = true;// Variable de clase para rastrear el estado del placeholder
        private static Image NoImagePlaceholder;
        public Suppliers(int userId, string username)
        {
            InitializeComponent();
            this.Load += Suppliers_Load;

            // 1. Inicializar el Placeholder al cargar el formulario
            txtSearch.Text = PlaceholderText;
            txtSearch.ForeColor = Color.Gray;
            // 2. Asignar los manejadores de eventos (si no lo hiciste en el diseñador)
            txtSearch.Enter += txtSearch_Enter;
            txtSearch.Leave += txtSearch_Leave;

             // 1. Recopilar y validar los datos de los controles
            Connection conexionDB = new Connection();
            connectionString = conexionDB.cadena_conexion();

            // 2. Ahora loadData() puede usar connectionString
            loadData();

            // El evento de carga solo se usará para llenar el ListBox si lo deseas
            this.Load += Suppliers_Load;

            ID = userId; name = username;

            // Configuración básica para simular un TextArea
            txtDescription.Multiline = true;
            txtDescription.ScrollBars = ScrollBars.Vertical; // Añade barra de desplazamiento
            txtDescription.AcceptsReturn = true;            // Permite usar la tecla 'Enter'
            txtDescription.Size = new System.Drawing.Size(400, 200); // Tamaño grande

            dataGridView1.DataError += new DataGridViewDataErrorEventHandler(dataGridView1_DataError);

            // 🌟 Cargar la imagen de reemplazo UNA SOLA VEZ
            try
            {
                // Reemplaza con la ruta a tu imagen (o usa Resources.NoImage si lo añades a recursos)
                NoImagePlaceholder = Image.FromFile("C:\\Users\\Admin\\Downloads\\descarga.png");
                // Si usas un recurso de tu proyecto, sería: 
                // NoImagePlaceholder = Properties.Resources.NoImage;
            }
            catch
            {
                // Si no se encuentra, usamos una imagen por defecto o la dejamos nula.
                NoImagePlaceholder = new Bitmap(1, 1); // Crea una imagen mínima para evitar errores
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            // 1. Recopilar y validar los datos de los controles
            string codeSupplier = txtCode.Text.Trim();
            string nameSupplier = txtName.Text.Trim();
            string description = txtDescription.Text.Trim();

            // Validación de campos numéricos (Price y Quantity)
            if (!decimal.TryParse(txtPrice.Text, out decimal price))
            {
                MessageBox.Show("El Precio debe ser un valor numérico válido.", "Error de Validación", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (!int.TryParse(txtQuantity.Text, out int quantity))
            {
                MessageBox.Show("La Cantidad debe ser un número entero válido.", "Error de Validación", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (!decimal.TryParse(txtPrice.Text, out decimal cantidadBase))
            {
                MessageBox.Show("Por favor, ingrese un valor numérico válido en la cantidad base.", "Error de Entrada", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtPrice.Focus();
                return;
            }

            // 2. Obtener el porcentaje de IVA seleccionado
            if (lblIva.SelectedItem == null)
            {
                MessageBox.Show("Por favor, seleccione un porcentaje de IVA.", "Error de Selección", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // El valor seleccionado es un string (ej: "16"). Intentamos convertirlo a decimal.
            string ivaString = lblIva.SelectedItem.ToString();
            if (!decimal.TryParse(ivaString, out decimal ivaPorcentaje))
            {
                MessageBox.Show("Error al leer el porcentaje de IVA.", "Error Interno", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 3. Convertir el porcentaje a factor decimal (ej: 16 -> 0.16)
            decimal factorIva = ivaPorcentaje / 100m;

            // 4. Calcular el monto del IVA
            decimal montoIva = cantidadBase * factorIva;

            // 5. Calcular el total (Cantidad Base + Monto IVA)
            decimal totalFinal = cantidadBase + montoIva;

            // 2. Establecer valores automáticos (asumiendo lógica básica)
            int status = 1; // Por defecto: Activo
            int createdBy = 1; // ID del usuario actual (debería venir de la sesión)
            int updatedBy = 1;
            DateTime createdAt = DateTime.Now;
            DateTime updatedAt = DateTime.Now;

            DialogResult resultado = MessageBox.Show(
            "Se ha calculado el IVA inicial. ¿Desea aplicar un IVA adicional antes de guardar?",
            "Confirmación de IVA",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question
            );

            // 3. Flujo de Control
            if (resultado == DialogResult.Yes)
            {

                if (resultado == DialogResult.Yes)
                {
                    FormIva formAdicional = new FormIva();

                    // PASAR LOS DATOS BÁSICOS
                    formAdicional.CodeSupplier = codeSupplier;
                    formAdicional.NameSupplier = nameSupplier;
                    formAdicional.Description = description;
                    formAdicional.TotalBase = totalFinal;
                    formAdicional.Quantity = quantity;


                    // **PASAR LA FUNCIÓN DE GUARDADO
                    // La expresión lambda captura las variables del scope (createdBy, createdAt, updatedBy) y solo recibe las variables actualizadas (total) y las básicas desde FormIva.
                    // Firmamos el delegado para los parámetros que **FormIva le devolverá/proporcionará** // (code, name, desc, total, qty, status, createdBy, updatedBy)
                    formAdicional.GuardarEnDBDelegate = (code, name, desc, total, qty, stat, cBy, uBy) =>
                    {
                        // La expresión lambda llama a tu función original, añadiendo las fechas  que FormIva no tiene.
                        return GuardarProveedorEnDB(code, name, desc, total, qty, stat, cBy, createdAt, uBy);
                    };

                    formAdicional.ShowDialog();
                }
            }
            else if(resultado == DialogResult.No) 
                {
                // 3. Llamar a la función que ejecuta la inserción SQL
                bool exito = GuardarProveedorEnDB(codeSupplier, nameSupplier, description, totalFinal, quantity, status, createdBy, createdAt, updatedBy);
                MessageBox.Show("Datos guardados exitosamente con IVA inicial.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
                StyleDataGridView();
            }
        }

        public bool GuardarProveedorEnDB(string code, string name, string desc, decimal totalFinal, int qty,int status, int createdBy, DateTime createdAt, int updatedBy)
        {
            // Consulta SQL con parámetros para evitar la inyección SQL (SIEMPRE usar parámetros)
            string query = @"INSERT INTO Suppliers ( Code_Supplier, Name_Supplier, Description, Price, Quantity,  Status, Created_By, Created_At, Updated_By,Updated_At, Image) VALUES ( @Code, @Name, @Desc, @Price, @Quantity,  @Status, @CreatedBy, @CreatedAt, @Updated_By, @Updated_At, @Image);";

            string carpetaDestino = @"C:\"; // Asegúrate de que esta carpeta exista

            // 1. Generar un nombre de archivo único para evitar colisiones
            string fileName = Path.GetFileName(imagePath);
            string newFileName = Guid.NewGuid().ToString() + Path.GetExtension(imagePath);

            // 2. Definir la ruta completa donde se guardará el archivo
            string fullPathDestino = Path.Combine(carpetaDestino, newFileName);

            // 3. Ruta que se guardará en la base de datos (puede ser relativa o absoluta)
            string rutaADb = newFileName; // Guardamos solo el nombre del archivo si la carpeta es conocida

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    // Definición de los parámetros
                    command.Parameters.AddWithValue("@Code", code);
                    command.Parameters.AddWithValue("@Name", name);
                    command.Parameters.AddWithValue("@Desc", desc);
                    // Asegúrate de que los tipos coincidan con la DB (DECIMAL(10,2))
                    command.Parameters.AddWithValue("@Price", totalFinal);
                    command.Parameters.AddWithValue("@Quantity", qty);
                    command.Parameters.AddWithValue("@Status", 1);
                    command.Parameters.AddWithValue("@CreatedBy", createdBy);
                    command.Parameters.AddWithValue("@CreatedAt", createdAt);
                    command.Parameters.AddWithValue("@Updated_By", updatedBy);
                    command.Parameters.AddWithValue("@Updated_At", createdAt);
                    command.Parameters.AddWithValue("@Image", fileName);
                    try
                    {
                        connection.Open();
                        int rowsAffected = command.ExecuteNonQuery();
                        loadData();
                        return rowsAffected > 0; // Retorna true si se insertó al menos una fila

                    }
                    catch (Exception ex)
                    {
                        // Muestra un mensaje de error si la inserción falla
                        MessageBox.Show($"Error al guardar el proveedor: {ex.Message}", "Error de Base de Datos", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return false;
                    }
                }
            }

        }
   
        private void Suppliers_Load(object sender, EventArgs e)
        {
            // 3 Llenar ListBox del numero 1 al 100
            for (int i = 1; i <= 100; i++)
            {
                lblIva.Items.Add(i);
            }
            StyleDataGridView();


        }

        public void StyleDataGridView()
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



            // 🌟 CLAVE PARA TAMAÑO: Altura y Modo de Columnas/Filas 🌟

            // **Ajuste de Altura de Fila (100 píxeles)**
            dataGridView1.RowTemplate.Height = 200; // ¡Fija la altura de la fila!

            // **Ajuste de Ancho de Columna**
            // Para que el ancho de columna de 100 píxeles en loadData() funcione, 
            // debes usar DataGridViewAutoSizeColumnsMode.None o .DisplayedCells.
            // Usaremos None para un control total (luego puedes usar .AllCellsExceptHeaders)
            dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            // Esto asegura que la fila se ajuste a la altura definida (100)
            dataGridView1.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
        }
        //Metodo para cargar datos de SQL al DataGridView
        public void loadData()
        {
            //// 1. Modificar la consulta SQL para incluir la columna de imagen
            //// ¡Asegúrate de que 'Image' es el nombre correcto de la columna en tu tabla!
            //string query = "SELECT Id_Supplier, Code_Supplier, Name_Supplier, Description, Price, Quantity, Created_At, Image FROM Suppliers";

            //// Ruta base donde se encuentran las imágenes
            //string imageBasePath = "C:/"; // La ruta que especificaste

            //// Usamos bloques 'using' para asegurar que la conexión y el comando se cierren y se eliminen correctamente.
            //try
            //{
            //    using (SqlConnection connection = new SqlConnection(connectionString))
            //    {
            //        connection.Open();

            //        using (SqlDataAdapter adapter = new SqlDataAdapter(query, connection))
            //        {
            //            dataTable.Clear();
            //            // Llenamos el dataTable con todos los datos, incluyendo el nombre del archivo de imagen
            //            adapter.Fill(dataTable);

            //            // --- INICIO DE LA MODIFICACIÓN ---

            //            // 2. Crear la nueva columna en el DataTable que contendrá la imagen cargada
            //            if (!dataTable.Columns.Contains("Loaded_Image_Column"))
            //            {
            //                dataTable.Columns.Add("Loaded_Image_Column", typeof(Image)); // La columna que contendrá el objeto Image
            //            }

            //            // 3. Iterar sobre las filas para cargar la imagen (Esta lógica ya estaba correcta)
            //            foreach (DataRow row in dataTable.Rows)
            //            {
            //                string imageFileName = row["Image"]?.ToString();

            //                if (!string.IsNullOrEmpty(imageFileName) && File.Exists(Path.Combine(imageBasePath, imageFileName)))
            //                {
            //                    try
            //                    {
            //                        // Cargar la imagen. Usamos un MemoryStream para liberar el archivo después de cargarlo.
            //                        Image originalImage = Image.FromFile(Path.Combine(imageBasePath, imageFileName));
            //                        using (MemoryStream ms = new MemoryStream())
            //                        {
            //                            originalImage.Save(ms, originalImage.RawFormat);
            //                            row["Loaded_Image_Column"] = Image.FromStream(ms);
            //                        }
            //                        originalImage.Dispose(); // Liberamos el recurso de archivo.
            //                    }
            //                    catch (Exception ex)
            //                    {
            //                        row["Loaded_Image_Column"] = null;
            //                        // Opcional: Loggear el error de carga de imagen para esa fila.
            //                    }
            //                }
            //                else
            //                {
            //                    // Si el campo está vacío o el archivo no existe, asignamos null,
            //                    // lo que activará el "No Imagen" en el DataGridView.
            //                    row["Loaded_Image_Column"] = null;
            //                }
            //            }

            //            // 4. Asignar el DataTable al DataGridView
            //            dataGridView1.DataSource = dataTable;
            //            dataGridView1.AllowUserToAddRows = false;

            //            // 5. Configurar las columnas del DataGridView

            //            // ... (Ocultar columna 'Image')
            //            if (dataGridView1.Columns.Contains("Image"))
            //            {
            //                dataGridView1.Columns["Image"].Visible = false;
            //            }

            //            // Configuración de la columna de imagen (¡Aquí está la clave!)
            //            if (dataGridView1.Columns.Contains("Loaded_Image_Column"))
            //            {
            //                //DataGridViewImageColumn imgCol = new DataGridViewImageColumn
            //                //{
            //                //    Name = "Image_Column_Display",
            //                //    HeaderText = "Imagen",
            //                //    DataPropertyName = "Loaded_Image_Column",

            //                //    // **IMPORTANTE para el tamaño:** Usamos 'Zoom' para que escale dentro de la celda
            //                //    ImageLayout = DataGridViewImageCellLayout.Zoom,

            //                //    // **¡ESTO YA ESTÁ CORRECTO!** Muestra "No Imagen" cuando el valor es null.
            //                //    DefaultCellStyle = { NullValue = "No Imagen" }
            //                //};

            //                //// ... (Reemplazar columna genérica)
            //                //int columnIndex = dataGridView1.Columns["Loaded_Image_Column"].Index;
            //                //dataGridView1.Columns.Remove("Loaded_Image_Column");
            //                //dataGridView1.Columns.Insert(columnIndex, imgCol);
            //                DataGridViewImageColumn imgCol = new DataGridViewImageColumn
            //                {
            //                    Name = "Image_Column_Display",
            //                    HeaderText = "Imagen",
            //                    DataPropertyName = "Loaded_Image_Column",
            //                    ImageLayout = DataGridViewImageCellLayout.Zoom,

            //                    // ¡ELIMINAR ESTA LÍNEA! Causa conflicto con CellFormatting.
            //                    // DefaultCellStyle = { NullValue = "No Imagen" } 
            //                };
            //            }

            //            dataGridView1.CellFormatting -= dataGridView1_CellFormatting; // <-- Desuscribir (por seguridad)
            //            dataGridView1.CellFormatting += dataGridView1_CellFormatting;
            //            // ... (Cambiar los nombres de los encabezados)
            //            dataGridView1.Columns["Id_Supplier"].HeaderText = "ID";
            //            dataGridView1.Columns["Code_Supplier"].HeaderText = "Codigo";
            //            dataGridView1.Columns["Name_Supplier"].HeaderText = "Proveedor";
            //            dataGridView1.Columns["Description"].HeaderText = "Descripción";
            //            dataGridView1.Columns["Price"].HeaderText = "Precio";
            //            dataGridView1.Columns["Quantity"].HeaderText = "Cantidad";
            //            dataGridView1.Columns["Created_At"].HeaderText = "Fecha Creación";

            //            // 🌟 CLAVE PARA IMÁGENES GRANDES: Aumentar la altura de las filas 🌟
            //            // Descomenta la línea que te permite establecer una altura de fila fija y grande.
            //            // 100 píxeles es un buen punto de partida, ajústalo según necesites.
            //            dataGridView1.RowTemplate.Height = 100; // ¡MODIFICA ESTE VALOR!


            //            // Opcional: Asegurarse de que el DataGridView use la altura del RowTemplate
            //            dataGridView1.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            //            // Si la quieres automática pero grande (depende de la configuración de AutoSizeRowsMode anterior):
            //            dataGridView1.AutoResizeRows(DataGridViewAutoSizeRowsMode.AllCellsExceptHeaders);
            //            // --- FIN DE LA MODIFICACIÓN ---
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    // Manejo de errores
            //    MessageBox.Show("Error al cargar los datos: " + ex.Message);
            //}
            // 1. Consulta SQL y ruta base
            string query = "SELECT Id_Supplier, Code_Supplier, Name_Supplier, Description, Price, Quantity, Created_At, Image FROM Suppliers";
            string imageBasePath = "C:/"; // La ruta que especificaste
            const string IMAGE_DISPLAY_COLUMN = "Image_Column_Display";

            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    using (SqlDataAdapter adapter = new SqlDataAdapter(query, connection))
                    {
                        dataTable.Clear();
                        adapter.Fill(dataTable);

                        // 2. Crear la columna de objeto Image si no existe
                        if (!dataTable.Columns.Contains("Loaded_Image_Column"))
                        {
                            dataTable.Columns.Add("Loaded_Image_Column", typeof(Image));
                        }

                        // 3. Iterar sobre las filas para cargar la imagen (sin cambios)
                        foreach (DataRow row in dataTable.Rows)
                        {
                            string imageFileName = row["Image"]?.ToString();
                            if (!string.IsNullOrEmpty(imageFileName) && File.Exists(Path.Combine(imageBasePath, imageFileName)))
                            {
                                try
                                {
                                    // Lógica de carga con MemoryStream
                                    Image originalImage = Image.FromFile(Path.Combine(imageBasePath, imageFileName));
                                    using (MemoryStream ms = new MemoryStream())
                                    {
                                        originalImage.Save(ms, originalImage.RawFormat);
                                        row["Loaded_Image_Column"] = Image.FromStream(ms);
                                    }
                                    originalImage.Dispose();
                                }
                                catch { row["Loaded_Image_Column"] = null; }
                            }
                            else
                            {
                                // Si es nulo, se manejará en CellFormatting para mostrar la imagen "NO IMAGEN"
                                row["Loaded_Image_Column"] = null;
                            }
                        }

                        // 4. Asignar el DataTable al DataGridView
                        dataGridView1.DataSource = dataTable;

                        // 5. Configurar la columna de imagen para la visualización

                        // Ocultar la columna de texto original con el nombre del archivo
                        if (dataGridView1.Columns.Contains("Image"))
                        {
                            dataGridView1.Columns["Image"].Visible = false;
                        }

                        // 🌟 CLAVE: Creación/Actualización de la DataGridViewImageColumn
                        if (!dataGridView1.Columns.Contains(IMAGE_DISPLAY_COLUMN))
                        {
                            //// Remover la columna de objeto Image generada automáticamente
                            //if (dataGridView1.Columns.Contains("Loaded_Image_Column"))
                            //{
                            //    dataGridView1.Columns["Loaded_Image_Column"].Visible = false;

                            //    DataGridViewImageColumn imgCol = new DataGridViewImageColumn
                            //    {
                            //        Name = IMAGE_DISPLAY_COLUMN,
                            //        HeaderText = "Imagen",
                            //        DataPropertyName = "Loaded_Image_Column", // Enlaza a la columna del DataTable con el objeto Image
                            //        ImageLayout = DataGridViewImageCellLayout.Zoom, // Escalar la imagen

                            //        // 🌟 AJUSTE DE CENTRADO (para el texto de la celda de imagen)
                            //        DefaultCellStyle = { Alignment = DataGridViewContentAlignment.MiddleCenter }
                            //    };

                            //    // Añadir la columna de imagen
                            //    dataGridView1.Columns.Insert(0, imgCol); // Insertar al inicio
                            //}
                            // Remover la columna de objeto Image generada automáticamente
                            if (dataGridView1.Columns.Contains("Loaded_Image_Column"))
                            {
                                dataGridView1.Columns["Loaded_Image_Column"].Visible = false;

                                DataGridViewImageColumn imgCol = new DataGridViewImageColumn
                                {
                                    Name = IMAGE_DISPLAY_COLUMN,
                                    HeaderText = "Imagen",
                                    DataPropertyName = "Loaded_Image_Column", // Enlaza a la columna del DataTable
                                    ImageLayout = DataGridViewImageCellLayout.Zoom,
                                    DefaultCellStyle = { Alignment = DataGridViewContentAlignment.MiddleCenter }
                                };

                                // 🎯 CAMBIO CLAVE: Usa Add() en lugar de Insert(0, ...)
                                // Cuando usas .Add(), la columna se añade al final de la colección de columnas.
                                dataGridView1.Columns.Add(imgCol);
                            }

                        }

                        // 🌟 AJUSTE DE ANCHO DE COLUMNA (100 Píxeles)
                        if (dataGridView1.Columns.Contains(IMAGE_DISPLAY_COLUMN))
                        {
                            dataGridView1.Columns[IMAGE_DISPLAY_COLUMN].Width = 100; // ❗ Ancho de 100 píxeles

                            // Configurar otras columnas a un ancho fijo si AutoSizeColumnsMode.Fill no es deseado
                            dataGridView1.Columns["Id_Supplier"].Width = 50;
                            // Si usaste DataGridViewAutoSizeColumnsMode.Fill, esto solo será una sugerencia
                            // y el ancho de 100 será ignorado, ya que el modo Fill lo distribuye.
                            // Para forzar 100, debes usar AutoSizeColumnsMode.None. (Ver StyleDataGridView)

                        }

                        // ... (Renombrar encabezados)
                        dataGridView1.Columns["Id_Supplier"].HeaderText = "ID";
                        dataGridView1.Columns["Code_Supplier"].HeaderText = "Codigo";
                        dataGridView1.Columns["Name_Supplier"].HeaderText = "Proveedor";
                        dataGridView1.Columns["Description"].HeaderText = "Descripción";
                        dataGridView1.Columns["Price"].HeaderText = "Precio";
                        dataGridView1.Columns["Quantity"].HeaderText = "Cantidad";
                        dataGridView1.Columns["Created_At"].HeaderText = "Fecha Creación";

                        dataGridView1.CellFormatting -= dataGridView1_CellFormatting;
                        dataGridView1.CellFormatting += dataGridView1_CellFormatting;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al cargar los datos: " + ex.Message);
            }
        }




        //Metodo que quita el foco de todo el formulario
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            this.ActiveControl = null; // Quita el foco de cualquier control
        }

        private void btnSave_MouseEnter(object sender, EventArgs e)
        {

            btnSave.BackColor = Color.FromArgb(0, 30, 80);
            btnSave.ForeColor = Color.White;
        }

        private void btnSave_MouseLeave(object sender, EventArgs e)
        {
            btnSave.BackColor = Color.FromArgb(0, 82, 138);
            btnSave.ForeColor = Color.White;
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            Dashboard F3 = new Dashboard(ID, name);
            F3.Show();
            this.Hide();
            // Mostrar el siguiente formulario
        }

        // Cuando el usuario HACE CLIC (entra) en el TextBox
        private void txtSearch_Enter(object sender, EventArgs e)
        {
            if (txtSearch.Text == PlaceholderText)
            {
                txtSearch.Text = "";
                txtSearch.ForeColor = Color.Black; // Cambiar a color normal de texto
            }
        }

        // Cuando el usuario SALE (pierde foco) del TextBox
        private void txtSearch_Leave(object sender, EventArgs e)
        {
            //if (string.IsNullOrWhiteSpace(txtSearch.Text))
            //{
            //    txtSearch.Text = PlaceholderText;
            //    txtSearch.ForeColor = Color.Gray; // Cambiar al color del placeholder
            //}// Si el usuario sale y el campo está vacío, reactivamos el placeholder
            if (string.IsNullOrWhiteSpace(txtSearch.Text))
            {
                txtSearch.Text = PlaceholderText;
                txtSearch.ForeColor = Color.Gray;
                isPlaceholderActive = true; // El placeholder está activo de nuevo
            }
            else
            {
                // Si hay texto, no es el placeholder (esto es importante para otros escenarios)
                isPlaceholderActive = false;
            }

            // **[IMPORTANTE]**
            // Si el placeholder se activó (texto vacío al salir), 
            // forzamos el filtro a limpiarse para mostrar todos los datos.
            if (isPlaceholderActive)
            {
                // Llamamos al evento de cambio de texto, pero sabemos que 
                // va a detectar la bandera y aplicar el filtro vacío.
                txtSearch_TextChanged(sender, e);
            }
        }

        private void txtSearch_TextChanged(object sender, EventArgs e)
        {
            if (dataTable.Rows.Count == 0 || dataGridView1.DataSource == null)
            {
                return; // No hay datos para filtrar
            }

            DataView dv = dataTable.DefaultView;
            string filter = "";

            // 1. Obtener el texto de búsqueda (asumiendo que es una búsqueda real)
            string searchText = txtSearch.Text.Trim();

            // 2. **Verificación CRÍTICA:**
            // Si el texto es igual al PlaceholderText Y el color es gris,
            // significa que el usuario ha borrado el texto y el Leave event lo reintrodujo.
            // En este caso, NO debe haber filtro.
            if (searchText == PlaceholderText.Trim() && txtSearch.ForeColor == Color.Gray)
            {
                // Tratamos esto como si el texto de búsqueda estuviera vacío.
                searchText = "";
            }

            // 3. Aplicar el filtro solo si hay un texto de búsqueda real (que no sea el placeholder)
            if (!string.IsNullOrEmpty(searchText))
            {
                // El texto de búsqueda no está vacío, construimos el filtro.
                string safeSearchText = searchText.Replace("'", "''");

                // Construcción del filtro (sin cambios)
                filter = string.Format(
                    "Code_Supplier LIKE '%{0}%' OR Name_Supplier LIKE '%{0}%' OR Description LIKE '%{0}%'",
                    safeSearchText
                );
            }
            // Si searchText se estableció a "" arriba, 'filter' sigue siendo una cadena vacía ("").

            try
            {
                // 4. Aplicar el filtro (vacío o no)
                // Si 'filter' está vacío, se muestran todas las filas.
                dv.RowFilter = filter;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error al aplicar el filtro: {ex.Message}", "Error");
            }
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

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
                pictureBox2.Image = Image.FromFile(imagePath);

            }
        }

        private void dataGridView1_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            // Verifica si el error es un error de formato (FormatException)
            if (e.Exception.GetType() == typeof(FormatException))
            {
                // Verifica si la columna es la de la imagen (usando el índice o el nombre)
                // Reemplaza "Image_Column_Display" con el nombre real de tu columna de imagen
                if (dataGridView1.Columns[e.ColumnIndex].Name == "Image_Column_Display")
                {
                    // 1. Marca el error como manejado
                    e.ThrowException = false;

                    // 2. Opcional: Establece el valor de la celda como nulo para forzar el NullValue
                    dataGridView1.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = DBNull.Value;

                    // 3. Salir para que el DataGridView continúe
                    return;
                }
            }

            // Si es cualquier otro error, o si el error es en otra columna, 
            // puedes mostrar el mensaje o dejar que el sistema lo maneje.
            // MessageBox.Show("Error en la celda: " + e.Exception.Message);
        }

        private void dataGridView1_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            const string IMAGE_COLUMN_NAME = "Image_Column_Display";

            if (dataGridView1.Columns[e.ColumnIndex].Name == IMAGE_COLUMN_NAME && e.RowIndex >= 0)
            {
                // 2. Verificar si el valor cargado del DataTable es nulo (no hay imagen)
                if (e.Value == null || e.Value == DBNull.Value)
                {
                    // 🌟 CLAVE: Asignar el objeto Image de reemplazo (NoImagePlaceholder) 🌟
                    e.Value = NoImagePlaceholder;

                    // 🌟 AJUSTE: El Centrado y el ImageLayout.Zoom se manejan automáticamente
                    // por la configuración en loadData() (DefaultCellStyle = Center).

                    // No establecemos e.FormattingApplied = true; para dejar que DataGridView
                    // dibuje la imagen de reemplazo como lo haría con cualquier otra imagen.
                }
                else
                {
                    // 3. Hay imagen (e.Value es un objeto Image).
                    // No hacemos nada; dejamos que DataGridView dibuje e.Value.
                }
            }
        }

    }
}
