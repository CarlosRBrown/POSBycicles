using Data;
using Microsoft.VisualBasic.ApplicationServices;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;

namespace LoginC
{
    public partial class Dashboard : Form
    {
        //Variables Globales
        public int ID;//Variable del ID del usuario que accede al sistema 
        public string name;//Variable del nombre del usuario que accede al sitema
        private string connectionString;//Variable para la cadena de conexion hacia DB

        public Dashboard(int userId, string username)
        {
            InitializeComponent();

            //Hacer zoom imagenes
			pictureBox1.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
			pictureBox1.SizeMode = PictureBoxSizeMode.Zoom; // O 

			pictureBox2.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
			pictureBox2.SizeMode = PictureBoxSizeMode.Zoom; // O 

			pictureBox3.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
			pictureBox3.SizeMode = PictureBoxSizeMode.Zoom; // O 

			pictureBox5.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
			pictureBox5.SizeMode = PictureBoxSizeMode.Zoom; // O 

            pictureBox6.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            pictureBox6.SizeMode = PictureBoxSizeMode.Zoom; // O 

            //PASAR LAS VARIABLES A LOS LABELS
            label3.Text = username;
            ID = userId; name = username;

            //INICIALIZAR LOS LABELS VACIOS
            label2.Text = "";
            label4.Text = "";
            label5.Text = "";
            label6.Text = "";
            label7.Text = "";

            //Acceder al metodo de conexion de DB de la clase Connection
            Connection conexionDB = new Connection();
            connectionString = conexionDB.cadena_conexion();

            CheckLowStock();
        }


        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void tableLayoutPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pictureBox3_Click(object sender, EventArgs e)
        {
			RegistersSales F3 = new RegistersSales(ID, name);
			F3.Show();
			this.Hide();
			// Mostrar el siguiente formulario
		}

        private void label4_Click(object sender, EventArgs e)
        {
            
        }

        private void pictureBox3_MouseEnter(object sender, EventArgs e)
        {
			label2.Text = "REGISTRO";
		}

        private void pictureBox3_MouseLeave(object sender, EventArgs e)
        {
			label2.Text = "";
		}

        private void pictureBox2_MouseEnter(object sender, EventArgs e)
        {
			label7.Text = "USUARIOS";
		}

        private void pictureBox2_MouseLeave(object sender, EventArgs e)
        {
			label7.Text = "";
		}

        private void pictureBox1_MouseEnter(object sender, EventArgs e)
        {
			label4.Text = "VENTAS";
		}

        private void pictureBox1_MouseLeave(object sender, EventArgs e)
        {
			label4.Text = "";
		}

        private void Dashboard_Load(object sender, EventArgs e)
        {
           
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            Sales F3 = new Sales(ID, name);
            F3.Show();
            this.Hide();
            // Mostrar el siguiente formulario
        }

        private void pictureBox5_MouseEnter(object sender, EventArgs e)
        {
			label5.Text = "CODIGO BARRAS";
		}

        private void pictureBox5_MouseLeave(object sender, EventArgs e)
        {
			label5.Text = "";
		}

        private void pictureBox2_Click(object sender, EventArgs e)
        {
			Users F3 = new Users(ID, name);
			F3.Show();
			this.Hide();
			// Mostrar el siguiente formulario
		}

        private void pictureBox6_Click(object sender, EventArgs e)
        {
            Suppliers F3 = new Suppliers(ID, name);
            F3.Show();
            this.Hide();
            // Mostrar el siguiente formulario
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void pictureBox6_MouseEnter(object sender, EventArgs e)
        {
            label6.Text = "PRODUCTOS";
        }

        private void pictureBox6_MouseLeave(object sender, EventArgs e)
        {
            label6.Text = "";
        }

        // Notificar cuando exista poco material en Stock (Usando ToolTip)
        public void CheckLowStock()
        {
            // *** 1. Configuración de la Conexión y la Consulta ***
            // (La consulta SQL permanece igual)
            string sqlQuery = "SELECT Description, Quantity FROM Suppliers WHERE Quantity < 10";

            // *** 2. Ejecutar la Consulta y Procesar los Resultados ***
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand command = new SqlCommand(sqlQuery, connection))
                {
                    try
                    {
                        connection.Open();

                        System.Text.StringBuilder lowStockMessage = new System.Text.StringBuilder();
                        int lowStockCount = 0;

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                // Usar "Description" para el nombre del producto/suministro
                                string itemName = reader["Description"].ToString();
                                int quantity = Convert.ToInt32(reader["Quantity"]);

                                // Añadir la información al mensaje del ToolTip
                                // Usamos un formato conciso para el ToolTip
                                lowStockMessage.AppendLine($"* {itemName} --- Stock: {quantity}");
                                lowStockCount++;
                            }
                        }

                        // *** 3. Configurar el ToolTip y el Icono de Alerta ***

                        if (lowStockCount > 0)
                        {
                            // Hay productos bajos de stock

                            // 3.1. Construir el mensaje completo para el ToolTip
                            lowStockMessage.Insert(0, $"⚠️ ¡{lowStockCount} Producto(s) Bajo Stock! ⚠️\n");

                            // 3.2. Asignar el mensaje al ToolTip para el control pbAlertIcon
                            // Asumimos que 'toolTip1' es el componente ToolTip
                            // Asumimos que 'pbAlertIcon' es el control (ej. PictureBox) que dispara el mensaje
                            toolTip2.SetToolTip(pictureBox9, lowStockMessage.ToString());

                            // 3.3. Hacer visible el control de alerta (ej. si es un PictureBox de advertencia)
                            pictureBox9.Visible = true;

                            // Opcional: Si quieres mantener el lblAlert, puedes darle una indicación corta:
                            // lblAlert.Text = "Stock Bajo. Pase el cursor sobre el icono ⚠️";
                        }
                        else
                        {
                            // No hay productos bajos de stock

                            // Limpiar el ToolTip y ocultar el icono de alerta
                            //toolTip2.SetToolTip(pictureBox9, "✅ Stock Ok.");
                            pictureBox9.Visible = false;

                            // Opcional: Limpiar el lblAlert (si se sigue usando)
                            // lblAlert.Text = "✅ No hay alertas de bajo stock.";
                        }

                        // Aseguramos que el antiguo lblAlert (si lo usabas para el mensaje largo) se vacíe o use para el status.
                        //lblAlert.Text = lowStockCount > 0 ? $"⚠️Stock Bajo ({lowStockCount})" : "✅ No hay alertas de bajo stock.";
                        lblAlert.Text = lowStockCount > 0 ? $"⚠️Stock Bajo ({lowStockCount})": " ";


                    }
                    catch (Exception ex)
                    {
                        // Manejo de errores de conexión o consulta
                        toolTip2.SetToolTip(pictureBox9, $"❌ Error DB: {ex.Message}");
                        pictureBox9.Visible = true;
                        lblAlert.Text = "❌ Error al consultar la DB.";
                    }
                }
            }
        }

        private void pictureBox10_Click(object sender, EventArgs e)
        {
            // Pregunta de confirmación al usuario
            var result = MessageBox.Show("¿Desea cerrar sesión?", "Confirmar cierre de sesión", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    // Abrir el formulario de Login y cerrar este Dashboard
                    Login loginForm = new Login();
                    loginForm.Show();

                    // Cerrar el Dashboard actual para liberar recursos.
                    this.Close();
                }
                catch (Exception ex)
                {
                    // Mostrar error si no se pudo abrir el formulario de Login
                    MessageBox.Show("No se pudo abrir el formulario de Login: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            // Si el usuario elige 'No' no se hace nada y se manti
        }
    }
}
