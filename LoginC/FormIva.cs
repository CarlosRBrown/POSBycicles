using Data;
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

namespace LoginC
{
    public partial class FormIva : Form
    {
        // Propiedades para recibir los datos del Formulario Principal
        public decimal TotalBase { get; set; }
        public decimal IvaInicialPorcentaje { get; set; }
        public string CodeSupplier { get; set; }
        public string NameSupplier { get; set; }
        public string Description { get; set; }
        public int Quantity { get; set; }

        private decimal totalActual;
        // La cadena de conexión, debe ser la misma que usas en el Formulario Principal
        public string connectionString;
        // Delegado/Función para llamar al método de guardado en el Formulario Principal
        public Func<string, string, string, decimal, int, int, int, int, bool> GuardarEnDBDelegate { get; set; }

        public FormIva()
        {
            InitializeComponent();
        }

        private void FormIva_Load(object sender, EventArgs e)
        {
            // Llenar ListBox del numero 1 al 100
            for (int i = 1; i <= 100; i++)
            {
                lblIva.Items.Add(i);
            }

            totalActual = TotalBase;
            // 1. Instanciar la clase Connection de la librería Data
            Connection conexionDB = new Connection();

            // 2. Llamar al método público para obtener la cadena de conexión
            connectionString = conexionDB.cadena_conexion();
        }

        private void button1_Click(object sender, EventArgs e)
        {

            bool continuarAplicandoIva;
            int ciclo = 0; // Contador para saber si es el primer IVA adicional o uno consecutivo

            do
            {
                continuarAplicandoIva = false;
                ciclo++;

                // 1. Validar la selección del IVA Adicional (Asume que el ListBox se llama lblIvaAdicional)
                if (lblIva.SelectedItem == null)
                {
                    MessageBox.Show($"Por favor, seleccione un porcentaje de IVA para el ciclo {ciclo}.", "Error de Selección", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    // Salimos del proceso si no hay selección
                    return;
                }

                // 2. Obtener y validar el porcentaje de IVA
                string ivaAdicionalString = lblIva.SelectedItem.ToString();
                if (!decimal.TryParse(ivaAdicionalString, out decimal ivaAdicionalPorcentaje))
                {
                    MessageBox.Show("Error al leer el porcentaje de IVA. El valor no es numérico.", "Error Interno", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // 3. Cálculo
                decimal factorIvaAdicional = ivaAdicionalPorcentaje / 100m;

                // El monto del IVA se calcula sobre el total acumulado
                decimal montoIvaAdicional = totalActual * factorIvaAdicional;
                // Acumular el nuevo total
                decimal nuevoTotalFinal = totalActual + montoIvaAdicional;

                // 4. Mostrar el resultado y preguntar por el siguiente ciclo
                DialogResult resultado = MessageBox.Show(
                    $"Ciclo {ciclo}: Se aplicó un {ivaAdicionalPorcentaje}% ($ {montoIvaAdicional:N2})\n" +
                    $"Total Acumulado: {nuevoTotalFinal:C}\n\n" +
                    "¿Desea aplicar **otro** IVA adicional a este nuevo total?",
                    "Confirmación de IVA Adicional",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question
                );

            // 5. Preparar para el siguiente ciclo o guardar
            if (resultado == DialogResult.Yes)
            {
                totalActual = nuevoTotalFinal;
                lblIva.SelectedIndex = -1;
                continuarAplicandoIva = true;
            }
            else // El usuario dijo 'No'
            {
                // 💡 CAMBIO: GUARDAR INMEDIATAMENTE EL TOTAL DE ESTE ÚLTIMO CÁLCULO
                int status = 1;
                int createdBy = 1;
                int updatedBy = 1;

                // Llamar al delegado de guardado con el nuevoTotalFinal
                if (GuardarEnDBDelegate != null && GuardarEnDBDelegate(
                    CodeSupplier,
                    NameSupplier,
                    Description,
                    nuevoTotalFinal, // <-- Usa el total calculado
                    Quantity,
                    status,
                    createdBy,
                    updatedBy))
                {
                    MessageBox.Show("Guardado exitoso con IVA(s) aplicado(s).", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.DialogResult = DialogResult.OK;
                    this.Close();
                }
                else
                {
                    // El mensaje de error ya se maneja en GuardarProveedorEnDB
                    MessageBox.Show("Fallo al guardar en la base de datos.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

                continuarAplicandoIva = false; // Detener el bucle y salir.
                return; // Salir de la función button1_Click inmediatamente.
            }

        } while (continuarAplicandoIva);
        }

        private void lblIva_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
    

