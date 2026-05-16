using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace grafica
{

    public partial class Form1 : Form
    {
        DataTable tabla = new DataTable();
        OpenFileDialog openFileDialog1 = new OpenFileDialog();
        private string ruta;

        public Form1()
        {
            InitializeComponent();
            dgvDatos.DataSource = tabla;

            cmbTipoGrafica.Items.Add("Barras");
            cmbTipoGrafica.Items.Add("Líneas");
            cmbTipoGrafica.Items.Add("Pastel");
            cmbTipoGrafica.SelectedIndex = 0;
        }
        void ConfigurarGrid()
        {
            dgvDatos.AllowUserToAddRows = true;
            dgvDatos.AllowUserToDeleteRows = true;
        }


        private void Form1_Load(object sender, EventArgs e)
        {
            ConfigurarGrid();
            dgvDatos.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;


        }
        private DataTable LeerCSV(string ruta)
        {
            DataTable dt = new DataTable();
            string[] lineas = File.ReadAllLines(ruta);

            if (lineas.Length == 0)
            {
                MessageBox.Show("El archivo está vacío");
                return dt;
            }

            char separador = lineas[0].Contains(";") ? ';' : ',';
          

            string[] encabezados = lineas[0].Split(separador);

            foreach (string encabezado in encabezados)
            {
                dt.Columns.Add(encabezado.Trim());
            }

            for (int i = 1; i < lineas.Length; i++)
            {
                if (!string.IsNullOrWhiteSpace(lineas[i]))
                {
                    string[] valores = lineas[i].Split(separador);

                    DataRow fila = dt.NewRow();

                    for (int j = 0; j < dt.Columns.Count; j++)
                    {
                        if (j < valores.Length)
                            fila[j] = valores[j];
                        else
                            fila[j] = DBNull.Value;
                    }

                    dt.Rows.Add(fila);
                }
            }

            return dt;
        }
        private void btnCargar_Click(object sender, EventArgs e)
        {

        }
        private void Abrir_Click(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Archivos CSV (*.csv)|*.csv";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                CargarCSV(ofd.FileName);
            }
        }

        void CargarCSV(string ruta)
        {
            if (cmbColumnaGrafica.SelectedItem == null)
            {
                MessageBox.Show("Selecciona una columna para graficar.");
                return;
            }

            string columna = cmbColumnaGrafica.SelectedItem.ToString();

            chartDatos.Series.Clear();
            chartDatos.ChartAreas.Clear();

            chartDatos.ChartAreas.Add("Area1");
            chartDatos.Series.Add("Datos");

            switch (cmbTipoGrafica.SelectedItem.ToString())
            {
                case "Barras":
                    chartDatos.Series[0].ChartType =
                        System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                    break;

                case "Líneas":
                    chartDatos.Series[0].ChartType =
                        System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    break;

                case "Pastel":
                    chartDatos.Series[0].ChartType =
                        System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Pie;
                    break;
            }

            int index = 0;

            foreach (DataRow row in tabla.Rows)
            {
                string texto = row[columna].ToString().Trim();

                texto = texto.Replace(",", ".");

                if (double.TryParse(texto,
                    System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out double valor))
                {
                    chartDatos.Series[0].Points.AddXY(index, valor);
                    index++;
                }
            }

            if (chartDatos.Series[0].Points.Count == 0)
            {
                MessageBox.Show("La columna seleccionada no contiene valores numéricos.");
            }

        }

     
        private void dgvDatos_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            DataTable dt = new DataTable();
            dgvDatos.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None; foreach (DataGridViewColumn col in dgvDatos.Columns)
            {
                dt.Columns.Add(col.HeaderText);
            }
        }
        void CalcularResumen()
        {
            if (cmbColumnaGrafica.SelectedItem == null)
                return;

            string columna = cmbColumnaGrafica.SelectedItem.ToString();

            var valores = tabla.AsEnumerable()
                .Where(r => double.TryParse(r[columna].ToString(), out _))
                .Select(r => Convert.ToDouble(r[columna]))
                .ToList();

            if (valores.Count == 0)
            {
                lblResumen.Text = "No hay valores numéricos.";
                return;
            }

            double suma = valores.Sum();
            double promedio = valores.Average();
            double maximo = valores.Max();
            double minimo = valores.Min();

            lblResumen.Text =
                $"Suma: {suma:F2} | Promedio: {promedio:F2} | Máximo: {maximo:F2} | Mínimo: {minimo:F2}";
        }
        void MostrarDescripcion()
        {
            string tipo = cmbTipoGrafica.SelectedItem.ToString();

            if (tipo == "Barras")
                lblDescripcion1.Text = "La gráfica de barras permite comparar categorías y visualizar jerarquía.";

            if (tipo == "Líneas")
                lblDescripcion1.Text = "La gráfica de líneas muestra tendencias y cambios en los datos.";

            if (tipo == "Pastel")
                lblDescripcion1.Text = "La gráfica de pastel representa porcentajes del total y permite identificar la categoría dominante.";
        }

        private void Form1_Load_1(object sender, EventArgs e)
        {

        }

        private void dgvDatos_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            DataTable dt = new DataTable();
            dgvDatos.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None; foreach (DataGridViewColumn col in dgvDatos.Columns)
            {
                dt.Columns.Add(col.HeaderText);
            }
        }

        private void btnGrafica_Click_1(object sender, EventArgs e)
        {
            if (tabla == null || tabla.Rows.Count == 0)
            {
                MessageBox.Show("No hay datos cargados.");
                return;
            }

            if (cmbColumnaGrafica.SelectedItem == null)
            {
                MessageBox.Show("Selecciona una columna.");
                return;
            }

            string columna = cmbColumnaGrafica.SelectedItem.ToString();

            chartDatos.Series.Clear();
            chartDatos.ChartAreas.Clear();

            ChartArea area = new ChartArea("Area1");
            chartDatos.ChartAreas.Add(area);

            area.AxisX.Interval = 1;
            area.AxisX.LabelStyle.Angle = -45;
            area.AxisX.MajorGrid.Enabled = false;
            area.AxisY.MajorGrid.LineColor = Color.LightGray;

            Series serie = new Series("Datos");
            serie.XValueType = ChartValueType.String;
            serie.YValueType = ChartValueType.Double;
            serie.IsValueShownAsLabel = false;

            var datosAgrupados = tabla.AsEnumerable()
                .Where(r => double.TryParse(r[columna].ToString(), out _))
                .GroupBy(r => r[0].ToString())
                .Select(g => new
                {
                    Categoria = g.Key,
                    Total = g.Sum(r => Convert.ToDouble(r[columna]))
                })
                .OrderByDescending(x => x.Total)
                .Take(10)
                .ToList();

            if (datosAgrupados.Count == 0)
            {
                MessageBox.Show("La columna no contiene valores numéricos.");
                return;
            }

            foreach (var item in datosAgrupados)
            {
                serie.Points.AddXY(item.Categoria, item.Total);
            }

            string tipo = cmbTipoGrafica.SelectedItem.ToString();

            if (tipo == "Barras")
                serie.ChartType = SeriesChartType.Column;

            else if (tipo == "Líneas")
                serie.ChartType = SeriesChartType.Line;

            else if (tipo == "Pastel")
            {
                serie.ChartType = SeriesChartType.Pie;
                serie["PieLabelStyle"] = "Outside";
                serie.Label = "#PERCENT";
            }

            chartDatos.Series.Add(serie);

            CalcularResumen();
            MostrarDescripcion();
        }

        private void btnCargar_Click_1(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Archivos CSV|*.csv";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                tabla = LeerCSV(ofd.FileName);
                dgvDatos.DataSource = tabla;

                cmbColumnaGrafica.Items.Clear();

                foreach (DataColumn col in tabla.Columns)
                {
                    cmbColumnaGrafica.Items.Add(col.ColumnName);
                }

                if (cmbColumnaGrafica.Items.Count > 0)
                    cmbColumnaGrafica.SelectedIndex = 0;
            }
        }

        private void cmbTipoGrafica_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void cmbColumnaGrafica_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
