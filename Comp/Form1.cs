using ExcelDataReader;
using Microsoft.Office.Interop.Excel;
using System.Data;
using System.Globalization;
using System.IO;
using System.Text;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using DataTable = System.Data.DataTable;
using Excel = Microsoft.Office.Interop.Excel;

namespace Comp
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }
        int archivo = 1;

        DataTable tablaf1 = new DataTable();
        DataTable tablaf2 = new DataTable();
        private void loadBtn_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Cargue el archivo del banco");
            import1();
            archivo = 2;
            MessageBox.Show("Cargue el archivo de BAS");
            import2();
            DataTable tablaf3 = CompararTablas(tablaf1, tablaf2);
            if (tablaf3.Rows.Count > 0)
            {
                dataGridView1.DataSource = tablaf3;
            }
            else
            {
                MessageBox.Show("Los archivos son iguales");
            }
                archivo = 1;
        }
        private void import1()
        {
            try
            {
                using (OpenFileDialog ofd = new OpenFileDialog() { Filter = "Archivos de excel|*.xlsx;*.xls" })
                {
                    if (ofd.ShowDialog() != DialogResult.OK)
                        return;

                    using (var stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read))
                    using (IExcelDataReader reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var dataSet = reader.AsDataSet(new ExcelDataSetConfiguration()
                        {
                            ConfigureDataTable = (tableReader) => new ExcelDataTableConfiguration()
                            {
                                UseHeaderRow = false
                            }
                        });

                        DataTable tabla1 = dataSet.Tables[0];
                        int filaEncabezado = BuscarFilaEncabezado(tabla1);

                        if (filaEncabezado == -1)
                        {
                            MessageBox.Show("No se encontró una fila de encabezados válida con las columnas esperadas.");
                            return;
                        }
                        DataTable tablaFinal1 = CrearYProcesarTabla(tabla1, filaEncabezado);
                        tablaf1 = tablaFinal1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}\n\"Error: Revise que no tenga abierto el archivo a exportar");
            }
        }

        private void import2()
        {
            try
            {
                using (OpenFileDialog ofd = new OpenFileDialog() { Filter = "Archivos de excel|*.xlsx;*.xls" })
                {
                    if (ofd.ShowDialog() != DialogResult.OK)
                        return;

                    using (var stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read))
                    using (IExcelDataReader reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var dataSet = reader.AsDataSet(new ExcelDataSetConfiguration()
                        {
                            ConfigureDataTable = (tableReader) => new ExcelDataTableConfiguration()
                            {
                                UseHeaderRow = false
                            }
                        });

                        DataTable tabla2 = dataSet.Tables[0];
                        int filaEncabezado = BuscarFilaEncabezado(tabla2);

                        if (filaEncabezado == -1)
                        {
                            MessageBox.Show("No se encontró una fila de encabezados válida con las columnas esperadas.");
                            return;
                        }
                        DataTable tablaFinal2 = CrearYProcesarTabla(tabla2, filaEncabezado);
                        tablaf2 = tablaFinal2;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}\n\"Error: Revise que no tenga abierto el archivo a exportar");
            }
        }

        private DataTable CompararTablas(DataTable tablaF1, DataTable tablaF2)
        {
            // Crear tabla vacía con la misma estructura que tablaF1
            DataTable tablaF3 = tablaF1.Clone();

            // HashSet para guardar las filas de tablaF2 (búsqueda rápida)
            HashSet<string> filasDeF2 = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Paso 1: Guardar todas las filas de tablaF2 como texto
            foreach (DataRow fila in tablaF2.Rows)
            {
                string filaComoTexto = ConvertirFilaATexto(fila);
                filasDeF2.Add(filaComoTexto);
            }

            // Paso 2: Revisar cada fila de tablaF1
            foreach (DataRow fila in tablaF1.Rows)
            {
                string filaComoTexto = ConvertirFilaATexto(fila);

                // Si esta fila NO está en tablaF2, la agregamos a tablaF3
                if (!filasDeF2.Contains(filaComoTexto))
                {
                    tablaF3.ImportRow(fila);
                }
            }

            return tablaF3;
        }

        // Convierte una fila completa a texto (minúsculas, sin espacios extra)
        private string ConvertirFilaATexto(DataRow fila)
        {
            List<string> valores = new List<string>();

            foreach (var celda in fila.ItemArray)
            {
                string valor = "";

                if (celda != null && celda != DBNull.Value)
                {
                    valor = celda.ToString().Trim().ToLower();
                }

                valores.Add(valor);
            }

            // Unir todos los valores con un separador
            return string.Join("|||", valores);
        }

        private int BuscarFilaEncabezado(DataTable tabla)
        {
            // HashSet para búsqueda O(1) en lugar de Array.Any() que es O(n)
            HashSet<string> columnasEsperadas;
            if (archivo == 1)
            {
                columnasEsperadas = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                 /* columnas excel banco */"Nº de cheque", "Fecha de pago", "Fecha de emisión", "Importe"
            };
            }
            else { 
                columnasEsperadas = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                /* columnas excel BAS*/  "AuxCantidad", "AuxFechaD", "AuxFechaVto", "AuxNroTarjeta"
            }; 
            }

            int maxFilasABuscar = Math.Min(10, tabla.Rows.Count);

            for (int i = 0; i < maxFilasABuscar; i++)
            {
                int coincidencias = 0;

                foreach (var celda in tabla.Rows[i].ItemArray)
                {
                    if (celda != null)
                    {
                        string valorCelda = celda.ToString().Trim();
                        if (columnasEsperadas.Contains(valorCelda))
                        {
                            coincidencias++;
                        }
                    }
                }
                if (coincidencias >= 2)
                {
                    return i;
                }
            }

            return -1;
        }
        private DataTable CrearYProcesarTabla(DataTable tabla, int filaEncabezado)
        {
            DataTable nuevaTabla = new DataTable();

            // HashSet para búsqueda rápida O(1)
            HashSet<string> columnasEsperadas;
            if (archivo == 1)
            {
                columnasEsperadas = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                 /* columnas excel banco */"Nº de cheque", "Fecha de pago", "Fecha de emisión", "Importe"
            };
            }
            else
            {
                columnasEsperadas = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                /* columnas excel BAS*/  "AuxCantidad", "AuxFechaD", "AuxFechaVto", "AuxNroTarjeta"
            };
            }

            // Mapeo de índices originales a nombres de columnas finales
            var mapaColumnas = new Dictionary<int, string>();

            // Crear solo las columnas que necesitamos
            int colIndex = 0;
            foreach (var celda in tabla.Rows[filaEncabezado].ItemArray)
            {
                string nombreColumna = celda?.ToString()?.Trim() ?? "";

                if (!string.IsNullOrEmpty(nombreColumna) && columnasEsperadas.Contains(nombreColumna))
                {
                    if (!nuevaTabla.Columns.Contains(nombreColumna))
                    {
                        nuevaTabla.Columns.Add(nombreColumna, typeof(string));
                        mapaColumnas[colIndex] = nombreColumna;
                    }
                }
                colIndex++;
            }


            // Procesar TODAS las filas en UNA SOLA PASADA
            for (int i = filaEncabezado + 1; i < tabla.Rows.Count; i++)
            {
                DataRow filaOriginal = tabla.Rows[i];

                // Verificar si es encabezado duplicado
                if (EsFilaEncabezadoDuplicado(filaOriginal, nuevaTabla, mapaColumnas))
                    continue;

                // Crear nueva fila temporalmente para validar
                DataRow nuevaFila = nuevaTabla.NewRow();

                // Copiar datos de las columnas mapeadas
                foreach (var kvp in mapaColumnas)
                {
                    int idxOriginal = kvp.Key;
                    string nombreColumnaFinal = kvp.Value;

                    if (idxOriginal < filaOriginal.ItemArray.Length)
                    {
                        string valor = filaOriginal[idxOriginal]?.ToString()?.Trim() ?? "";
                        nuevaFila[nombreColumnaFinal] = valor;
                    }
                }


                nuevaTabla.Rows.Add(nuevaFila);
            }

            return nuevaTabla;
        }
        private bool EsFilaEncabezadoDuplicado(DataRow fila, DataTable tabla, Dictionary<int, string> mapaColumnas)
        {
            int coincidencias = 0;

            foreach (var kvp in mapaColumnas)
            {
                int idxOriginal = kvp.Key;
                string nombreColumna = kvp.Value;

                if (idxOriginal < fila.ItemArray.Length)
                {
                    string valorCelda = fila[idxOriginal]?.ToString()?.Trim() ?? "";

                    if (!string.IsNullOrEmpty(valorCelda) &&
                        valorCelda.Equals(nombreColumna, StringComparison.OrdinalIgnoreCase))
                    {
                        coincidencias++;
                    }
                }
            }

            return coincidencias >= 2;
        }

        private void Form1_Load(object sender, EventArgs e)
        {

        }
    }
}
