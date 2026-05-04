using Microsoft.Azure.WebJobs;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Logging;
using OfficeOpenXml;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace azurefunctionsexcelmpp
{
    public class Function1
    {
        [FunctionName("Function1")]
        public async Task Run([BlobTrigger("excel-files/{name}", Connection = "StorageMarcos")] Stream myBlob,
            string name,
            [Blob("graficos-excel/{name}.png", FileAccess.Write, Connection = "StorageMarcos")]
            Stream outputBlob,
            ILogger log)
        {
            log.LogInformation($"C# Blob trigger function Processed blob\n Name:{name} \n Size: {myBlob.Length} Bytes");
            ExcelPackage.License.SetNonCommercialPersonal("factura1");
            //CREAMOS PACKAGE PARA LEER EL XLSX
            ExcelPackage package = new ExcelPackage(myBlob);
            ExcelWorksheet worksheet = package.Workbook.Worksheets[0];
            string connectionString = @"Data Source=sqlpedroche3430.database.windows.net;Initial Catalog=AZURETAJAMAR;Persist Security Info=True;User ID=adminsql;Password=Admin123;Encrypt=True;Trust Server Certificate=True";
            string sql = "INSERT INTO FACTURAS(CLIENTE, CONCEPTO, PRECIO) values"
                + "(@cliente, @concepto, @precio)";

            SqlConnection cn = new SqlConnection(connectionString);
            SqlCommand com = new SqlCommand();
            com.Connection = cn;
            com.CommandType = System.Data.CommandType.Text;
            com.CommandText = sql;
            cn.Open();

            var totalesPorCliente = new Dictionary<string, int>();

            //EXCEL COMIENZA SUS FILAS EN 1 (NUESTRA CABECERA)
            for (int i = 2; i <= worksheet.Dimension.Rows; i++)
            {
                string cliente = worksheet.Cells[i, 1].Text;
                string concepto = worksheet.Cells[i, 2].Text;
                int precio = int.Parse(worksheet.Cells[i, 3].Text);
                com.Parameters.AddWithValue("@cliente", cliente);
                com.Parameters.AddWithValue("@concepto", concepto);
                com.Parameters.AddWithValue("@precio", precio);
                com.ExecuteNonQuery();
                com.Parameters.Clear();
                log.LogInformation("Cliente:" + cliente);
                // Acumular totales por cliente para el gráfico
                if (totalesPorCliente.ContainsKey(cliente))
                {
                    totalesPorCliente[cliente] += precio;
                }
                else
                {
                    totalesPorCliente[cliente] = precio;
                }
            }

            cn.Close();
            byte[] png = GenerarGraficoPng(totalesPorCliente);
            await outputBlob.WriteAsync(png);

            log.LogInformation($"Gráfico PNG guardado en: graficos-output/{name}.png");
        }

        private byte[] GenerarGraficoPng
        (Dictionary<string, int> totalesPorCliente)
        {
            var plt = new ScottPlot.Plot();

            double[] valores = totalesPorCliente.Values.Select(v => (double)v).ToArray();
            string[] etiquetas = totalesPorCliente.Keys.ToArray();

            var pie = plt.Add.Pie(valores);
            pie.SliceLabelDistance = 1.3;

            // Asignar etiquetas a cada slice
            for (int i = 0; i < pie.Slices.Count; i++)
            {
                pie.Slices[i].Label = $"{etiquetas[i]}\n({valores[i]:N0}€)";
                pie.Slices[i].LegendText = etiquetas[i];
            }

            plt.Title("Total de Precio por Cliente");
            plt.ShowLegend();
            plt.Axes.Frameless();
            plt.HideAxesAndGrid();

            return plt.GetImageBytes(600, 400, ScottPlot.ImageFormat.Png);
        }
    }
}
