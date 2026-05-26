using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeOpenXml;

namespace TYPSA.SharedLib.ExcelAutocad
{
    public class cls_00_ReadCoordFromExcel
    {
        public static Dictionary<string, List<(double X, double Y)>> ReadCoordinatesFromExcel(string filePath)
        {
            var result = new Dictionary<string, List<(double X, double Y)>>();

            // try
            try
            {
                // Registramos
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                // Abrimos Excel
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    // Leemos primera hoja
                    var ws = package.Workbook.Worksheets[1];
                    int rowCount = ws.Dimension.End.Row;
                    // Leemos a partir de fila 2
                    for (int row = 2; row <= rowCount; row++)
                    {
                        // Registramos las columnas
                        string xStr = ws.Cells[row, 1].Text?.Trim();
                        string yStr = ws.Cells[row, 2].Text?.Trim();
                        string name = ws.Cells[row, 3].Text?.Trim();
                        // Validamos
                        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(xStr) || string.IsNullOrWhiteSpace(yStr)) continue;

                        // Normalizar el separador decimal
                        xStr = xStr.Replace(',', '.');
                        yStr = yStr.Replace(',', '.');
                        // Validamos
                        if (double.TryParse(xStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double x) &&
                            double.TryParse(yStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double y))
                        {
                            // Validamos
                            if (!result.ContainsKey(name))
                                result[name] = new List<(double X, double Y)>();
                            // Almacenamos
                            result[name].Add((x, y));
                        }
                    }
                }
            }
            // catch
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Error reading Excel file:\n\n{ex.Message}\n\n{ex.StackTrace}",
                    "Excel Read Exception",
                    MessageBoxButtons.OK, MessageBoxIcon.Error
                );
            }

            // return
            return result;
        }
    }
}
