using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using OfficeOpenXml;

namespace TYPSA.SharedLib.ExcelAutocad
{
    public class cls_00_ExportLayoutUpdateReportToExcel
    {
        public static void ExportLayoutUpdateReportToExcel(
            Dictionary<string, Dictionary<string, bool>> results
        )
        {
            // Registramos
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            // Abrimos Excel
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("Layout Update Report");

                // Header
                ws.Cells[1, 1].Value = "File";
                ws.Cells[1, 2].Value = "Date Of Issue";
                ws.Cells[1, 3].Value = "Doc Status";
                ws.Cells[1, 4].Value = "Suitability";
                ws.Cells[1, 5].Value = "Revision Concat";
                ws.Cells[1, 6].Value = "Revision";
                ws.Cells[1, 7].Value = "RevClouds Detected";
                ws.Cells[1, 8].Value = "RevClouds Deleted";
                ws.Cells[1, 9].Value = "Triangle Detected";
                ws.Cells[1, 10].Value = "Triangle Deleted";
                ws.Cells[1, 11].Value = "Plot Config Assigned";

                ws.Cells[1, 1, 1, 11].Style.Font.Bold = true;

                int row = 2;
                // Iteramos
                foreach (var fileEntry in results)
                {
                    string fileName = fileEntry.Key;
                    var flags = fileEntry.Value;

                    ws.Cells[row, 1].Value = fileName;
                    ws.Cells[row, 2].Value = flags.TryGetValue("DateOfIssue", out bool issue) ? issue : false;
                    ws.Cells[row, 3].Value = flags.TryGetValue("DocStatus", out bool status) ? status : false;
                    ws.Cells[row, 4].Value = flags.TryGetValue("Suitability", out bool suit) ? suit : false;
                    ws.Cells[row, 5].Value = flags.TryGetValue("RevisionConcat", out bool revc) ? revc : false;
                    ws.Cells[row, 6].Value = flags.TryGetValue("Revision", out bool rev) ? rev : false;
                    ws.Cells[row, 7].Value = flags.TryGetValue("RevisionCloudsDetected", out bool cloudsDetected) ? cloudsDetected : false;
                    ws.Cells[row, 8].Value = flags.TryGetValue("RevisionCloudsDeleted", out bool cloudsDeleted) ? cloudsDeleted : false;
                    ws.Cells[row, 9].Value = flags.TryGetValue("TriangleDetected", out bool triDet) ? triDet : false;
                    ws.Cells[row, 10].Value = flags.TryGetValue("TriangleDeleted", out bool triDel) ? triDel : false;
                    ws.Cells[row, 11].Value = flags.TryGetValue("PlotConfigAssigned", out bool plotConfig) ? plotConfig : false;

                    // Contamos
                    row++;
                }

                int lastRow = row - 1;

                // Crear tabla
                var tableRange = ws.Cells[1, 1, lastRow, 11];
                var table = ws.Tables.Add(tableRange, "LayoutUpdateTable");
                table.TableStyle = OfficeOpenXml.Table.TableStyles.Medium2;

                // Formato condicional TRUE → verde
                var trueRule = ws.ConditionalFormatting.AddEqual(ws.Cells[2, 2, lastRow, 11]);
                trueRule.Formula = "TRUE";
                trueRule.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                trueRule.Style.Fill.BackgroundColor.Color = System.Drawing.Color.LightGreen;

                // Formato condicional FALSE → rojo
                var falseRule = ws.ConditionalFormatting.AddEqual(ws.Cells[2, 2, lastRow, 11]);
                falseRule.Formula = "FALSE";
                falseRule.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                falseRule.Style.Fill.BackgroundColor.Color = System.Drawing.Color.LightCoral;

                ws.Cells.AutoFitColumns();

                using (var stream = new MemoryStream())
                {
                    package.SaveAs(stream);
                    stream.Position = 0;

                    string tempFile = Path.Combine(
                        Path.GetTempPath(),
                        $"LayoutUpdateReport_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
                    );

                    File.WriteAllBytes(tempFile, stream.ToArray());

                    Process.Start(new ProcessStartInfo(tempFile) { UseShellExecute = true });
                }
            }
        }

        public static Dictionary<string, (bool ReadyForIfc, bool Updated, bool Printed, bool Delivered, string PlotConfig)> GetDocStatusDict(string excelPath)
        {
            var dict = new Dictionary<string,
                (bool ReadyForIfc, bool Updated, bool Printed, bool Delivered, string PlotConfig)>
                (StringComparer.OrdinalIgnoreCase);

            try
            {
                using (var package = new ExcelPackage(new FileInfo(excelPath)))
                {
                    var ws = package.Workbook.Worksheets["Document Listing"];
                    if (ws == null)
                        throw new Exception("No se encontró la hoja 'Document Listing' en el Excel.");

                    if (ws.Dimension == null)
                        throw new Exception("La hoja 'Document Listing' está vacía.");

                    int rows = ws.Dimension.End.Row;
                    int cols = ws.Dimension.End.Column;

                    int docRefCol = -1;
                    int readyCol = -1;
                    int updatedCol = -1;
                    int printedCol = -1;
                    int deliveredCol = -1;
                    int plotConfigCol = -1;

                    int headerRow = 2;

                    // 🔍 Buscar headers
                    for (int c = 2; c <= cols; c++)
                    {
                        string header = ws.Cells[headerRow, c].Text?.Trim() ?? string.Empty;

                        if (header.Equals("Doc Ref", StringComparison.OrdinalIgnoreCase))
                            docRefCol = c;
                        else if (header.Equals("Ready for IFC", StringComparison.OrdinalIgnoreCase))
                            readyCol = c;
                        else if (header.Equals("Updated", StringComparison.OrdinalIgnoreCase))
                            updatedCol = c;
                        else if (header.Equals("Printed", StringComparison.OrdinalIgnoreCase))
                            printedCol = c;
                        else if (header.Equals("Delivered", StringComparison.OrdinalIgnoreCase))
                            deliveredCol = c;
                        else if (header.Equals("Plot Config", StringComparison.OrdinalIgnoreCase))
                            plotConfigCol = c;
                    }

                    if (docRefCol < 0 || readyCol < 0 || updatedCol < 0 ||
                        printedCol < 0 || deliveredCol < 0 || plotConfigCol < 0)
                        throw new Exception("No se encontraron columnas necesarias (Doc Ref / Ready for IFC / Updated / Printed / Delivered / Plot Config).");

                    // 📄 Leer datos
                    for (int r = headerRow + 1; r <= rows; r++)
                    {
                        string docRef = ws.Cells[r, docRefCol].Text?.Trim() ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(docRef)) continue;

                        string readyTxt = ws.Cells[r, readyCol].Text?.Trim() ?? string.Empty;
                        string updatedTxt = ws.Cells[r, updatedCol].Text?.Trim() ?? string.Empty;
                        string printedTxt = ws.Cells[r, printedCol].Text?.Trim() ?? string.Empty;
                        string deliveredTxt = ws.Cells[r, deliveredCol].Text?.Trim() ?? string.Empty;
                        string plotConfig = ws.Cells[r, plotConfigCol].Text?.Trim() ?? string.Empty;

                        bool ready = readyTxt.Equals("Yes", StringComparison.OrdinalIgnoreCase);
                        bool updated = updatedTxt.Equals("Yes", StringComparison.OrdinalIgnoreCase);
                        bool printed = printedTxt.Equals("Yes", StringComparison.OrdinalIgnoreCase);
                        bool delivered = deliveredTxt.Equals("Yes", StringComparison.OrdinalIgnoreCase);

                        dict[docRef] = (ready, updated, printed, delivered, plotConfig);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(
                    $"Error leyendo Excel:\n{ex.Message}\n\nRuta:\n{excelPath}",
                    "Error Excel"
                );

                return new Dictionary<string,
                    (bool ReadyForIfc, bool Updated, bool Printed, bool Delivered, string PlotConfig)>
                    (StringComparer.OrdinalIgnoreCase);
            }

            return dict;
        }



    }
}
