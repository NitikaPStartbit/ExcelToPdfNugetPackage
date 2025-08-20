using static System.Net.Mime.MediaTypeNames;
using System.Xml.Linq;
using ClosedXML.Excel;
using PdfSharpCore.Pdf;
using PdfSharpCore.Drawing;

namespace ExcelToPdfConvertor
{
    // <summary>
    // Provides functionality to convert Excel (.xlsx) files into PDF documents.
    // Uses ClosedXML to read Excel and PdfSharpCore to generate PDF.
    // </summary>

    public class ExcelToPdfService
    {
        public void ConvertExcelToPdf(string excelPath, string pdfPath)
        {
            // Validate input file path
            if (string.IsNullOrWhiteSpace(excelPath))
                throw new ArgumentException("Excel path cannot be null or empty.", nameof(excelPath));

            // Ensure the file exists
            if (!File.Exists(excelPath))
                throw new FileNotFoundException("Excel file not found.", excelPath);

            // Open Excel workbook
            using var workbook = new XLWorkbook(excelPath);

            // Create a new PDF document
            using var document = new PdfDocument();

            // Process each worksheet in Excel
            foreach (var worksheet in workbook.Worksheets)
            {
                var page = document.AddPage();                 // Create new page
                var gfx = XGraphics.FromPdfPage(page);         // Graphics object for drawing
                double y = 20;                                 // Track vertical position

                // Extract column headers (first row assumed as headers)
                var headers = worksheet.FirstRowUsed()
                                       .CellsUsed()
                                       .Select(c => c.GetFormattedString())
                                       .ToList();

                // Print headers only once at top
                string headerLine = string.Join("   ", headers);
                gfx.DrawString(
                    headerLine,
                    new XFont("Arial", 12, XFontStyle.Bold),
                    XBrushes.Black,
                    new XRect(20, y, page.Width - 40, page.Height - 40),
                    XStringFormats.TopLeft
                );
                y += 30;

                // Loop through each data row (skip header row)
                foreach (var row in worksheet.RowsUsed().Skip(1))
                {
                    var values = row.CellsUsed().Select(c => c.GetFormattedString()).ToList();

                    // Print row as object format starting with "{"
                    gfx.DrawString("{", new XFont("Arial", 10), XBrushes.Black,
                        new XRect(20, y, page.Width - 40, page.Height - 40), XStringFormats.TopLeft);
                    y += 15;

                    // Print each cell value inside curly braces
                    for (int i = 0; i < values.Count; i++)
                    {
                        string line = values[i];

                        // Remove trailing comma for last value to keep it neat
                        if (i < values.Count - 1)
                            line += ",";

                        gfx.DrawString(
                            line,
                            new XFont("Arial", 10),
                            XBrushes.Black,
                            new XRect(40, y, page.Width - 60, page.Height - 40),
                            XStringFormats.TopLeft
                        );
                        y += 15;
                    }

                    // Closing brace for row object
                    gfx.DrawString("},", new XFont("Arial", 10), XBrushes.Black,
                        new XRect(20, y, page.Width - 40, page.Height - 40), XStringFormats.TopLeft);
                    y += 25;

                    // ✅ Handle page overflow (start new page if needed)
                    if (y > page.Height - 60)
                    {
                        page = document.AddPage();
                        gfx = XGraphics.FromPdfPage(page);
                        y = 20;

                        // Reprint headers on new page for clarity
                        gfx.DrawString(
                            headerLine,
                            new XFont("Arial", 12, XFontStyle.Bold),
                            XBrushes.Black,
                            new XRect(20, y, page.Width - 40, page.Height - 40),
                            XStringFormats.TopLeft
                        );
                        y += 30;
                    }
                }
            }

            // Save PDF to given path
            document.Save(pdfPath);
        }
    }
}
