using System;
using ExcelToPdfConvertor;

namespace ExcelToPdfDemoApp
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize the converter
                var service = new ExcelToPdfService();

                // Paths (make sure input file exists)
                string excelPath = @"C:\Users\startbit\Downloads\on campus excel formate (5).xlsx";
                string pdfPath = @"C:\Users\startbit\Downloads\oncampus_output.pdf";

                // Convert Excel to PDF
                service.ConvertExcelToPdf(excelPath, pdfPath);

                Console.WriteLine("✅ Excel file successfully converted to PDF!");
                Console.WriteLine($"📄 Output saved at: {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("❌ Error occurred: " + ex.Message);
            }
        }
    }
}
