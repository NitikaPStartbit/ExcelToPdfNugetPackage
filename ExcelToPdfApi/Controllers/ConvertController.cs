using ExcelToPdfConvertor;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;

namespace ExcelToPdfApi.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class ConvertController : ControllerBase
    {
        private readonly ExcelToPdfService _excelToPdfService;

        public ConvertController()
        {
            // Initialize service from NuGet package
            _excelToPdfService = new ExcelToPdfService();
        }

        [HttpPost("excel-to-pdf")]
        public async Task<IActionResult> ConvertExcelToPdf(IFormFile file)
        {
            if (file == null || file.Length == 0)
                return BadRequest("Please upload a valid Excel file.");

            // Create a temp path for uploaded Excel file
            var uploadsFolder = Path.Combine(Path.GetTempPath(), "ExcelUploads");
            Directory.CreateDirectory(uploadsFolder);

            var excelFilePath = Path.Combine(uploadsFolder, file.FileName);

            // Save the uploaded file
            using (var stream = new FileStream(excelFilePath, FileMode.Create))
            {
                await file.CopyToAsync(stream);
            }

            // Output path for PDF
            var pdfFilePath = Path.Combine(uploadsFolder, Path.GetFileNameWithoutExtension(file.FileName) + ".pdf");

            // Use your custom NuGet package here
            _excelToPdfService.ConvertExcelToPdf(excelFilePath, pdfFilePath);

            // Read the PDF file back to return to client
            var pdfBytes = await System.IO.File.ReadAllBytesAsync(pdfFilePath);

            // Return as downloadable file
            return File(pdfBytes, "application/pdf", Path.GetFileName(pdfFilePath));
        }
    }
}
