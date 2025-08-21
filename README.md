# 📂 Excel to Pdf Converter

A reusable .NET class library to convert Excel to Pdf.

## ✨Features
1. ✅ Convert Excel workbooks into PDF format.
2. ✅ Exports rows as structured objects (with { ... } format).
3. ✅ Handles page overflow by continuing data on new pages.
4. ✅ Lightweight and easy to integrate into any .NET project.

## 🚀 Installation
Install the NuGet package:

```bash
dotnet add package ExcelToPdfConvertor --version 1.0.1
```

---

## Usage Example
 
```csharp
using ExcelToPdfConvertor;

_excelToPdfService.ConvertExcelToPdf(excelFilePath, pdfFilePath);
```

---

## Usage Example (ASP.NET Core API)
 
```csharp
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
```

---

## Notes
- Currently supports .xlsx Excel format (via ClosedXML).
- Exports rows as structured objects (with { ... } format).
- Can be integrated into ASP.NET Core APIs, or console applications.

---
 
## License
MIT License
