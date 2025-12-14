using Microsoft.AspNetCore.Mvc;
using OfficeOpenXml;
using WebApplication1.Services;

namespace WebApplication1.Controllers
{
    public class FileUploadController(IConfiguration configuration) : ControllerBase
    {
        [HttpPost("bulk-transaction")]
        [Consumes("multipart/form-data")]
        public async Task<IActionResult> UploadFile(IFormFile file)
        {
            if (file == null || file.Length == 0)
                return BadRequest("No file uploaded.");

            var excelFileName = file.FileName.Trim();
            var sanitizedFileName = excelFileName.Replace(" ", "_");
            var fileName = $"{DateTime.Now.Ticks}_{sanitizedFileName}";
            var folderPath = Path.Combine(Directory.GetCurrentDirectory(), "SavedFiles");

            if (!Directory.Exists(folderPath))
                Directory.CreateDirectory(folderPath);

            var fullPath = Path.Combine(folderPath, fileName);
            using (var stream = new FileStream(fullPath, FileMode.Create))
            {
                await file.CopyToAsync(stream);
            }

            ExcelPackage.License.SetNonCommercialPersonal("david");

            var fileInfo = new FileInfo(fullPath);

            using (var package = new ExcelPackage(fileInfo))
            {
                var worksheet = package.Workbook.Worksheets[0];

                if (worksheet == null)
                    return BadRequest("No worksheet found in the uploaded Excel file.");

                using (var reader = new ExcelTransactionReader(worksheet, headerRow: 1, detectDataTypes: true))
                {
                    // Print column metadata
                    DynamicTableHelper.PrintColumnMetadata(reader);

                    // Bulk insert
                    var connectionString = configuration.GetConnectionString("DefaultConnection");
                    var tableName = sanitizedFileName.Split(".")[0] + DateTime.UtcNow.Ticks;

                    DynamicTableHelper.BulkInsert(connectionString, tableName, reader);

                    Console.WriteLine($"Successfully imported data to table: {tableName}");
                }
            }

            return Ok(new { fullPath });
        }
    }
}
