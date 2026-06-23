using Microsoft.AspNetCore.Http;

namespace Excel_Automater.Models
{
    public class UploadViewModel
    {
        public IFormFile ExcelFile { get; set; }
    }
}
