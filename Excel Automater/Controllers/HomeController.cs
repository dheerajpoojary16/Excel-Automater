using Excel_Automater.Models;
using Excel_Automater.Services;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging;
using System;
using System.Diagnostics;
using System.Threading.Tasks;

namespace Excel_Automater.Controllers
{
    public class HomeController : Controller
    {
        private readonly ILogger<HomeController> _logger;
        private readonly IExcelSplitService _excelSplitService;

        public HomeController(ILogger<HomeController> logger, IExcelSplitService excelSplitService)
        {
            _logger = logger;
            _excelSplitService = excelSplitService;
        }

        public IActionResult Index()
        {
            return View();
        }

        [HttpPost]
        public async Task<IActionResult> Upload(UploadViewModel model)
        {
            if (model?.ExcelFile == null || model.ExcelFile.Length == 0)
            {
                ViewBag.Error = "Please select a valid Excel file.";
                return View("Index");
            }

            try
            {
                var zipBytes = await _excelSplitService.SplitExcelByTeamCodeAsync(model.ExcelFile);
                return File(zipBytes, "application/zip", "TeamCodeFiles.zip");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error processing Excel file.");
                ViewBag.Error = $"An error occurred: {ex.Message}";
                return View("Index");
            }
        }

        public IActionResult Privacy()
        {
            return View();
        }

        
    }
}
