using ClosedXML.Excel;
using Microsoft.AspNetCore.Http;
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading.Tasks;

namespace Excel_Automater.Services
{
    public class ExcelSplitService : IExcelSplitService
    {
        public async Task<byte[]> SplitExcelByTeamCodeAsync(IFormFile file)
        {
            if (file == null || file.Length == 0)
                throw new ArgumentException("File is empty or null.");

            // 1. Read the uploaded Excel file into memory.
            using var inputStream = new MemoryStream();
            await file.CopyToAsync(inputStream);
            inputStream.Position = 0;

            using var workbook = new XLWorkbook(inputStream);
            
            // 2. Iterate through all worksheets to find the first one that has used rows
            // and contains a header named "Team Code" in row 1.
            IXLWorksheet worksheet = null;
            int teamCodeColumnIndex = 0;
            int lastCol = 0;
            int lastRow = 0;

            foreach (var ws in workbook.Worksheets)
            {
                var wsLastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
                var wsLastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;

                if (wsLastRow > 0 && wsLastCol > 0)
                {
                    // Check row 1 for "Team Code" header
                    for (int col = 1; col <= wsLastCol; col++)
                    {
                        var headerValue = ws.Cell(1, col).GetString().Trim();
                        if (headerValue.Equals("Team Code", StringComparison.OrdinalIgnoreCase))
                        {
                            worksheet = ws;
                            teamCodeColumnIndex = col;
                            lastCol = wsLastCol;
                            lastRow = wsLastRow;
                            break; // Stop searching columns once found
                        }
                    }

                    if (worksheet != null)
                        break; // Stop searching worksheets once a valid one is found
                }
            }

            // 4. If no worksheet contains a "Team Code" column: throw an exception.
            if (worksheet == null || teamCodeColumnIndex == 0)
            {
                throw new Exception("No worksheet containing a Team Code column was found.");
            }

            // 6. Read all data rows until the last used row.
            // 7. Ignore rows where Team Code is blank.
            // 8. Group all rows by Team Code.
            var groupedData = new Dictionary<string, List<IXLRow>>();

            for (int r = 2; r <= lastRow; r++)
            {
                var row = worksheet.Row(r);
                var teamCode = row.Cell(teamCodeColumnIndex).GetString().Trim();

                if (!string.IsNullOrEmpty(teamCode))
                {
                    if (!groupedData.ContainsKey(teamCode))
                    {
                        groupedData[teamCode] = new List<IXLRow>();
                    }
                    groupedData[teamCode].Add(row);
                }
            }

            // 11. Create a ZIP archive in memory.
            using var outStream = new MemoryStream();
            using (var archive = new ZipArchive(outStream, ZipArchiveMode.Create, true))
            {
                // 9. For each Team Code:
                foreach (var group in groupedData)
                {
                    var teamCode = group.Key;
                    var rows = group.Value;

                    // Create a new workbook
                    using var teamWorkbook = new XLWorkbook();
                    
                    // Create a worksheet named after the Team Code (Excel limits worksheet name to 31 characters)
                    string safeSheetName = teamCode.Length > 31 ? teamCode.Substring(0, 31) : teamCode;
                    var teamWorksheet = teamWorkbook.Worksheets.Add(safeSheetName);

                    // Copy all original headers
                    for (int col = 1; col <= lastCol; col++)
                    {
                        teamWorksheet.Cell(1, col).Value = worksheet.Cell(1, col).Value;
                        teamWorksheet.Cell(1, col).Style = worksheet.Cell(1, col).Style;
                    }

                    // Copy all rows belonging to that Team Code
                    int newRowIndex = 2;
                    foreach (var originalRow in rows)
                    {
                        for (int col = 1; col <= lastCol; col++)
                        {
                            teamWorksheet.Cell(newRowIndex, col).Value = originalRow.Cell(col).Value;
                            teamWorksheet.Cell(newRowIndex, col).Style = originalRow.Cell(col).Style;
                        }
                        newRowIndex++;
                    }

                    // Adjust column widths based on contents
                    teamWorksheet.Columns().AdjustToContents();

                    // 10. Save each workbook into a MemoryStream.
                    using var teamStream = new MemoryStream();
                    teamWorkbook.SaveAs(teamStream);
                    teamStream.Position = 0;

                    // 12. Add each workbook to the ZIP as '{TeamCode}.xlsx'
                    var entry = archive.CreateEntry($"{teamCode}.xlsx", CompressionLevel.Fastest);
                    using var entryStream = entry.Open();
                    await teamStream.CopyToAsync(entryStream);
                }
            } // The archive must be disposed here to finalize the ZIP structure.

            // 13. Return the ZIP archive as byte[].
            return outStream.ToArray();
        }
    }
}
