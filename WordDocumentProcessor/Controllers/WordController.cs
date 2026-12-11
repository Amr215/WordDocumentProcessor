using Microsoft.AspNetCore.Mvc;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using WordDocumentProcessor.Models;
using WordDocumentProcessor.ViewModels;

namespace WordDocumentProcessor.Controllers
{
    public class WordController : Controller
    {
        private static readonly HashSet<string> WordExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".docx", ".doc"
        };

        private static readonly HashSet<string> ExcelExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".xlsx", ".xls"
        };

        [HttpGet]
        public IActionResult ProcessForm()
        {
            return View();
        }

        [HttpPost]
        public async Task<IActionResult> ProcessDocuments(List<IFormFile> files, string outputPath)
        {
            // Set default output path if not provided
            if (string.IsNullOrWhiteSpace(outputPath))
            {
                outputPath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "Reports", "word_Report.json");
            }
            else if (!outputPath.EndsWith("word_Report.json"))
            {
                outputPath = Path.Combine(outputPath, "word_Report.json");
            }

            // Ensure the Reports directory exists
            CreateDirectoryIfNotExists(Path.GetDirectoryName(outputPath));

            var report = new Report
            {
                FilesProcessed = new List<string>(),
                FilesWithMissingMetadata = new List<string>(),
                TotalWordCount = 0
            };

            List<MetaDataViewModel> listMetaData = new List<MetaDataViewModel>();

            foreach (var file in files)
            {
                var extension = Path.GetExtension(file.FileName);
                if (!WordExtensions.Contains(extension) && !ExcelExtensions.Contains(extension))
                {
                    continue;
                }

                // Ensure files are saved to wwwroot/UploadedFiles
                var uploadsFolder = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "UploadedFiles");
                CreateDirectoryIfNotExists(uploadsFolder);

                var filePath = Path.Combine(uploadsFolder, file.FileName);
                await using (var stream = new FileStream(filePath, FileMode.Create))
                {
                    await file.CopyToAsync(stream);
                }

                if (System.IO.File.Exists(filePath))
                {
                    var isExcel = ExcelExtensions.Contains(extension);
                    var metadata = isExcel ? ExtractExcelMetadata(filePath) : ExtractWordMetadata(filePath);
                    var wordCount = isExcel ? CountExcelWords(filePath) : CountWordWords(filePath);
                    var pageCount = isExcel ? GetExcelSheetCount(filePath) : GetWordPageCount(filePath);

                    report.FilesProcessed.Add(file.FileName);
                    report.TotalWordCount += wordCount;

                    if (metadata == null ||
                        string.IsNullOrWhiteSpace(metadata.Title) ||
                        string.IsNullOrWhiteSpace(metadata.Author) ||
                        metadata.CreationDate == null)
                    {
                        report.FilesWithMissingMetadata.Add(file.FileName);
                    }

                    MetaDataViewModel metaDataViewModel = new MetaDataViewModel
                    {
                        FileName = file.FileName,
                        Title = metadata?.Title,
                        Author = metadata?.Author,
                        CreationDate = metadata?.CreationDate,
                        PageCount = pageCount,
                        WordCount = wordCount,
                    };
                    listMetaData.Add(metaDataViewModel);
                }
            }

            // Serialize report and write to file
            string jsonReport = JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true });
            await System.IO.File.WriteAllTextAsync(outputPath, jsonReport);

            // Prepare ViewModel
            ResultViewModel resultViewModel = new ResultViewModel
            {
                Report = report,
                ListMetadata = listMetaData
            };

            return View("Result", resultViewModel);
        }

        private Models.Metadata? ExtractWordMetadata(string filePath)
        {
            try
            {
                using (WordprocessingDocument wordDocument = WordprocessingDocument.Open(filePath, false))
                {
                    var properties = wordDocument.PackageProperties;

                    return new Models.Metadata
                    {
                        Title = properties.Title,
                        Author = properties.Creator,
                        CreationDate = properties.Created
                    };
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading Word metadata from {filePath}: {ex.Message}");
                return null;
            }
        }

        private Models.Metadata? ExtractExcelMetadata(string filePath)
        {
            try
            {
                using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
                {
                    var properties = spreadsheet.PackageProperties;

                    return new Models.Metadata
                    {
                        Title = properties.Title,
                        Author = properties.Creator,
                        CreationDate = properties.Created
                    };
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading Excel metadata from {filePath}: {ex.Message}");
                return null;
            }
        }

        private int CountWordWords(string filePath)
        {
            try
            {
                using (WordprocessingDocument wordDocument = WordprocessingDocument.Open(filePath, false))
                {
                    var body = wordDocument.MainDocumentPart?.Document.Body;
                    if (body == null)
                    {
                        return 0;
                    }

                    var textElements = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>();
                    return textElements.Sum(te => te.Text.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error counting words in Word file {filePath}: {ex.Message}");
                return 0;
            }
        }

        private int CountExcelWords(string filePath)
        {
            try
            {
                using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
                {
                    var workbookPart = spreadsheet.WorkbookPart;
                    if (workbookPart?.Workbook?.Sheets == null)
                    {
                        return 0;
                    }

                    var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;
                    var wordCount = 0;

                    foreach (var sheet in workbookPart.Workbook.Sheets.OfType<Sheet>())
                    {
                        if (sheet.Id?.Value == null)
                        {
                            continue;
                        }

                        if (workbookPart.GetPartById(sheet.Id.Value) is not WorksheetPart worksheetPart)
                        {
                            continue;
                        }

                        foreach (var cell in worksheetPart.Worksheet.Descendants<Cell>())
                        {
                            var cellText = GetCellText(cell, sharedStrings);
                            if (!string.IsNullOrWhiteSpace(cellText))
                            {
                                wordCount += cellText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                            }
                        }
                    }

                    return wordCount;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error counting words in Excel file {filePath}: {ex.Message}");
                return 0;
            }
        }

        private static string GetCellText(Cell cell, SharedStringTable? sharedStrings)
        {
            if (cell.CellValue == null)
            {
                return string.Empty;
            }

            var value = cell.CellValue.InnerText;

            if (cell.DataType?.Value == CellValues.SharedString && sharedStrings != null
                && int.TryParse(value, out var sharedIndex)
                && sharedIndex >= 0
                && sharedIndex < sharedStrings.ChildElements.Count)
            {
                return sharedStrings.ElementAt(sharedIndex).InnerText;
            }

            if (cell.DataType?.Value == CellValues.InlineString)
            {
                return cell.InlineString?.Text?.Text ?? cell.InnerText;
            }

            return value;
        }

        private int GetWordPageCount(string filePath)
        {
            try
            {
                var doc = new Aspose.Words.Document(filePath);
                return doc.PageCount;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error getting page count for {filePath}: {ex.Message}");
                return 0;
            }
        }

        private int GetExcelSheetCount(string filePath)
        {
            try
            {
                using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
                {
                    return spreadsheet.WorkbookPart?.Workbook?.Sheets?.Count() ?? 0;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error getting sheet count for {filePath}: {ex.Message}");
                return 0;
            }
        }

        private void CreateDirectoryIfNotExists(string? directoryPath)
        {
            if (!string.IsNullOrEmpty(directoryPath) && !Directory.Exists(directoryPath))
            {
                Directory.CreateDirectory(directoryPath);
            }
        }
    }
}
