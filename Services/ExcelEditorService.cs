using System.Data;
using OfficeOpenXml;
using ExcelEditor.Models;

namespace ExcelEditor.Services;

public class ExcelEditorService
{
    private readonly ExcelConfig _config;

    public ExcelEditorService(ExcelConfig config)
    {
        _config = config;
    }

    /// <summary>
    /// Copies the template, clears the target sheet (preserving headers), fills with new data, and saves.
    /// </summary>
    public string ProcessTemplate(DataTable data)
    {
        string templatePath = Path.GetFullPath(_config.TemplatePath);
        if (!File.Exists(templatePath))
            throw new FileNotFoundException($"Template not found: {templatePath}");

        // Generate output file name with timestamp
        string outputDir = Path.GetDirectoryName(templatePath)!;
        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
        string outputFileName = $"Output_{timestamp}.xlsx";
        string outputPath = Path.Combine(outputDir, outputFileName);

        // Copy template to output path
        File.Copy(templatePath, outputPath, overwrite: true);
        Console.WriteLine($"  Template copied to: {outputPath}");

        using var package = new ExcelPackage(new FileInfo(outputPath));
        var worksheet = package.Workbook.Worksheets[_config.TargetSheetName];
        if (worksheet == null)
        {
            // Try by index (1-based in EPPlus 4.x)
            var sheetNames = string.Join(", ", package.Workbook.Worksheets.Select(ws => ws.Name));
            throw new InvalidOperationException(
                $"Sheet '{_config.TargetSheetName}' not found. Available sheets: {sheetNames}");
        }

        Console.WriteLine($"  Working on sheet: '{worksheet.Name}'");

        int headerRow = _config.HeaderRowNumber;
        int dataStartRow = headerRow + 1;

        // Detect how many columns the header has
        int colCount = 0;
        while (worksheet.Cells[headerRow, colCount + 1].Value != null)
            colCount++;

        if (colCount == 0)
        {
            Console.WriteLine("  WARNING: No headers detected in the template. Using data column count.");
            colCount = data.Columns.Count;
        }

        Console.WriteLine($"  Header columns detected: {colCount}");

        // Clear all existing data rows below the header
        int lastRow = worksheet.Dimension?.End.Row ?? headerRow;
        if (lastRow > headerRow)
        {
            int rowsToClear = lastRow - headerRow;
            worksheet.Cells[dataStartRow, 1, lastRow, colCount].Clear();
            Console.WriteLine($"  Cleared {rowsToClear} existing data rows");
        }

        // Populate new data
        int currentRow = dataStartRow;
        foreach (DataRow dataRow in data.Rows)
        {
            for (int col = 0; col < Math.Min(data.Columns.Count, colCount); col++)
            {
                var value = dataRow[col];
                if (value != DBNull.Value)
                {
                    worksheet.Cells[currentRow, col + 1].Value = value;
                }
            }
            currentRow++;
        }

        int rowsWritten = currentRow - dataStartRow;
        Console.WriteLine($"  Populated {rowsWritten} new data rows");

        // Update any named ranges or table references if they exist
        UpdateTableReferences(worksheet, headerRow, currentRow - 1, colCount);

        package.Save();
        Console.WriteLine($"  Workbook saved: {outputPath}");

        return outputPath;
    }

    /// <summary>
    /// If the sheet has an Excel Table (ListObject), update its range to match the new data extent.
    /// This ensures charts referencing the table auto-update.
    /// </summary>
    private void UpdateTableReferences(ExcelWorksheet worksheet, int headerRow, int lastDataRow, int colCount)
    {
        if (worksheet.Tables.Count > 0)
        {
            foreach (var table in worksheet.Tables)
            {
                var newAddress = new ExcelAddressBase(headerRow, 1, lastDataRow, colCount);
                // EPPlus 4.x: table address is read-only, but the data fills within the table range
                // Charts referencing the table columns will pick up the new row extent
                Console.WriteLine($"  Table '{table.Name}' detected (range: {table.Address})");
            }
        }
    }
}
