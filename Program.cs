using Microsoft.Extensions.Configuration;
using ExcelEditor.Models;
using ExcelEditor.Services;

namespace ExcelEditor;

class Program
{
    static void Main(string[] args)
    {
        Console.ForegroundColor = ConsoleColor.Cyan;
        Console.WriteLine("╔══════════════════════════════════════╗");
        Console.WriteLine("║       Excel Editor Console App       ║");
        Console.WriteLine("╚══════════════════════════════════════╝");
        Console.ResetColor();
        Console.WriteLine();

        try
        {
            // 1. Load configuration
            WriteStep(1, "Loading configuration...");
            var configuration = new ConfigurationBuilder()
                .SetBasePath(AppContext.BaseDirectory)
                .AddJsonFile("appsettings.json", optional: false, reloadOnChange: false)
                .Build();

            var dbConfig = new DatabaseConfig();
            configuration.GetSection("Database").Bind(dbConfig);

            var excelConfig = new ExcelConfig();
            configuration.GetSection("Excel").Bind(excelConfig);

            var distConfig = new DistributionConfig();
            configuration.GetSection("Distribution").Bind(distConfig);

            Console.WriteLine("  Configuration loaded successfully.");
            Console.WriteLine();

            // 2. Fetch data from SQL
            WriteStep(2, "Fetching data from SQL Server...");
            var sqlService = new SqlDataService(dbConfig);
            var data = sqlService.FetchData();
            Console.WriteLine();

            // 3. Process Excel template
            WriteStep(3, "Processing Excel template...");
            var excelService = new ExcelEditorService(excelConfig);
            string outputPath = excelService.ProcessTemplate(data);
            Console.WriteLine();

            // 4. Distribute — copy to path
            WriteStep(4, "Distributing report...");
            var fileDistService = new FileDistributionService(distConfig);
            fileDistService.CopyToDestination(outputPath);

            // 5. Distribute — email
            var emailService = new EmailService(distConfig.Email);
            emailService.SendReport(outputPath);
            Console.WriteLine();

            // Done
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("✓ Process completed successfully!");
            Console.WriteLine($"  Output file: {outputPath}");
            Console.ResetColor();
        }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine();
            Console.WriteLine($"✗ ERROR: {ex.Message}");
            Console.ResetColor();
            Console.WriteLine();
            Console.ForegroundColor = ConsoleColor.DarkGray;
            Console.WriteLine(ex.StackTrace);
            Console.ResetColor();
            Environment.ExitCode = 1;
        }
    }

    private static void WriteStep(int step, string message)
    {
        Console.ForegroundColor = ConsoleColor.Yellow;
        Console.Write($"[Step {step}] ");
        Console.ResetColor();
        Console.WriteLine(message);
    }
}
