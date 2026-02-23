using ExcelEditor.Models;

namespace ExcelEditor.Services;

public class FileDistributionService
{
    private readonly DistributionConfig _config;

    public FileDistributionService(DistributionConfig config)
    {
        _config = config;
    }

    /// <summary>
    /// Copies the output file to the configured destination path.
    /// </summary>
    public void CopyToDestination(string outputFilePath)
    {
        if (string.IsNullOrWhiteSpace(_config.CopyToPath))
        {
            Console.WriteLine("  File copy: skipped (no CopyToPath configured)");
            return;
        }

        try
        {
            string destinationDir = _config.CopyToPath;

            // If CopyToPath is a directory, append the filename; if it's a full file path, use as-is
            string destinationPath;
            if (Directory.Exists(destinationDir) || !Path.HasExtension(destinationDir))
            {
                // It's a directory path
                Directory.CreateDirectory(destinationDir);
                destinationPath = Path.Combine(destinationDir, Path.GetFileName(outputFilePath));
            }
            else
            {
                // It's a full file path
                Directory.CreateDirectory(Path.GetDirectoryName(destinationDir)!);
                destinationPath = destinationDir;
            }

            File.Copy(outputFilePath, destinationPath, overwrite: true);
            Console.WriteLine($"  Copied to: {destinationPath}");
        }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine($"  ERROR copying file: {ex.Message}");
            Console.ResetColor();
        }
    }
}
