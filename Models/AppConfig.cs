namespace ExcelEditor.Models;

public class DatabaseConfig
{
    public string ConnectionString { get; set; } = string.Empty;
    public string Query { get; set; } = string.Empty;
    /// <summary>
    /// Path to a .sql file containing the query. If set, this takes priority over the inline Query.
    /// </summary>
    public string QueryFilePath { get; set; } = string.Empty;
}

public class ExcelConfig
{
    public string TemplatePath { get; set; } = "Templates/Template.xlsx";
    public string TargetSheetName { get; set; } = "RawData";
    public int HeaderRowNumber { get; set; } = 1;
}

public class EmailConfig
{
    public bool Enabled { get; set; } = false;
    public string SmtpHost { get; set; } = string.Empty;
    public int SmtpPort { get; set; } = 587;
    public bool UseSsl { get; set; } = true;
    public string Username { get; set; } = string.Empty;
    public string Password { get; set; } = string.Empty;
    public string FromAddress { get; set; } = string.Empty;
    public string FromName { get; set; } = "Excel Editor";
    public List<string> ToAddresses { get; set; } = new();
    public string Subject { get; set; } = "Updated Report";
    public string Body { get; set; } = "Please find the updated report attached.";
}

public class DistributionConfig
{
    public string OutputFileName { get; set; } = "Report_{timestamp}.xlsx";
    public string CopyToPath { get; set; } = string.Empty;
    public EmailConfig Email { get; set; } = new();
}
