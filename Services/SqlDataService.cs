using System.Data;
using Microsoft.Data.SqlClient;
using ExcelEditor.Models;

namespace ExcelEditor.Services;

public class SqlDataService
{
    private readonly DatabaseConfig _config;

    public SqlDataService(DatabaseConfig config)
    {
        _config = config;
    }

    public DataTable FetchData()
    {
        var dataTable = new DataTable();

        // Resolve the SQL query — file takes priority over inline
        string query = ResolveQuery();
        Console.WriteLine($"  Query: {query.Substring(0, Math.Min(query.Length, 80)).Trim()}...");

        using var connection = new SqlConnection(_config.ConnectionString);
        connection.Open();
        Console.WriteLine($"  Connected to: {MaskConnectionString(_config.ConnectionString)}");

        using var command = new SqlCommand(query, connection);
        command.CommandTimeout = 120;

        using var adapter = new SqlDataAdapter(command);
        adapter.Fill(dataTable);

        Console.WriteLine($"  Retrieved {dataTable.Rows.Count} rows, {dataTable.Columns.Count} columns");
        return dataTable;
    }

    private string ResolveQuery()
    {
        // If a query file path is configured, read from file
        if (!string.IsNullOrWhiteSpace(_config.QueryFilePath))
        {
            string filePath = Path.GetFullPath(_config.QueryFilePath);
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Query file not found: {filePath}");

            string query = File.ReadAllText(filePath).Trim();
            Console.WriteLine($"  Query loaded from file: {filePath}");
            return query;
        }

        // Fall back to inline query
        if (string.IsNullOrWhiteSpace(_config.Query))
            throw new InvalidOperationException("No SQL query configured. Set either 'QueryFilePath' or 'Query' in appsettings.json.");

        return _config.Query;
    }

    private static string MaskConnectionString(string connectionString)
    {
        // Hide sensitive parts for console logging
        var builder = new SqlConnectionStringBuilder(connectionString);
        if (!string.IsNullOrEmpty(builder.Password))
            builder.Password = "****";
        return $"{builder.DataSource}/{builder.InitialCatalog}";
    }
}
