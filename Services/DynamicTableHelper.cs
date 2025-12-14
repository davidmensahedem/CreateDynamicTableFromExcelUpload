using Microsoft.Data.SqlClient;

namespace WebApplication1.Services
{
    public class DynamicTableHelper
    {
        public static string GenerateCreateTableScript(Dictionary<string, ColumnMetadata> columns, string tableName)
        {
            var columnDefinitions = new List<string>();

            foreach (var kvp in columns)
            {
                var columnName = kvp.Key;
                var metadata = kvp.Value;
                columnDefinitions.Add($"[{columnName}] {metadata.SqlDataType} NULL");
            }

            return $@"
            IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = '{tableName}')
            BEGIN
                CREATE TABLE [{tableName}] (
                    [Id] INT IDENTITY(1,1) PRIMARY KEY,
                    {string.Join(",\n        ", columnDefinitions)}
                )
            END";
        }

        public static void BulkInsert(string connectionString, string tableName, ExcelTransactionReader reader)
        {
            using (var connection = new SqlConnection(connectionString))
            {
                connection.Open();

                // Create table dynamically
                var createTableScript = GenerateCreateTableScript(reader.Columns, tableName);
                using (var cmd = new SqlCommand(createTableScript, connection))
                {
                    cmd.ExecuteNonQuery();
                }

                // Bulk insert data
                using (var bulkCopy = new SqlBulkCopy(connection))
                {
                    bulkCopy.DestinationTableName = tableName;
                    bulkCopy.BatchSize = 1000;
                    bulkCopy.BulkCopyTimeout = 300;

                    // Map columns
                    foreach (var columnName in reader.Columns.Keys)
                    {
                        bulkCopy.ColumnMappings.Add(columnName, columnName);
                    }

                    bulkCopy.WriteToServer(reader);
                }
            }
        }

        public static void PrintColumnMetadata(ExcelTransactionReader reader)
        {
            Console.WriteLine("Column Metadata:");
            Console.WriteLine(new string('-', 100));
            Console.WriteLine($"{"Sanitized Name",-25} {"Original Name",-25} {"Col #",-8} {"Data Type",-15} {"SQL Type",-15}");
            Console.WriteLine(new string('-', 100));

            foreach (var kvp in reader.Columns)
            {
                var name = kvp.Key;
                var meta = kvp.Value;
                Console.WriteLine($"{name,-25} {meta.OriginalName,-25} {meta.ColumnNumber,-8} {meta.DataType.Name,-15} {meta.SqlDataType,-15}");
            }
        }
    }
}
