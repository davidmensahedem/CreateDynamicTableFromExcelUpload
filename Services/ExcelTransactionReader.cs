using OfficeOpenXml;
using System.Data;
namespace WebApplication1.Services
{
    public class ColumnMetadata
    {
        public string OriginalName { get; set; }
        public int ColumnNumber { get; set; }
        public Type DataType { get; set; }
        public string SqlDataType { get; set; }
    }
    public class ExcelTransactionReader : IDataReader
    {
        private readonly ExcelWorksheet _worksheet;
        private readonly Dictionary<string, ColumnMetadata> _columns;
        private readonly List<string> _columnNames;
        private readonly int _startRow;
        private readonly int _endRow;
        private int _currentRow;
        private bool _disposed;

        public Dictionary<string, ColumnMetadata> Columns => _columns;

        public ExcelTransactionReader(ExcelWorksheet worksheet, int headerRow = 1, bool detectDataTypes = true)
        {
            _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
            _startRow = headerRow + 1;
            _endRow = worksheet.Dimension?.End.Row ?? 0;
            _currentRow = _startRow - 1;

            _columns = [];
            _columnNames = [];

            if (worksheet.Dimension != null)
            {
                for (int col = 1; col <= worksheet.Dimension.End.Column; col++)
                {
                    var headerValue = worksheet.Cells[headerRow, col].Value?.ToString() ?? $"Column{col}";
                    var sanitizedName = SanitizeColumnName(headerValue, $"{col}");

                    // Ensure unique column names
                    var uniqueName = GetUniqueColumnName(sanitizedName);

                    var metadata = new ColumnMetadata
                    {
                        OriginalName = headerValue,
                        ColumnNumber = col,
                        DataType = detectDataTypes ? DetectDataType(col) : typeof(string),
                    };
                    metadata.SqlDataType = MapToSqlType(metadata.DataType);

                    _columns[uniqueName] = metadata;
                    _columnNames.Add(uniqueName);
                }
            }
        }

        public int FieldCount => _columns.Count;
        public object this[int i] => GetValue(i);
        public object this[string name] => GetValue(GetOrdinal(name));
        public int Depth => 0;
        public bool IsClosed => _disposed;
        public int RecordsAffected => -1;

        private string MapToSqlType(Type dataType)
        {
            if (dataType == typeof(int))
                return "INT";
            if (dataType == typeof(long))
                return "BIGINT";
            if (dataType == typeof(decimal) || dataType == typeof(double) || dataType == typeof(float))
                return "DECIMAL(18,2)";
            if (dataType == typeof(DateTime))
                return "DATETIME";
            if (dataType == typeof(bool))
                return "BIT";
            if (dataType == typeof(Guid))
                return "UNIQUEIDENTIFIER";

            return "NVARCHAR(MAX)";
        }

        private string GetUniqueColumnName(string baseName)
        {
            if (!_columns.ContainsKey(baseName))
                return baseName;

            int counter = 1;
            string uniqueName;
            do
            {
                uniqueName = $"{baseName}_{counter}";
                counter++;
            } while (_columns.ContainsKey(uniqueName));

            return uniqueName;
        }

        public bool Read()
        {
            if (_currentRow >= _endRow)
                return false;

            _currentRow++;
            return _currentRow <= _endRow;
        }

        public object GetValue(int i)
        {
            if (i < 0 || i >= _columnNames.Count)
                throw new IndexOutOfRangeException();

            var columnName = _columnNames[i];
            var metadata = _columns[columnName];
            var cellValue = _worksheet.Cells[_currentRow, metadata.ColumnNumber].Value;

            if (cellValue == null)
                return DBNull.Value;

            // Convert to target data type
            try
            {
                // Handle DateTime separately to prevent Excel OLE date being treated as a number
                if (metadata.DataType == typeof(DateTime))
                {
                    // Check if the value is numeric (Excel OLE date)
                    if (cellValue is double oleDateValue && LooksLikeExcelOADate(oleDateValue))
                    {
                        // Convert Excel OLE date (numeric value) to DateTime
                        return DateTime.FromOADate(oleDateValue);
                    }

                    return Convert.ToDateTime(cellValue);
                }

                if (metadata.DataType == typeof(int))
                    return Convert.ToInt32(cellValue);
                if (metadata.DataType == typeof(decimal))
                    return Convert.ToDecimal(cellValue);
                if (metadata.DataType == typeof(bool))
                    return Convert.ToBoolean(cellValue);

                return cellValue.ToString();
            }
            catch
            {
                // In case of any conversion failure, return as string
                return cellValue.ToString();
            }
        }

        private bool LooksLikeExcelOADate(double value)
        {
            return value > 20000 && value < 60000;
        }

        public object GetValue2(int i)
        {
            if (i < 0 || i >= _columnNames.Count)
                throw new IndexOutOfRangeException();

            var columnName = _columnNames[i];
            var metadata = _columns[columnName];
            var cellValue = _worksheet.Cells[_currentRow, metadata.ColumnNumber].Value;

            if (cellValue == null)
                return DBNull.Value;

            // Convert to target data type
            try
            {
                if (metadata.DataType == typeof(int))
                    return Convert.ToInt32(cellValue);
                if (metadata.DataType == typeof(decimal))
                    return Convert.ToDecimal(cellValue);
                if (metadata.DataType == typeof(DateTime))
                    return Convert.ToDateTime(cellValue);
                if (metadata.DataType == typeof(bool))
                    return Convert.ToBoolean(cellValue);

                return cellValue.ToString();
            }
            catch
            {
                return cellValue.ToString();
            }
        }

        public string GetName(int i)
        {
            if (i < 0 || i >= _columnNames.Count)
                throw new IndexOutOfRangeException();
            return _columnNames[i];
        }

        public int GetOrdinal(string name)
        {
            var index = _columnNames.IndexOf(name);
            if (index == -1)
                throw new IndexOutOfRangeException($"Column '{name}' not found");
            return index;
        }

        public string GetDataTypeName(int i) => GetFieldType(i).Name;

        public Type GetFieldType(int i)
        {
            var columnName = _columnNames[i];
            return _columns[columnName].DataType;
        }

        public bool IsDBNull(int i)
        {
            var value = GetValue(i);
            return value == null || value == DBNull.Value;
        }

        public int GetValues(object[] values)
        {
            int count = Math.Min(values.Length, _columnNames.Count);
            for (int i = 0; i < count; i++)
                values[i] = GetValue(i);
            return count;
        }

        public DataTable GetSchemaTable()
        {
            var schemaTable = new DataTable();
            schemaTable.Columns.Add("ColumnName", typeof(string));
            schemaTable.Columns.Add("OriginalName", typeof(string));
            schemaTable.Columns.Add("ColumnOrdinal", typeof(int));
            schemaTable.Columns.Add("ColumnNumber", typeof(int));
            schemaTable.Columns.Add("DataType", typeof(Type));
            schemaTable.Columns.Add("SqlDataType", typeof(string));

            for (int i = 0; i < _columnNames.Count; i++)
            {
                var columnName = _columnNames[i];
                var metadata = _columns[columnName];

                var row = schemaTable.NewRow();
                row["ColumnName"] = columnName;
                row["OriginalName"] = metadata.OriginalName;
                row["ColumnOrdinal"] = i;
                row["ColumnNumber"] = metadata.ColumnNumber;
                row["DataType"] = metadata.DataType;
                row["SqlDataType"] = metadata.SqlDataType;
                schemaTable.Rows.Add(row);
            }

            return schemaTable;
        }

        private string SanitizeColumnName(string name, string colNumber)
        {
            if (string.IsNullOrWhiteSpace(name))
                return $"Column_{colNumber}";

            // Remove invalid characters for SQL column names
            var sanitized = new string(name.Where(c => char.IsLetterOrDigit(c) || c == '_').ToArray());

            // Ensure it doesn't start with a number
            if (string.IsNullOrEmpty(sanitized) || char.IsDigit(sanitized[0]))
                sanitized = "_" + sanitized;

            return sanitized;
        }

        private Type TryParseValue(string value)
        {
            object cellValue = value?.Trim();
            DateTime dateValue = default;
            string stringValue = null;
            decimal decimalValue = default;

            try
            {
                switch (cellValue)
                {
                    case DateTime dt:
                        dateValue = dt;
                        stringValue = dt.ToString("dd/MM/yyyy");
                        decimalValue = Convert.ToDecimal(dt.ToOADate());
                        return typeof(DateTime);

                    case double d:
                        decimalValue = Convert.ToDecimal(d);
                        if (LooksLikeExcelOADate(d))
                        {
                            try
                            {
                                var parsed = DateTime.FromOADate(d);
                                dateValue = parsed;
                                stringValue = parsed.ToString("dd/MM/yyyy");
                                return typeof(DateTime);
                            }
                            catch
                            {
                                // Keep as numeric string if date conversion fails
                                stringValue = d.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
                            }
                        }
                        else
                        {
                            stringValue = d.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
                        }
                        return typeof(decimal);

                    case decimal dec:
                        decimalValue = dec;
                        var dAsDouble = Convert.ToDouble(dec);
                        if (LooksLikeExcelOADate(dAsDouble))
                        {
                            try
                            {
                                var parsed = DateTime.FromOADate(dAsDouble);
                                dateValue = parsed;
                                stringValue = parsed.ToString("dd/MM/yyyy");
                                return typeof(DateTime);
                            }
                            catch
                            {
                                stringValue = dec.ToString(System.Globalization.CultureInfo.InvariantCulture);
                            }
                        }
                        else
                        {
                            stringValue = dec.ToString(System.Globalization.CultureInfo.InvariantCulture);
                        }
                        return typeof(decimal);

                    case int i:
                        decimalValue = i;
                        var iAsDouble = Convert.ToDouble(i);
                        if (LooksLikeExcelOADate(iAsDouble))
                        {
                            try
                            {
                                var parsed = DateTime.FromOADate(iAsDouble);
                                dateValue = parsed;
                                stringValue = parsed.ToString("dd/MM/yyyy");
                                return typeof(DateTime);
                            }
                            catch
                            {
                                stringValue = i.ToString();
                            }
                        }
                        else
                        {
                            stringValue = i.ToString();
                        }
                        return typeof(decimal);

                    default:
                        {
                            // Fallback: treat as string and attempt parsing
                            var raw = cellValue?.ToString()?.Trim() ?? string.Empty;
                            stringValue = raw;

                            if (string.IsNullOrEmpty(raw))
                            {
                                // nothing more to do
                                break;
                            }

                            // Try DateTime parse (invariant culture, allow common formats)
                            if (DateTime.TryParse(raw, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var parsedDate))
                            {
                                dateValue = parsedDate;
                                stringValue = parsedDate.ToString("dd/MM/yyyy");
                                return typeof(DateTime);
                            }
                            else
                            {
                                // Try numeric parse using invariant culture (allow thousands, decimals)
                                if (double.TryParse(raw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var parsedDouble))
                                {
                                    decimalValue = Convert.ToDecimal(parsedDouble);
                                    if (LooksLikeExcelOADate(parsedDouble))
                                    {
                                        try
                                        {
                                            var parsedFromOa = DateTime.FromOADate(parsedDouble);
                                            dateValue = parsedFromOa;
                                            stringValue = parsedFromOa.ToString("dd/MM/yyyy");
                                            return typeof(DateTime);
                                        }
                                        catch
                                        {
                                            // keep numeric string
                                        }
                                    }
                                    return typeof(decimal);
                                }
                            }
                            break;
                        }
                }
            }
            catch
            {
                // Handle unexpected errors gracefully
                return typeof(string);
            }

            // Default return type if no match found
            return typeof(string);
        }


        private Type TryParseValue2(string value)
        {
            if (bool.TryParse(value, out _))
                return typeof(bool);

            string[] dateFormats = new string[] { "MM/dd/yyyy", "yyyy-MM-dd", "M/d/yyyy", "M/d/yyyy HH:mm:ss" };
            if (DateTime.TryParseExact(value, dateFormats, null, System.Globalization.DateTimeStyles.None, out _))
                return typeof(DateTime);

            if (decimal.TryParse(value, out _))
                return typeof(decimal);

            if (long.TryParse(value, out _))
                return typeof(long);

            return typeof(string);
        }

        private Type DetectDataType(int columnNumber)
        {
            var sampleSize = Math.Min(100, _endRow - _startRow + 1);
            var types = new Dictionary<Type, int>();

            for (int row = _startRow; row < _startRow + sampleSize && row <= _endRow; row++)
            {
                var value = _worksheet.Cells[row, columnNumber].Value;
                if (value == null) continue;

                // Try to parse the value to different common types, with prioritized order
                Type detectedType = TryParseValue(value.ToString());

                if (detectedType != null)
                {
                    if (!types.ContainsKey(detectedType))
                        types[detectedType] = 0;

                    types[detectedType]++;
                }
                else
                {
                    // Fallback to string if no matching type is found
                    if (!types.ContainsKey(typeof(string)))
                        types[typeof(string)] = 0;

                    types[typeof(string)]++;
                }
            }

            if (types.Count == 0)
                return typeof(string);

            // Return the most common type, defaulting to string if mixed
            var dominantType = types.OrderByDescending(x => x.Value).First().Key;

            // If less than 80% of values match the dominant type, use string
            var totalValues = types.Values.Sum();
            if (types[dominantType] < totalValues * 0.8)
                return typeof(string);

            return dominantType;
        }

        public void Close() => Dispose();

        public void Dispose()
        {
            if (!_disposed)
            {
                _disposed = true;
            }
        }

        // Required interface methods
        public bool NextResult() => false;
        public bool GetBoolean(int i) => Convert.ToBoolean(GetValue(i));
        public byte GetByte(int i) => Convert.ToByte(GetValue(i));
        public long GetBytes(int i, long fieldOffset, byte[] buffer, int bufferoffset, int length) => 0;
        public char GetChar(int i) => Convert.ToChar(GetValue(i));
        public long GetChars(int i, long fieldoffset, char[] buffer, int bufferoffset, int length) => 0;
        public IDataReader GetData(int i) => throw new NotImplementedException();
        public DateTime GetDateTime(int i) => Convert.ToDateTime(GetValue(i));
        public decimal GetDecimal(int i) => Convert.ToDecimal(GetValue(i));
        public double GetDouble(int i) => Convert.ToDouble(GetValue(i));
        public float GetFloat(int i) => Convert.ToSingle(GetValue(i));
        public Guid GetGuid(int i) => Guid.Parse(GetValue(i).ToString());
        public short GetInt16(int i) => Convert.ToInt16(GetValue(i));
        public int GetInt32(int i) => Convert.ToInt32(GetValue(i));
        public long GetInt64(int i) => Convert.ToInt64(GetValue(i));
        public string GetString(int i) => GetValue(i)?.ToString();
    }
}
