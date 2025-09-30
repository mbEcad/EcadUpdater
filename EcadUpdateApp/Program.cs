using OfficeOpenXml;
using System.IO;
using Microsoft.Data.SqlClient;
using System.Text;

// Set EPPlus license context for non-commercial use
ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

Console.WriteLine("Excel Datei Leser - EcadUpdateApp");

try
{
    // Beispiel: Excel-Datei lesen
    string excelFilePath = "/var/home/maxbleh/ECAD/tmp/Mappe4.xlsx";
    
    ReadExcelFile(excelFilePath);
}
catch (Exception ex)
{
    Console.WriteLine($"Fehler beim Lesen der Excel-Datei: {ex.Message}");
}

static void ReadExcelFile(string filePath)
{
    using var package = new ExcelPackage(new FileInfo(filePath));
    var worksheet = package.Workbook.Worksheets[0];
    
    Console.WriteLine($"\nArbeitsblatt: {worksheet.Name}");
    Console.WriteLine($"Dimension: {worksheet.Dimension?.Address ?? "Leer"}");
    
    if (worksheet.Dimension == null)
    {
        Console.WriteLine("Das Arbeitsblatt ist leer.");
        return;
    }
    
    int rowCount = worksheet.Dimension.Rows;
    int colCount = worksheet.Dimension.Columns;
    
    Console.WriteLine($"Anzahl Zeilen: {rowCount}, Anzahl Spalten: {colCount}\n");
    
    // SQL Connection String - bitte anpassen
    string connectionString = "Server=ecp-sql-cl01.database.windows.net;Database=ECP-ComponentList;UID=ecpSQLAdmin;PWD=#1PW4SQL;Trusted_Connection=False; TrustServerCertificate=True;";
    
    // Liste für gesammelte SQL-Statements
    List<string> sqlStatements = new List<string>();
    
    for (int row = 2; row <= rowCount; row++)
    {
        var bauteilname = worksheet.Cells[row, 1].Value?.ToString();
        var kunde = worksheet.Cells[row, 6].Value?.ToString();
        var status = worksheet.Cells[row, 13].Value?.ToString();
        var consultation = worksheet.Cells[row, 8].Value?.ToString();
        var kommentar = worksheet.Cells[row, 12].Value?.ToString();
        Console.WriteLine($"Zeile {row}: Bauteilname='{bauteilname}', Kunde='{kunde}', Status='{status}'");
        
        if (!string.IsNullOrEmpty(bauteilname) && !string.IsNullOrEmpty(kunde))
        {
            try
            {
                var (bauteilId, kundenBauteilId) = ExecuteSqlQuery(connectionString, bauteilname, kunde);
                Console.WriteLine($"  -> Bauteilstamm ID: {bauteilId}");
                Console.WriteLine($"  -> KundenBauteilMapping ID: {kundenBauteilId}");
                
                var consultationTypeId = !string.IsNullOrEmpty(consultation) ? GetConsultationTypeId(connectionString, consultation) : "Nicht gefunden";
                Console.WriteLine($"  -> ConsultationType ID: {consultationTypeId}");

                // SQL-Statements generieren und zur Liste hinzufügen
                if (bauteilId != "Nicht gefunden" && kundenBauteilId != "Nicht gefunden" && consultationTypeId != "Nicht gefunden")
                {
                    try
                    {
                        // INSERT Statement für Comments (immer ausführen)
                        string insertSql = $"INSERT INTO [ECP-ComponentList].dbo.Comments (comment, [date], commentator, id_kundenbauteilmapping, username, commenttype, commentfor, id_consultation_type, id_component) VALUES('{kommentar}', getdate(), 'E', {kundenBauteilId}, 'import@ecp.ooo', 'answer', '', {consultationTypeId}, {bauteilId})";
                        sqlStatements.Add(insertSql);
                        Console.WriteLine($"  -> INSERT SQL: {insertSql}");
                        
                        // Prüfe ob Status 'Bauteil wird nicht mehr benötigt' ist
                        if (status == "Bauteil wird nicht mehr benötigt")
                        {
                            Console.WriteLine("  -> Status erkannt: Bauteil wird nicht mehr benötigt");
                            
                            string sql1 = $"UPDATE Bauteilstamm SET Status = 6 WHERE id = {bauteilId}";
                            string sql2 = $"UPDATE Consultations SET is_answered = 1 WHERE id_component = {bauteilId} AND id_customer_component = {kundenBauteilId}";
                            
                            sqlStatements.Add(sql1);
                            sqlStatements.Add(sql2);
                            
                            Console.WriteLine($"  -> UPDATE SQL 1: {sql1}");
                            Console.WriteLine($"  -> UPDATE SQL 2: {sql2}");
                        }
                        else
                        {
                            // Für alle anderen Status: UPDATE Consultations
                            string consultationUpdateSql = $"UPDATE Consultations SET is_answered = 1 WHERE id_customer_component = {kundenBauteilId} AND id_component = {bauteilId} AND id_consultation_type = {consultationTypeId}";
                            string sql1 = $"UPDATE Bauteilstamm SET Status = 3 WHERE id = {bauteilId}";
                            sqlStatements.Add(consultationUpdateSql);
                            Console.WriteLine($"  -> UPDATE Consultations SQL: {consultationUpdateSql}");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  -> Fehler beim Generieren der SQL-Statements: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("  -> SQL-Statements nicht generiert: IDs nicht gefunden");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  -> SQL Fehler: {ex.Message}");
            }
        }
        else
        {
            Console.WriteLine("  -> Übersprungen: Leere Werte");
        }
        Console.WriteLine();
    }
    
    // Alle gesammelten SQL-Statements anzeigen
    if (sqlStatements.Count > 0)
    {
        Console.WriteLine("=" + new string('=', 60));
        Console.WriteLine("GESAMMELTE SQL-STATEMENTS:");
        Console.WriteLine("=" + new string('=', 60));
        
        for (int i = 0; i < sqlStatements.Count; i++)
        {
            Console.WriteLine($"{i + 1}. {sqlStatements[i]}");
        }
        
        Console.WriteLine($"\nGesamt: {sqlStatements.Count} SQL-Statements gesammelt");
        
        // SQL-Statements in Transaction testen
        Console.WriteLine("\n" + "=" + new string('=', 60));
        Console.WriteLine("TESTE SQL-STATEMENTS IN TRANSACTION:");
        Console.WriteLine("=" + new string('=', 60));
        
        ExecuteStatementsInTransaction(connectionString, sqlStatements);
    }
    else
    {
        Console.WriteLine("Keine SQL-Statements zum Ausführen gesammelt.");
    }
}

static (string bauteilId, string kundenBauteilId) ExecuteSqlQuery(string connectionString, string bauteilname, string kunde)
{
    string query = @"
        SELECT b.id, k.id
        FROM Bauteilstamm b 
        LEFT JOIN KundenBauteilMapping k ON k.BauteilId = b.id 
        WHERE k.Kunde = @Kunde AND b.Bauteilname = @Bauteilname";
    
    using var connection = new SqlConnection(connectionString);
    using var command = new SqlCommand(query, connection);
    
    // Parameter hinzufügen um SQL Injection zu vermeiden
    command.Parameters.AddWithValue("@Kunde", kunde);
    command.Parameters.AddWithValue("@Bauteilname", bauteilname);
    
    connection.Open();
    using var reader = command.ExecuteReader();
    
    if (reader.Read())
    {
        var bauteilId = reader[0]?.ToString() ?? "Nicht gefunden";
        var kundenBauteilId = reader[1]?.ToString() ?? "Nicht gefunden";
        return (bauteilId, kundenBauteilId);
    }
    
    return ("Nicht gefunden", "Nicht gefunden");
}

static string GetConsultationTypeId(string connectionString, string status)
{
    string query = "SELECT id_consultation FROM ConsultationTypes WHERE de = @Status";
    
    using var connection = new SqlConnection(connectionString);
    using var command = new SqlCommand(query, connection);
    
    // Parameter hinzufügen um SQL Injection zu vermeiden
    command.Parameters.AddWithValue("@Status", status);
    
    connection.Open();
    var result = command.ExecuteScalar();
    
    return result?.ToString() ?? "9999";
}

static void ExecuteStatementsInTransaction(string connectionString, List<string> sqlStatements)
{
    using var connection = new SqlConnection(connectionString);
    connection.Open();
    
    // VORHER: Zähle aktuelle Datensätze in den betroffenen Tabellen
    Console.WriteLine("\n" + new string('-', 50));
    Console.WriteLine("VORHER-NACHHER VALIDIERUNG");
    Console.WriteLine(new string('-', 50));
    
    var beforeCounts = GetTableCounts(connection);
    Console.WriteLine("Aktuelle Datensätze VOR der Transaction:");
    foreach (var count in beforeCounts)
    {
        Console.WriteLine($"  {count.Key}: {count.Value}");
    }
    
    using var transaction = connection.BeginTransaction();
    
    try
    {
        Console.WriteLine("\nTransaction gestartet...");
        var logEntries = new List<LogEntry>();
        var startTime = DateTime.Now;
        
        for (int i = 0; i < sqlStatements.Count; i++)
        {
            try
            {
                var statementStartTime = DateTime.Now;
                using var command = new SqlCommand(sqlStatements[i], connection, transaction);
                int rowsAffected = command.ExecuteNonQuery();
                var statementEndTime = DateTime.Now;
                
                var logEntry = new LogEntry
                {
                    StatementNumber = i + 1,
                    SqlStatement = sqlStatements[i],
                    RowsAffected = rowsAffected,
                    StartTime = statementStartTime,
                    EndTime = statementEndTime,
                    Success = true,
                    ErrorMessage = null
                };
                
                logEntries.Add(logEntry);
                Console.WriteLine($"Statement {i + 1}: OK ({rowsAffected} Zeilen betroffen) - {statementEndTime:HH:mm:ss.fff}");
            }
            catch (Exception ex)
            {
                var logEntry = new LogEntry
                {
                    StatementNumber = i + 1,
                    SqlStatement = sqlStatements[i],
                    RowsAffected = 0,
                    StartTime = DateTime.Now,
                    EndTime = DateTime.Now,
                    Success = false,
                    ErrorMessage = ex.Message
                };
                
                logEntries.Add(logEntry);
                Console.WriteLine($"Statement {i + 1}: FEHLER - {ex.Message}");
                throw; // Re-throw um Transaction zu rollback
            }
        }
        
        // NACHHER: Zähle Datensätze nach der Transaction (vor Rollback)
        var afterCounts = GetTableCounts(connection, transaction);
        var endTime = DateTime.Now;
        
        Console.WriteLine("\nDatensätze NACH der Transaction (vor Rollback):");
        foreach (var count in afterCounts)
        {
            Console.WriteLine($"  {count.Key}: {count.Value}");
        }
        
        // Berechne Differenzen
        Console.WriteLine("\nÄNDERUNGEN:");
        foreach (var beforeCount in beforeCounts)
        {
            if (afterCounts.ContainsKey(beforeCount.Key))
            {
                var difference = afterCounts[beforeCount.Key] - beforeCount.Value;
                Console.WriteLine($"  {beforeCount.Key}: {beforeCount.Value} → {afterCounts[beforeCount.Key]} ({difference:+0;-0;0})");
            }
        }
        
        // Alle Statements erfolgreich - Rollback für Test
        transaction.Commit();
        
        // Detaillierte Zusammenfassung
        PrintDetailedSummary(logEntries, startTime, endTime, sqlStatements.Count);
        
        Console.WriteLine($"\n✅ ALLE {sqlStatements.Count} STATEMENTS ERFOLGREICH GETESTET!");
        Console.WriteLine("Transaction wurde zurückgerollt (Test-Modus)");
    }
    catch (Exception ex)
    {
        transaction.Rollback();
        Console.WriteLine($"\n❌ FEHLER IN TRANSACTION: {ex.Message}");
        Console.WriteLine("Transaction wurde zurückgerollt");
    }
}

static Dictionary<string, int> GetTableCounts(SqlConnection connection, SqlTransaction? transaction = null)
{
    var counts = new Dictionary<string, int>();
    
    // Zähle relevante Tabellen
    string[] tables = { "Comments", "Bauteilstamm", "Consultations" };
    
    foreach (var table in tables)
    {
        try
        {
            using var command = new SqlCommand($"SELECT COUNT(*) FROM [ECP-ComponentList].dbo.{table}", connection, transaction);
            var count = (int)command.ExecuteScalar();
            counts[table] = count;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Fehler beim Zählen von {table}: {ex.Message}");
            counts[table] = -1;
        }
    }
    
    return counts;
}

static void PrintDetailedSummary(List<LogEntry> logEntries, DateTime startTime, DateTime endTime, int totalStatements)
{
    Console.WriteLine("\n" + new string('=', 60));
    Console.WriteLine("DETAILLIERTE ZUSAMMENFASSUNG");
    Console.WriteLine(new string('=', 60));
    
    var successfulStatements = logEntries.Count(e => e.Success);
    var failedStatements = logEntries.Count(e => !e.Success);
    var totalRowsAffected = logEntries.Where(e => e.Success).Sum(e => e.RowsAffected);
    
    Console.WriteLine($"Gesamtzeit: {(endTime - startTime).TotalSeconds:F2} Sekunden");
    Console.WriteLine($"Erfolgreiche Statements: {successfulStatements}/{totalStatements}");
    Console.WriteLine($"Fehlgeschlagene Statements: {failedStatements}");
    Console.WriteLine($"Gesamte betroffene Zeilen: {totalRowsAffected}");
    
    // Gruppiere nach Statement-Typ
    var insertStatements = logEntries.Where(e => e.SqlStatement.TrimStart().StartsWith("INSERT", StringComparison.OrdinalIgnoreCase)).ToList();
    var updateStatements = logEntries.Where(e => e.SqlStatement.TrimStart().StartsWith("UPDATE", StringComparison.OrdinalIgnoreCase)).ToList();
    
    Console.WriteLine($"\nStatement-Typen:");
    Console.WriteLine($"  INSERT: {insertStatements.Count} ({insertStatements.Sum(e => e.RowsAffected)} Zeilen)");
    Console.WriteLine($"  UPDATE: {updateStatements.Count} ({updateStatements.Sum(e => e.RowsAffected)} Zeilen)");
    
    // Zeige fehlgeschlagene Statements
    if (failedStatements > 0)
    {
        Console.WriteLine($"\nFehlgeschlagene Statements:");
        foreach (var failed in logEntries.Where(e => !e.Success))
        {
            Console.WriteLine($"  Statement {failed.StatementNumber}: {failed.ErrorMessage}");
        }
    }
}

public class LogEntry
{
    public int StatementNumber { get; set; }
    public string SqlStatement { get; set; } = string.Empty;
    public int RowsAffected { get; set; }
    public DateTime StartTime { get; set; }
    public DateTime EndTime { get; set; }
    public bool Success { get; set; }
    public string? ErrorMessage { get; set; }
}