// Services/ExcelService.cs

using OfficeOpenXml;
using Dossier.Models;
using System.Globalization;

namespace Dossier.Services;

public class ExcelService : IExcelService
{
    public List<string> GetSheetNames(string filePath)
    {
        var sheetNames = new List<string>();
        using var package = new ExcelPackage(new FileInfo(filePath));
        foreach (var worksheet in package.Workbook.Worksheets)
        {
            sheetNames.Add(worksheet.Name);
        }
        return sheetNames;
    }

    public List<StudentRecord> LoadStudentsFromFile(string filePath, string sheetName = "Dept In-tray")
    {
        var students = new List<StudentRecord>();
        using var package = new ExcelPackage(new FileInfo(filePath));
        var worksheet = package.Workbook.Worksheets[sheetName];
        if (worksheet == null)
        {
            worksheet = package.Workbook.Worksheets.FirstOrDefault();
            if (worksheet == null) throw new InvalidOperationException("No worksheets found.");
        }
        
        int studentNoCol = -1;
        int decisionCol = -1;
        int nameCol = -1;
        int forenameCol = -1;
        int surnameCol = -1;
        int programmeCol = -1;
        int receivedDateCol = -1;
        int dueDateCol = -1;
        int dobCol = -1;
        int batchCol = -1;
        int feeStatusCol = -1;
        int ukGradeCol = -1;
        int qualityRankCol = -1;
        int personalTutorCol = -1;
        int patRequiredCol = -1;
        int routeCol = -1;

        int headerRow = 1;
        int colCount = worksheet.Dimension?.Columns ?? 0;
        
        Console.WriteLine("=== Excel Column Headers ===");
        for (int col = 1; col <= colCount; col++)
        {
            string header = worksheet.Cells[headerRow, col].Value?.ToString()?.Trim() ?? "";
            Console.WriteLine($"  Column {col}: '{header}'");
        }
        
        for (int col = 1; col <= colCount; col++)
        {
            string header = worksheet.Cells[headerRow, col].Value?.ToString()?.Trim().ToLowerInvariant() ?? "";
            
            if (string.IsNullOrEmpty(header)) continue;

            if (studentNoCol == -1 && (header == "studentno" || header == "student_no" || header == "student number" || header == "student id" || header == "id"))
                studentNoCol = col;
            
            if (decisionCol == -1 && (header == "decision" || header == "status" || header == "offer"))
                decisionCol = col;
            
            if (nameCol == -1 && (header == "name" || header == "applicant name" || header == "student name"))
                nameCol = col;
                
            if (forenameCol == -1 && (header == "forename" || header == "firstname" || header == "first name"))
                forenameCol = col;
            
            if (surnameCol == -1 && (header == "surname" || header == "lastname" || header == "last name"))
                surnameCol = col;

            if (programmeCol == -1 && header == "programme")
                programmeCol = col;

            if (receivedDateCol == -1 && (header == "receiveddate" || header == "received date" || header == "received on" || header == "receivedon"))
                receivedDateCol = col;

            if (dueDateCol == -1 && (header == "duedate" || header == "due date"))
                dueDateCol = col;

            if (dobCol == -1 && (header == "dateofbirth" || header == "date of birth" || header == "dob" || header == "birthdate" || header == "birth date"))
                dobCol = col;

            if (batchCol == -1 && header == "batch")
                batchCol = col;
            if (feeStatusCol == -1 && (header == "feestatus" || header == "fee status" || header == "fee_status"))
                feeStatusCol = col;
            if (ukGradeCol == -1 && (header == "ukgrade" || header == "uk grade" || header == "uk_grade"))
                ukGradeCol = col;
            if (qualityRankCol == -1 && (header == "applicationqualityrank" || header == "application quality rank"
                || header == "at note (ranking)" || header == "atnote(ranking)" || header == "at note ranking"
                || header == "at ranking" || header == "atranking" || header == "ranking"))
                qualityRankCol = col;

            // PAT tab: the tutor code to assign. Matches the PIVOT column (e.g. "2026-27 PAT (PIVOT)").
            if (personalTutorCol == -1 && (header == "personal tutor" || header == "pat code" || header == "tutor code"
                || header == "personal tutor allocation" || header == "pat (pivot)"))
                personalTutorCol = col;

            // PAT tab: the "PAT Required" column — an "N" here means skip the record.
            if (patRequiredCol == -1 && header == "pat required")
                patRequiredCol = col;

            // PAT tab: the "Route" column (programme name used to derive the Portico route code).
            if (routeCol == -1 && header == "route")
                routeCol = col;
        }

        for (int col = 1; col <= colCount; col++)
        {
            string header = worksheet.Cells[headerRow, col].Value?.ToString()?.Trim().ToLowerInvariant() ?? "";
            if (string.IsNullOrEmpty(header)) continue;

            if (studentNoCol == -1 && header.Contains("student") && header.Contains("no")) studentNoCol = col;

            // "(PIVOT)" uniquely marks the tutor-code column; avoids matching "PAT Required".
            if (personalTutorCol == -1 && (header.Contains("pivot") || (header.Contains("personal") && header.Contains("tutor"))))
                personalTutorCol = col;

            if (patRequiredCol == -1 && header.Contains("pat") && header.Contains("required"))
                patRequiredCol = col;

            if (routeCol == -1 && header.Contains("route"))
                routeCol = col;
            if (decisionCol == -1 && header.Contains("decision")) decisionCol = col;

            if (programmeCol == -1 && (header == "prog" || header == "progcode" || header == "prog code" || header == "progshort" || header == "route"))
                programmeCol = col;

            if (forenameCol == -1 && header.Contains("forename")) forenameCol = col;
            if (surnameCol == -1 && header.Contains("surname")) surnameCol = col;

            if (receivedDateCol == -1 && header.Contains("received")) receivedDateCol = col;
            if (dueDateCol == -1 && header.Contains("due") && header.Contains("date")) dueDateCol = col;
            if (dobCol == -1 && (header.Contains("birth") || header == "dob")) dobCol = col;

            if (batchCol == -1 && header.Contains("batch")) batchCol = col;
            if (feeStatusCol == -1 && header.Contains("fee") && header.Contains("status")) feeStatusCol = col;
            if (ukGradeCol == -1 && header.Contains("uk") && header.Contains("grade")) ukGradeCol = col;
            // Never match "THERanking" (the institution's Times Higher Education ranking) — the
            // application quality rank lives in "AT Ranking" / "AT Note (Ranking)".
            if (qualityRankCol == -1 && header.Contains("rank") && !header.Contains("theranking")) qualityRankCol = col;
        }

        Console.WriteLine($"=== Detected Columns ===");
        Console.WriteLine($"  StudentNo column: {studentNoCol}");
        Console.WriteLine($"  Decision column: {decisionCol}");
        
        if (nameCol > 0) Console.WriteLine($"  Name column: {nameCol}");
        if (forenameCol > 0) Console.WriteLine($"  Forename column: {forenameCol}");
        if (surnameCol > 0) Console.WriteLine($"  Surname column: {surnameCol}");
        
        Console.WriteLine($"  Programme column: {programmeCol}");
        
        if (studentNoCol == -1) throw new InvalidOperationException("Could not find StudentNo column.");
        if (decisionCol == -1)
        {
            Console.WriteLine("WARNING: Decision column not found. Accept/Reject processing won't work, but Merge Overview will.");
        }
        if (programmeCol == -1)
        {
            Console.WriteLine("WARNING: Programme column not found! Row matching may fail.");
        }

        int rowCount = worksheet.Dimension?.Rows ?? 0;

        // Detect the Portico programme-code column by value shape (e.g. "TMSCOMSDDI19"),
        // independent of the (possibly duplicated) "Programme" header.
        int programmeCodeCol = -1;
        for (int col = 1; col <= colCount && programmeCodeCol == -1; col++)
        {
            for (int probe = headerRow + 1; probe <= Math.Min(rowCount, headerRow + 20); probe++)
            {
                var sample = worksheet.Cells[probe, col].Value?.ToString()?.Trim() ?? "";
                if (LooksLikeProgrammeCode(sample)) { programmeCodeCol = col; break; }
            }
        }
        if (programmeCodeCol > 0) Console.WriteLine($"  Programme CODE column: {programmeCodeCol}");

        for (int row = headerRow + 1; row <= rowCount; row++)
        {
            string? studentNo = worksheet.Cells[row, studentNoCol].Value?.ToString()?.Trim();
            if (string.IsNullOrWhiteSpace(studentNo)) continue;

            string programmeValue = programmeCol > 0 ? worksheet.Cells[row, programmeCol].Value?.ToString()?.Trim() ?? "" : "";

            string forename = "";
            string surname = "";

            if (nameCol > 0)
            {
                var fullName = worksheet.Cells[row, nameCol].Value?.ToString()?.Trim() ?? "";
                var nameParts = fullName.Split(' ', 2);
                forename = nameParts.Length > 0 ? nameParts[0] : "";
                surname = nameParts.Length > 1 ? nameParts[1] : "";
            }
            else
            {
                forename = forenameCol > 0 ? worksheet.Cells[row, forenameCol].Value?.ToString()?.Trim() ?? "" : "";
                surname = surnameCol > 0 ? worksheet.Cells[row, surnameCol].Value?.ToString()?.Trim() ?? "" : "";
            }

            var record = new StudentRecord
            {
                StudentNo = studentNo,
                Decision = decisionCol > 0 ? worksheet.Cells[row, decisionCol].Value?.ToString()?.Trim() ?? "" : "",
                Forename = forename,
                Surname = surname,
                Programme = programmeValue,
                ReceivedDate = receivedDateCol > 0 ? ParseExcelDate(worksheet.Cells[row, receivedDateCol]) : null,
                DueDate = dueDateCol > 0 ? ParseExcelDate(worksheet.Cells[row, dueDateCol]) : null,
                DateOfBirth = dobCol > 0 ? ParseExcelDate(worksheet.Cells[row, dobCol]) : null,
                Status = ProcessingStatus.Pending,
                Batch = batchCol > 0 ? worksheet.Cells[row, batchCol].Value?.ToString()?.Trim() ?? "" : "",
                FeeStatus = feeStatusCol > 0 ? worksheet.Cells[row, feeStatusCol].Value?.ToString()?.Trim() ?? "" : "",
                UKGrade = ukGradeCol > 0 ? worksheet.Cells[row, ukGradeCol].Value?.ToString()?.Trim() ?? "" : "",
                ApplicationQualityRank = qualityRankCol > 0 ? worksheet.Cells[row, qualityRankCol].Value?.ToString()?.Trim() ?? "" : "",
                PersonalTutor = personalTutorCol > 0 ? worksheet.Cells[row, personalTutorCol].Value?.ToString()?.Trim() ?? "" : "",
                PatRequired = patRequiredCol > 0 ? worksheet.Cells[row, patRequiredCol].Value?.ToString()?.Trim() ?? "" : "",
                Route = routeCol > 0 ? worksheet.Cells[row, routeCol].Value?.ToString()?.Trim() ?? "" : "",
                ProgrammeCode = programmeCodeCol > 0 ? worksheet.Cells[row, programmeCodeCol].Value?.ToString()?.Trim() ?? "" : "",
            };

            if (students.Count < 5)
            {
                Console.WriteLine($"  Loaded: StudentNo={record.StudentNo}, Decision={record.Decision}, Name={record.Forename} {record.Surname}, Programme='{record.Programme}'");
            }

            students.Add(record);
        }

        Console.WriteLine($"=== Total loaded: {students.Count} students ===");
        return students;
    }

    public List<StudentRecord> LoadStudentsFromCsv(string filePath)
    {
        var students = new List<StudentRecord>();
        var lines = File.ReadAllLines(filePath);

        if (lines.Length == 0) throw new InvalidOperationException("CSV file is empty.");

        // Parse header row - detect delimiter (comma or tab)
        var delimiter = lines[0].Contains('\t') ? '\t' : ',';
        var headers = ParseCsvLine(lines[0], delimiter);

        Console.WriteLine("=== CSV Column Headers ===");
        for (int col = 0; col < headers.Length; col++)
        {
            Console.WriteLine($"  Column {col}: '{headers[col]}'");
        }

        int studentNoCol = -1;
        int decisionCol = -1;
        int nameCol = -1;
        int forenameCol = -1;
        int surnameCol = -1;
        int programmeCol = -1;
        int receivedDateCol = -1;
        int dueDateCol = -1;
        int dobCol = -1;
        int batchCol = -1;
        int feeStatusCol = -1;
        int ukGradeCol = -1;
        int qualityRankCol = -1;
        int personalTutorCol = -1;
        int patRequiredCol = -1;
        int routeCol = -1;

        // Pass 1: exact match
        for (int col = 0; col < headers.Length; col++)
        {
            string header = headers[col].Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(header)) continue;

            if (studentNoCol == -1 && (header == "studentno" || header == "student_no" || header == "student number" || header == "student id" || header == "id"))
                studentNoCol = col;

            if (decisionCol == -1 && (header == "decision" || header == "status" || header == "offer"))
                decisionCol = col;

            if (nameCol == -1 && (header == "name" || header == "applicant name" || header == "student name"))
                nameCol = col;

            if (forenameCol == -1 && (header == "forename" || header == "firstname" || header == "first name"))
                forenameCol = col;

            if (surnameCol == -1 && (header == "surname" || header == "lastname" || header == "last name"))
                surnameCol = col;

            if (programmeCol == -1 && header == "programme")
                programmeCol = col;

            if (receivedDateCol == -1 && (header == "receiveddate" || header == "received date" || header == "received on" || header == "receivedon"))
                receivedDateCol = col;

            if (dueDateCol == -1 && (header == "duedate" || header == "due date"))
                dueDateCol = col;

            if (dobCol == -1 && (header == "dateofbirth" || header == "date of birth" || header == "dob" || header == "birthdate" || header == "birth date"))
                dobCol = col;

            if (batchCol == -1 && header == "batch")
                batchCol = col;
            if (feeStatusCol == -1 && (header == "feestatus" || header == "fee status" || header == "fee_status"))
                feeStatusCol = col;
            if (ukGradeCol == -1 && (header == "ukgrade" || header == "uk grade" || header == "uk_grade"))
                ukGradeCol = col;
            if (qualityRankCol == -1 && (header == "applicationqualityrank" || header == "application quality rank"
                || header == "at note (ranking)" || header == "atnote(ranking)" || header == "at note ranking"
                || header == "at ranking" || header == "atranking" || header == "ranking"))
                qualityRankCol = col;

            // PAT tab: the tutor code to assign. Matches the PIVOT column (e.g. "2026-27 PAT (PIVOT)").
            if (personalTutorCol == -1 && (header == "personal tutor" || header == "pat code" || header == "tutor code"
                || header == "personal tutor allocation" || header == "pat (pivot)"))
                personalTutorCol = col;

            // PAT tab: the "PAT Required" column — an "N" here means skip the record.
            if (patRequiredCol == -1 && header == "pat required")
                patRequiredCol = col;

            // PAT tab: the "Route" column (programme name used to derive the Portico route code).
            if (routeCol == -1 && header == "route")
                routeCol = col;
        }

        // Pass 2: fuzzy match
        for (int col = 0; col < headers.Length; col++)
        {
            string header = headers[col].Trim().ToLowerInvariant();
            if (string.IsNullOrEmpty(header)) continue;

            if (studentNoCol == -1 && header.Contains("student") && header.Contains("no")) studentNoCol = col;

            // "(PIVOT)" uniquely marks the tutor-code column; avoids matching "PAT Required".
            if (personalTutorCol == -1 && (header.Contains("pivot") || (header.Contains("personal") && header.Contains("tutor"))))
                personalTutorCol = col;

            if (patRequiredCol == -1 && header.Contains("pat") && header.Contains("required"))
                patRequiredCol = col;

            if (routeCol == -1 && header.Contains("route"))
                routeCol = col;
            if (decisionCol == -1 && header.Contains("decision")) decisionCol = col;

            if (programmeCol == -1 && (header == "prog" || header == "progcode" || header == "prog code" || header == "progshort" || header == "route"))
                programmeCol = col;

            if (forenameCol == -1 && header.Contains("forename")) forenameCol = col;
            if (surnameCol == -1 && header.Contains("surname")) surnameCol = col;

            if (receivedDateCol == -1 && header.Contains("received")) receivedDateCol = col;
            if (dueDateCol == -1 && header.Contains("due") && header.Contains("date")) dueDateCol = col;
            if (dobCol == -1 && (header.Contains("birth") || header == "dob")) dobCol = col;

            if (batchCol == -1 && header.Contains("batch")) batchCol = col;
            if (feeStatusCol == -1 && header.Contains("fee") && header.Contains("status")) feeStatusCol = col;
            if (ukGradeCol == -1 && header.Contains("uk") && header.Contains("grade")) ukGradeCol = col;
            // Never match "THERanking" (the institution's Times Higher Education ranking) — the
            // application quality rank lives in "AT Ranking" / "AT Note (Ranking)".
            if (qualityRankCol == -1 && header.Contains("rank") && !header.Contains("theranking")) qualityRankCol = col;
        }

        // Detect the Portico programme-code column by value shape (e.g. "TMSCOMSDDI19").
        int programmeCodeCol = -1;
        for (int col = 0; col < headers.Length && programmeCodeCol == -1; col++)
        {
            for (int r = 1; r < Math.Min(lines.Length, 21); r++)
            {
                if (string.IsNullOrWhiteSpace(lines[r])) continue;
                var f = ParseCsvLine(lines[r], delimiter);
                var sample = col < f.Length ? f[col].Trim() : "";
                if (LooksLikeProgrammeCode(sample)) { programmeCodeCol = col; break; }
            }
        }

        Console.WriteLine($"=== Detected Columns ===");
        Console.WriteLine($"  StudentNo column: {studentNoCol}");
        Console.WriteLine($"  Decision column: {decisionCol}");
        if (programmeCodeCol >= 0) Console.WriteLine($"  Programme CODE column: {programmeCodeCol}");
        if (nameCol >= 0) Console.WriteLine($"  Name column: {nameCol}");
        if (forenameCol >= 0) Console.WriteLine($"  Forename column: {forenameCol}");
        if (surnameCol >= 0) Console.WriteLine($"  Surname column: {surnameCol}");
        Console.WriteLine($"  Programme column: {programmeCol}");

        if (studentNoCol == -1) throw new InvalidOperationException("Could not find StudentNo column in CSV.");
        if (decisionCol == -1)
        {
            Console.WriteLine("WARNING: Decision column not found in CSV. Accept/Reject processing won't work, but Merge Overview will.");
        }
        if (programmeCol == -1)
        {
            Console.WriteLine("WARNING: Programme column not found! Row matching may fail.");
        }

        // Parse data rows
        for (int row = 1; row < lines.Length; row++)
        {
            if (string.IsNullOrWhiteSpace(lines[row])) continue;

            var fields = ParseCsvLine(lines[row], delimiter);

            string studentNo = studentNoCol < fields.Length ? fields[studentNoCol].Trim() : "";
            if (string.IsNullOrWhiteSpace(studentNo)) continue;

            string programmeValue = programmeCol >= 0 && programmeCol < fields.Length
                ? fields[programmeCol].Trim() : "";

            string forename = "";
            string surname = "";

            if (nameCol >= 0 && nameCol < fields.Length)
            {
                var fullName = fields[nameCol].Trim();
                var nameParts = fullName.Split(' ', 2);
                forename = nameParts.Length > 0 ? nameParts[0] : "";
                surname = nameParts.Length > 1 ? nameParts[1] : "";
            }
            else
            {
                forename = forenameCol >= 0 && forenameCol < fields.Length ? fields[forenameCol].Trim() : "";
                surname = surnameCol >= 0 && surnameCol < fields.Length ? fields[surnameCol].Trim() : "";
            }

            var record = new StudentRecord
            {
                StudentNo = studentNo,
                Decision = decisionCol >= 0 && decisionCol < fields.Length ? fields[decisionCol].Trim() : "",
                Forename = forename,
                Surname = surname,
                Programme = programmeValue,
                ReceivedDate = receivedDateCol >= 0 && receivedDateCol < fields.Length ? ParseDateString(fields[receivedDateCol].Trim()) : null,
                DueDate = dueDateCol >= 0 && dueDateCol < fields.Length ? ParseDateString(fields[dueDateCol].Trim()) : null,
                DateOfBirth = dobCol >= 0 && dobCol < fields.Length ? ParseDateString(fields[dobCol].Trim()) : null,
                Status = ProcessingStatus.Pending,
                Batch = batchCol >= 0 && batchCol < fields.Length ? fields[batchCol].Trim() : "",
                FeeStatus = feeStatusCol >= 0 && feeStatusCol < fields.Length ? fields[feeStatusCol].Trim() : "",
                UKGrade = ukGradeCol >= 0 && ukGradeCol < fields.Length ? fields[ukGradeCol].Trim() : "",
                ApplicationQualityRank = qualityRankCol >= 0 && qualityRankCol < fields.Length ? fields[qualityRankCol].Trim() : "",
                PersonalTutor = personalTutorCol >= 0 && personalTutorCol < fields.Length ? fields[personalTutorCol].Trim() : "",
                PatRequired = patRequiredCol >= 0 && patRequiredCol < fields.Length ? fields[patRequiredCol].Trim() : "",
                Route = routeCol >= 0 && routeCol < fields.Length ? fields[routeCol].Trim() : "",
                ProgrammeCode = programmeCodeCol >= 0 && programmeCodeCol < fields.Length ? fields[programmeCodeCol].Trim() : "",
            };

            if (students.Count < 5)
            {
                Console.WriteLine($"  Loaded: StudentNo={record.StudentNo}, Decision={record.Decision}, Name={record.Forename} {record.Surname}, Programme='{record.Programme}'");
            }

            students.Add(record);
        }

        Console.WriteLine($"=== Total loaded: {students.Count} students ===");
        return students;
    }

    // A Portico programme code looks like "TMSCOMSDDI19" / "TMSDATSMLE01": starts with T,
    // uppercase letters, ends in digits. Matched on the first whitespace-delimited token so a
    // trailing tag (e.g. "TMSCOMSDDI19 PG") still counts.
    private static readonly System.Text.RegularExpressions.Regex ProgrammeCodeRegex =
        new(@"^T[A-Z]{2,}\d{2,}$", System.Text.RegularExpressions.RegexOptions.Compiled);

    internal static bool LooksLikeProgrammeCode(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return false;
        var token = value.Trim().Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)[0].ToUpperInvariant();
        return token.Length >= 8 && token.Length <= 16 && ProgrammeCodeRegex.IsMatch(token);
    }

    private static DateTime? ParseExcelDate(ExcelRange cell)
    {
        if (cell.Value == null) return null;

        // EPPlus may return the value as a DateTime already
        if (cell.Value is DateTime dt)
            return dt;

        // Excel stores dates as OLE Automation doubles
        if (cell.Value is double d)
        {
            try { return DateTime.FromOADate(d); }
            catch { return null; }
        }

        // Fallback: parse from string using UK-first formats
        return ParseDateString(cell.Value.ToString()?.Trim() ?? "");
    }

    private static DateTime? ParseDateString(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;

        // Try UK format first (dd/MM/yyyy), then common variants
        string[] formats = {
            "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy",
            "dd/MM/yyyy HH:mm:ss", "d/M/yyyy HH:mm:ss",
            "yyyy-MM-dd", "yyyy-MM-dd HH:mm:ss",
            "MM/dd/yyyy", "M/d/yyyy"
        };

        if (DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var parsed))
            return parsed;

        // Last resort
        if (DateTime.TryParse(value, new CultureInfo("en-GB"), DateTimeStyles.None, out var ukParsed))
            return ukParsed;

        return null;
    }

    private static string[] ParseCsvLine(string line, char delimiter)
    {
        var fields = new List<string>();
        bool inQuotes = false;
        var current = new System.Text.StringBuilder();

        for (int i = 0; i < line.Length; i++)
        {
            char c = line[i];

            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        current.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    current.Append(c);
                }
            }
            else
            {
                if (c == '"')
                {
                    inQuotes = true;
                }
                else if (c == delimiter)
                {
                    fields.Add(current.ToString());
                    current.Clear();
                }
                else
                {
                    current.Append(c);
                }
            }
        }

        fields.Add(current.ToString());
        return fields.ToArray();
    }
}
