// Services/IPorticoAutomationService.cs

using Dossier.Models;

namespace Dossier.Services;

public interface IPorticoAutomationService
{
    event EventHandler<string>? StatusUpdated;
    event EventHandler<StudentRecord>? StudentProcessed;
    
    bool DebugMode { get; set; }
    bool IsInitialised { get; }
    bool IsBrowserAlive { get; }

    // When set (e.g. "2026/27"), each student search first selects that academic year
    // in the Portico "Year" dropdown instead of the default "Current Applications".
    // Left null by the main Portico tab so its behaviour is unchanged.
    string? TargetAcademicYear { get; set; }
    
    Task InitialiseAsync(AppConfig config);
    Task<bool> LoginAsync();
    Task<bool> NavigateToUclSelectAsync();
    Task ProcessStudentAcceptAsync(StudentRecord student);
    Task ProcessStudentRejectAsync(StudentRecord student);
    Task ProcessStudentMergeOverviewAsync(StudentRecord student, string downloadPath);

    // Opens the student's Portico record and scrapes the yellow "COMMON NOTES" box on the
    // Overview tab (the admissions equivalency assessment). Returns the note text, or ""
    // when the student can't be opened or the box is empty. Never throws — recovers to the
    // search page on failure so the caller can continue to the next student.
    Task<string> ScrapeCommonNotesAsync(StudentRecord student);

    // PAT (Personal Tutor Allocations) flow.
    //   1. NavigateToPersonalTutorAllocationsAsync — open the page from the My Portico home (All Students).
    //   2. ApplyPatDepartmentAsync — set the Department (once per spreadsheet) and Apply New Criteria.
    //   3. ApplyPatProgrammeAsync — set the Programme/route code (once per programme) and Apply New Criteria.
    //   4. ProcessStudentPatAsync — per student: enter Student ID, Apply, type the tutor code into the
    //      student's row Personal Tutor box, Save, then OK.
    Task<bool> NavigateToPersonalTutorAllocationsAsync();
    Task ApplyPatDepartmentAsync(string department);
    Task ApplyPatProgrammeAsync(string programmeCode);
    Task ProcessStudentPatAsync(StudentRecord student);
    Task<string> DownloadDepartmentReportAsync(string fullProgrammeName, string downloadDir);
    Task<string> DownloadIndividualStudentOverviewCsvAsync(string studentNumber, string downloadDir);
    Task CloseAsync(bool handOffToUser = false);
}
