using Xunit;
using Dossier.Services;

namespace Dossier.Tests.Services;

// The in-tray student-number column header varies between Portico exports. LoadInTrayRecords
// must resolve it fuzzily rather than requiring the exact "Student No." spelling, otherwise
// every row matches a blank number and the merge produces nothing.
public class CsvInTrayHeaderTests : IDisposable
{
    private readonly CsvService _svc = new();
    private readonly List<string> _tempFiles = new();

    private string TempCsv(string content)
    {
        var path = Path.Combine(Path.GetTempPath(), $"dossier_intray_{Guid.NewGuid()}.csv");
        File.WriteAllText(path, content);
        _tempFiles.Add(path);
        return path;
    }

    public void Dispose()
    {
        foreach (var f in _tempFiles) if (File.Exists(f)) File.Delete(f);
    }

    [Theory]
    [InlineData("Student No.")]
    [InlineData("Student No")]
    [InlineData("Student Number")]
    [InlineData("StudentNo")]
    [InlineData("Applicant ID")]
    public void StudentNumber_HeaderVariants_AreRead(string header)
    {
        var path = TempCsv($"Received on,{header},Name\n01-Nov-26,27048183,QINGYANG LING\n");
        var records = _svc.LoadInTrayRecords(path);

        Assert.Single(records);
        Assert.Equal("27048183", records[0].StudentNo);
        Assert.Equal("QINGYANG LING", records[0].Name);
    }

    [Fact]
    public void PeekInTrayHeaders_ReturnsHeaderRow()
    {
        var path = TempCsv("Received on,Student Number,Name\n01-Nov-26,27048183,A B\n");
        var headers = _svc.PeekInTrayHeaders(path);
        Assert.Contains("Student Number", headers);
    }
}
