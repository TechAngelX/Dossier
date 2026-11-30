using Xunit;
using Dossier.Services;

namespace Dossier.Tests.Services;

// Covers the GPA fallback: when the equivalency note is blank (the bulk department report
// often leaves it empty), DetermineUKClassification should still classify confident cases
// from the raw Overall grade/GPA + country/institution, and leave genuinely ambiguous ones
// as "??" for the Portico Common Notes co-check to resolve.
public class GradeClassificationGpaFallbackTests
{
    private readonly GradeClassificationService _svc = new(new EquivalencyService());

    private string Classify(string gpa, string country = "", string institution = "", string note = "")
        => _svc.DetermineUKClassification(gpa, note, country, "Bachelors degree (undergraduate)", institution);

    [Theory]
    [InlineData("76.46", "United Kingdom", "", "1.0")]   // Manchester percentage, UK
    [InlineData("70", "United Kingdom", "", "1.0")]       // Nottingham, UK
    [InlineData("65", "United Kingdom", "", "2.1")]
    [InlineData("55", "United Kingdom", "", "2.2")]
    [InlineData("42", "United Kingdom", "", "3.0")]
    public void BlankNote_UkPercentage_Classifies(string gpa, string country, string inst, string expected)
        => Assert.Equal(expected, Classify(gpa, country, inst));

    [Theory]
    [InlineData("First Class", "Ireland")]
    [InlineData("first class honours", "")]
    public void BlankNote_FirstClassText_IsFirst(string gpa, string country)
        => Assert.Equal("1.0", Classify(gpa, country));

    [Fact]
    public void BlankNote_UkPartnerInstitution_UsesUkScale()
        => Assert.Equal("1.0", Classify("77%", "China", "Xi'an Jiaotong-Liverpool University"));

    [Theory]
    [InlineData("Second Class")]   // ambiguous between 2.1 / 2.2 — leave for the co-check
    [InlineData("")]               // no data at all
    public void BlankNote_Ambiguous_StaysUnresolved(string gpa)
        => Assert.Equal("??", Classify(gpa, "United Kingdom"));

    [Fact]
    public void PresentNote_StillWins_OverRawGpa()
    {
        // Note is authoritative: a clear "2.1" narrative classifies as 2.1 regardless of the raw field.
        var result = _svc.DetermineUKClassification(
            "90", "Applicant has a current grade of 65. UK 2.1: Bachelors @ 60%.",
            "United Kingdom", "Bachelors degree (undergraduate)", "");
        Assert.Equal("2.1", result);
    }
}
