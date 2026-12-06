using FluentDocx.Model;
using FluentDocx.CvStudio.Layout;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;
using DocumentFormat.OpenXml.Packaging;
using System.Text;
using System.Xml.Linq;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// Integration tests for CvStudio: builder API, template engine, layout rendering, and output validation.
/// </summary>
public class CvIntegrationTests
{
    #region Builder — Build() returns valid WordDocument

    [Fact]
    public void Build_ReturnsNonNull_Document()
    {
        // Arrange
        var model = new CvDataModel
        {
            FirstName = "Jane",
            LastName = "Doe",
            Title = "Software Engineer"
        };

        // Act
        var doc = FluentCvBuilder.For(model).Build();

        // Assert
        doc.Should().NotBeNull();
        doc.Elements.Should().NotBeEmpty();
    }

    [Fact]
    public void Build_ForNullModel_ThrowsArgumentNullException()
    {
        // Act & Assert
        var act = () => FluentCvBuilder.For((CvDataModel)null!).Build();
        act.Should().Throw<ArgumentNullException>();
    }

    #endregion

    #region Fluent API — Section Helpers

    [Fact]
    public void Fluent_API_Name_SetsFirstNameAndLastName()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Name("John", "Doe")
            .Build();

        // Assert — the model should have been populated (verified by re-reading via Elements or direct check)
        model.FirstName.Should().Be("John");
        model.LastName.Should().Be("Doe");
    }

    [Fact]
    public void Fluent_API_Title_SetsTitle()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Title("Senior Developer")
            .Build();

        model.Title.Should().Be("Senior Developer");
    }

    [Fact]
    public void Fluent_API_Experience_AddsExperienceToModel()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Experience(e =>
            {
                e.Company = "Acme Corp";
                e.Role = "Engineer";
            })
            .Build();

        model.Experiences.Should().HaveCount(1);
        model.Experiences[0].Company.Should().Be("Acme Corp");
        model.Experiences[0].Role.Should().Be("Engineer");
    }

    [Fact]
    public void Fluent_API_Education_AddsEducationToModel()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Education(edu =>
            {
                edu.Institution = "MIT";
                edu.Degree = "BS Computer Science";
            })
            .Build();

        model.Education.Should().HaveCount(1);
        model.Education[0].Institution.Should().Be("MIT");
    }

    [Fact]
    public void Fluent_API_Skills_AddsSkillCategoryToModel()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Skills(cat =>
            {
                cat.Name = "Programming";
                cat.Skills.Add(new CvSkill { Name = "C#", Proficiency = 90 });
            })
            .Build();

        model.SkillCategories.Should().HaveCount(1);
        model.SkillCategories[0].Name.Should().Be("Programming");
    }

    [Fact]
    public void Fluent_API_Contact_AddsContactItem()
    {
        // Arrange
        var model = new CvDataModel();

        // Act
        FluentCvBuilder.For(model)
            .Contact("Email", "jane@example.com")
            .Build();

        model.Contacts.Should().HaveCount(1);
        model.Contacts[0].Value.Should().Be("jane@example.com");
    }

    [Fact]
    public void Fluent_API_WithAvatar_SetsAvatarBytes()
    {
        // Arrange
        var model = new CvDataModel();
        var dummyPng = new byte[] {
            0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, // PNG signature
            0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52, // IHDR chunk
            0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, // 1x1 pixel
            0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53, // 8-bit RGB
            0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, // IDAT chunk
            0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
            0x00, 0x00, 0x03, 0x00, 0x01, 0x00, 0x05, 0xFE, // more IDAT
            0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, // IEND chunk
            0xAE, 0x42, 0x60, 0x82                           // CRC
        };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .WithAvatar(dummyPng, "png")
            .Build();

        model.AvatarBytes.Should().NotBeNull();
        model.AvatarFormat.Should().Be("png");
    }

    #endregion

    #region CvTemplateEngine

    [Fact]
    public void RenderAsDocument_ReturnsNonNull_Document()
    {
        // Arrange
        var model = new CvDataModel
        {
            FirstName = "Test",
            LastName = "User"
        };

        // Act
        var doc = CvTemplateEngine.RenderAsDocument(model);

        // Assert
        doc.Should().NotBeNull();
    }

    [Fact]
    public void RenderAsDocument_ForNullModel_Throws()
    {
        // Act & Assert
        var act = () => CvTemplateEngine.RenderAsDocument(null!);
        act.Should().Throw<ArgumentNullException>();
    }

    #endregion

    #region Output Validation — .docx

    [Fact]
    public void Build_ProducesValidDocx()
    {
        // Arrange
        var model = CreateSampleModel();
        var path = Path.Combine(Path.GetTempPath(), $"cv-test-{Guid.NewGuid()}.docx");

        try
        {
            // Act
            using var doc = FluentCvBuilder.For(model).Build();
            doc.SaveAs(path);

            // Assert — save back and reopen as docx
            using var reopened = WordDocument.Load(path);
            reopened.Elements.Should().NotBeEmpty();
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    [Fact]
    public void Build_ProducesDocxWithExpectedElements()
    {
        // Arrange
        var model = CreateSampleModel();

        // Act
        using var doc = FluentCvBuilder.For(model).Build();
        var elements = doc.Elements.ToList();

        // Assert — layout uses two tables; paragraphs are nested in cell Elements
        elements.Should().Contain(e => e is WordTable);
        // Check nested elements in table cells
        var allNested = elements
            .OfType<WordTable>()
            .SelectMany(t => t.Rows)
            .SelectMany(r => r.Cells)
            .SelectMany(c => c.Elements);
        allNested.Should().Contain(e => e is WordParagraph);
    }

    [Fact]
    public void SaveAs_DocxFile_WritesValidZipPackage()
    {
        // Arrange
        var model = CreateSampleModel();
        var path = Path.GetTempFileName() + ".docx";

        try
        {
            // Act
            using var doc = FluentCvBuilder.For(model).Build();
            doc.SaveAs(path);

            // Assert — verify it's a valid OOXML package (ZIP with correct content types)
            File.Exists(path).Should().BeTrue();
            using var zip = WordprocessingDocument.Open(path, false);
            zip.MainDocumentPart.Should().NotBeNull();
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    #endregion

    #region Output Validation — .pdf

    [Fact]
    public void SavePdf_ProducesValidPdf()
    {
        // Arrange
        var model = CreateSampleModel();
        var path = Path.GetTempFileName() + ".pdf";

        try
        {
            // Act
            using var doc = FluentCvBuilder.For(model).Build();
            doc.SavePdf(path);

            // Assert — verify PDF header
            File.Exists(path).Should().BeTrue();
            using var fs = File.OpenRead(path);
            var header = new byte[5];
            _ = fs.Read(header, 0, 5);
            header.StartsPdf().Should().BeTrue();
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    #endregion

    #region Theme Selection

    [Fact]
    public void Build_WithCustomTheme_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };
        var navyTheme = CvThemes.Navy();

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Theme(navyTheme)
            .Build();

        // Assert
        doc.Elements.Should().NotBeEmpty();
    }

    [Fact]
    public void Build_WithReferenceTemplateTheme_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Theme(CvThemes.ReferenceTemplate())
            .Build();

        doc.Elements.Should().NotBeEmpty();
    }

    [Fact]
    public void Build_WithNavyTheme_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Theme(CvThemes.Navy())
            .Build();

        doc.Elements.Should().NotBeEmpty();
    }

    #endregion

    #region Layout Preset Selection

    [Fact]
    public void Build_WithReferenceTemplate_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Layout(CvLayoutPreset.ReferenceTemplate)
            .Build();

        doc.Elements.Should().NotBeEmpty();
    }

    [Fact]
    public void Build_WithAPresetThatHasNoRenderer_ThrowsInvalidOperationException()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act & Assert
        // Every preset in the enum has a renderer, so an out-of-range value is the only
        // way left to reach the guard.
        var act = () => FluentCvBuilder.For(model)
            .Layout((CvLayoutPreset)99)
            .Build();
        act.Should().Throw<InvalidOperationException>();
    }

    #endregion

    #region Density Presets

    [Fact]
    public void Build_WithCompactDensity_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Density(CvSpacing.Compact)
            .Build();

        doc.Elements.Should().NotBeEmpty();
    }

    [Fact]
    public void Build_WithSpaciousDensity_ProducesDocument()
    {
        // Arrange
        var model = new CvDataModel { FirstName = "Test" };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Density(CvSpacing.Spacious)
            .Build();

        doc.Elements.Should().NotBeEmpty();
    }

    #endregion

    #region Full End-to-End — Complete CV

    [Fact]
    public void Build_FullCV_ProducesCompleteDocument()
    {
        // Arrange
        var model = new CvDataModel
        {
            FirstName = "Pedro",
            LastName = "Fernandes",
            Title = "Software Engineer",
            Summary = "Experienced software engineer with 10+ years in web development.",
            Contacts =
            {
                new CvContactItem("Phone", "+1 234-567-890"),
                new CvContactItem("Email", "pedro@example.com")
            },
            Experiences =
            {
                new CvExperience
                {
                    Company = "Acme Corp",
                    Role = "Senior Engineer",
                    StartDate = "2020",
                    EndDate = "Present",
                    Achievements = { "Led team of 5", "Shipped product to 1M users" }
                }
            },
            Education =
            {
                new CvEducation
                {
                    Institution = "MIT",
                    Degree = "BS Computer Science",
                    StartDate = "2014",
                    EndDate = "2018"
                }
            },
            SkillCategories =
            {
                new CvSkillCategory
                {
                    Name = "Programming",
                    Skills =
                    {
                        new CvSkill { Name = "C#", Proficiency = 90 },
                        new CvSkill { Name = "JavaScript", Proficiency = 80 }
                    }
                }
            }
        };

        // Act
        using var doc = FluentCvBuilder.For(model)
            .Theme(CvThemes.Navy())
            .Density(CvSpacing.Standard)
            .Build();

        // Assert
        doc.Elements.Should().NotBeEmpty();
        doc.Elements.Any(e => e is WordTable).Should().BeTrue();
        // Paragraphs are nested in table cells
        var hasNestedPara = doc.Elements
            .OfType<WordTable>()
            .SelectMany(t => t.Rows)
            .SelectMany(r => r.Cells)
            .SelectMany(c => c.Elements)
            .Any(e => e is WordParagraph);
        hasNestedPara.Should().BeTrue();
    }

    #endregion

    #region Helpers

    private static CvDataModel CreateSampleModel() => new()
    {
        FirstName = "Jane",
        LastName = "Doe",
        Title = "Software Engineer",
        Summary = "Experienced software engineer.",
        Contacts =
        {
            new("Phone", "+1 555-555-5555"),
            new("Email", "jane@example.com")
        },
        Experiences =
        {
            new CvExperience
            {
                Company = "Acme Corp",
                Role = "Engineer",
                StartDate = "2020",
                EndDate = "Present"
            }
        },
        Education =
        {
            new CvEducation
            {
                Institution = "Stanford",
                Degree = "MS Computer Science"
            }
        }
    };

    #endregion
}

/// <summary>Extension for ASCII-only string matching.</summary>
internal static class StringExtensions
{
    public static IEnumerable<char> ASCIIWhere(this string s, Func<int, bool> predicate) =>
        s.Select((c, i) => (c, i)).Where(t => predicate(t.i)).Select(t => t.c);

    // Simple extension to check PDF header from raw bytes
    public static bool StartsPdf(this byte[] bytes) =>
        bytes.Length >= 5 &&
        bytes[0] == '%' && bytes[1] == 'P' && bytes[2] == 'D' &&
        bytes[3] == 'F' && bytes[4] == '-';
}
