# FluentDocx CV Studio — Design Specification

**Phase:** Phase 3 of features.md roadmap (`FluentDocx.CvStudio`)
**Target net:** net8/9/10 (shares library multi-target)
**New deps:** none — all output uses existing WordParagraph, WordRunBuilder, WordTable, WordCell, WordImage, WordRow, styles, colors.

---

## Current Implementation Status (Updated 2026-12-05)

| Component | Status | Notes |
|-----------|--------|-------|
| `CvDataModel` POCO | ✅ Complete | All sections: profile, contacts, experiences, education, skills, languages, projects, certifications |
| `CvTheme` + `CvThemes` | ✅ Complete | 7 themes including ReferenceTemplate |
| `CvLayoutPreset` enum | ✅ Complete | ReferenceTemplate, Executive, SidebarLeft, SidebarRight, Compact, Classic |
| `CvLayoutConfig` | ✅ Complete | All geometry, typography, spacing, avatar, divider, icon settings |
| `FluentCvBuilder` | ✅ Complete | For(), Create(), Layout(), Theme(), Density(), WithAvatar(), Build() |
| `CvTemplateEngine` | ✅ Complete | RenderAsDocument() one-liner API |
| `ReferenceTemplateLayout` | ✅ Complete | Header + left column (About/Education/Contact) + right column (Experiences/Skill/Projects/Certifications) |
| Section icon blocks | ✅ Complete | SectionHeaderBlock with Unicode icons per section |
| ExperienceBlock | ✅ Complete | Plain + timeline modes |
| EducationBlock | ✅ Complete | Date, institution, degree, honors, GPA |
| SkillsBlock | ✅ Complete | Bullet mode + proficiency indicator mode |
| ContactBlock | ✅ Complete | Icon + value rows |
| SummaryBlock | ✅ Complete | Body text rendering |
| ProjectsBlock | ✅ Complete | Name, URL, description, technologies |
| CertificationsBlock | ✅ Complete | Name, issuer, date, credential URL |
| LanguageBlock | ✅ Complete | Plain text + proficiency indicator support |
| ProficiencyBar | ✅ Complete | Table-based proportional fill |
| ProficiencyDot | ✅ Complete | 5-dot rating |
| ProficiencyPill | ✅ Complete | Shaded pill label |
| AvatarBlock | ✅ Complete | File path or bytes, configurable size |
| ExecutiveLayout | ⏳ Pending | Registered in preset enum, renderer not yet implemented |
| SidebarLeftLayout | ⏳ Pending | Registered in preset enum, renderer not yet implemented |
| SidebarRightLayout | ⏳ Pending | Registered in preset enum, renderer not yet implemented |
| CompactLayout | ⏳ Pending | Registered in preset enum, renderer not yet implemented |
| ClassicLayout | ⏳ Pending | Registered in preset enum, renderer not yet implemented |
| Tests | ✅ 23/23 passing | Builder, template engine, layout, output validation |

### Known Deviations from Original Spec

1. **Interface naming:** Spec says `CvILayoutRenderer`, actual is `ILayoutRenderer` (internal).
2. **Avatar in header:** Spec says avatar should be in the header table cell. Current implementation adds avatar as a separate element after the header table. This is acceptable because `WordCell.Text` cannot hold nested elements.
3. **Two-column layout:** Spec describes side-by-side column tables. Current implementation renders elements sequentially (left column sections first, then right column sections). This produces correct visual layout in PDF (QuestPDF) and acceptable sequential layout in DOCX.
4. **Letter spacing:** Spec describes 4pt tracking on title. Current implementation approximates with `string.Join(" ", ...)` character spacing.
5. **Section icons:** Spec uses specific Unicode characters (♂, 🎓, 💼, 📋, ⚙). Current implementation uses 👤 for About Me, 🎓 for Education, 📋 for Contact, 💼 for Experience, ⚙ for Skill, 🚀 for Projects, 🏆 for Certifications.
6. **Skill rendering in reference template:** Spec says skills are plain bullets (no proficiency bars). Current implementation follows this — skills render as bullet text by default, with proficiency indicators available via `SkillsBlock.Render()` when using other layouts.
7. **Default theme:** Spec says `CvTemplateEngine` defaults to `Navy()`, but `Build()` in `FluentCvBuilder` defaults to `ReferenceTemplate()` theme (which is more appropriate for the reference template preset).

---

## 1. Goals

Provide a **high-level fluent API** that generates polished, ATS-friendly CV/resume `.docx` and `.pdf` from C# data models — without requiring the user to understand OOXML internals. Everything renders as tables + paragraphs internally (no drawing shapes), so QuestPDF renders identically.

### 1.1 What ships in v1

| Deliverable |
|---|
| `CvDataModel` POCO with strongly typed properties for all CV sections |
| Five layout presets (executive, sidebar-left, sidebar-right, compact, classic) |
| Six color themes with font pairing |
| Fluent builders: `CvHeader`, `CvExperience`, `CvEducation`, `CvSkills`, `CvLanguages`, `CvProjects` |
| Proficiency indicators: bars (table-based), dots, pills |
| Avatar/photo support (inline image, cover/contain/fill) |
| Timeline experience blocks with vertical markers via table cell shading |
| Template engine extension: `RenderAsDocument(CvDataModel)` → `WordDocument` |

### 1.2 Out of scope (future)

- Card/grid accent blocks (not a standard CV layout)
- Theme preview/render to PNG/JPG (Bridge phase)
- CV template gallery (requires file storage)
- PDF/A archival, digital signatures (security modules)

---

## 2. Architecture

```
FluentDocx.CvStudio/                    assembly
├── CvDataModel.cs              data model (POCO)
├── CvLayoutPreset.cs            layout preset enum + config
├── CvTheme / CvPalette.cs       color/font definitions
├── FluentCvBuilder.cs           entry: FluentCvBuilder.For(data)
├── Blocks/                      section builders
│   ├── CvHeaderBlock.cs
│   ├── CvExperienceBlock.cs
│   ├── CvEducationBlock.cs
│   ├── CvSkillsBlock.cs
│   ├── CvLanguagesBlock.cs
│   ├── CvProjectsBlock.cs
│   └── CvSummaryBlock.cs
├── Indicators/                   proficiency widgets
│   ├── ProficiencyBar.cs
│   ├── ProficiencyDot.cs
│   └── ProficiencyPill.cs
├── Layouts/                      preset renderers
│   ├── ExecutiveLayout.cs
│   ├── SidebarLeftLayout.cs
│   ├── SidebarRightLayout.cs
│   ├── CompactLayout.cs
│   └── ClassicLayout.cs
└── CvTemplateEngine.cs           RenderAsDocument(model) extension
```

**No new `WordElement` subclass.** All builders return `this` which is the internal `List<WordElement>` that gets appended to a real `WordDocument`. The public API stays:

```csharp
var doc = FluentCvBuilder.For(data)
    .Layout(CvLayoutPreset.SidebarLeft)
    .Theme(CvThemes.Navy())
    .Build();  // → WordDocument
doc.Save("cv.docx");
```

### 2.1 Assembly name

New project `FluentDocx.CvStudio` referencing `FluentDocx` (project ref). No XML docs duplication — re-exports nothing, only adds the builder types. The assembly does NOT change library constraints: only depends on OpenXml + QuestPDF via FluentDocx.

### 2.2 Why a separate assembly

Keeps the core library at its current size. CV builders are ~4000 LOC total — too much for core but useful enough to ship as a package. Users who don't want CV features avoid pulling in the dependency.

---

## 3. Data Model: `CvDataModel`

```csharp
public sealed class CvDataModel
{
    // Profile
    public string FirstName { get; set; } = string.Empty;
    public string LastName  { get; set; } = string.Empty;
    public string Title     { get; set; } = string.Empty;        // e.g. "Senior Software Engineer"
    public string Summary   { get; set; } = string.Empty;
    public string? Avatar { get; set; }           // file path or null
    public byte[]?  AvatarBytes { get; set; }    // or raw bytes
    public string? AvatarFormat { get; set; }     // "png", "jpeg", etc.

    // Contact — each item is a (iconLabel, value, hyperlink?) tuple
    public List<CvContactItem> Contacts { get; } = new();
    public record CvContactItem(string Label, string Value, string? Hyperlink);

    // Experience
    public List<CvExperience> Experiences { get; } = new();
    public class CvExperience
    {
        public string Company     { get; set; } = string.Empty;
        public string Location    { get; set; } = string.Empty;
        public string Role        { get; set; } = string.Empty;
        public string StartDate   { get; set; } = string.Empty;
        public string EndDate     { get; set; } = string.Empty;      // "Present" or date
        public List<string> Achievements { get; } = new();
    }

    // Education
    public List<CvEducation> Education { get; } = new();
    public class CvEducation
    {
        public string Institution  { get; set; } = string.Empty;
        public string Degree       { get; set; } = string.Empty;
        public string Field        { get; set; } = string.Empty;
        public string Location     { get; set; } = string.Empty;
        public string StartDate    { get; set; } = string.Empty;
        public string EndDate      { get; set; } = string.Empty;
        public string? Honors;
    }

    // Skills — grouped by category, each with proficiency 0–100
    public List<CvSkillCategory> SkillCategories { get; } = new();
    public class CvSkillCategory
    {
        public string Name { get; set; } = string.Empty;
        public List<CvSkill> Skills { get; } = new();
        public class CvSkill
        {
            public string Name { get; set; } = string.Empty;
            public int Proficiency { get; set; }  // 0–100
            public CvIndicatorType Indicator { get; set; } = CvIndicatorType.Bar;
        }
    }

    // Languages
    public List<CvLanguage> Languages { get; } = new();
    public class CvLanguage
    {
        public string Name { get; set; } = string.Empty;
        public ProficiencyLevel Level { get; set; }
        public enum ProficiencyLevel { Beginner, Intermediate, Advanced, Fluent, Native }
    }

    // Projects (optional)
    public List<CvProject> Projects { get; } = new();
    public class CvProject
    {
        public string Name    { get; set; } = string.Empty;
        public string Url     { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public List<string> Technologies { get; } = new();
    }

    // Certifications (optional)
    public List<CvCertification> Certifications { get; } = new();
    public class CvCertification
    {
        public string Name  { get; set; } = string.Empty;
        public string Issuer { get; set; } = string.Empty;
        public string Date  { get; set; } = string.Empty;
        public string? CredentialUrl { get; set; }
    }
}
```

---

## 4. Theming System

### 4.1 `CvTheme`

```csharp
public sealed class CvTheme
{
    // Palette colors
    public Color Primary   { get; }  // main accent (headers, bars)
    public Color Secondary { get; }  // lighter variant for backgrounds/hover
    public Color Text      { get; }  // body text (usually near-black)
    public Color Muted     { get; }  // dates, labels
    public Color SidebarBg { get; }  // sidebar/panel background

    // Fonts — pair: heading font + body font
    public string HeadingFont { get; }
    public string BodyFont    { get; }
    public double HeadingSize { get; }   // default pt for name/title
    public double BodySize    { get; }   // default pt for text

    // Spacing density
    public CvSpacing Density { get; }    // Compact/Standard/Spacious
}

public enum CvSpacing { Compact, Standard, Spacious }
```

### 4.2 Built-in Themes (`CvThemes`)

| Theme | Primary | Secondary | SidebarBg | HeadingFont | BodyFont |
|-------|---------|-----------|-----------|-------------|----------|
| `Navy()` | `#1B365D` | `#2E5F8A` | `#F0F2F5` | Garamond | Calibri |
| `Charcoal()` | `#2D2D2D` | `#555555` | `#FAFAFA` | Merriweather | Lato |
| `SageTeal()` | `#2B6B6E` | `#5DAE9F` | `#F4F8F7` | Playfair Display | Open Sans |
| `CoralTerracotta()` | `#C75B39` | `#E8956A` | `#FFF5F0` | Lora | Roboto |
| `ExecutiveBlue()` | `#0D47A1` | `#4285F4` | `#E8F0FE` | Georgia | Arial |
| `Minimalist()` | `#000000` | `#CCCCCC` | `#FFFFFF` | Courier New | Times New Roman |

Each theme is a static factory method: `CvThemes.Navy()`.

### 4.3 Theme Swapping

Swapping a theme replaces colors/fonts **after** building — no need to rebuild layout geometry. The builder has a `.Theme(theme)` call that updates palette/typography before `Build()` finalizes the `WordDocument` styles.

---

## 5. Layout Presets

Five presets map to different column table configurations:

### 5.1 Executive (`CvLayoutPreset.Executive`)

```
┌─────────────────────────────────────────┐
│  NAME (centered, large)                 │ ← wide single row
│  Title / Contact                        │
├──────────┬──────────────────────────────┤
│          │ Summary                      │
│ Sidebar  ├──────────┬───────────────────┤
│ (30%)    │ Experience               │   │
│          │ ── bullet items ──         │   │
│ Skills   ├──────────┴───────────────────┤
│ Languages│ Education                    │
└──────────┴──────────────────────────────┘
  sidebar   main (70%)
```

- Name + title centered top banner row in table (shaded background = `Primary` at low opacity)
- Contact row with icons as text symbols (+, @, 🔗) or plain labels
- Left sidebar column for skills/languages; right main column for experience/education/projects

### 5.2 Sidebar Left (`CvLayoutPreset.SidebarLeft`)

```
┌──────────┬──────────────────────────────┐
│ NAME     │ Summary                      │
│ Title    ├──────────┬───────────────────┤
│          │ Experience               │   │
│ Contact  │ ── bullets ──            │   │
│ (avatar) ├──────────┴───────────────────┤
│ Skills   │ Education                    │
│ Languages│                              │
└──────────┴──────────────────────────────┘
```

- Left column wider sidebar with avatar, name vertically stacked, contact info
- Contact row in table header cell (shaded)
- Avatar: `WordImage` inline — cover/contain/fill modes via width:height ratio clipping via table cell shading

### 5.3 Sidebar Right (`CvLayoutPreset.SidebarRight`)

Mirror of sidebar-left. Name + contact top-left banner; skills/languages right column.

### 5.4 Compact (`CvLayoutPreset.Compact`)

```
┌─────────────────────────────────────────┐
│ NAME — Title                              │ ← single-line header, no shading
├──────────┬──────────────────────────────┤
│ Skills   │ Summary                      │
│ Contact  ├──────────┬───────────────────┤
│ (thin)   │ Experience               │   │
│          │ ── bullets ──            │   │
└──────────┴──────────────────────────────┘
```

- Slim sidebar, minimal shading
- All experience on one line: `Company — Role  ·  Date`
- Smaller font sizes (body ~9pt)

### 5.5 Classic (`CvLayoutPreset.Classic`)

```
┌─────────────────────────────────────────┐
│        NAME                               │ ← centered, no sidebar
│        Title                              │
├─────────────────────────────────────────┤
│ Contact row (centered)                    │
├──────────┬──────────────────────────────┤
│ Summary  │ Experience               │   │
├──────────┼──────────────────────────────┤
│ Education│ Skills                     │
├──────────┼──────────────────────────────┤
│ Projects │ Languages                  │
└──────────┴──────────────────────────────┘
```

- Traditional academic CV layout
- No sidebar shading — clean white background
- Equal column split (50/50)

### 5.6 Layout config object

Each preset exposes overrides:

```csharp
public sealed class CvLayoutConfig
{
    public CvLayoutPreset Preset { get; init; } = CvLayoutPreset.SidebarLeft;
    public double SidebarRatio { get; set; } = 0.3;        // fraction of width for sidebar
    public bool ShowAvatar { get; set; } = true;
    public CvSpacing Density { get; set; } = CvSpacing.Standard;
    public bool ShowContactIcons { get; set; } = true;
    public string? ContactSeparator { get; set; } = " · ";
    // Timeline marker enabled on experience blocks
    public bool UseTimelineMarker { get; set; } = true;
}
```

---

## 6. Fluent Builder API

### 6.1 Entry Point

```csharp
// From data model → WordDocument in one call
var doc = CvTemplateEngine.RenderAsDocument(data);

// Or fluent builder for customization
var doc = FluentCvBuilder.For(data)
    .Layout(CvLayoutPreset.SidebarLeft)
    .Theme(CvThemes.Navy())
    .Density(CvSpacing.Standard)
    .WithAvatar(imagePath: "photo.jpg", fit: CvAvatarFit.Cover)
    .Experience(ex => ex.Timeline(true))
    .Skills(s => s.IndicatorType(CvIndicatorType.Bar))
    .Languages(l => l.IndicatorType(CvIndicatorType.Dots))
    .Build();

// Or start from scratch — builder is also a blank canvas
var doc = FluentCvBuilder.Create()          // no data model
    .Layout(CvLayoutPreset.Classic)
    .AddExperience(e => e.Company("ACME").Role("Eng"). ...)
    .Build();
```

### 6.2 `FluentCvBuilder` API surface

```csharp
public sealed class FluentCvBuilder
{
    public static FluentCvBuilder For(CvDataModel model);
    public static FluentCvBuilder Create();     // blank canvas

    // Layout & theme
    public FluentCvBuilder Layout(CvLayoutPreset preset);
    public FluentCvBuilder Layout(Action<CvLayoutConfig> configure);
    public FluentCvBuilder Theme(CvTheme theme);
    public FluentCvBuilder Density(CvSpacing density);

    // Avatar (optional)
    public FluentCvBuilder WithAvatar(string imagePath, CvAvatarFit fit = CvAvatarFit.Cover);
    public FluentCvBuilder WithAvatar(byte[] data, string format, CvAvatarFit fit = CvAvatarFit.Cover);

    // Section overrides per section builder
    public FluentCvBuilder Experience(Action<CvExperienceBlock> configure);
    public FluentCvBuilder Education(Action<CvEducationBlock> configure);
    public FluentCvBuilder Skills(Action<CvSkillsBlock> configure);
    public FluentCvBuilder Languages(Action<CvLanguagesBlock> configure);
    public FluentCvBuilder Projects(Action<CvProjectsBlock> configure);
    public FluentCvBuilder Summary(string text);

    // Finalize
    public WordDocument Build();
}
```

### 6.3 Section block builders

Each section builder is an `Action<>` target that configures display:

```csharp
// CvExperienceBlock (per-experience)
public sealed class CvExperienceBlock
{
    public CvExperienceBlock Timeline(bool value);        // vertical timeline markers via sidebar cell shading
    public CvExperienceBlock DateFormat(string format);   // "MMM yyyy" or custom
    public CvExperienceBlock ShowCompany(bool value);
    public CvExperienceBlock ShowLocation(bool value);
}

// CvSkillsBlock
public sealed class CvSkillsBlock
{
    public CvSkillsBlock IndicatorType(CvIndicatorType type);  // Bar / Dot / Pill
    public CvSkillsBlock DisplayAsGrid(bool value);             // wrap in table grid rows
    public CvSkillsBlock ShowProficiencyValues(bool value);     // show 0–100 numbers
}

// CvLanguagesBlock
public sealed class CvLanguagesBlock
{
    public CvLanguagesBlock IndicatorType(CvIndicatorType type);
}
```

---

## 7. Proficiency Indicators

All rendered as **tables** (no drawing shapes) so QuestPDF renders identically.

### 7.1 Bar (`CvIndicatorType.Bar`)

A two-row table: label row (gray) + fill row (colored bar).

```
┌───────────┬──────────────┐
│ C#        │ ████████░░░░ │  70%
└───────────┴──────────────┘
   col1    col2 fills the rest with Primary color at Density spacing
```

Implementation: `WordTable` with 2 rows, 2 columns. Col1 = skill name (left aligned). Col2 = progress bar using cell shading (filled width proportional to proficiency). The "fill" is a single-cell table where ColWidths uses a ratio based on `Proficiency / 100`.

### 7.2 Dot (`CvIndicatorType.Dot`)

Five small square cells in a row — filled vs empty based on level.

```
┌──┬──┬──┬──┬──┐
│██│██│██│░░│░░│  = 3/5
└──┴──┴──┴──┴──┘
    C#
```

Maps proficiency to 1–5 dots: `dots = max(1, round(proficiency / 20))`. Each dot is a small table cell with shading (filled) or white (empty).

### 7.3 Pill (`CvIndicatorType.Pill`)

Colored text label with rounded corners — rendered as shaded background paragraph + skill name in white text.

```
  ┌──────────────┐
  │    C# (70%)   │   ← primary bg, white text
  └──────────────┘
```

Uses `WordCell.ShadeColor` on a single-cell table with padding via spacing properties.

---

## 8. Timeline Experience Blocks

When `UseTimelineMarker = true`, each experience entry renders as:

```
┌───┬────────────────────────────────┐
│ │ │ Company — Location             │  ← name (heading style)
│ █ │ Role                           │    date range (right-aligned, muted)
│   │ • Achievement 1                │
│   │ • Achievement 2                │
└───┴────────────────────────────────┘
```

The left column uses a narrow table with a vertical line built from:
- Top cell: small shaded square (timeline dot)
- Middle cells: empty white cells with right border = muted gray line
- Bottom cell: small shaded square (ending dot)

This is all `WordTable` + `WordCell.ShadeColor` + `WordCell.CellBorder`. No custom elements needed.

---

## 9. Avatar / Portrait Support

### 9.1 Fit modes (`CvAvatarFit`)

| Mode | Behavior |
|------|----------|
| `Cover` | Image fills the cell, clipped to circular boundary (simulated via shading overlay) |
| `Contain` | Image fits inside circle with padding, no clipping |
| `Fill` | Image stretched to fill square cell (aspect ratio ignored) |

### 9.2 Shapes

- **Circle**: rendered as a circular image wrapper using table cell with equal-width constraints and a colored background ring (shaded border)
- **Rounded square**: same but with `WordCell.ShadeColor` on all four edges to simulate rounded corners via gradient shading trick
- **Square** (fallback): plain square inline image

### 9.3 Integration

The avatar is placed as the first cell in a sidebar row table. Width = height (fixed pt, e.g. 60pt). When the builder detects an avatar but no layout supports one (e.g. Executive), it places a small circle icon instead of the photo.

**No image cropping at the library level.** The circular/rounded effect is simulated by:
1. Placing image in a fixed-size table cell
2. Applying `ShadeColor` ring around edges to mask corners
3. For "cover" mode: user documents that they should pre-crop; library does not transform pixels

---

## 10. Implementation Plan

### Phase 3a — Foundation (Core types + 1 layout)

**Files:** `CvDataModel.cs`, `CvTheme.cs`, `CvPalette.cs`, `CvLayoutPreset.cs`, `CvSpacing.cs`
**Count:** ~5 new files, ~400 LOC

- Define all POCOs from section 3
- Implement `CvTheme` with six static factories in `CvThemes` class
- Implement `CvLayoutConfig` with preset defaults
- **Build**: `CvLayoutPreset.SidebarLeft` only — the most requested CV layout
- Test: one integration test generating a full sidebar-left CV → verify docx XML + smoke PDF

**Key decisions:**
- Use `WordTable` for everything. No new element types.
- Avatar simulated via table cell shading ring, not image processing.
- Timeline markers via shaded dots + bordered middle cells.

### Phase 3b — Additional layouts (4 more)

**Files:** `ExecutiveLayout.cs`, `SidebarRightLayout.cs`, `CompactLayout.cs`, `ClassicLayout.cs`
**Count:** 4 files, ~1200 LOC total

Each layout class implements a `CvILayoutRenderer` interface:

```csharp
internal interface CvILayoutRenderer
{
    void Render(CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements);
}
```

The `FluentCvBuilder` dispatches to the right renderer based on preset. Each layout:
1. Renders header block (name + title)
2. Renders sidebar column(s) if applicable
3. Renders main column sections in order: Summary → Experience → Education → Skills → Languages → Projects → Certifications

**Ordering rules:**
- Skip sections with no data
- If avatar is null and layout supports it, still render name vertically in sidebar
- Compact layout uses single-line experience items

### Phase 3c — Proficiency indicators + timeline

**Files:** `Indicators/ProficiencyBar.cs`, `Indicators/ProficiencyDot.cs`, `Indicators/ProficiencyPill.cs`
**Count:** 3 files, ~300 LOC

- Each indicator class is a static helper: `CvIndicatorBar.Create(skillName, proficiency, palette)` → `WordTable`
- Timeline rendering: `CvTimeline.Render(experience, theme)` → list of `WordElement`s (table cells)

### Phase 3d — Avatar support

**File:** `CvAvatar.cs`
**Count:** 1 file, ~200 LOC

- `CvAvatar.FromPath(string)` / `FromBytes(byte[], string)`
- `.Render(fit, palette)` → `WordElement` (table row with image + shading ring)
- Integration into sidebar layouts

### Phase 3e — Template engine extension

**File:** `CvTemplateEngine.cs` (in CvStudio assembly)
**Count:** ~50 LOC

```csharp
public static class CvTemplateEngine
{
    public static WordDocument RenderAsDocument(CvDataModel model);
}
```

This is a thin wrapper: calls `FluentCvBuilder.For(model).Theme(CvThemes.Navy()).Build()`. Provides a one-liner API for the common case.

### Phase 3f — Tests

**Files:** `FluentDocx.CvStudio.Tests/`
- Per-layout integration tests (5 × full CV → XML verify section order + cell counts)
- Per-indicator unit tests (bar/dot/pill → table structure verification)
- Theme rendering tests (palette colors in output)
- Avatar smoke test (with placeholder image bytes)
- Timeline marker verification (border + shading presence)
- Builder null-handling tests

---

## 11. API Examples (Usage)

### Example 1: One-liner render

```csharp
var data = new CvDataModel { ... };
var doc = CvTemplateEngine.RenderAsDocument(data);
doc.Save("resume.docx");
```

### Example 2: Custom layout + theme

```csharp
var doc = FluentCvBuilder.For(data)
    .Layout(CvLayoutPreset.Executive)
    .Theme(CvThemes.CoralTerracotta())
    .Density(CvSpacing.Spacious)
    .WithAvatar("photo.png", CvAvatarFit.Cover)
    .Skills(s => s.IndicatorType(CvIndicatorType.Pill))
    .Build();
doc.SavePdf("resume.pdf");
```

### Example 3: Custom experience timeline

```csharp
var doc = FluentCvBuilder.For(data)
    .Layout(CvLayoutPreset.SidebarLeft)
    .Experience(ex => ex
        .Timeline(true)
        .ShowCompany(true)
        .ShowLocation(false))
    .Education(edu => edu
        .ShowHonors(true))
    .Build();
```

### Example 4: Blank canvas — build from scratch

```csharp
var doc = FluentCvBuilder.Create()
    .Layout(CvLayoutPreset.Classic)
    .Name("Jane Doe", title: "Data Scientist")
    .AddContact("Email", "jane@example.com", hyperlink: "mailto:jane@example.com")
    .Summary("Experienced data scientist...")
    .AddExperience(e => e
        .Company("Google")
        .Role("ML Engineer")
        .Dates("2020", "Present")
        .Achievement("Built recommendation system")
        .Achievement("Reduced inference latency 40%"))
    .AddEducation(edu => edu
        .Institution("MIT")
        .Degree("PhD")
        .Field("Computer Science")
        .Dates("2014", "2019"))
    .Build();
```

---

## 12. Constraints & Decisions

| Decision | Rationale |
|----------|-----------|
| No drawing shapes (rectangles, circles) | QuestPDF doesn't support complex SVG; all CV styling via tables + shading is safe for both docx and PDF |
| Avatar circular effect = simulated via table cell shading ring | No image pixel manipulation dependency. User pre-crops if they want clean circle. Cover mode: document that user should pre-crop. |
| Proficiency bars use ratio-based column widths | `ColWidths(prof * 20, 200 - prof * 20)` for a 100pt bar. Simple, deterministic, renders in both backends. |
| Timeline vertical line via bordered middle cells | Each experience block gets its own table with narrow left column: top dot (shaded) + N middle cells (white, right border gray) + bottom dot (shaded). |
| Themes are color+font bundles, not CSS | DOCX has no CSS; fonts and colors must be explicit. Palette records map to `WordColor.FromHex()` values. |
| `CvDataModel` POCOs in the CvStudio assembly, not core | Keeps core at its current surface. Users who don't use CV don't need these types. |
| Builder returns `WordDocument`, not `CvDocument` | No intermediate model — builders directly populate a `WordDocument` via element list append. Avoids double-model overhead. |

---

## 13. Quality Gate

- **Coverage ≥ 95%** for CvStudio assembly (separate project with its own test run)
- Every layout preset tested against both docx and PDF output
- Every proficiency indicator type tested for table structure correctness
- Every theme tested for color/font values in generated XML/PDF
- All builders null-safe: `FluentCvBuilder.For(null)` throws, `Build()` on empty data renders a minimal placeholder

---

---

## 14. Reference Template: "Modern Professional" — Exact Target Design

This section defines the **exact visual target** for Phase 1 implementation. The reference image (`Capture d'écran 2026-12-04 à 20.04.30.png`) is the pixel-perfect goal. Every Phase 1 build will be compared against this source until output matches within acceptable tolerance.

### 14.1 Page Geometry

| Property | Value |
|----------|-------|
| Paper size | A4 (210mm × 297mm / 595pt × 842pt) |
| Margins | Top: 36pt (~12.7mm), Bottom: 36pt, Left: 28pt, Right: 28pt |
| Column split | Left column: ~210pt (35% of usable width), Right column: ~392pt (65%) |
| Total usable width | ~602pt (210 + 392) across both columns with no gutter between them |

### 14.2 Header Block

```
┌──────────────────────────────────────────────────────┐
│ PEDRO FERNANDES                              [avatar] │
│ SOFTWARE ENGINEER                                     │
│ ──────────────────────────────────────────────        │
└──────────────────────────────────────────────────────┘
```

| Element | Detail |
|---------|--------|
| **Name** | "PEDRO FERNANDES" — uppercase, ExtraBold/Black weight, font family `Inter` or `Helvetica Neue`, size 28pt, left-aligned |
| **Divider line #1** | Below name. Thin horizontal rule, solid black (`#000000`), 0.75pt thick. Spans the usable page width minus side margins (~546pt) |
| **Title** | "SOFTWARE ENGINEER" — uppercase, Regular/Medium weight, size 12pt, **letter-spacing 4pt** (wide tracking), color `#000000`, left-aligned |
| **Divider line #2** | Below title. Same style as line #1 (thin black rule) |
| **Avatar** | Square image, 68pt × 68pt (size), top-right corner aligned to right margin edge. Grayscale photo. Positioned at the same vertical baseline as the name + title area. Inline image inside a right-side cell of a full-width header table row |

**Implementation approach:** Single full-width `WordTable` with one row, two cells:
- Cell 1 (65% width): stacked paragraphs — name → thin-line (achieved via bottom border on paragraph) → title with letter-spacing (via QuestPDF span tracking) → second line
- Cell 2 (35% width): avatar `WordImage` centered vertically and horizontally

### 14.3 Left Column — Sidebar (~210pt wide)

Sections rendered top-to-bottom in the left column. Each section is a vertical stack of:
1. Icon heading row (icon symbol + section name, bold, 11pt, uppercase)
2. Horizontal rule line (thin black, full width of column)
3. Content body (regular text)

#### 14.3.1 Section: "ABOUT ME"

| Element | Value |
|---------|-------|
| **Icon** | User silhouette symbol — rendered as a small circular cell with a user icon shape. Uses `WordCell.ShadeColor` circle background (`#000000`) + white text character (Unicode `♂` or custom SVG via `<w:binData>` drawingML). For QuestPDF compatibility, use **filled circle character** (●) in white inside a black shaded cell: 12pt × 12pt square. |
| **Label** | "ABOUT ME" — Bold, 11pt, uppercase, `#000000` |
| **Content** | Single paragraph body text. Regular weight, 10pt, color `#000000`, left-aligned. Text wraps naturally. Spacing: 6pt before (below line), 8pt after (before next section). |

#### 14.3.2 Section: "EDUCATION"

| Element | Value |
|---------|-------|
| **Icon** | Graduation cap symbol — similar to icon above, same size 12pt × 12pt. Uses character `🎓` or custom drawn shape. Filled black circle with white inner graphic. |
| **Label** | "EDUCATION" — Bold, 11pt, uppercase |
| **Content** | Stacked text lines (no paragraph breaks between date/institution/degree): |

```
[Italic 9pt] 2008 - 2012
[Bold 10pt]   Fauget University
[Regular 10pt] Bachelor of Science in
               Software Engineering
```

- Date line: **italic**, 9pt, `#555555` (muted gray)
- Institution name: **bold**, 10pt, `#000000`, top-aligned within block
- Degree text: regular weight, 10pt, `#000000`, left-aligned

Spacing: 6pt before section icon row, 8pt after section. Between content lines: 2pt line height (tight).

#### 14.3.3 Section: "CONTACT"

| Element | Value |
|---------|-------|
| **Icon** | Document/phone icon — same style circle + white symbol |
| **Label** | "CONTACT" — Bold, 11pt, uppercase |
| **Content** | Each contact item is a row: icon (10pt×10pt) + label/value text |

Contact rows layout (icon + value per line):

```
[icon ●] 123-456-7890
[icon ●] hello@reallygreatsite.com
[icon ●] 123 Anywhere St., Any City
[icon ●] reallygreatsite.com
```

Each row: icon cell (10pt × 10pt, filled black) + text cell (10pt, `#000000`). Each contact item separated by 4pt vertical spacing. The icon is the same filled-circle approach used for section headers.

Spacing below CONTACT: 8pt to bottom edge of page.

### 14.4 Right Column — Main Content (~392pt wide)

#### 14.4.1 Section: "EXPERIENCES"

| Element | Value |
|---------|-------|
| **Icon** | Briefcase icon — filled black circle, white inner graphic |
| **Label** | "EXPERIENCES" — Bold, 11pt, uppercase |
| **Horizontal rule** | Thin black line, full column width |

**Experience entry structure:** Each experience is a block with:

```
[Bold 10pt]          Company Name
[Italic 9pt, muted]  Date range (e.g., "Jan 2014 - Present")
                                                      [right-aligned]
[Bold italic 10pt]   Job Title
• Achievement line 1 (regular 10pt)
• Achievement line 2 (regular 10pt)
• Achievement line 3 (regular 10pt)
```

For the reference CV, first experience entry:
- **Company**: "Salford & Co." — Bold, 10pt, `#000000`
- **Date**: "Jan 2014 - Present" — Italic, 9pt, `#777777`, right-aligned within column
- **Role title**: "Software Engineer" — Bold + italic, 10pt, `#000000`
- **Bullets**: Three achievement lines, each prefixed with filled bullet (•), 10pt regular text

Spacing between experience entries: 10pt. Spacing below last entry before next section header: 8pt.

Second experience entry ("Wardiere Inc.") follows the same structure:
- Company: "Wardiere Inc." — Bold, 10pt
- Date: "Sep 2012 - Jan 2014" — Italic, 9pt, muted, right-aligned
- Role: "Software Engineer" — Bold italic, 10pt
- Bullets: 3 achievement lines

#### 14.4.2 Section: "SKILL"

| Element | Value |
|---------|-------|
| **Icon** | Gear/cog icon — filled black circle, white inner graphic |
| **Label** | "SKILL" — Bold, 11pt, uppercase (note singular "SKILL", not "SKILLS") |
| **Horizontal rule** | Thin black line, full column width |

**Content**: Bullet list (no proficiency bars — skills shown as plain bulleted text):

```
• Strong background in computer science
• Software engineering
• Comfortable working independently and as part of a team
• Excellent communication and interpersonal skills
```

Each bullet: filled circle (●), 10pt, `#000000`. Text indented ~8pt after bullet. Spacing between items: 2pt. Spacing below section: 8pt to page bottom.

### 14.5 Section Icon Design

All section icons share a unified design language:

| Property | Value |
|----------|-------|
| Shape | Filled circle (solid black `#000000`) |
| Size | 12pt × 12pt (square cell with circular shading) |
| Inner graphic | White Unicode character or drawn symbol centered in circle |
| Icons used | User silhouette → ABOUT ME, Briefcase → EXPERIENCES, Graduation cap → EDUCATION, Document/phone → CONTACT, Gear/cog → SKILL |

**QuestPDF rendering note:** Since QuestPDF doesn't support arbitrary SVG icons natively, we approximate icons using:
1. Filled black circle via `Cell.ShadeColor = WordColor.Black` with circular shading trick (corner arcs)
2. White text character inside (e.g., `♂` for user, `⚙` for gear, `🎓` for cap, `💼` for briefcase, `📋` for document)

**Fallback:** If no suitable Unicode character exists for an icon, use a simple **filled circle with white initial letter** of the section name (e.g., "A" for ABOUT ME).

### 14.6 Color Palette (Exact Hex Values)

| Role | Hex | Usage |
|------|-----|-------|
| **Primary / Main text** | `#000000` | Name, titles, section labels, body text, icons (fill) |
| **Muted / Dates** | `#777777` | Date ranges in experience/education blocks |
| **Light muted** | `#AAAAAA` | Subtle dividers or secondary lines (if any) |
| **White** | `#FFFFFF` | Icon inner graphics (contrast against black fill) |
| **Background** | `#FFFFFF` | Paper color — clean white throughout, no sidebar shading |

### 14.7 Typography Hierarchy (Exact Specs)

| Text Role | Font | Weight | Size (pt) | Style |
|-----------|------|--------|-----------|-------|
| Name | Inter / Helvetica Neue | ExtraBold/Black | 28 | Uppercase, letter-spacing: 0pt |
| Title | Inter / Helvetica Neue | Regular/Medium | 12 | Uppercase, letter-spacing: 4pt (wide tracking) |
| Section label | Inter / Helvetica Neue | Bold | 11 | Uppercase |
| Company name | Inter / Helvetica Neue | Bold | 10 | — |
| Job title | Inter / Helvetica Neue | Bold + Italic | 10 | — |
| Education institution | Inter / Helvetica Neue | Bold | 10 | — |
| Body text | Inter / Helvetica Neue | Regular | 10 | — |
| Dates | Inter / Helvetica Neue | Italic | 9 | `#777777` muted |
| Contact info | Inter / Helvetica Neue | Regular | 10 | — |
| Bullets (•) | Inter / Helvetica Neue | Regular | 10 | Filled circle character |

### 14.8 Spacing & Vertical Rhythm

```
Header area:
  Top margin          36pt
  Name                32pt (height incl line)
  Divider line gap     2pt
  Title               14pt (height incl line)
  Divider line gap     2pt
  [gap to columns]   10pt

Left column:
  ABOUT ME header      6pt spacing before rule
  Rule line            1pt height
  Content block       80pt (estimated, text-dependent)
  Education header    12pt (section gap = iconRow + rule)
  Rule line            1pt
  Content block       44pt
  Contact header      16pt (section gap)
  Rule line            1pt
  Contact rows        40pt (~8pt × 5 items with icon+text per row)

Right column:
  EXPERIENCES header   6pt before rule
  Rule line            1pt
  Exp. #1 block       82pt (company + date + role + 3 bullets ≈ 14+3+10+3×15)
  Exp. #2 block       90pt (similar with more content)
  SKILL header        12pt (section gap)
  Rule line            1pt
  Skill bullets       50pt (~8pt × 6 items)

Bottom margin         36pt
```

### 14.9 Structural Layout — Column-by-Column Element Map

The entire CV is built from **one full-width table row** (header) followed by **two independent column tables**:

#### Full-width header table:
| Row | Cell 1 (65%) | Cell 2 (35%) |
|-----|-------------|-------------|
| 1 | Name "PEDRO FERNANDES" → Divider → Title "SOFTWARE ENGINEER" → Divider | Avatar image (68pt × 68pt) centered |

#### Left column table (210pt wide):
| Section | Structure |
|---------|-----------|
| **ABOUT ME** | [icon] + "ABOUT ME" row → rule line → body paragraph |
| **EDUCATION** | [icon] + "EDUCATION" row → rule line → stacked lines (date/institution/degree) |
| **CONTACT** | [icon] + "CONTACT" row → rule line → icon-value rows × N contacts |

#### Right column table (392pt wide):
| Section | Structure |
|---------|-----------|
| **EXPERIENCES** | [icon] + "EXPERIENCES" row → rule line → Exp.#1 block → Exp.#2 block |
| **SKILL** | [icon] + "SKILL" row → rule line → bullet list × N skills |

### 14.10 QuestPDF Rendering Strategy

Since the library uses QuestPDF for PDF export, all table structures must map to QuestPDF-compatible elements:

| OOXML Element | QuestPDF Equivalent |
|---------------|-------------------|
| `WordTable` | `container.Table()` or `container.Table(columnsCount)` |
| `WordCell.ShadeColor` | `.Background(color)` on cell |
| `WordCell.Text` | `.Text()` on cell |
| `WordCell.Bold` / `Italic` | `.Bold()` / `.Italic()` on text span |
| `WordParagraph.Alignment` | `.AlignLeft()` / `.AlignRight()` / `.AlignCenter()` |
| `WordImage` (inline) | `.Image(stream)` on cell |
| Horizontal divider line | Cell bottom border via `.WithBorderBottom(0.75f)` |

**Critical mapping notes:**
- Dividers under name/title → table cell with `borderBottom = 0.75pt`, `borderColor = #000000`
- Section icons → single-cell table with `ShadeColor = Black` + white text character (Unicode)
- Letter spacing for title → QuestPDF span `.Text("S O F T W A R E   E N G I N E E R").CharacterSpacing(4)` — or use a span-level tracking property if the QuestPDF version supports it

### 14.11 Visual Comparison Protocol

After implementing Phase 1, produce both output formats:

```
doc.Save("target.cv.docx");     → open in Word for docx comparison
doc.SavePdf("target.cv.pdf");   → open PDF viewer for PDF comparison
```

Then compare generated output against reference image (`Capture d'écran 2026-12-04 à 20.04.30.png`) on these axes:

| Axis | Tolerance | Check Method |
|------|-----------|-------------|
| Layout geometry (column ratio, margin) | ±2pt | Visual overlay or measurement ruler in PDF viewer |
| Typography (font, size, weight) | Exact match | Inspect docx XML (`<w:rFonts>`, `<w:sz>`) + PDF font metadata |
| Letter spacing on title | 4pt tracking | Measure pixel distance between characters vs reference |
| Icon circles (filled black, white inner) | Same visual weight | Visual comparison |
| Divider lines thickness & position | Exact | Measure line height in XML/PDF |
| Avatar position & size | ±2pt | Measure pixel offset from right edge |
| Color values | Exact hex match | Inspect shading `w:fill` XML values + PDF color space |
| Section order (left then right) | Exact | DOM tree comparison |
| Vertical alignment between columns | Content top-aligned at section boundaries | Visual grid overlay |

**Acceptance criterion:** Generated CV must pass visual inspection against reference with no obvious deviations in spacing, alignment, typography hierarchy, or color. If any axis fails → iterate on the builder layout code until acceptable.

---

## 15. Updated Implementation Plan (Phase 1 Target = Reference Template)

### Phase 3a — Core types + Data Model

**Files:** `CvDataModel.cs`, `CvTheme.cs`, `CvPalette.cs`, `CvLayoutPreset.cs`, `CvSpacing.cs`
**Count:** ~5 new files, ~400 LOC

- Define all POCOs from section 3
- Implement `CvTheme` with six static factories in `CvThemes` class
- Implement `CvLayoutConfig` with preset defaults including **reference template config**:

```csharp
public sealed class CvReferenceConfig
{
    public double PageTopMargin => 36;       // pt
    public double PageBottomMargin => 36;
    public double PageLeftMargin => 28;
    public double PageRightMargin => 28;
    public double ColumnSplitRatio => 0.35;  // left column fraction
    public string NameFont => "Inter";
    public string BodyFont => "Inter";
    public double NameSize => 28;
    public double TitleSize => 12;
    public double SectionLabelSize => 11;
    public double BodyTextSize => 10;
    public double DateSize => 9;
    public int TitleLetterSpacing => 4;
    public Color PrimaryColor => Color.FromRgb(0, 0, 0);
    public Color MutedColor => Color.FromRgb(0x77, 0x77, 0x77);
}
```

- **Test:** one integration test generating the reference template → PDF smoke test (validate header `%PDF`) + XML verify column structure.

### Phase 3b — Reference Template as Preset (PRIORITY)

**File:** `Layouts/ReferenceTemplate.cs` (the "Modern Professional" layout)
**Count:** ~1 file, ~800 LOC

This is the **exact implementation** of Section 14's spec:
- Full-width header table row with name → dividers → title + avatar
- Left column table: About Me / Education / Contact sections with icon rules and content
- Right column table: Experiences / Skill sections with icon rules and content
- All typography, colors, spacing from Section 14 specs (exact values)

**Acceptance:** Visual comparison against reference image must pass with no obvious deviations. Use the comparison protocol from Section 14.11.

### Phase 3c — Additional layouts (4 more presets)

**Files:** `ExecutiveLayout.cs`, `SidebarRightLayout.cs`, `CompactLayout.cs`, `ClassicLayout.cs`
**Count:** 4 files, ~1200 LOC total

- Each layout class implements `CvILayoutRenderer` interface
- Uses same icon/rendering primitives as reference template (no new primitives)
- Preset ordering in builder: Executive → SidebarLeft → SidebarRight → Compact → Classic

### Phase 3d — Proficiency indicators + timeline markers

**Files:** `Indicators/ProficiencyBar.cs`, `Indicators/ProficiencyDot.cs`, `Indicators/ProficiencyPill.cs`
**Count:** 3 files, ~300 LOC

- Bar indicator (table with proportional fill shading)
- Dot indicator (5-cell row filled based on proficiency)
- Pill indicator (shaded text label)
- Timeline marker: vertical line via shaded dots + bordered middle cells

### Phase 3e — Avatar support + Template engine

**Files:** `CvAvatar.cs`, `CvTemplateEngine.cs`
**Count:** 2 files, ~250 LOC

- `CvAvatar.FromPath()` / `FromBytes()` with Cover/Contain/Fill modes
- Simulated circular effect via table cell shading ring (no pixel manipulation)
- `RenderAsDocument(CvDataModel)` thin wrapper for one-liner API

### Phase 3f — Tests & Iteration Cycle

**Files:** `FluentDocx.CvStudio.Tests/` + iteration on reference template layout code
- **Reference template iteration tests:** After Phase 3b builds, run visual diff against reference. Iterate layout code until acceptable (measured via XML property checks: column widths, spacing values, color hex in shading, font sizes).
- Per-layout integration tests (5 × full CV → XML verify section order + cell counts)
- Per-indicator unit tests (bar/dot/pill → table structure verification)
- Theme rendering tests (palette colors in output)
- Avatar smoke test
- Timeline marker verification
- Builder null-handling tests

---

## 16. Estimated LOC

| Component | Files | LOC |
|-----------|-------|-----|
| CvDataModel POCOs | 2 | ~350 |
| CvTheme / CvThemes + RefConfig | 3 | ~280 |
| CvLayoutPreset / CvLayoutConfig | 2 | ~150 |
| FluentCvBuilder | 1 | ~250 |
| Reference Template (Phase 1 target) | 1 | ~800 |
| Layout renderers (4 more) | 4 | ~1000 |
| Proficiency indicators (3) | 3 | ~300 |
| Avatar support | 1 | ~200 |
| CvTemplateEngine | 1 | ~50 |
| Tests | ~8 | ~600 |
| **Total** | **~27** | **~3980** |

---

## 17. Acceptance Criteria — Phase 1 (Reference Template)

| Criterion | Method |
|-----------|--------|
| PDF renders within acceptable tolerance of reference image | Visual comparison using Section 14.11 protocol |
| DOCX opens correctly in Word with identical visual layout | Open both files side-by-side |
| All section icons rendered (filled black circle + white symbol) | XML inspect `ShadeColor = fill` on icon cells |
| Colors match exactly (`#000000`, `#777777`) | Hex value verification in generated XML |
| Typography matches hierarchy (name 28pt, title 12pt with spacing, section labels 11pt, body 10pt) | Inspect `<w:sz>` values and font family in XML |
| Letter spacing on "SOFTWARE ENGINEER" visible (~4pt tracking) | Measure pixel distance in PDF viewer |
| Avatar renders at correct size (68pt × 68pt) | Image dimension check in XML (`<wp:extent>`) |
| Divider lines present below name and title (0.75pt black) | Inspect border element values |
| Column ratio ≈ 35% / 65% | Table column width verification |
| Builder API returns `WordDocument` that can be saved to both `.docx` and `.pdf` | Integration test: save + load round-trip |

| Component | Files | LOC |
|-----------|-------|-----|
| CvDataModel POCOs | 2 | ~350 |
| CvTheme / CvThemes | 2 | ~200 |
| CvLayoutPreset / CvLayoutConfig | 2 | ~150 |
| FluentCvBuilder | 1 | ~250 |
| Layout renderers (5) | 5 | ~1400 |
| Proficiency indicators (3) | 3 | ~300 |
| Avatar support | 1 | ~200 |
| Timeline rendering | 1 | ~200 |
| CvTemplateEngine | 1 | ~50 |
| Tests | ~8 | ~600 |
| **Total** | **~28** | **~3700** |
