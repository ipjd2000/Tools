# Document Formatter Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a **Format Document** menu to the LLDOCX Word ribbon. It applies a named format (page setup, headers and footers, page numbers, and per-role paragraph formatting) to the open document in one undoable step. The organization's formats ship with the installer, and users can create their own.

**Architecture:**
- **`LLDOCX.Formatting`** (netstandard2.0, no Office references) holds the format model, JSON storage, validation, header-text tokens, role detection, and Apply planning and summary. All of it is unit-tested.
- **The VSTO add-in** (`LLDOCX`) reads paragraph facts from Word, calls the library to classify them and plan the Apply, and changes the document. It also adds the ribbon menu and the WinForms windows.
- **The organization formats** are JSON files in `LLDOCX/LLDOCX/Formats/`, copied beside the add-in DLL and installed by the MSI.

**Tech Stack:**
- C# with `System.Text.Json` 10.0.14 (the version `LLDOCX.DeepCheck` uses).
- MSTest on net10.0.
- VSTO on .NET Framework 4.7.2, with Word interop and WinForms.
- WiX 3.

**Spec:** `LLDOCX/docs/superpowers/specs/2026-12-07-document-formatter-design.md`

## Global Constraints

- **Paths and shell:** paths are relative to the repository root, `Tools/`. Shell commands run from `Tools/LLDOCX/` unless a step says otherwise.
- **Target frameworks:**
  - `LLDOCX.Formatting`: netstandard2.0 with `LangVersion` 7.3. So no switch expressions, `using var`, `is not`, ranges or nullable reference annotations.
  - `LLDOCX.Formatting.Tests`: net10.0, MSTest 3.6.1.
  - The add-in: .NET Framework 4.7.2, `LangVersion` latest.
- **Dependency limits:** `LLDOCX.Formatting` must not reference Office, WinForms or any other LLDOCX project.
- **Don't change:** every Page and Role setting is optional, and `null` means *Don't change*.
- **Units:** measurements are stored in points (1 inch = 72 pt). The editor shows margins and indents in inches, and font sizes and spacing in points.
- **Kept at Apply, always:**
  - underlining, strikethrough, double strikethrough, superscript, subscript and highlighting;
  - symbol fonts: Symbol, Wingdings, Wingdings 2, Wingdings 3, Webdings, MT Extra, Marlett;
  - equations, text, fields, bookmarks, comments, hyperlinks, images and list numbering.
- **Bold and italics** covering a whole paragraph follow the role's setting only in Title and Heading 1–3 paragraphs.
- **Underlining is never a role detection cue.**
- **The Scan marker** is document variable `LLDocxFormatted` with value `1`. It holds no other data.
- **Undo record name:** `LL-Docx: Apply format`.
- **User-visible app name:** `LLDocxConstant.AppName` ("LL-Docx").
- **Branch:** `feature/document-formatter`.
- **Commits:** commit after each task. Each commit message ends with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.

## Build and test environment

- **Library tasks (2–8):** need only the .NET 10 SDK, which is installed. They run with `dotnet test LLDOCX.Formatting.Tests`.
- **Task 1 (Undo trial):** needs Word with macros allowed, and no Visual Studio.
- **Add-in and installer tasks (9–14):** need Visual Studio 2022 with the **Office/SharePoint development** workload, the **.NET Framework 4.7.2 targeting pack** and the WiX 3 extension. This machine has only VS Build Tools, so a person builds, runs (F5 starts Word with the add-in) and checks those tasks. Each ends with a manual checklist.
- **Order:** Tasks 2–8 don't depend on Task 1's result and may run while it waits for a person. **Tasks 10 and 11 must not start until Task 1 has passed.**

## File Structure

```
LLDOCX/
  LLDOCX.sln                                (modify) add Formatting, Formatting.Tests
  LLDOCX.Formatting/                        (new) netstandard2.0
    LLDOCX.Formatting.csproj
    FormatModel.cs        enums, DocumentFormat, PageSettings, HeaderFooterArea,
                          PageNumberPosition, BorderSettings, RoleSettings
    FormatSerializer.cs   JSON read/write, FormatFileException
    HeaderText.cs         token parsing ({page} {pages} {date} {filename} {field:Label}), slot texts
    PaperSizes.cs         paper dimensions and identification
    FormatValidator.cs    FormatProblem, Validate(), CheckFitsPaper()
    FormatStore.cs        loading both folders, save/copy/delete, FormatLoadResult
    RoleClassifier.cs     ParagraphFacts, StyleKind, ParagraphLocation, Classify()
    ApplyPlanner.cs       ExistingArea, AreaConflict, ApplyQuestions, ApplyAnswers, GetQuestions()
    ApplySummary.cs       summary text
    FieldText.cs          editor text <-> optional numbers (inches/points)
  LLDOCX.Formatting.Tests/                  (new) MSTest net10.0
    LLDOCX.Formatting.Tests.csproj
    TestFormats.cs, FormatSerializerTests.cs, HeaderTextTests.cs, FormatValidatorTests.cs,
    FormatStoreTests.cs, RoleClassifierTests.cs, ApplyPlannerTests.cs, OrganizationFormatsTests.cs,
    FieldTextTests.cs, PaperSizesTests.cs
  LLDOCX/                                   (existing add-in)
    LLDOCX.csproj                           (modify) reference, package, new files, Formats content
    Formats/                                (new) organization formats, copied to output
      us-patent-application.json, uspto-response.json, letter.json, memo.json
    Formatting/                             (new) Word layer
      FormatPaths.cs          org and personal folders
      WordStyles.cs           built-in style lookup, StyleKind resolution
      DocumentReader.cs       Word -> ParagraphFacts, ExistingArea
      FormatApplier.cs        styles + paragraphs
      StyleWriter.cs          RoleSettings -> Word.Style / paragraph
      CharacterPreserver.cs   capture/restore kept character formatting
      PageApplier.cs          page setup, borders, headers, footers, page numbers
      FormatController.cs     Apply steps, undo, failure handling
      ApplyOptionsDialog.cs   fill-in values, track changes, header conflicts
      ManageFormatsForm.cs    list + actions
      FormatEditorForm.cs     General / Page / Text tabs
      RoleSettingsPanel.cs    role editor panel
      EditorControls.cs       shared editor helpers (Choice, combos, tri-state boxes)
      BorderEditor.cs         border fields
    RibbonExplorer.xml / .cs                (modify) Format Document menu
    ThisAddIn.cs                            (modify) ribbon refresh on document change
    Helpers/WordDocumentHelper.cs           (modify) Scan: Letter accepted, font prompt
  LLDOCXSetup/Product.wxs                   (modify) ship library, dependencies, config, Formats
  docs/superpowers/plans/2026-12-09-document-formatter.md   (this plan; Task 1 records results here)
```

---

### Task 1: Undo trial in Word

The spec makes this the first build step. It checks that one Undo reverses style, page, header and document-variable changes made inside one `UndoRecord`, and that `Document.Undo(1)` does the same from code. It runs as a VBA macro, which uses the same Word object model as the add-in.

**Files:**
- Modify: `LLDOCX/docs/superpowers/plans/2026-12-09-document-formatter.md` (the "Task 1 results" section at the end of this task)

**Interfaces:**
- Consumes: nothing
- Produces: a pass or fail result that gates Tasks 10 and 11

- [ ] **Step 1: Make the test document**

In Word, create a new document with:
- 5 paragraphs of body text in Normal, plus one line styled Heading 1;
- a header containing `OLD HEADER`, and a footer containing `OLD FOOTER`;
- 1.25" margins.

Save it as `UndoTrial.docx`.

- [ ] **Step 2: Add the macro**

Press Alt+F11, then Insert > Module, and paste:

```vba
Option Explicit

Private Sub ChangeEverything(doc As Document)
    doc.Styles(wdStyleNormal).Font.Name = "Arial"
    doc.Styles(wdStyleNormal).Font.Size = 15
    doc.Styles(wdStyleHeading1).Font.Color = wdColorRed
    doc.Paragraphs(2).Style = doc.Styles(wdStyleHeading2)
    doc.Paragraphs(3).Range.Font.Size = 20
    With doc.Sections(1).PageSetup
        .TopMargin = InchesToPoints(2)
        .LeftMargin = InchesToPoints(0.5)
        .DifferentFirstPageHeaderFooter = True
    End With
    doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text = "NEW HEADER"
    Dim r As Range
    Set r = doc.Sections(1).Footers(wdHeaderFooterPrimary).Range
    r.Text = "Page "
    r.Collapse wdCollapseEnd
    doc.Fields.Add r, wdFieldPage
    doc.Sections(1).Borders.Enable = True
    doc.Variables.Add "LLDocxTrial", "1"
End Sub

Public Sub TrialManualUndo()
    Dim doc As Document: Set doc = ActiveDocument
    Application.UndoRecord.StartCustomRecord "LL-Docx: Apply format"
    ChangeEverything doc
    Application.UndoRecord.EndCustomRecord
    MsgBox "Changed. Now press Ctrl+Z ONCE and compare with the original."
End Sub

Public Sub TrialCodeUndo()
    Dim doc As Document: Set doc = ActiveDocument
    Application.UndoRecord.StartCustomRecord "LL-Docx: Apply format"
    ChangeEverything doc
    Application.UndoRecord.EndCustomRecord
    doc.Undo 1
    MsgBox "Undone by code. Compare with the original."
End Sub
```

- [ ] **Step 3: Test manual Undo**

Run `TrialManualUndo`. Check that the Undo list (the arrow beside Undo) shows one entry, "LL-Docx: Apply format". Press Ctrl+Z once and confirm all of these:
- body font is back to the original;
- Heading 1 color is back;
- paragraph 2 is Normal again;
- paragraph 3 is back to its original size;
- margins are 1.25";
- different first page is off;
- the header says `OLD HEADER` and the footer says `OLD FOOTER`;
- there is no page border.

Run `Debug.Print ActiveDocument.Variables.Count` in the Immediate window and note the result, since the variable may survive.

- [ ] **Step 4: Test Undo from code**

Close the document without saving and reopen it. Run `TrialCodeUndo` and check the same list.

- [ ] **Step 5: Record the results and commit**

Replace the placeholder line under "Task 1 results" below with the facts observed: Word version and build, pass or fail for each check in each trial, and whether the variable survived. If any check other than the variable failed, **stop**. Report the result to the user, because the spec's failure design has to be revisited before Tasks 10 and 11.

```bash
git add docs/superpowers/plans/2026-12-09-document-formatter.md
git commit -m "docs(formatter): record Word undo trial results

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

#### Task 1 results

Run on 2026-12-10 by automation (PowerShell, Word COM, a separate hidden instance on a throwaway document), with the user's approval. Word 16.0, build 16.0.17932. Only the from-code case (`Document.Undo(1)` after one custom undo record) was run; the manual Ctrl+Z case is left for the Task 11 checklist.

| Change inside the record | Restored by one Undo? |
|---|---|
| Normal style font and size | Yes |
| Heading 1 color | Yes |
| Paragraph style (Normal to Heading 2) | Yes |
| Direct font size on a paragraph | Yes |
| Top and left margins | Yes |
| Different first page | Yes |
| Header text | Yes |
| Footer text with a PAGE field | Yes |
| Page border | Yes |
| Document variable | No (it survives, as the spec allows) |

**Result: PASS.** Tasks 10 and 11 may proceed.

---

### Task 2: Formatting library, format model and JSON

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/LLDOCX.Formatting.csproj`
- Create: `LLDOCX/LLDOCX.Formatting/FormatModel.cs`
- Create: `LLDOCX/LLDOCX.Formatting/FormatSerializer.cs`
- Create: `LLDOCX/LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj`
- Create: `LLDOCX/LLDOCX.Formatting.Tests/TestFormats.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/FormatSerializerTests.cs`
- Modify: `LLDOCX/LLDOCX.sln` (via `dotnet sln add`)

**Interfaces:**
- Consumes: nothing
- Produces (namespace `LLDOCX.Formatting`):
  - enums `FormatRole { Title, Heading1, Heading2, Heading3, Body, BlockQuote, List, Footnote, TableText }`, `FormatSource { Organization, Personal }`, `PaperSize { Letter, Legal, A4 }`, `PageOrientation { Portrait, Landscape }`, `AreaMode { LeaveAsIs, Replace }`, `AreaKind { Header, Footer, FirstPageHeader, FirstPageFooter }`, `Slot { Left, Center, Right }`, `PageNumberStyle { Arabic, LowerRoman, UpperRoman, LowerLetter, UpperLetter }`, `TextAlignment { Left, Center, Right, Justified }`, `LineSpacingRule { Single, OnePointFive, Double, Multiple, Exactly, AtLeast }`, `[Flags] BorderSides { None=0, Top=1, Bottom=2, Left=4, Right=8, All=15 }`, `BorderLine { Single, Double, Dotted, Dashed }`
  - `DocumentFormat` with `SchemaVersion`, `Id`, `Name`, `Description`, `DocumentType`, `DetectUnstyledHeadings`, `Page`, `Roles` (`Dictionary<FormatRole, RoleSettings>`), `Source`, `FilePath`, `RoleSettings GetRole(FormatRole)`, `const int CurrentSchemaVersion = 1`
  - `PageSettings` with `Paper`, `Orientation`, `MarginTop/Bottom/Left/Right` (`double?`), `PageBorder` (`BorderSettings`), `DifferentFirstPage` (`bool?`), `Header`, `Footer`, `FirstPageHeader`, `FirstPageFooter` (`HeaderFooterArea`, never null), `PageNumberPosition`, `PageNumberStyle` (`PageNumberStyle?`), `StartingPageNumber` (`int?`), `HeaderFooterArea GetArea(AreaKind)`
  - `HeaderFooterArea` with `Mode`, `Left`, `Center`, `Right`, `string GetSlot(Slot)`
  - `PageNumberPosition` with `Area` (`AreaKind`, Header or Footer only) and `Slot`
  - `BorderSettings` with `Sides`, `Line`, `Width` (pt), `Color` (`#RRGGBB`)
  - `RoleSettings` with `FontName`, `FontSize`, `Color`, `Bold`, `Italic`, `AllCaps`, `Alignment`, `LineSpacing`, `LineSpacingValue`, `SpaceBefore`, `SpaceAfter`, `LeftIndent`, `RightIndent`, `FirstLineIndent` (negative = hanging), `KeepWithNext`, `Border`, `bool IsEmpty()`
  - `FormatFileException : Exception`
  - `FormatSerializer.ToJson(DocumentFormat)`, `FromJson(string)`, `Clone(DocumentFormat)`

- [ ] **Step 1: Create the projects**

Run from `Tools/LLDOCX/`:

```bash
dotnet new classlib -o LLDOCX.Formatting -f netstandard2.0
dotnet new mstest -o LLDOCX.Formatting.Tests -f net10.0
rm LLDOCX.Formatting/Class1.cs LLDOCX.Formatting.Tests/Test1.cs LLDOCX.Formatting.Tests/UnitTest1.cs 2>/dev/null; true
dotnet sln LLDOCX.sln add LLDOCX.Formatting/LLDOCX.Formatting.csproj LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj
```

Replace `LLDOCX.Formatting/LLDOCX.Formatting.csproj` with:

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>netstandard2.0</TargetFramework>
    <LangVersion>7.3</LangVersion>
    <RootNamespace>LLDOCX.Formatting</RootNamespace>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="System.Text.Json" Version="10.0.14" />
  </ItemGroup>
</Project>
```

Replace `LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj` with:

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>disable</Nullable>
    <IsPackable>false</IsPackable>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="Microsoft.NET.Test.Sdk" Version="17.11.1" />
    <PackageReference Include="MSTest.TestAdapter" Version="3.6.1" />
    <PackageReference Include="MSTest.TestFramework" Version="3.6.1" />
  </ItemGroup>
  <ItemGroup>
    <ProjectReference Include="..\LLDOCX.Formatting\LLDOCX.Formatting.csproj" />
  </ItemGroup>
</Project>
```

If `dotnet new mstest` created an `MSTestSettings.cs` file, keep it: it only sets parallelization.

- [ ] **Step 2: Write the shared test helper**

`LLDOCX/LLDOCX.Formatting.Tests/TestFormats.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

static class TestFormats
{
    /// <summary>A format with every setting filled in.</summary>
    public static DocumentFormat Full(string name = "Full")
    {
        var f = new DocumentFormat
        {
            Id = Guid.NewGuid().ToString("D"),
            Name = name,
            Description = "Every setting",
            DocumentType = "Test",
            DetectUnstyledHeadings = false,
        };
        f.Page.Paper = PaperSize.Letter;
        f.Page.Orientation = PageOrientation.Portrait;
        f.Page.MarginTop = 72; f.Page.MarginBottom = 72; f.Page.MarginLeft = 90; f.Page.MarginRight = 72;
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Line = BorderLine.Double, Width = 0.75, Color = "#112233" };
        f.Page.DifferentFirstPage = true;
        f.Page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "Docket {field:Docket No.}", Right = "{date}" };
        f.Page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace };
        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center };
        f.Page.PageNumberStyle = PageNumberStyle.LowerRoman;
        f.Page.StartingPageNumber = 3;
        f.Roles[FormatRole.Body] = new RoleSettings
        {
            FontName = "Times New Roman", FontSize = 12, Color = "#000000", Bold = false, Italic = false, AllCaps = false,
            Alignment = TextAlignment.Justified, LineSpacing = LineSpacingRule.Exactly, LineSpacingValue = 24,
            SpaceBefore = 0, SpaceAfter = 6, LeftIndent = 0, RightIndent = 0, FirstLineIndent = -18, KeepWithNext = false,
            Border = new BorderSettings { Sides = BorderSides.Top | BorderSides.Bottom, Line = BorderLine.Single, Width = 0.5, Color = "#000000" },
        };
        f.Roles[FormatRole.Heading1] = new RoleSettings { Bold = true, KeepWithNext = true };
        return f;
    }

    /// <summary>A valid format that changes nothing.</summary>
    public static DocumentFormat Empty(string name = "Empty") =>
        new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = name };
}
```

- [ ] **Step 3: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/FormatSerializerTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatSerializerTests
{
    [TestMethod]
    public void Full_format_round_trips()
    {
        var original = TestFormats.Full();
        var back = FormatSerializer.FromJson(FormatSerializer.ToJson(original));

        Assert.AreEqual(original.Id, back.Id);
        Assert.AreEqual("Full", back.Name);
        Assert.IsFalse(back.DetectUnstyledHeadings);
        Assert.AreEqual(PaperSize.Letter, back.Page.Paper);
        Assert.AreEqual(90.0, back.Page.MarginLeft);
        Assert.AreEqual(BorderSides.All, back.Page.PageBorder.Sides);
        Assert.AreEqual(BorderLine.Double, back.Page.PageBorder.Line);
        Assert.AreEqual(AreaMode.Replace, back.Page.Header.Mode);
        Assert.AreEqual("Docket {field:Docket No.}", back.Page.Header.Left);
        Assert.AreEqual(AreaKind.Footer, back.Page.PageNumberPosition.Area);
        Assert.AreEqual(Slot.Center, back.Page.PageNumberPosition.Slot);
        Assert.AreEqual(PageNumberStyle.LowerRoman, back.Page.PageNumberStyle);
        Assert.AreEqual(3, back.Page.StartingPageNumber);
        var body = back.GetRole(FormatRole.Body);
        Assert.AreEqual(LineSpacingRule.Exactly, body.LineSpacing);
        Assert.AreEqual(24.0, body.LineSpacingValue);
        Assert.AreEqual(-18.0, body.FirstLineIndent);
        Assert.AreEqual(BorderSides.Top | BorderSides.Bottom, body.Border.Sides);
        Assert.IsTrue(back.GetRole(FormatRole.Heading1).Bold.Value);
    }

    [TestMethod]
    public void Dont_change_settings_are_not_written_and_read_back_as_null()
    {
        var json = FormatSerializer.ToJson(TestFormats.Empty());
        StringAssert.DoesNotMatch(json, new System.Text.RegularExpressions.Regex("marginTop|paper|fontName"));
        var back = FormatSerializer.FromJson(json);
        Assert.IsNull(back.Page.Paper);
        Assert.IsNull(back.Page.MarginTop);
        Assert.IsNull(back.Page.PageNumberPosition);
        Assert.AreEqual(AreaMode.LeaveAsIs, back.Page.Header.Mode);
        Assert.IsNull(back.GetRole(FormatRole.Body));
        Assert.IsTrue(back.DetectUnstyledHeadings);
    }

    [TestMethod]
    public void Roles_are_written_by_name()
    {
        StringAssert.Contains(FormatSerializer.ToJson(TestFormats.Full()), "\"Body\"");
    }

    [TestMethod]
    public void Missing_page_and_roles_are_filled_in()
    {
        var f = FormatSerializer.FromJson("{\"schemaVersion\":1,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"X\"}");
        Assert.IsNotNull(f.Page);
        Assert.IsNotNull(f.Page.Footer);
        Assert.IsNotNull(f.Roles);
    }

    [TestMethod]
    public void Unknown_properties_are_ignored()
    {
        var f = FormatSerializer.FromJson("{\"schemaVersion\":1,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"X\",\"later\":5}");
        Assert.AreEqual("X", f.Name);
    }

    [DataTestMethod]
    [DataRow("not json", "not a valid format")]
    [DataRow("null", "empty")]
    [DataRow("{\"schemaVersion\":2,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\"}", "newer version")]
    [DataRow("{\"schemaVersion\":0,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\"}", "schema version")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"nope\",\"name\":\"X\"}", "valid ID")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\" \"}", "no name")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\",\"page\":{\"paper\":\"Tabloid\"}}", "not a valid format")]
    public void Bad_files_are_rejected_with_a_reason(string json, string reasonPart)
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(json));
        StringAssert.Contains(ex.Message, reasonPart);
    }

    [TestMethod]
    public void Clone_is_independent_and_keeps_source_and_path()
    {
        var f = TestFormats.Full();
        f.Source = FormatSource.Organization;
        f.FilePath = @"C:\x.json";
        var c = FormatSerializer.Clone(f);
        c.GetRole(FormatRole.Body).FontSize = 99;
        c.Page.Header.Left = "changed";
        Assert.AreEqual(12.0, f.GetRole(FormatRole.Body).FontSize);
        Assert.AreEqual("Docket {field:Docket No.}", f.Page.Header.Left);
        Assert.AreEqual(FormatSource.Organization, c.Source);
        Assert.AreEqual(@"C:\x.json", c.FilePath);
    }

    [TestMethod]
    public void Clone_works_on_an_unnamed_new_format()
    {
        var c = FormatSerializer.Clone(new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "" });
        Assert.AreEqual("", c.Name);
    }

    [TestMethod]
    public void IsEmpty_is_true_only_with_no_settings()
    {
        Assert.IsTrue(new RoleSettings().IsEmpty());
        Assert.IsFalse(new RoleSettings { KeepWithNext = false }.IsEmpty());
        Assert.IsFalse(new RoleSettings { Border = new BorderSettings() }.IsEmpty());
    }
}
```

- [ ] **Step 4: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests`
Expected: build FAILS, because `DocumentFormat` and `FormatSerializer` don't exist.

- [ ] **Step 5: Write the model**

`LLDOCX/LLDOCX.Formatting/FormatModel.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace LLDOCX.Formatting
{
    public enum FormatRole { Title, Heading1, Heading2, Heading3, Body, BlockQuote, List, Footnote, TableText }
    public enum FormatSource { Organization, Personal }
    public enum PaperSize { Letter, Legal, A4 }
    public enum PageOrientation { Portrait, Landscape }
    public enum AreaMode { LeaveAsIs, Replace }
    public enum AreaKind { Header, Footer, FirstPageHeader, FirstPageFooter }
    public enum Slot { Left, Center, Right }
    public enum PageNumberStyle { Arabic, LowerRoman, UpperRoman, LowerLetter, UpperLetter }
    public enum TextAlignment { Left, Center, Right, Justified }
    public enum LineSpacingRule { Single, OnePointFive, Double, Multiple, Exactly, AtLeast }
    [Flags] public enum BorderSides { None = 0, Top = 1, Bottom = 2, Left = 4, Right = 8, All = 15 }
    public enum BorderLine { Single, Double, Dotted, Dashed }

    /// <summary>A named format. Every Page and Role setting that is null means "Don't change".</summary>
    public sealed class DocumentFormat
    {
        public const int CurrentSchemaVersion = 1;

        public int SchemaVersion { get; set; } = CurrentSchemaVersion;
        public string Id { get; set; }
        public string Name { get; set; }
        public string Description { get; set; }
        public string DocumentType { get; set; }
        public bool DetectUnstyledHeadings { get; set; } = true;
        public PageSettings Page { get; set; } = new PageSettings();
        public Dictionary<FormatRole, RoleSettings> Roles { get; set; } = new Dictionary<FormatRole, RoleSettings>();

        [JsonIgnore] public FormatSource Source { get; set; } = FormatSource.Personal;
        [JsonIgnore] public string FilePath { get; set; }

        /// <summary>The role's settings, or null when the role is entirely "Don't change".</summary>
        public RoleSettings GetRole(FormatRole role)
        {
            RoleSettings s;
            return Roles != null && Roles.TryGetValue(role, out s) && s != null && !s.IsEmpty() ? s : null;
        }
    }

    public sealed class PageSettings
    {
        public PaperSize? Paper { get; set; }
        public PageOrientation? Orientation { get; set; }
        public double? MarginTop { get; set; }
        public double? MarginBottom { get; set; }
        public double? MarginLeft { get; set; }
        public double? MarginRight { get; set; }
        public BorderSettings PageBorder { get; set; }
        public bool? DifferentFirstPage { get; set; }
        public HeaderFooterArea Header { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea Footer { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea FirstPageHeader { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea FirstPageFooter { get; set; } = new HeaderFooterArea();
        /// <summary>Null means no page number is inserted.</summary>
        public PageNumberPosition PageNumberPosition { get; set; }
        public PageNumberStyle? PageNumberStyle { get; set; }
        public int? StartingPageNumber { get; set; }

        public HeaderFooterArea GetArea(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return Header;
                case AreaKind.Footer: return Footer;
                case AreaKind.FirstPageHeader: return FirstPageHeader;
                default: return FirstPageFooter;
            }
        }
    }

    public sealed class HeaderFooterArea
    {
        public AreaMode Mode { get; set; } = AreaMode.LeaveAsIs;
        public string Left { get; set; }
        public string Center { get; set; }
        public string Right { get; set; }

        public string GetSlot(Slot slot)
        {
            switch (slot)
            {
                case Slot.Left: return Left;
                case Slot.Center: return Center;
                default: return Right;
            }
        }
    }

    public sealed class PageNumberPosition
    {
        /// <summary>Header or Footer (the primary areas) only.</summary>
        public AreaKind Area { get; set; } = AreaKind.Footer;
        public Slot Slot { get; set; } = Slot.Center;
    }

    public sealed class BorderSettings
    {
        /// <summary>None removes the border.</summary>
        public BorderSides Sides { get; set; } = BorderSides.None;
        public BorderLine Line { get; set; } = BorderLine.Single;
        /// <summary>Points. One of FormatValidator.AllowedBorderWidths.</summary>
        public double Width { get; set; } = 0.5;
        /// <summary>#RRGGBB.</summary>
        public string Color { get; set; } = "#000000";
    }

    public sealed class RoleSettings
    {
        public string FontName { get; set; }
        public double? FontSize { get; set; }
        /// <summary>#RRGGBB.</summary>
        public string Color { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public bool? AllCaps { get; set; }
        public TextAlignment? Alignment { get; set; }
        public LineSpacingRule? LineSpacing { get; set; }
        /// <summary>Lines for Multiple; points for Exactly and AtLeast; unused otherwise.</summary>
        public double? LineSpacingValue { get; set; }
        public double? SpaceBefore { get; set; }
        public double? SpaceAfter { get; set; }
        public double? LeftIndent { get; set; }
        public double? RightIndent { get; set; }
        /// <summary>Negative values are a hanging indent.</summary>
        public double? FirstLineIndent { get; set; }
        public bool? KeepWithNext { get; set; }
        public BorderSettings Border { get; set; }

        public bool IsEmpty()
        {
            return string.IsNullOrEmpty(FontName) && FontSize == null && string.IsNullOrEmpty(Color)
                && Bold == null && Italic == null && AllCaps == null && Alignment == null && LineSpacing == null
                && SpaceBefore == null && SpaceAfter == null && LeftIndent == null && RightIndent == null
                && FirstLineIndent == null && KeepWithNext == null && Border == null;
        }
    }
}
```

- [ ] **Step 6: Write the serializer**

`LLDOCX/LLDOCX.Formatting/FormatSerializer.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace LLDOCX.Formatting
{
    public sealed class FormatFileException : Exception
    {
        public FormatFileException(string message, Exception inner = null) : base(message, inner) { }
    }

    public static class FormatSerializer
    {
        static readonly JsonSerializerOptions Options = CreateOptions();

        static JsonSerializerOptions CreateOptions()
        {
            var o = new JsonSerializerOptions
            {
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true,
            };
            o.Converters.Add(new JsonStringEnumConverter());
            return o;
        }

        public static string ToJson(DocumentFormat format)
        {
            return JsonSerializer.Serialize(format, Options);
        }

        /// <summary>Reads a format file. Throws FormatFileException with a user-readable reason.</summary>
        public static DocumentFormat FromJson(string json)
        {
            DocumentFormat f;
            try
            {
                f = JsonSerializer.Deserialize<DocumentFormat>(json, Options);
            }
            catch (JsonException ex)
            {
                throw new FormatFileException("The file is not a valid format: " + ex.Message, ex);
            }
            if (f == null) throw new FormatFileException("The file is empty.");
            if (f.SchemaVersion > DocumentFormat.CurrentSchemaVersion)
                throw new FormatFileException("It was made by a newer version of LL-Docx.");
            if (f.SchemaVersion < 1) throw new FormatFileException("It has no schema version.");
            Guid id;
            if (!Guid.TryParse(f.Id, out id)) throw new FormatFileException("It has no valid ID.");
            f.Id = id.ToString("D");
            if (string.IsNullOrWhiteSpace(f.Name)) throw new FormatFileException("It has no name.");
            Normalize(f);
            return f;
        }

        /// <summary>A deep, independent copy. Keeps Source and FilePath.</summary>
        public static DocumentFormat Clone(DocumentFormat format)
        {
            var copy = JsonSerializer.Deserialize<DocumentFormat>(ToJson(format), Options);
            Normalize(copy);
            copy.Source = format.Source;
            copy.FilePath = format.FilePath;
            return copy;
        }

        static void Normalize(DocumentFormat f)
        {
            if (f.Page == null) f.Page = new PageSettings();
            if (f.Page.Header == null) f.Page.Header = new HeaderFooterArea();
            if (f.Page.Footer == null) f.Page.Footer = new HeaderFooterArea();
            if (f.Page.FirstPageHeader == null) f.Page.FirstPageHeader = new HeaderFooterArea();
            if (f.Page.FirstPageFooter == null) f.Page.FirstPageFooter = new HeaderFooterArea();
            if (f.Roles == null) f.Roles = new Dictionary<FormatRole, RoleSettings>();
        }
    }
}
```

- [ ] **Step 7: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests`
Expected: PASS, all tests in `FormatSerializerTests`.

- [ ] **Step 8: Commit**

```bash
git add LLDOCX.sln LLDOCX.Formatting LLDOCX.Formatting.Tests
git commit -m "feat(formatter): add format model and JSON serializer

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 3: Header and footer codes

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/HeaderText.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/HeaderTextTests.cs`

**Interfaces:**
- Consumes: `PageSettings`, `HeaderFooterArea`, `AreaKind`, `Slot`, `AreaMode` (Task 2)
- Produces:
  - `enum TokenKind { Text, Page, Pages, FileName, Date, Field }`
  - `sealed class TextPart { TokenKind Kind; string Value; }`. `Value` is the literal text for `Text` and the label for `Field`, and null otherwise
  - `static bool HeaderText.TryParse(string text, out List<TextPart> parts, out string error)`
  - `static List<string> HeaderText.FieldLabels(PageSettings page)`: distinct labels (ignoring case, first spelling kept) from areas set to Replace, in the order Header, Footer, FirstPageHeader, FirstPageFooter, then Left, Center, Right
  - `static string HeaderText.SlotText(PageSettings page, AreaKind kind, Slot slot)`: the slot's text, with `{page}` added when the page number position is that slot (`{page}` alone if the slot is empty). It returns null for an empty slot

**Code syntax:**
- The codes are `{page}`, `{pages}`, `{date}`, `{filename}` and `{field:Label}`, matched ignoring case.
- `{{` and `}}` are literal braces.
- A label is trimmed and must be 1–40 characters.

- [ ] **Step 1: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/HeaderTextTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class HeaderTextTests
{
    static List<TextPart> Parse(string s)
    {
        Assert.IsTrue(HeaderText.TryParse(s, out var parts, out var error), error);
        return parts;
    }

    static string Error(string s)
    {
        Assert.IsFalse(HeaderText.TryParse(s, out _, out var error));
        return error;
    }

    [TestMethod]
    public void Empty_and_null_give_no_parts()
    {
        Assert.AreEqual(0, Parse(null).Count);
        Assert.AreEqual(0, Parse("").Count);
    }

    [TestMethod]
    public void Plain_text_is_one_part()
    {
        var p = Parse("Attorney Docket");
        Assert.AreEqual(1, p.Count);
        Assert.AreEqual(TokenKind.Text, p[0].Kind);
        Assert.AreEqual("Attorney Docket", p[0].Value);
    }

    [TestMethod]
    public void Codes_are_recognized_ignoring_case()
    {
        var p = Parse("Page {PAGE} of {pages} {Date} {filename}");
        CollectionAssert.AreEqual(
            new[] { TokenKind.Text, TokenKind.Page, TokenKind.Text, TokenKind.Pages, TokenKind.Text, TokenKind.Date, TokenKind.Text, TokenKind.FileName },
            p.Select(x => x.Kind).ToArray());
        Assert.AreEqual("Page ", p[0].Value);
        Assert.AreEqual(" of ", p[2].Value);
    }

    [TestMethod]
    public void Field_label_is_trimmed()
    {
        var p = Parse("No. {field:  Application No. }");
        Assert.AreEqual(TokenKind.Field, p[1].Kind);
        Assert.AreEqual("Application No.", p[1].Value);
    }

    [TestMethod]
    public void Doubled_braces_are_literal_and_merge_with_text()
    {
        var p = Parse("a {{b}} c");
        Assert.AreEqual(1, p.Count);
        Assert.AreEqual("a {b} c", p[0].Value);
    }

    [DataTestMethod]
    [DataRow("Page {page", "no matching")]
    [DataRow("Page }", "no matching")]
    [DataRow("{pagenumber}", "Unknown code")]
    [DataRow("{}", "Unknown code")]
    [DataRow("{field:}", "label")]
    [DataRow("{field:   }", "label")]
    [DataRow("{field:12345678901234567890123456789012345678901}", "label")]
    [DataRow("{field:a{b}", "can't contain")]
    public void Malformed_text_reports_a_reason(string text, string reasonPart)
    {
        StringAssert.Contains(Error(text), reasonPart);
    }

    [TestMethod]
    public void Field_labels_come_from_replace_areas_only_in_order_without_duplicates()
    {
        var page = new PageSettings();
        page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "{field:Docket No.}", Right = "{field:Client}" };
        page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Center = "{field:docket no.} {field:Matter}" };
        page.FirstPageHeader = new HeaderFooterArea { Mode = AreaMode.LeaveAsIs, Left = "{field:Ignored}" };
        CollectionAssert.AreEqual(new[] { "Docket No.", "Client", "Matter" }, HeaderText.FieldLabels(page));
    }

    [TestMethod]
    public void Field_labels_skip_malformed_text()
    {
        var page = new PageSettings();
        page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "{field:A", Right = "{field:B}" };
        CollectionAssert.AreEqual(new[] { "B" }, HeaderText.FieldLabels(page));
    }

    [TestMethod]
    public void Slot_text_adds_the_page_number_where_positioned()
    {
        var page = new PageSettings
        {
            Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "Confidential" },
            PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center },
        };
        Assert.AreEqual("{page}", HeaderText.SlotText(page, AreaKind.Footer, Slot.Center));
        Assert.AreEqual("Confidential", HeaderText.SlotText(page, AreaKind.Footer, Slot.Left));
        Assert.IsNull(HeaderText.SlotText(page, AreaKind.Footer, Slot.Right));
        Assert.IsNull(HeaderText.SlotText(page, AreaKind.Header, Slot.Center));
    }
}
```

- [ ] **Step 2: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests --filter HeaderTextTests`
Expected: build FAILS, because `HeaderText` doesn't exist.

- [ ] **Step 3: Write the implementation**

`LLDOCX/LLDOCX.Formatting/HeaderText.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Text;

namespace LLDOCX.Formatting
{
    public enum TokenKind { Text, Page, Pages, FileName, Date, Field }

    public sealed class TextPart
    {
        public TextPart(TokenKind kind, string value) { Kind = kind; Value = value; }
        public TokenKind Kind { get; private set; }
        /// <summary>Literal text for Text, the label for Field, otherwise null.</summary>
        public string Value { get; private set; }
    }

    /// <summary>Parses header and footer text with codes such as {page} and {field:Docket No.}.</summary>
    public static class HeaderText
    {
        public const int MaxLabelLength = 40;
        static readonly AreaKind[] AreaOrder = { AreaKind.Header, AreaKind.Footer, AreaKind.FirstPageHeader, AreaKind.FirstPageFooter };
        static readonly Slot[] SlotOrder = { Slot.Left, Slot.Center, Slot.Right };

        public static bool TryParse(string text, out List<TextPart> parts, out string error)
        {
            parts = new List<TextPart>();
            error = null;
            if (string.IsNullOrEmpty(text)) return true;
            var literal = new StringBuilder();
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (c == '{' && i + 1 < text.Length && text[i + 1] == '{') { literal.Append('{'); i += 2; continue; }
                if (c == '}' && i + 1 < text.Length && text[i + 1] == '}') { literal.Append('}'); i += 2; continue; }
                if (c == '}') { error = "A '}' has no matching '{'. Type }} for a literal brace."; return false; }
                if (c != '{') { literal.Append(c); i++; continue; }

                int close = text.IndexOf('}', i + 1);
                if (close < 0) { error = "A '{' has no matching '}'. Type {{ for a literal brace."; return false; }
                string body = text.Substring(i + 1, close - i - 1);
                if (body.IndexOf('{') >= 0) { error = "Codes can't contain '{'."; return false; }
                TextPart token;
                if (!TryMakeToken(body, out token, out error)) return false;
                if (literal.Length > 0) { parts.Add(new TextPart(TokenKind.Text, literal.ToString())); literal.Clear(); }
                parts.Add(token);
                i = close + 1;
            }
            if (literal.Length > 0) parts.Add(new TextPart(TokenKind.Text, literal.ToString()));
            return true;
        }

        static bool TryMakeToken(string body, out TextPart token, out string error)
        {
            token = null;
            error = null;
            string name = body.Trim();
            if (name.StartsWith("field:", StringComparison.OrdinalIgnoreCase))
            {
                string label = name.Substring(6).Trim();
                if (label.Length == 0 || label.Length > MaxLabelLength)
                {
                    error = "A {field:...} label must be 1 to " + MaxLabelLength + " characters.";
                    return false;
                }
                token = new TextPart(TokenKind.Field, label);
                return true;
            }
            switch (name.ToLowerInvariant())
            {
                case "page": token = new TextPart(TokenKind.Page, null); return true;
                case "pages": token = new TextPart(TokenKind.Pages, null); return true;
                case "date": token = new TextPart(TokenKind.Date, null); return true;
                case "filename": token = new TextPart(TokenKind.FileName, null); return true;
            }
            error = "Unknown code {" + body + "}. Use {page}, {pages}, {date}, {filename} or {field:Label}.";
            return false;
        }

        public static List<string> FieldLabels(PageSettings page)
        {
            var labels = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var kind in AreaOrder)
            {
                var area = page.GetArea(kind);
                if (area == null || area.Mode != AreaMode.Replace) continue;
                foreach (var slot in SlotOrder)
                {
                    List<TextPart> parts;
                    string error;
                    if (!TryParse(area.GetSlot(slot), out parts, out error)) continue;
                    foreach (var p in parts)
                        if (p.Kind == TokenKind.Field && seen.Add(p.Value)) labels.Add(p.Value);
                }
            }
            return labels;
        }

        public static string SlotText(PageSettings page, AreaKind kind, Slot slot)
        {
            var area = page.GetArea(kind);
            string text = area == null ? null : area.GetSlot(slot);
            var pos = page.PageNumberPosition;
            if (pos != null && pos.Area == kind && pos.Slot == slot)
                text = string.IsNullOrEmpty(text) ? "{page}" : text + "{page}";
            return string.IsNullOrEmpty(text) ? null : text;
        }
    }
}
```

- [ ] **Step 4: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests --filter HeaderTextTests`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add LLDOCX.Formatting/HeaderText.cs LLDOCX.Formatting.Tests/HeaderTextTests.cs
git commit -m "feat(formatter): parse header and footer codes

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 4: Paper sizes and format validation

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/PaperSizes.cs`
- Create: `LLDOCX/LLDOCX.Formatting/FormatValidator.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/PaperSizesTests.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/FormatValidatorTests.cs`

**Interfaces:**
- Consumes: the model (Task 2) and `HeaderText.TryParse` (Task 3)
- Produces:
  - `static void PaperSizes.Portrait(PaperSize paper, out double width, out double height)` (points)
  - `static PaperSize? PaperSizes.Identify(double widthPt, double heightPt)`: either orientation, within 2 pt
  - `enum ProblemSeverity { Error, Warning }`
  - `sealed class FormatProblem { string Field; string Message; ProblemSeverity Severity; }`
  - `static List<FormatProblem> FormatValidator.Validate(DocumentFormat format, IEnumerable<DocumentFormat> otherFormats, Func<string, bool> isFontInstalled)`. `isFontInstalled` may be null, which skips the font check
  - `static bool FormatValidator.HasErrors(IEnumerable<FormatProblem>)`
  - `static string FormatValidator.CheckFitsPaper(PageSettings page, double pageWidth, double pageHeight, double currentTop, double currentBottom, double currentLeft, double currentRight)`. It returns null when the format's margins (or the current ones, where the format says *Don't change*) leave at least 72 pt each way, and a message otherwise
  - `static readonly double[] FormatValidator.AllowedBorderWidths = { 0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6 }`

**Field names** used in `FormatProblem.Field`, which the editor uses to highlight the field:
- `name`
- `page.margins`, `page.marginTop`, `page.marginBottom`, `page.marginLeft`, `page.marginRight`
- `page.pageBorder`, `page.startingPageNumber`, `page.pageNumberPosition`
- `page.<area>.<slot>`, where area is `header`, `footer`, `firstPageHeader` or `firstPageFooter`, and slot is `left`, `center` or `right`
- `roles.<Role>.<property>`, where property is `fontName`, `fontSize`, `color`, `lineSpacingValue`, `spaceBefore`, `spaceAfter`, `leftIndent`, `rightIndent`, `firstLineIndent` or `border`

- [ ] **Step 1: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/PaperSizesTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class PaperSizesTests
{
    [DataTestMethod]
    [DataRow(612.0, 792.0, PaperSize.Letter)]
    [DataRow(792.0, 612.0, PaperSize.Letter)]
    [DataRow(613.5, 790.5, PaperSize.Letter)]
    [DataRow(612.0, 1008.0, PaperSize.Legal)]
    [DataRow(595.3, 841.9, PaperSize.A4)]
    [DataRow(841.9, 595.3, PaperSize.A4)]
    public void Identifies_known_sizes_in_either_orientation(double w, double h, PaperSize expected)
    {
        Assert.AreEqual(expected, PaperSizes.Identify(w, h));
    }

    [TestMethod]
    public void Unknown_sizes_are_null()
    {
        Assert.IsNull(PaperSizes.Identify(500, 700));
        Assert.IsNull(PaperSizes.Identify(612, 795));
    }

    [TestMethod]
    public void Portrait_dimensions()
    {
        PaperSizes.Portrait(PaperSize.Legal, out var w, out var h);
        Assert.AreEqual(612.0, w);
        Assert.AreEqual(1008.0, h);
    }
}
```

`LLDOCX/LLDOCX.Formatting.Tests/FormatValidatorTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatValidatorTests
{
    static List<FormatProblem> Check(DocumentFormat f, params DocumentFormat[] others) =>
        FormatValidator.Validate(f, others, name => name != "Missing Font");

    static void AssertError(DocumentFormat f, string field, string messagePart)
    {
        var problems = Check(f);
        Assert.IsTrue(problems.Any(p => p.Field == field && p.Severity == ProblemSeverity.Error && p.Message.Contains(messagePart)),
            "Expected error on " + field + "; got: " + string.Join(" | ", problems.Select(p => p.Field + ": " + p.Message)));
    }

    static DocumentFormat WithBody(RoleSettings body)
    {
        var f = TestFormats.Empty();
        f.Roles[FormatRole.Body] = body;
        return f;
    }

    [TestMethod]
    public void Full_and_empty_formats_are_valid()
    {
        Assert.AreEqual(0, Check(TestFormats.Full()).Count);
        Assert.AreEqual(0, Check(TestFormats.Empty()).Count);
    }

    [TestMethod]
    public void Name_is_required()
    {
        var f = TestFormats.Empty(" ");
        AssertError(f, "name", "Enter a name");
    }

    [TestMethod]
    public void Name_must_be_unique_ignoring_case_but_a_format_may_keep_its_own_name()
    {
        var f = TestFormats.Empty("Letter");
        var dup = new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = " letter " };
        Assert.IsTrue(FormatValidator.Validate(dup, new[] { f }, null).Any(p => p.Field == "name" && p.Message.Contains("already called")));
        var sameFormat = FormatValidator.Validate(f, new[] { FormatSerializer.Clone(f) }, null);
        Assert.AreEqual(0, sameFormat.Count);
    }

    [DataTestMethod]
    [DataRow(0.5)]
    [DataRow(1639.0)]
    public void Font_size_out_of_range(double size)
    {
        AssertError(WithBody(new RoleSettings { FontSize = size }), "roles.Body.fontSize", "1 to 1638");
    }

    [TestMethod]
    public void Negative_spacing_is_an_error()
    {
        AssertError(WithBody(new RoleSettings { SpaceBefore = -1 }), "roles.Body.spaceBefore", "0");
        AssertError(WithBody(new RoleSettings { SpaceAfter = -1 }), "roles.Body.spaceAfter", "0");
    }

    [TestMethod]
    public void Indent_out_of_range_is_an_error()
    {
        AssertError(WithBody(new RoleSettings { FirstLineIndent = -2000 }), "roles.Body.firstLineIndent", "between");
    }

    [TestMethod]
    public void Color_must_be_hex()
    {
        AssertError(WithBody(new RoleSettings { Color = "black" }), "roles.Body.color", "#RRGGBB");
    }

    [TestMethod]
    public void Line_spacing_value_is_required_and_ranged_for_multiple_exactly_and_at_least()
    {
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Multiple }), "roles.Body.lineSpacingValue", "lines");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Multiple, LineSpacingValue = 200 }), "roles.Body.lineSpacingValue", "lines");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Exactly }), "roles.Body.lineSpacingValue", "points");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.AtLeast, LineSpacingValue = 0.1 }), "roles.Body.lineSpacingValue", "points");
        Assert.AreEqual(0, Check(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Double })).Count);
    }

    [TestMethod]
    public void Border_width_and_color_are_checked()
    {
        AssertError(WithBody(new RoleSettings { Border = new BorderSettings { Sides = BorderSides.All, Width = 0.6 } }), "roles.Body.border", "width");
        AssertError(WithBody(new RoleSettings { Border = new BorderSettings { Sides = BorderSides.All, Color = "red" } }), "roles.Body.border", "#RRGGBB");
        var f = TestFormats.Empty();
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Width = 7 };
        AssertError(f, "page.pageBorder", "width");
    }

    [TestMethod]
    public void Missing_font_is_only_a_warning()
    {
        var problems = Check(WithBody(new RoleSettings { FontName = "Missing Font" }));
        Assert.AreEqual(1, problems.Count);
        Assert.AreEqual(ProblemSeverity.Warning, problems[0].Severity);
        Assert.AreEqual("roles.Body.fontName", problems[0].Field);
        Assert.IsFalse(FormatValidator.HasErrors(problems));
    }

    [TestMethod]
    public void Font_check_is_skipped_without_a_lookup()
    {
        Assert.AreEqual(0, FormatValidator.Validate(WithBody(new RoleSettings { FontName = "Missing Font" }), new DocumentFormat[0], null).Count);
    }

    [TestMethod]
    public void Negative_margin_is_an_error()
    {
        var f = TestFormats.Empty();
        f.Page.MarginLeft = -1;
        AssertError(f, "page.marginLeft", "0");
    }

    [TestMethod]
    public void Margins_that_leave_no_room_are_an_error_when_paper_and_orientation_are_set()
    {
        var f = TestFormats.Empty();
        f.Page.Paper = PaperSize.Letter;
        f.Page.Orientation = PageOrientation.Portrait;
        f.Page.MarginLeft = 300; f.Page.MarginRight = 250; // 612 - 550 = 62 < 72
        AssertError(f, "page.margins", "1 inch");
        f.Page.Orientation = null; // checked at Apply instead
        Assert.AreEqual(0, Check(f).Count);
    }

    [TestMethod]
    public void CheckFitsPaper_uses_current_margins_for_dont_change()
    {
        var page = new PageSettings { MarginLeft = 300 };
        Assert.IsNull(FormatValidator.CheckFitsPaper(page, 612, 792, 72, 72, 72, 72));     // 612-300-72 = 240
        Assert.IsNotNull(FormatValidator.CheckFitsPaper(page, 612, 792, 72, 72, 72, 250));  // 612-300-250 = 62
        Assert.IsNotNull(FormatValidator.CheckFitsPaper(new PageSettings { MarginTop = 400, MarginBottom = 330 }, 612, 792, 0, 0, 0, 0));
    }

    [TestMethod]
    public void Starting_page_number_cannot_be_negative()
    {
        var f = TestFormats.Empty();
        f.Page.StartingPageNumber = -1;
        AssertError(f, "page.startingPageNumber", "0");
    }

    [TestMethod]
    public void Malformed_header_text_is_an_error_on_its_slot()
    {
        var f = TestFormats.Empty();
        f.Page.FirstPageFooter = new HeaderFooterArea { Mode = AreaMode.Replace, Right = "{pagenum}" };
        AssertError(f, "page.firstPageFooter.right", "Unknown code");
    }

    [TestMethod]
    public void Page_number_position_needs_a_replace_area_and_an_empty_slot()
    {
        var f = TestFormats.Empty();
        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center };
        AssertError(f, "page.pageNumberPosition", "Replace");

        f.Page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Center = "Page" };
        AssertError(f, "page.pageNumberPosition", "already has text");

        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.FirstPageFooter, Slot = Slot.Left };
        AssertError(f, "page.pageNumberPosition", "header or footer");
    }
}
```

- [ ] **Step 2: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests --filter "PaperSizesTests|FormatValidatorTests"`
Expected: build FAILS, because `PaperSizes` and `FormatValidator` don't exist.

- [ ] **Step 3: Write `PaperSizes`**

`LLDOCX/LLDOCX.Formatting/PaperSizes.cs`:

```csharp
using System;

namespace LLDOCX.Formatting
{
    public static class PaperSizes
    {
        public const double Tolerance = 2.0;

        public static void Portrait(PaperSize paper, out double width, out double height)
        {
            switch (paper)
            {
                case PaperSize.Legal: width = 612; height = 1008; return;
                case PaperSize.A4: width = 595.3; height = 841.9; return;
                default: width = 612; height = 792; return;
            }
        }

        /// <summary>The paper whose size matches, in either orientation, or null.</summary>
        public static PaperSize? Identify(double widthPt, double heightPt)
        {
            double shortSide = Math.Min(widthPt, heightPt), longSide = Math.Max(widthPt, heightPt);
            foreach (PaperSize p in Enum.GetValues(typeof(PaperSize)))
            {
                double w, h;
                Portrait(p, out w, out h);
                if (Math.Abs(w - shortSide) <= Tolerance && Math.Abs(h - longSide) <= Tolerance) return p;
            }
            return null;
        }
    }
}
```

- [ ] **Step 4: Write `FormatValidator`**

`LLDOCX/LLDOCX.Formatting/FormatValidator.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace LLDOCX.Formatting
{
    public enum ProblemSeverity { Error, Warning }

    public sealed class FormatProblem
    {
        public FormatProblem(string field, string message, ProblemSeverity severity)
        {
            Field = field; Message = message; Severity = severity;
        }
        public string Field { get; private set; }
        public string Message { get; private set; }
        public ProblemSeverity Severity { get; private set; }
    }

    public static class FormatValidator
    {
        public static readonly double[] AllowedBorderWidths = { 0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6 };
        public const double MinTextArea = 72;
        const double MaxLength = 1584;
        static readonly Regex HexColor = new Regex("^#[0-9A-Fa-f]{6}$");

        public static bool HasErrors(IEnumerable<FormatProblem> problems)
        {
            return problems.Any(p => p.Severity == ProblemSeverity.Error);
        }

        public static List<FormatProblem> Validate(DocumentFormat format, IEnumerable<DocumentFormat> otherFormats, Func<string, bool> isFontInstalled)
        {
            var problems = new List<FormatProblem>();
            CheckName(format, otherFormats ?? Enumerable.Empty<DocumentFormat>(), problems);
            CheckPage(format.Page ?? new PageSettings(), problems);
            if (format.Roles != null)
                foreach (var pair in format.Roles.OrderBy(p => p.Key))
                    if (pair.Value != null) CheckRole(pair.Key, pair.Value, isFontInstalled, problems);
            return problems;
        }

        public static string CheckFitsPaper(PageSettings page, double pageWidth, double pageHeight,
            double currentTop, double currentBottom, double currentLeft, double currentRight)
        {
            double top = page.MarginTop ?? currentTop, bottom = page.MarginBottom ?? currentBottom;
            double left = page.MarginLeft ?? currentLeft, right = page.MarginRight ?? currentRight;
            if (pageWidth - left - right < MinTextArea || pageHeight - top - bottom < MinTextArea)
                return "The margins leave less than 1 inch for text on this paper.";
            return null;
        }

        static void CheckName(DocumentFormat f, IEnumerable<DocumentFormat> others, List<FormatProblem> problems)
        {
            string name = (f.Name ?? "").Trim();
            if (name.Length == 0) { problems.Add(Error("name", "Enter a name.")); return; }
            foreach (var o in others)
            {
                if (o == null || string.Equals(o.Id, f.Id, StringComparison.OrdinalIgnoreCase)) continue;
                if (string.Equals((o.Name ?? "").Trim(), name, StringComparison.OrdinalIgnoreCase))
                {
                    problems.Add(Error("name", "Another format is already called \"" + name + "\"."));
                    return;
                }
            }
        }

        static void CheckPage(PageSettings page, List<FormatProblem> problems)
        {
            NonNegative(page.MarginTop, "page.marginTop", "Top margin", problems);
            NonNegative(page.MarginBottom, "page.marginBottom", "Bottom margin", problems);
            NonNegative(page.MarginLeft, "page.marginLeft", "Left margin", problems);
            NonNegative(page.MarginRight, "page.marginRight", "Right margin", problems);

            if (page.Paper != null && page.Orientation != null)
            {
                double w, h;
                PaperSizes.Portrait(page.Paper.Value, out w, out h);
                if (page.Orientation == PageOrientation.Landscape) { double t = w; w = h; h = t; }
                string fit = CheckFitsPaper(page, w, h, 0, 0, 0, 0);
                if (fit != null) problems.Add(Error("page.margins", fit));
            }

            if (page.PageBorder != null) CheckBorder(page.PageBorder, "page.pageBorder", problems);
            if (page.StartingPageNumber != null && page.StartingPageNumber < 0)
                problems.Add(Error("page.startingPageNumber", "The starting page number must be 0 or more."));

            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                var area = page.GetArea(kind);
                if (area == null) continue;
                foreach (Slot slot in Enum.GetValues(typeof(Slot)))
                {
                    List<TextPart> parts;
                    string error;
                    if (!HeaderText.TryParse(area.GetSlot(slot), out parts, out error))
                        problems.Add(Error("page." + AreaField(kind) + "." + slot.ToString().ToLowerInvariant(), error));
                }
            }

            var pos = page.PageNumberPosition;
            if (pos != null)
            {
                if (pos.Area != AreaKind.Header && pos.Area != AreaKind.Footer)
                    problems.Add(Error("page.pageNumberPosition", "Page numbers can go in the header or footer only."));
                else
                {
                    var area = page.GetArea(pos.Area);
                    string areaName = pos.Area == AreaKind.Header ? "header" : "footer";
                    if (area == null || area.Mode != AreaMode.Replace)
                        problems.Add(Error("page.pageNumberPosition", "Page numbers need the " + areaName + " set to Replace."));
                    else if (!string.IsNullOrEmpty(area.GetSlot(pos.Slot)))
                        problems.Add(Error("page.pageNumberPosition",
                            "That part of the " + areaName + " already has text. Use {page} in the text instead."));
                }
            }
        }

        static void CheckRole(FormatRole role, RoleSettings r, Func<string, bool> isFontInstalled, List<FormatProblem> problems)
        {
            string p = "roles." + role + ".";
            if (!string.IsNullOrEmpty(r.FontName) && isFontInstalled != null && !isFontInstalled(r.FontName))
                problems.Add(new FormatProblem(p + "fontName", "The font \"" + r.FontName + "\" isn't installed on this PC.", ProblemSeverity.Warning));
            if (r.FontSize != null && (r.FontSize < 1 || r.FontSize > 1638))
                problems.Add(Error(p + "fontSize", "Font size must be 1 to 1638 points."));
            if (!string.IsNullOrEmpty(r.Color) && !HexColor.IsMatch(r.Color))
                problems.Add(Error(p + "color", "Color must be written as #RRGGBB."));

            if (r.LineSpacing == LineSpacingRule.Multiple && (r.LineSpacingValue == null || r.LineSpacingValue < 0.06 || r.LineSpacingValue > 132))
                problems.Add(Error(p + "lineSpacingValue", "Enter 0.06 to 132 lines."));
            if ((r.LineSpacing == LineSpacingRule.Exactly || r.LineSpacing == LineSpacingRule.AtLeast)
                && (r.LineSpacingValue == null || r.LineSpacingValue < 0.7 || r.LineSpacingValue > MaxLength))
                problems.Add(Error(p + "lineSpacingValue", "Enter 0.7 to 1584 points."));

            InRange(r.SpaceBefore, 0, MaxLength, p + "spaceBefore", "Space before must be between 0 and 1584 points.", problems);
            InRange(r.SpaceAfter, 0, MaxLength, p + "spaceAfter", "Space after must be between 0 and 1584 points.", problems);
            InRange(r.LeftIndent, -MaxLength, MaxLength, p + "leftIndent", "Left indent must be between -22 and 22 inches.", problems);
            InRange(r.RightIndent, -MaxLength, MaxLength, p + "rightIndent", "Right indent must be between -22 and 22 inches.", problems);
            InRange(r.FirstLineIndent, -MaxLength, MaxLength, p + "firstLineIndent", "First-line indent must be between -22 and 22 inches.", problems);
            if (r.Border != null) CheckBorder(r.Border, p + "border", problems);
        }

        static void CheckBorder(BorderSettings b, string field, List<FormatProblem> problems)
        {
            if (b.Sides == BorderSides.None) return;
            if (!AllowedBorderWidths.Contains(b.Width))
                problems.Add(Error(field, "Border width must be one of " + string.Join(", ", AllowedBorderWidths) + " points."));
            if (string.IsNullOrEmpty(b.Color) || !HexColor.IsMatch(b.Color))
                problems.Add(Error(field, "Border color must be written as #RRGGBB."));
        }

        static void NonNegative(double? value, string field, string label, List<FormatProblem> problems)
        {
            if (value != null && (value < 0 || value > MaxLength))
                problems.Add(Error(field, label + " must be between 0 and 22 inches."));
        }

        static void InRange(double? value, double min, double max, string field, string message, List<FormatProblem> problems)
        {
            if (value != null && (value < min || value > max)) problems.Add(Error(field, message));
        }

        static string AreaField(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "header";
                case AreaKind.Footer: return "footer";
                case AreaKind.FirstPageHeader: return "firstPageHeader";
                default: return "firstPageFooter";
            }
        }

        static FormatProblem Error(string field, string message)
        {
            return new FormatProblem(field, message, ProblemSeverity.Error);
        }
    }
}
```

- [ ] **Step 5: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests --filter "PaperSizesTests|FormatValidatorTests"`
Expected: PASS.

- [ ] **Step 6: Commit**

```bash
git add LLDOCX.Formatting/PaperSizes.cs LLDOCX.Formatting/FormatValidator.cs LLDOCX.Formatting.Tests/PaperSizesTests.cs LLDOCX.Formatting.Tests/FormatValidatorTests.cs
git commit -m "feat(formatter): validate formats and identify paper sizes

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 5: Format storage

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/FormatStore.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/FormatStoreTests.cs`

**Interfaces:**
- Consumes: `DocumentFormat`, `FormatSource`, `FormatSerializer`, `FormatFileException` (Task 2)
- Produces:
  - `sealed class FormatLoadProblem { string FilePath; string Reason; }`
  - `sealed class FormatLoadResult { List<DocumentFormat> Formats; List<FormatLoadProblem> Problems; }`. `Formats` lists organization formats first, then personal ones, each sorted by name ignoring case
  - `sealed class FormatStore(string organizationFolder, string personalFolder)` with:
    - `FormatLoadResult LoadAll()`
    - `DocumentFormat CreateNew()`: a new ID, empty name, Personal, not saved
    - `DocumentFormat Copy(DocumentFormat source, IEnumerable<DocumentFormat> existing)`: an independent Personal copy with a new ID, named `Copy of <name>` (or `Copy of <name> (2)`, `(3)` and so on, to be unique), not saved
    - `void Save(DocumentFormat format)`: writes `<personal>\<id>.json` via a temporary file. Throws `InvalidOperationException` for an Organization format
    - `void Delete(DocumentFormat format)`: throws `InvalidOperationException` for an Organization format

- [ ] **Step 1: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/FormatStoreTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatStoreTests
{
    string _root, _org, _personal;

    [TestInitialize]
    public void Init()
    {
        _root = Path.Combine(Path.GetTempPath(), "lldocx-formats-" + Guid.NewGuid().ToString("N"));
        _org = Path.Combine(_root, "org");
        _personal = Path.Combine(_root, "personal");
        Directory.CreateDirectory(_org);
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(_root)) Directory.Delete(_root, true);
    }

    FormatStore Store() => new FormatStore(_org, _personal);

    void WriteOrg(DocumentFormat f, string fileName = null) =>
        File.WriteAllText(Path.Combine(_org, fileName ?? f.Id + ".json"), FormatSerializer.ToJson(f));

    [TestMethod]
    public void Loads_organization_then_personal_each_sorted_by_name()
    {
        WriteOrg(TestFormats.Empty("Memo"));
        WriteOrg(TestFormats.Empty("letter"));
        var store = Store();
        var mine = store.CreateNew();
        mine.Name = "Alpha";
        store.Save(mine);

        var result = store.LoadAll();
        CollectionAssert.AreEqual(new[] { "letter", "Memo", "Alpha" }, result.Formats.Select(f => f.Name).ToArray());
        CollectionAssert.AreEqual(new[] { FormatSource.Organization, FormatSource.Organization, FormatSource.Personal },
            result.Formats.Select(f => f.Source).ToArray());
        Assert.AreEqual(0, result.Problems.Count);
        Assert.AreEqual(Path.Combine(_personal, mine.Id + ".json"), result.Formats[2].FilePath);
    }

    [TestMethod]
    public void Missing_personal_folder_is_not_a_problem_and_is_created_on_save()
    {
        Assert.AreEqual(0, Store().LoadAll().Problems.Count);
        var f = Store().CreateNew();
        f.Name = "X";
        Store().Save(f);
        Assert.IsTrue(File.Exists(Path.Combine(_personal, f.Id + ".json")));
    }

    [TestMethod]
    public void Missing_organization_folder_is_reported_and_personal_still_loads()
    {
        Directory.Delete(_org);
        var f = Store().CreateNew(); f.Name = "Mine"; Store().Save(f);
        var result = Store().LoadAll();
        Assert.AreEqual(1, result.Formats.Count);
        Assert.AreEqual(1, result.Problems.Count);
        StringAssert.Contains(result.Problems[0].Reason, "organization formats folder");
    }

    [TestMethod]
    public void Bad_files_are_skipped_with_reasons_and_others_still_load()
    {
        WriteOrg(TestFormats.Empty("Good"));
        File.WriteAllText(Path.Combine(_org, "broken.json"), "{ not json");
        File.WriteAllText(Path.Combine(_org, "newer.json"),
            "{\"schemaVersion\":9,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"Future\"}");
        File.WriteAllText(Path.Combine(_org, "notes.txt"), "ignored");

        var result = Store().LoadAll();
        CollectionAssert.AreEqual(new[] { "Good" }, result.Formats.Select(f => f.Name).ToArray());
        Assert.AreEqual(2, result.Problems.Count);
        Assert.IsTrue(result.Problems.Any(p => p.FilePath.EndsWith("broken.json") && p.Reason.Contains("not a valid format")));
        Assert.IsTrue(result.Problems.Any(p => p.FilePath.EndsWith("newer.json") && p.Reason.Contains("newer version")));
    }

    [TestMethod]
    public void Duplicate_id_keeps_the_organization_format()
    {
        var org = TestFormats.Empty("Org");
        WriteOrg(org);
        Directory.CreateDirectory(_personal);
        var clash = FormatSerializer.Clone(org);
        clash.Name = "Personal clash";
        File.WriteAllText(Path.Combine(_personal, "clash.json"), FormatSerializer.ToJson(clash));

        var result = Store().LoadAll();
        CollectionAssert.AreEqual(new[] { "Org" }, result.Formats.Select(f => f.Name).ToArray());
        Assert.IsTrue(result.Problems.Single().Reason.Contains("same ID"));
    }

    [TestMethod]
    public void Leftover_temporary_file_is_ignored()
    {
        Directory.CreateDirectory(_personal);
        File.WriteAllText(Path.Combine(_personal, Guid.NewGuid() + ".json.tmp"), "{ half written");
        var result = Store().LoadAll();
        Assert.AreEqual(0, result.Formats.Count);
        Assert.AreEqual(0, result.Problems.Count);
    }

    [TestMethod]
    public void Saving_again_replaces_the_file()
    {
        var store = Store();
        var f = store.CreateNew(); f.Name = "First"; store.Save(f);
        f.Name = "Second"; store.Save(f);
        Assert.AreEqual(1, Directory.GetFiles(_personal).Length);
        Assert.AreEqual("Second", store.LoadAll().Formats.Single().Name);
    }

    [TestMethod]
    public void Organization_formats_cannot_be_saved_or_deleted()
    {
        WriteOrg(TestFormats.Empty("Org"));
        var org = Store().LoadAll().Formats.Single();
        Assert.ThrowsException<InvalidOperationException>(() => Store().Save(org));
        Assert.ThrowsException<InvalidOperationException>(() => Store().Delete(org));
        Assert.AreEqual(1, Directory.GetFiles(_org).Length);
    }

    [TestMethod]
    public void Copy_is_personal_independent_and_uniquely_named()
    {
        WriteOrg(TestFormats.Full("Letter"));
        var store = Store();
        var formats = store.LoadAll().Formats;
        var org = formats.Single();

        var copy = store.Copy(org, formats);
        Assert.AreEqual("Copy of Letter", copy.Name);
        Assert.AreEqual(FormatSource.Personal, copy.Source);
        Assert.AreNotEqual(org.Id, copy.Id);
        Assert.IsNull(copy.FilePath);
        copy.GetRole(FormatRole.Body).FontSize = 30;
        Assert.AreEqual(12.0, org.GetRole(FormatRole.Body).FontSize);

        store.Save(copy);
        var again = store.Copy(org, store.LoadAll().Formats);
        Assert.AreEqual("Copy of Letter (2)", again.Name);
    }

    [TestMethod]
    public void Delete_removes_the_file()
    {
        var store = Store();
        var f = store.CreateNew(); f.Name = "Gone"; store.Save(f);
        store.Delete(f);
        Assert.AreEqual(0, store.LoadAll().Formats.Count);
        store.Delete(f); // deleting twice is harmless
    }

    [TestMethod]
    public void CreateNew_has_a_new_id_and_no_settings()
    {
        var f = Store().CreateNew();
        Assert.IsTrue(Guid.TryParse(f.Id, out _));
        Assert.AreEqual("", f.Name);
        Assert.AreEqual(FormatSource.Personal, f.Source);
        Assert.AreEqual(0, f.Roles.Count);
        Assert.IsNull(f.Page.Paper);
    }
}
```

- [ ] **Step 2: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests --filter FormatStoreTests`
Expected: build FAILS, because `FormatStore` doesn't exist.

- [ ] **Step 3: Write the implementation**

`LLDOCX/LLDOCX.Formatting/FormatStore.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace LLDOCX.Formatting
{
    public sealed class FormatLoadProblem
    {
        public FormatLoadProblem(string filePath, string reason) { FilePath = filePath; Reason = reason; }
        public string FilePath { get; private set; }
        public string Reason { get; private set; }
    }

    public sealed class FormatLoadResult
    {
        public List<DocumentFormat> Formats { get; } = new List<DocumentFormat>();
        public List<FormatLoadProblem> Problems { get; } = new List<FormatLoadProblem>();
    }

    /// <summary>Organization formats (read-only) and the user's own formats, one JSON file each.</summary>
    public sealed class FormatStore
    {
        static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

        public FormatStore(string organizationFolder, string personalFolder)
        {
            OrganizationFolder = organizationFolder;
            PersonalFolder = personalFolder;
        }

        public string OrganizationFolder { get; private set; }
        public string PersonalFolder { get; private set; }

        public FormatLoadResult LoadAll()
        {
            var result = new FormatLoadResult();
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (Directory.Exists(OrganizationFolder))
                result.Formats.AddRange(LoadFolder(OrganizationFolder, FormatSource.Organization, ids, result.Problems));
            else
                result.Problems.Add(new FormatLoadProblem(OrganizationFolder, "The organization formats folder is missing. Reinstall LL-Docx."));

            if (Directory.Exists(PersonalFolder))
                result.Formats.AddRange(LoadFolder(PersonalFolder, FormatSource.Personal, ids, result.Problems));
            return result;
        }

        static List<DocumentFormat> LoadFolder(string folder, FormatSource source, HashSet<string> ids, List<FormatLoadProblem> problems)
        {
            var loaded = new List<DocumentFormat>();
            var files = Directory.GetFiles(folder)
                .Where(p => string.Equals(Path.GetExtension(p), ".json", StringComparison.OrdinalIgnoreCase))
                .OrderBy(p => p, StringComparer.OrdinalIgnoreCase);
            foreach (var path in files)
            {
                DocumentFormat f;
                try
                {
                    f = FormatSerializer.FromJson(File.ReadAllText(path, Encoding.UTF8));
                }
                catch (FormatFileException ex) { problems.Add(new FormatLoadProblem(path, ex.Message)); continue; }
                catch (IOException ex) { problems.Add(new FormatLoadProblem(path, "It can't be read: " + ex.Message)); continue; }
                catch (UnauthorizedAccessException ex) { problems.Add(new FormatLoadProblem(path, "It can't be read: " + ex.Message)); continue; }

                if (!ids.Add(f.Id))
                {
                    problems.Add(new FormatLoadProblem(path, "Another format with the same ID was already loaded."));
                    continue;
                }
                f.Source = source;
                f.FilePath = path;
                loaded.Add(f);
            }
            return loaded.OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        public DocumentFormat CreateNew()
        {
            return new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "", Source = FormatSource.Personal };
        }

        public DocumentFormat Copy(DocumentFormat source, IEnumerable<DocumentFormat> existing)
        {
            var copy = FormatSerializer.Clone(source);
            copy.Id = Guid.NewGuid().ToString("D");
            copy.Source = FormatSource.Personal;
            copy.FilePath = null;

            var names = new HashSet<string>((existing ?? Enumerable.Empty<DocumentFormat>()).Select(f => (f.Name ?? "").Trim()),
                StringComparer.OrdinalIgnoreCase);
            string baseName = "Copy of " + (source.Name ?? "").Trim();
            string name = baseName;
            for (int n = 2; names.Contains(name); n++) name = baseName + " (" + n + ")";
            copy.Name = name;
            return copy;
        }

        public void Save(DocumentFormat format)
        {
            if (format.Source == FormatSource.Organization)
                throw new InvalidOperationException("Organization formats can't be changed.");
            Directory.CreateDirectory(PersonalFolder);
            string path = Path.Combine(PersonalFolder, format.Id + ".json");
            string temp = path + ".tmp";
            File.WriteAllText(temp, FormatSerializer.ToJson(format), Utf8NoBom);
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
            format.FilePath = path;
        }

        public void Delete(DocumentFormat format)
        {
            if (format.Source == FormatSource.Organization)
                throw new InvalidOperationException("Organization formats can't be deleted.");
            string path = Path.Combine(PersonalFolder, format.Id + ".json");
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
```

- [ ] **Step 4: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests --filter FormatStoreTests`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add LLDOCX.Formatting/FormatStore.cs LLDOCX.Formatting.Tests/FormatStoreTests.cs
git commit -m "feat(formatter): load, save, copy and delete formats

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 6: Paragraph role detection

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/RoleClassifier.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/RoleClassifierTests.cs`

**Interfaces:**
- Consumes: `FormatRole` (Task 2)
- Produces:
  - `enum StyleKind { Other, Normal, Title, Subtitle, Heading1, Heading2, Heading3, Heading4, Heading5, Heading6, Heading7, Heading8, Heading9, TableOfContents, Caption, Quote, List }`. The Word layer resolves each paragraph's style to one of these, following the style's base styles
  - `enum ParagraphLocation { Body, Table, Footnote, Endnote }`
  - `sealed class ParagraphFacts { string Text; ParagraphLocation Location; StyleKind Style; int OutlineLevel (1–9, 10 = body text, default 10); string ListString (null when not auto-numbered or bulleted); bool Centered; bool AllBold; bool AllCapsFormatting; double LeftIndent; double RightIndent }` (points)
  - `static List<FormatRole?> RoleClassifier.Classify(IList<ParagraphFacts> paragraphs, bool detectUnstyledHeadings)`: one entry per paragraph, where null means "leave alone"
  - `const double RoleClassifier.BlockQuoteIndent = 28.8` (0.4")

The rules are the spec's table, in order; the first match wins. "First non-empty paragraph" means the first paragraph in `Location.Body` whose text isn't blank.

- [ ] **Step 1: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/RoleClassifierTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class RoleClassifierTests
{
    static ParagraphFacts P(string text, StyleKind style = StyleKind.Normal) =>
        new ParagraphFacts { Text = text, Style = style };

    static FormatRole? One(ParagraphFacts p, bool detect = true) =>
        RoleClassifier.Classify(new[] { P("Earlier body text."), p }, detect)[1];

    [DataTestMethod]
    [DataRow(StyleKind.TableOfContents)]
    [DataRow(StyleKind.Caption)]
    [DataRow(StyleKind.Subtitle)]
    [DataRow(StyleKind.Heading4)]
    [DataRow(StyleKind.Heading9)]
    public void Rule1_some_styles_are_left_alone(StyleKind style)
    {
        Assert.IsNull(One(P("Anything", style)));
    }

    [TestMethod]
    public void Rule2_footnotes_and_endnotes()
    {
        Assert.AreEqual(FormatRole.Footnote, One(new ParagraphFacts { Text = "See x.", Location = ParagraphLocation.Footnote }));
        Assert.AreEqual(FormatRole.Footnote, One(new ParagraphFacts { Text = "See x.", Location = ParagraphLocation.Endnote, Style = StyleKind.Heading1 }));
    }

    [TestMethod]
    public void Rule3_patent_paragraph_numbers_are_body_even_with_a_list_style()
    {
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "The device...", Style = StyleKind.List, ListString = "[0001]" }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "The device...", ListString = "[00012]" }));
    }

    [DataTestMethod]
    [DataRow(StyleKind.Title, FormatRole.Title)]
    [DataRow(StyleKind.Heading1, FormatRole.Heading1)]
    [DataRow(StyleKind.Heading2, FormatRole.Heading2)]
    [DataRow(StyleKind.Heading3, FormatRole.Heading3)]
    [DataRow(StyleKind.Quote, FormatRole.BlockQuote)]
    [DataRow(StyleKind.List, FormatRole.List)]
    public void Rule4_styles(StyleKind style, FormatRole expected)
    {
        Assert.AreEqual(expected, One(P("Some words here.", style)));
    }

    [TestMethod]
    public void Rule4_style_beats_table_location()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Results", Style = StyleKind.Heading2, Location = ParagraphLocation.Table }));
    }

    [TestMethod]
    public void Rule5_outline_level()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Lowercase words.", Style = StyleKind.Other, OutlineLevel = 2 }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Lowercase words.", Style = StyleKind.Other, OutlineLevel = 4 }));
    }

    [TestMethod]
    public void Rule6_table_text_including_numbered_cells()
    {
        Assert.AreEqual(FormatRole.TableText, One(new ParagraphFacts { Text = "TOTAL", Location = ParagraphLocation.Table }));
        Assert.AreEqual(FormatRole.TableText, One(new ParagraphFacts { Text = "Item", Location = ParagraphLocation.Table, ListString = "1." }));
    }

    [TestMethod]
    public void Rule7_other_numbers_and_bullets_are_lists()
    {
        Assert.AreEqual(FormatRole.List, One(new ParagraphFacts { Text = "A method comprising...", ListString = "1." }));
        Assert.AreEqual(FormatRole.List, One(new ParagraphFacts { Text = "Point", ListString = "•" }));
    }

    [TestMethod]
    public void Rule8_indented_both_sides_is_a_block_quote()
    {
        Assert.AreEqual(FormatRole.BlockQuote, One(new ParagraphFacts { Text = "Quoted text.", LeftIndent = 36, RightIndent = 28.8 }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Quoted text.", LeftIndent = 36, RightIndent = 20 }));
    }

    [TestMethod]
    public void Rule9_title_cue_only_on_first_non_empty_paragraph()
    {
        var title = new ParagraphFacts { Text = "Response to Office Action", Centered = true, AllBold = true };
        var list = RoleClassifier.Classify(new[] { P("   "), title, new ParagraphFacts { Text = "Other Heading", Centered = true, AllBold = true } }, true);
        Assert.AreEqual(FormatRole.Body, list[0]);
        Assert.AreEqual(FormatRole.Title, list[1]);
        Assert.AreEqual(FormatRole.Heading2, list[2]);
    }

    [TestMethod]
    public void Rule9_title_needs_centered_no_period_and_bold_or_caps()
    {
        Assert.AreEqual(FormatRole.Title, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "IN THE UNITED STATES PATENT AND TRADEMARK OFFICE", Centered = true } }, true)[0]);
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "A centered sentence.", Centered = true, AllBold = true } }, true)[0]);
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "Plain centered words", Centered = true } }, true)[0]);
    }

    [TestMethod]
    public void Title_cue_ignores_text_in_tables_and_footnotes_when_finding_the_first_paragraph()
    {
        var list = RoleClassifier.Classify(new[]
        {
            new ParagraphFacts { Text = "Cell", Location = ParagraphLocation.Table },
            new ParagraphFacts { Text = "MY TITLE", Centered = true },
        }, true);
        Assert.AreEqual(FormatRole.Title, list[1]);
    }

    [DataTestMethod]
    [DataRow("BACKGROUND", FormatRole.Heading1)]
    [DataRow("WHAT IS CLAIMED IS:", FormatRole.Heading1)]
    [DataRow("ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE", FormatRole.Heading1)]
    [DataRow("ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE THIRTEEN", FormatRole.Body)]
    [DataRow("THE END.", FormatRole.Body)]
    [DataRow("FIRST, SECOND,", FormatRole.Body)]
    [DataRow("A B C", FormatRole.Body)]
    [DataRow("1. 2.", FormatRole.Body)]
    public void Rule10_all_caps_heading_cue(string text, FormatRole expected)
    {
        Assert.AreEqual(expected, One(P(text)));
    }

    [TestMethod]
    public void Rule10_caps_formatting_counts_as_all_caps()
    {
        Assert.AreEqual(FormatRole.Heading1, One(new ParagraphFacts { Text = "Summary", AllCapsFormatting = true }));
    }

    [TestMethod]
    public void Rule11_bold_heading_cue()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Detailed description", AllBold = true }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "A whole bold sentence.", AllBold = true }));
    }

    [TestMethod]
    public void Cues_are_skipped_when_detection_is_off()
    {
        Assert.AreEqual(FormatRole.Body, One(P("VIA EMAIL"), detect: false));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Re: Patent", AllBold = true }, detect: false));
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "LETTER", Centered = true } }, false)[0]);
    }

    [TestMethod]
    public void Underlined_text_is_not_a_cue()
    {
        // ParagraphFacts has no underline input at all, so an underlined new claim is plain body text.
        Assert.AreEqual(FormatRole.Body, One(P("21. (New) A widget comprising a lever.")));
    }

    [TestMethod]
    public void Empty_paragraphs_are_body()
    {
        Assert.AreEqual(FormatRole.Body, One(P("")));
        Assert.AreEqual(FormatRole.Body, One(P(null)));
    }
}
```

- [ ] **Step 2: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests --filter RoleClassifierTests`
Expected: build FAILS, because `RoleClassifier` doesn't exist.

- [ ] **Step 3: Write the implementation**

`LLDOCX/LLDOCX.Formatting/RoleClassifier.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace LLDOCX.Formatting
{
    public enum StyleKind
    {
        Other, Normal, Title, Subtitle,
        Heading1, Heading2, Heading3, Heading4, Heading5, Heading6, Heading7, Heading8, Heading9,
        TableOfContents, Caption, Quote, List
    }

    public enum ParagraphLocation { Body, Table, Footnote, Endnote }

    /// <summary>What the Word layer reads about one paragraph. Indents are in points.</summary>
    public sealed class ParagraphFacts
    {
        public string Text { get; set; }
        public ParagraphLocation Location { get; set; } = ParagraphLocation.Body;
        public StyleKind Style { get; set; } = StyleKind.Normal;
        /// <summary>1-9, or 10 for body text.</summary>
        public int OutlineLevel { get; set; } = 10;
        /// <summary>The automatic number or bullet, or null.</summary>
        public string ListString { get; set; }
        public bool Centered { get; set; }
        public bool AllBold { get; set; }
        public bool AllCapsFormatting { get; set; }
        public double LeftIndent { get; set; }
        public double RightIndent { get; set; }
    }

    public static class RoleClassifier
    {
        public const double BlockQuoteIndent = 28.8;
        const int MaxTitleWords = 20;
        const int MaxHeadingWords = 12;
        static readonly Regex PatentNumber = new Regex(@"^\[\d{3,5}\]$");
        static readonly char[] Whitespace = { ' ', '\t', ' ', '\r', '\n', '\v', '\f' };

        public static List<FormatRole?> Classify(IList<ParagraphFacts> paragraphs, bool detectUnstyledHeadings)
        {
            var roles = new List<FormatRole?>(paragraphs.Count);
            bool seenNonEmpty = false;
            foreach (var p in paragraphs)
            {
                bool isFirst = false;
                if (p.Location == ParagraphLocation.Body && !string.IsNullOrWhiteSpace(p.Text) && !seenNonEmpty)
                {
                    isFirst = true;
                    seenNonEmpty = true;
                }
                roles.Add(ClassifyOne(p, isFirst, detectUnstyledHeadings));
            }
            return roles;
        }

        static FormatRole? ClassifyOne(ParagraphFacts p, bool isFirstNonEmpty, bool detect)
        {
            // 1. Styles that are left alone
            switch (p.Style)
            {
                case StyleKind.TableOfContents: case StyleKind.Caption: case StyleKind.Subtitle:
                case StyleKind.Heading4: case StyleKind.Heading5: case StyleKind.Heading6:
                case StyleKind.Heading7: case StyleKind.Heading8: case StyleKind.Heading9:
                    return null;
            }
            // 2. Footnotes and endnotes
            if (p.Location == ParagraphLocation.Footnote || p.Location == ParagraphLocation.Endnote) return FormatRole.Footnote;
            // 3. Patent paragraph numbers
            if (p.ListString != null && PatentNumber.IsMatch(p.ListString.Trim())) return FormatRole.Body;
            // 4. Styles
            switch (p.Style)
            {
                case StyleKind.Title: return FormatRole.Title;
                case StyleKind.Heading1: return FormatRole.Heading1;
                case StyleKind.Heading2: return FormatRole.Heading2;
                case StyleKind.Heading3: return FormatRole.Heading3;
                case StyleKind.Quote: return FormatRole.BlockQuote;
                case StyleKind.List: return FormatRole.List;
            }
            // 5. Outline level
            if (p.OutlineLevel == 1) return FormatRole.Heading1;
            if (p.OutlineLevel == 2) return FormatRole.Heading2;
            if (p.OutlineLevel == 3) return FormatRole.Heading3;
            // 6. Tables
            if (p.Location == ParagraphLocation.Table) return FormatRole.TableText;
            // 7. Other numbers and bullets
            if (!string.IsNullOrEmpty(p.ListString)) return FormatRole.List;
            // 8. Indented on both sides
            if (p.LeftIndent >= BlockQuoteIndent && p.RightIndent >= BlockQuoteIndent) return FormatRole.BlockQuote;

            string text = (p.Text ?? "").Trim();
            if (detect && text.Length > 0)
            {
                int words = text.Split(Whitespace, StringSplitOptions.RemoveEmptyEntries).Length;
                bool caps = p.AllCapsFormatting || IsAllCaps(text);
                // 9. Title cue
                if (isFirstNonEmpty && p.Centered && words <= MaxTitleWords && !text.EndsWith(".") && (p.AllBold || caps))
                    return FormatRole.Title;
                bool headingShape = words <= MaxHeadingWords && !EndsWithAny(text, ".,;") && HasWordOfThreeLetters(text);
                // 10. All-caps heading cue
                if (headingShape && caps) return FormatRole.Heading1;
                // 11. Bold heading cue
                if (headingShape && p.AllBold) return FormatRole.Heading2;
            }
            // 12. Everything else
            return FormatRole.Body;
        }

        static bool IsAllCaps(string text)
        {
            return text.Any(char.IsLetter) && !text.Any(char.IsLower);
        }

        static bool EndsWithAny(string text, string chars)
        {
            return text.Length > 0 && chars.IndexOf(text[text.Length - 1]) >= 0;
        }

        static bool HasWordOfThreeLetters(string text)
        {
            return text.Split(Whitespace, StringSplitOptions.RemoveEmptyEntries)
                .Any(w => w.Count(char.IsLetter) >= 3);
        }
    }
}
```

- [ ] **Step 4: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests --filter RoleClassifierTests`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add LLDOCX.Formatting/RoleClassifier.cs LLDOCX.Formatting.Tests/RoleClassifierTests.cs
git commit -m "feat(formatter): detect paragraph roles

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 7: Apply questions and summary

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/ApplyPlanner.cs`
- Create: `LLDOCX/LLDOCX.Formatting/ApplySummary.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/ApplyPlannerTests.cs`

**Interfaces:**
- Consumes: the model (Task 2) and `HeaderText.FieldLabels` (Task 3)
- Produces:
  - `sealed class ExistingArea { AreaKind Kind; string Text; bool HasPicture; bool IsEmpty }`. The Word layer creates one per area that has content in any section
  - `sealed class AreaConflict { AreaKind Kind; string CurrentText }`: the display text, trimmed, at most 200 characters plus `…`, then ` [picture]` when there is one
  - `sealed class ApplyQuestions { List<string> FieldLabels; bool AskTrackChanges; List<AreaConflict> Conflicts; bool HasAny }`
  - `sealed class ApplyAnswers { Dictionary<string,string> FieldValues (case-insensitive); bool TrackFormatting; HashSet<AreaKind> ReplaceConfirmed }`
  - `static ApplyQuestions ApplyPlanner.GetQuestions(DocumentFormat format, IEnumerable<ExistingArea> existing, bool trackChangesOn)`
  - `static bool ApplyPlanner.ShouldReplace(DocumentFormat format, AreaKind kind, IEnumerable<ExistingArea> existing, ApplyAnswers answers)`: true when the area is set to Replace and either has no content or the user confirmed it
  - `static string ApplyPlanner.AreaName(AreaKind kind)`: "Header", "Footer", "First-page header" or "First-page footer"
  - `sealed class ApplySummary` with `void Count(FormatRole? role)`, `List<string> AreaNotes`, `List<string> Skipped`, `List<string> MissingFonts`, `string ToText()`

- [ ] **Step 1: Write the failing tests**

`LLDOCX/LLDOCX.Formatting.Tests/ApplyPlannerTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class ApplyPlannerTests
{
    static DocumentFormat HeaderReplacing(string left = "Docket {field:Docket No.}")
    {
        var f = TestFormats.Empty();
        f.Page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = left };
        return f;
    }

    [TestMethod]
    public void Nothing_to_ask_for_an_empty_format()
    {
        var q = ApplyPlanner.GetQuestions(TestFormats.Empty(), new ExistingArea[0], false);
        Assert.IsFalse(q.HasAny);
        Assert.AreEqual(0, q.FieldLabels.Count);
        Assert.AreEqual(0, q.Conflicts.Count);
    }

    [TestMethod]
    public void Asks_for_field_values_and_track_changes()
    {
        var q = ApplyPlanner.GetQuestions(HeaderReplacing(), new ExistingArea[0], true);
        CollectionAssert.AreEqual(new[] { "Docket No." }, q.FieldLabels);
        Assert.IsTrue(q.AskTrackChanges);
        Assert.IsTrue(q.HasAny);
    }

    [TestMethod]
    public void Conflict_only_for_replace_areas_with_content()
    {
        var existing = new[]
        {
            new ExistingArea { Kind = AreaKind.Header, Text = "  OLD HEADER  " },
            new ExistingArea { Kind = AreaKind.Footer, Text = "Page 1" },          // footer is Leave as is
            new ExistingArea { Kind = AreaKind.FirstPageHeader, Text = " " },
        };
        var f = HeaderReplacing("plain");
        f.Page.FirstPageHeader = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "x" };
        var q = ApplyPlanner.GetQuestions(f, existing, false);
        Assert.AreEqual(1, q.Conflicts.Count);
        Assert.AreEqual(AreaKind.Header, q.Conflicts[0].Kind);
        Assert.AreEqual("OLD HEADER", q.Conflicts[0].CurrentText);
        Assert.IsFalse(q.AskTrackChanges);
    }

    [TestMethod]
    public void Pictures_count_as_content_and_long_text_is_shortened()
    {
        var f = HeaderReplacing("plain");
        var q = ApplyPlanner.GetQuestions(f, new[] { new ExistingArea { Kind = AreaKind.Header, Text = "", HasPicture = true } }, false);
        Assert.AreEqual("[picture]", q.Conflicts.Single().CurrentText);

        q = ApplyPlanner.GetQuestions(f, new[] { new ExistingArea { Kind = AreaKind.Header, Text = new string('a', 250), HasPicture = true } }, false);
        Assert.AreEqual(new string('a', 200) + "… [picture]", q.Conflicts.Single().CurrentText);
    }

    [TestMethod]
    public void ShouldReplace_follows_mode_content_and_answers()
    {
        var f = HeaderReplacing("plain");
        var withHeader = new[] { new ExistingArea { Kind = AreaKind.Header, Text = "OLD" } };
        var keep = new ApplyAnswers();
        var replace = new ApplyAnswers();
        replace.ReplaceConfirmed.Add(AreaKind.Header);

        Assert.IsTrue(ApplyPlanner.ShouldReplace(f, AreaKind.Header, new ExistingArea[0], keep));
        Assert.IsFalse(ApplyPlanner.ShouldReplace(f, AreaKind.Header, withHeader, keep));
        Assert.IsTrue(ApplyPlanner.ShouldReplace(f, AreaKind.Header, withHeader, replace));
        Assert.IsFalse(ApplyPlanner.ShouldReplace(f, AreaKind.Footer, new ExistingArea[0], replace));
    }

    [TestMethod]
    public void Field_values_are_case_insensitive()
    {
        var a = new ApplyAnswers();
        a.FieldValues["Docket No."] = "LL-123";
        Assert.AreEqual("LL-123", a.FieldValues["docket no."]);
    }

    [TestMethod]
    public void Summary_lists_counts_notes_fonts_and_skips()
    {
        var s = new ApplySummary();
        s.Count(FormatRole.Body); s.Count(FormatRole.Body); s.Count(FormatRole.Heading1); s.Count(null);
        s.AreaNotes.Add("Header kept.");
        s.MissingFonts.Add("Garamond Pro");
        s.Skipped.Add("Text boxes were not changed.");
        Assert.AreEqual(
            "Paragraphs formatted: 1 heading 1, 2 body." + Environment.NewLine +
            "Left alone: 1 paragraph." + Environment.NewLine +
            "Header kept." + Environment.NewLine +
            "Not installed on this PC: Garamond Pro." + Environment.NewLine +
            "Text boxes were not changed.",
            s.ToText());
    }

    [TestMethod]
    public void Summary_with_nothing_formatted()
    {
        Assert.AreEqual("No paragraphs were changed.", new ApplySummary().ToText());
    }
}
```

- [ ] **Step 2: Run the tests to check they fail**

Run: `dotnet test LLDOCX.Formatting.Tests --filter ApplyPlannerTests`
Expected: build FAILS, because `ApplyPlanner` and `ApplySummary` don't exist.

- [ ] **Step 3: Write `ApplyPlanner`**

`LLDOCX/LLDOCX.Formatting/ApplyPlanner.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Linq;

namespace LLDOCX.Formatting
{
    public sealed class ExistingArea
    {
        public AreaKind Kind { get; set; }
        public string Text { get; set; }
        public bool HasPicture { get; set; }
        public bool IsEmpty { get { return string.IsNullOrWhiteSpace(Text) && !HasPicture; } }
    }

    public sealed class AreaConflict
    {
        public AreaConflict(AreaKind kind, string currentText) { Kind = kind; CurrentText = currentText; }
        public AreaKind Kind { get; private set; }
        public string CurrentText { get; private set; }
    }

    public sealed class ApplyQuestions
    {
        public List<string> FieldLabels { get; } = new List<string>();
        public bool AskTrackChanges { get; set; }
        public List<AreaConflict> Conflicts { get; } = new List<AreaConflict>();
        public bool HasAny { get { return FieldLabels.Count > 0 || AskTrackChanges || Conflicts.Count > 0; } }
    }

    public sealed class ApplyAnswers
    {
        public Dictionary<string, string> FieldValues { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>True: Track Changes stays on while formatting. False: it is paused.</summary>
        public bool TrackFormatting { get; set; }
        public HashSet<AreaKind> ReplaceConfirmed { get; } = new HashSet<AreaKind>();
    }

    public static class ApplyPlanner
    {
        const int MaxPreview = 200;

        public static ApplyQuestions GetQuestions(DocumentFormat format, IEnumerable<ExistingArea> existing, bool trackChangesOn)
        {
            var q = new ApplyQuestions();
            q.FieldLabels.AddRange(HeaderText.FieldLabels(format.Page));
            q.AskTrackChanges = trackChangesOn;
            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                var area = format.Page.GetArea(kind);
                if (area == null || area.Mode != AreaMode.Replace) continue;
                var current = Find(existing, kind);
                if (current == null || current.IsEmpty) continue;
                q.Conflicts.Add(new AreaConflict(kind, Preview(current)));
            }
            return q;
        }

        public static bool ShouldReplace(DocumentFormat format, AreaKind kind, IEnumerable<ExistingArea> existing, ApplyAnswers answers)
        {
            var area = format.Page.GetArea(kind);
            if (area == null || area.Mode != AreaMode.Replace) return false;
            var current = Find(existing, kind);
            return current == null || current.IsEmpty || answers.ReplaceConfirmed.Contains(kind);
        }

        public static string AreaName(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "Header";
                case AreaKind.Footer: return "Footer";
                case AreaKind.FirstPageHeader: return "First-page header";
                default: return "First-page footer";
            }
        }

        static ExistingArea Find(IEnumerable<ExistingArea> existing, AreaKind kind)
        {
            return (existing ?? Enumerable.Empty<ExistingArea>()).FirstOrDefault(a => a.Kind == kind);
        }

        static string Preview(ExistingArea area)
        {
            string text = (area.Text ?? "").Trim();
            if (text.Length > MaxPreview) text = text.Substring(0, MaxPreview) + "…";
            if (area.HasPicture) text = text.Length == 0 ? "[picture]" : text + " [picture]";
            return text;
        }
    }
}
```

- [ ] **Step 4: Write `ApplySummary`**

`LLDOCX/LLDOCX.Formatting/ApplySummary.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Linq;

namespace LLDOCX.Formatting
{
    public sealed class ApplySummary
    {
        readonly Dictionary<FormatRole, int> _counts = new Dictionary<FormatRole, int>();
        int _leftAlone;

        public List<string> AreaNotes { get; } = new List<string>();
        public List<string> Skipped { get; } = new List<string>();
        public List<string> MissingFonts { get; } = new List<string>();

        public void Count(FormatRole? role)
        {
            if (role == null) { _leftAlone++; return; }
            int n;
            _counts.TryGetValue(role.Value, out n);
            _counts[role.Value] = n + 1;
        }

        public string ToText()
        {
            var lines = new List<string>();
            var parts = Enum.GetValues(typeof(FormatRole)).Cast<FormatRole>()
                .Where(r => _counts.ContainsKey(r))
                .Select(r => _counts[r] + " " + RoleName(r))
                .ToList();
            if (parts.Count > 0) lines.Add("Paragraphs formatted: " + string.Join(", ", parts) + ".");
            if (_leftAlone > 0) lines.Add("Left alone: " + _leftAlone + (_leftAlone == 1 ? " paragraph." : " paragraphs."));
            lines.AddRange(AreaNotes);
            if (MissingFonts.Count > 0) lines.Add("Not installed on this PC: " + string.Join(", ", MissingFonts.Distinct()) + ".");
            lines.AddRange(Skipped);
            return lines.Count == 0 ? "No paragraphs were changed." : string.Join(Environment.NewLine, lines);
        }

        static string RoleName(FormatRole role)
        {
            switch (role)
            {
                case FormatRole.Title: return "title";
                case FormatRole.Heading1: return "heading 1";
                case FormatRole.Heading2: return "heading 2";
                case FormatRole.Heading3: return "heading 3";
                case FormatRole.Body: return "body";
                case FormatRole.BlockQuote: return "block quote";
                case FormatRole.List: return "list";
                case FormatRole.Footnote: return "footnote";
                default: return "table text";
            }
        }
    }
}
```

- [ ] **Step 5: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests --filter ApplyPlannerTests`
Expected: PASS.

- [ ] **Step 6: Commit**

```bash
git add LLDOCX.Formatting/ApplyPlanner.cs LLDOCX.Formatting/ApplySummary.cs LLDOCX.Formatting.Tests/ApplyPlannerTests.cs
git commit -m "feat(formatter): plan Apply questions and summarize results

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 8: Organization formats

The draft values come from the spec's "Organization formats: starting values" table. They are for lozaip.com to review before release, including the patent values against 37 CFR 1.52.

**Files:**
- Create: `LLDOCX/LLDOCX/Formats/us-patent-application.json`
- Create: `LLDOCX/LLDOCX/Formats/uspto-response.json`
- Create: `LLDOCX/LLDOCX/Formats/letter.json`
- Create: `LLDOCX/LLDOCX/Formats/memo.json`
- Modify: `LLDOCX/LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/OrganizationFormatsTests.cs`

**Interfaces:**
- Consumes: `FormatStore`, `FormatValidator` (Tasks 4 and 5)
- Produces: four format files with fixed IDs. Task 9 copies them beside the add-in, and Task 14 installs them

- [ ] **Step 1: Copy the formats into the test output**

In `LLDOCX/LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj`, add before `</Project>`:

```xml
  <ItemGroup>
    <None Include="..\LLDOCX\Formats\*.json" Link="OrgFormats\%(Filename)%(Extension)" CopyToOutputDirectory="PreserveNewest" />
  </ItemGroup>
```

- [ ] **Step 2: Write the failing test**

`LLDOCX/LLDOCX.Formatting.Tests/OrganizationFormatsTests.cs`:

```csharp
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class OrganizationFormatsTests
{
    static FormatLoadResult Load() =>
        new FormatStore(Path.Combine(AppContext.BaseDirectory, "OrgFormats"),
                        Path.Combine(Path.GetTempPath(), "lldocx-none-" + Guid.NewGuid().ToString("N"))).LoadAll();

    static DocumentFormat Named(string name) => Load().Formats.Single(f => f.Name == name);

    [TestMethod]
    public void All_four_load_without_problems()
    {
        var result = Load();
        Assert.AreEqual(0, result.Problems.Count, string.Join(" | ", result.Problems.Select(p => p.FilePath + ": " + p.Reason)));
        CollectionAssert.AreEqual(new[] { "Letter", "Memo", "US Patent Application", "USPTO Response" },
            result.Formats.Select(f => f.Name).ToArray());
        Assert.IsTrue(result.Formats.All(f => f.Source == FormatSource.Organization));
    }

    [TestMethod]
    public void All_four_are_valid()
    {
        var all = Load().Formats;
        foreach (var f in all)
        {
            var problems = FormatValidator.Validate(f, all, null);
            Assert.AreEqual(0, problems.Count, f.Name + ": " + string.Join(" | ", problems.Select(p => p.Field + ": " + p.Message)));
        }
    }

    [TestMethod]
    public void Common_values()
    {
        foreach (var f in Load().Formats)
        {
            Assert.AreEqual(PaperSize.Letter, f.Page.Paper, f.Name);
            Assert.AreEqual(PageOrientation.Portrait, f.Page.Orientation, f.Name);
            Assert.AreEqual(72.0, f.Page.MarginTop, f.Name);
            Assert.AreEqual(72.0, f.Page.MarginLeft, f.Name);
            var body = f.GetRole(FormatRole.Body);
            Assert.AreEqual("Times New Roman", body.FontName, f.Name);
            Assert.AreEqual(12.0, body.FontSize, f.Name);
            Assert.AreEqual("#000000", body.Color, f.Name);
            Assert.AreEqual(TextAlignment.Left, body.Alignment, f.Name);
            Assert.AreEqual(LineSpacingRule.Single, f.GetRole(FormatRole.Footnote).LineSpacing, f.Name);
        }
    }

    [TestMethod]
    public void Patent_application()
    {
        var f = Named("US Patent Application");
        Assert.AreEqual(LineSpacingRule.Double, f.GetRole(FormatRole.Body).LineSpacing);
        Assert.AreEqual(LineSpacingRule.Double, f.GetRole(FormatRole.List).LineSpacing);
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.Header.Mode);
        Assert.AreEqual(AreaMode.Replace, f.Page.Footer.Mode);
        Assert.AreEqual(AreaKind.Footer, f.Page.PageNumberPosition.Area);
        Assert.AreEqual(Slot.Center, f.Page.PageNumberPosition.Slot);
        Assert.AreEqual(1, f.Page.StartingPageNumber);
        Assert.IsTrue(f.DetectUnstyledHeadings);
    }

    [TestMethod]
    public void Uspto_response()
    {
        var f = Named("USPTO Response");
        Assert.AreEqual(LineSpacingRule.OnePointFive, f.GetRole(FormatRole.Body).LineSpacing);
        CollectionAssert.AreEqual(new[] { "Application No.", "Docket No." }, HeaderText.FieldLabels(f.Page));
        Assert.AreEqual("Page {page} of {pages}", f.Page.Footer.Center);
    }

    [TestMethod]
    public void Letter()
    {
        var f = Named("Letter");
        Assert.IsFalse(f.DetectUnstyledHeadings);
        Assert.IsTrue(f.Page.DifferentFirstPage.Value);
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.FirstPageHeader.Mode);
        Assert.AreEqual("{date}", f.Page.Header.Center);
        Assert.AreEqual(12.0, f.GetRole(FormatRole.Body).SpaceAfter);
        Assert.IsNull(f.GetRole(FormatRole.Title));
        Assert.IsNull(f.GetRole(FormatRole.Heading1));
    }

    [TestMethod]
    public void Memo()
    {
        var f = Named("Memo");
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.Header.Mode);
        Assert.AreEqual(AreaKind.Footer, f.Page.PageNumberPosition.Area);
        Assert.IsTrue(f.GetRole(FormatRole.Title).Bold.Value);
    }
}
```

- [ ] **Step 3: Run the test to check it fails**

Run: `dotnet test LLDOCX.Formatting.Tests --filter OrganizationFormatsTests`
Expected: FAIL. The organization folder doesn't exist yet, so `All_four_load_without_problems` reports "folder is missing" and `Named` finds nothing.

- [ ] **Step 4: Write the four formats**

`LLDOCX/LLDOCX/Formats/us-patent-application.json`:

```json
{
  "schemaVersion": 1,
  "id": "3c1f2b8e-6a4d-4f7b-9c2e-1d5a8b7e0f31",
  "name": "US Patent Application",
  "description": "Specification, claims and abstract. Letter paper, 1\" margins, double spacing, page numbers centered at the bottom.",
  "documentType": "Patent application",
  "detectUnstyledHeadings": true,
  "page": {
    "paper": "Letter", "orientation": "Portrait",
    "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72,
    "header": { "mode": "LeaveAsIs" },
    "footer": { "mode": "Replace" },
    "firstPageHeader": { "mode": "LeaveAsIs" },
    "firstPageFooter": { "mode": "LeaveAsIs" },
    "pageNumberPosition": { "area": "Footer", "slot": "Center" },
    "pageNumberStyle": "Arabic",
    "startingPageNumber": 1
  },
  "roles": {
    "Title":      { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Center" },
    "Heading1":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading2":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading3":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Body":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "alignment": "Left", "lineSpacing": "Double" },
    "List":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Double" },
    "BlockQuote": { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "Footnote":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "TableText":  { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" }
  }
}
```

`LLDOCX/LLDOCX/Formats/uspto-response.json`:

```json
{
  "schemaVersion": 1,
  "id": "7a9e4c12-3b58-4d6f-8e21-5c0b9f4a7d62",
  "name": "USPTO Response",
  "description": "Office action responses and amendments. Application and docket numbers in the header, 1.5 spacing.",
  "documentType": "USPTO response",
  "detectUnstyledHeadings": true,
  "page": {
    "paper": "Letter", "orientation": "Portrait",
    "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72,
    "header": { "mode": "Replace", "left": "Application No. {field:Application No.}", "right": "Docket No. {field:Docket No.}" },
    "footer": { "mode": "Replace", "center": "Page {page} of {pages}" },
    "firstPageHeader": { "mode": "LeaveAsIs" },
    "firstPageFooter": { "mode": "LeaveAsIs" }
  },
  "roles": {
    "Title":      { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Center" },
    "Heading1":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading2":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading3":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Body":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "alignment": "Left", "lineSpacing": "OnePointFive" },
    "List":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "OnePointFive" },
    "BlockQuote": { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "Footnote":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "TableText":  { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" }
  }
}
```

`LLDOCX/LLDOCX/Formats/letter.json`:

```json
{
  "schemaVersion": 1,
  "id": "b24d6e90-1f7a-4c3b-a5d8-9e2f0c6b1a73",
  "name": "Letter",
  "description": "Client letters. Single spacing; letterhead kept on page one; recipient, date and page number on later pages.",
  "documentType": "Letter",
  "detectUnstyledHeadings": false,
  "page": {
    "paper": "Letter", "orientation": "Portrait",
    "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72,
    "differentFirstPage": true,
    "header": { "mode": "Replace", "left": "{field:Recipient}", "center": "{date}", "right": "Page {page}" },
    "footer": { "mode": "LeaveAsIs" },
    "firstPageHeader": { "mode": "LeaveAsIs" },
    "firstPageFooter": { "mode": "LeaveAsIs" }
  },
  "roles": {
    "Body":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "alignment": "Left", "lineSpacing": "Single", "spaceAfter": 12 },
    "List":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single", "spaceAfter": 12 },
    "BlockQuote": { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "Footnote":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "TableText":  { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" }
  }
}
```

`LLDOCX/LLDOCX/Formats/memo.json`:

```json
{
  "schemaVersion": 1,
  "id": "e5f8a1c3-9d2b-4e6a-b7f0-3a4c8d1e2b94",
  "name": "Memo",
  "description": "Internal memos. Single spacing, page numbers centered at the bottom.",
  "documentType": "Memo",
  "detectUnstyledHeadings": true,
  "page": {
    "paper": "Letter", "orientation": "Portrait",
    "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72,
    "header": { "mode": "LeaveAsIs" },
    "footer": { "mode": "Replace" },
    "firstPageHeader": { "mode": "LeaveAsIs" },
    "firstPageFooter": { "mode": "LeaveAsIs" },
    "pageNumberPosition": { "area": "Footer", "slot": "Center" }
  },
  "roles": {
    "Title":      { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Center" },
    "Heading1":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading2":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Heading3":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "bold": true, "alignment": "Left", "keepWithNext": true },
    "Body":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "alignment": "Left", "lineSpacing": "Single", "spaceAfter": 12 },
    "List":       { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single", "spaceAfter": 12 },
    "BlockQuote": { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "Footnote":   { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" },
    "TableText":  { "fontName": "Times New Roman", "fontSize": 12, "color": "#000000", "lineSpacing": "Single" }
  }
}
```

- [ ] **Step 5: Run the tests to check they pass**

Run: `dotnet test LLDOCX.Formatting.Tests`
Expected: PASS, every test in the project.

- [ ] **Step 6: Commit**

```bash
git add LLDOCX/Formats LLDOCX.Formatting.Tests/LLDOCX.Formatting.Tests.csproj LLDOCX.Formatting.Tests/OrganizationFormatsTests.cs
git commit -m "feat(formatter): add draft organization formats

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 9: Add-in wiring, ribbon menu and document reading

This task's menu reports how the document's paragraphs would be classified and changes nothing. Tasks 10 and 11 replace `FormatController.RunApply` with the real Apply. Doing this first lets role detection be checked against real documents before any code changes them.

**Files:**
- Modify: `LLDOCX/LLDOCX/LLDOCX.csproj`
- Create: `LLDOCX/LLDOCX/Formatting/FormatPaths.cs`
- Create: `LLDOCX/LLDOCX/Formatting/WordStyles.cs`
- Create: `LLDOCX/LLDOCX/Formatting/DocumentReader.cs`
- Create: `LLDOCX/LLDOCX/Formatting/FormatController.cs`
- Modify: `LLDOCX/LLDOCX/RibbonExplorer.xml`
- Modify: `LLDOCX/LLDOCX/RibbonExplorer.cs`
- Modify: `LLDOCX/LLDOCX/ThisAddIn.cs`

**Interfaces:**
- Consumes: `FormatStore`, `RoleClassifier`, `ParagraphFacts`, `StyleKind`, `ParagraphLocation`, `ExistingArea`, `ApplySummary`, `FormatRole`, `AreaKind`
- Produces (namespace `LLDOCX.Formatter`, in the add-in):
  - `static class FormatPaths { string OrganizationFolder; string PersonalFolder; FormatStore CreateStore(); }`
  - `sealed class WordStyles(Word.Document doc)` with `StyleKind Resolve(Word.Style style)`, `Word.Style Builtin(Word.WdBuiltinStyle id)` and `Word.Style TableTextStyle()`. The last creates `LL Table Text` (based on Normal) if it's missing
  - `sealed class ReadParagraph { Word.Paragraph Paragraph; ParagraphFacts Facts; Word.Style Style; bool NumberingFromStyle; }`
  - `static class DocumentReader` with `List<ReadParagraph> ReadParagraphs(Word.Document doc, WordStyles styles)` and `List<ExistingArea> ReadAreas(Word.Document doc)`
  - `static Word.HeaderFooter DocumentReader.Area(Word.Section section, AreaKind kind)`
  - `sealed class FormatController(Word.Application app)` with `void Apply(string formatId)`, `void ManageFormats()` (shows "coming soon" until Task 12), `static string CheckDocument(Word.Application app, out Word.Document doc)`
  - In `ThisAddIn`: `RibbonExplorer Ribbon { get; }`. In `RibbonExplorer`: `void Invalidate()`

- [ ] **Step 1: Reference the library and include the formats**

In Visual Studio:
- right-click the **LLDOCX** project > **Add > Project Reference…** and tick **LLDOCX.Formatting**;
- then **Manage NuGet Packages…** and install **System.Text.Json 10.0.14**.

Then edit `LLDOCX/LLDOCX/LLDOCX.csproj`. In the `ItemGroup` holding the `Compile` items, add:

```xml
    <Compile Include="Formatting\FormatPaths.cs" />
    <Compile Include="Formatting\WordStyles.cs" />
    <Compile Include="Formatting\DocumentReader.cs" />
    <Compile Include="Formatting\FormatController.cs" />
```

And before `</Project>`'s final `Import` elements, add:

```xml
  <ItemGroup>
    <Content Include="Formats\*.json">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
    </Content>
  </ItemGroup>
```

Check that the file now contains these two lines (Visual Studio may add extra child elements, which is fine):

```xml
    <ProjectReference Include="..\LLDOCX.Formatting\LLDOCX.Formatting.csproj">
    <PackageReference Include="System.Text.Json">
```

- [ ] **Step 2: Write `FormatPaths`**

`LLDOCX/LLDOCX/Formatting/FormatPaths.cs`:

```csharp
using System;
using System.IO;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    static class FormatPaths
    {
        /// <summary>The Formats folder beside the installed add-in. CodeBase, not Location: VSTO may shadow-copy the DLL.</summary>
        public static string OrganizationFolder
        {
            get
            {
                string dll = new Uri(typeof(FormatPaths).Assembly.CodeBase).LocalPath;
                return Path.Combine(Path.GetDirectoryName(dll), "Formats");
            }
        }

        public static string PersonalFolder
        {
            get
            {
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "LL-Docx", "Formats");
            }
        }

        public static FormatStore CreateStore()
        {
            return new FormatStore(OrganizationFolder, PersonalFolder);
        }
    }
}
```

- [ ] **Step 3: Write `WordStyles`**

`LLDOCX/LLDOCX/Formatting/WordStyles.cs`:

```csharp
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Finds built-in styles by identifier (so non-English Word works) and resolves a style to a StyleKind.</summary>
    sealed class WordStyles
    {
        public const string TableTextStyleName = "LL Table Text";
        const int MaxBaseDepth = 12;

        readonly Word.Document _doc;
        readonly Dictionary<string, StyleKind> _builtinKinds = new Dictionary<string, StyleKind>();
        readonly Dictionary<string, StyleKind> _resolved = new Dictionary<string, StyleKind>();

        public WordStyles(Word.Document doc)
        {
            _doc = doc;
            Map(Word.WdBuiltinStyle.wdStyleNormal, StyleKind.Normal);
            Map(Word.WdBuiltinStyle.wdStyleTitle, StyleKind.Title);
            Map(Word.WdBuiltinStyle.wdStyleSubtitle, StyleKind.Subtitle);
            Map(Word.WdBuiltinStyle.wdStyleHeading1, StyleKind.Heading1);
            Map(Word.WdBuiltinStyle.wdStyleHeading2, StyleKind.Heading2);
            Map(Word.WdBuiltinStyle.wdStyleHeading3, StyleKind.Heading3);
            Map(Word.WdBuiltinStyle.wdStyleHeading4, StyleKind.Heading4);
            Map(Word.WdBuiltinStyle.wdStyleHeading5, StyleKind.Heading5);
            Map(Word.WdBuiltinStyle.wdStyleHeading6, StyleKind.Heading6);
            Map(Word.WdBuiltinStyle.wdStyleHeading7, StyleKind.Heading7);
            Map(Word.WdBuiltinStyle.wdStyleHeading8, StyleKind.Heading8);
            Map(Word.WdBuiltinStyle.wdStyleHeading9, StyleKind.Heading9);
            foreach (var toc in new[] {
                Word.WdBuiltinStyle.wdStyleTOC1, Word.WdBuiltinStyle.wdStyleTOC2, Word.WdBuiltinStyle.wdStyleTOC3,
                Word.WdBuiltinStyle.wdStyleTOC4, Word.WdBuiltinStyle.wdStyleTOC5, Word.WdBuiltinStyle.wdStyleTOC6,
                Word.WdBuiltinStyle.wdStyleTOC7, Word.WdBuiltinStyle.wdStyleTOC8, Word.WdBuiltinStyle.wdStyleTOC9,
                Word.WdBuiltinStyle.wdStyleTableOfFigures })
                Map(toc, StyleKind.TableOfContents);
            Map(Word.WdBuiltinStyle.wdStyleCaption, StyleKind.Caption);
            Map(Word.WdBuiltinStyle.wdStyleQuote, StyleKind.Quote);
            Map(Word.WdBuiltinStyle.wdStyleIntenseQuote, StyleKind.Quote);
            Map(Word.WdBuiltinStyle.wdStyleBlockQuotation, StyleKind.Quote);
            foreach (var list in new[] {
                Word.WdBuiltinStyle.wdStyleListParagraph,
                Word.WdBuiltinStyle.wdStyleList, Word.WdBuiltinStyle.wdStyleList2, Word.WdBuiltinStyle.wdStyleList3,
                Word.WdBuiltinStyle.wdStyleList4, Word.WdBuiltinStyle.wdStyleList5,
                Word.WdBuiltinStyle.wdStyleListBullet, Word.WdBuiltinStyle.wdStyleListBullet2, Word.WdBuiltinStyle.wdStyleListBullet3,
                Word.WdBuiltinStyle.wdStyleListBullet4, Word.WdBuiltinStyle.wdStyleListBullet5,
                Word.WdBuiltinStyle.wdStyleListNumber, Word.WdBuiltinStyle.wdStyleListNumber2, Word.WdBuiltinStyle.wdStyleListNumber3,
                Word.WdBuiltinStyle.wdStyleListNumber4, Word.WdBuiltinStyle.wdStyleListNumber5 })
                Map(list, StyleKind.List);
        }

        void Map(Word.WdBuiltinStyle id, StyleKind kind)
        {
            var s = Builtin(id);
            if (s != null) _builtinKinds[s.NameLocal] = kind;
        }

        public Word.Style Builtin(Word.WdBuiltinStyle id)
        {
            try { object key = id; return _doc.Styles[ref key]; }
            catch (COMException) { return null; }
        }

        /// <summary>The first built-in style found walking from this style through its base styles; Other if none.</summary>
        public StyleKind Resolve(Word.Style style)
        {
            if (style == null) return StyleKind.Other;
            string start = style.NameLocal;
            StyleKind cached;
            if (_resolved.TryGetValue(start, out cached)) return cached;

            StyleKind kind = StyleKind.Other;
            Word.Style current = style;
            for (int depth = 0; current != null && depth < MaxBaseDepth; depth++)
            {
                StyleKind found;
                if (_builtinKinds.TryGetValue(current.NameLocal, out found)) { kind = found; break; }
                current = BaseOf(current);
            }
            _resolved[start] = kind;
            return kind;
        }

        Word.Style BaseOf(Word.Style style)
        {
            try
            {
                object baseName = style.get_BaseStyle();
                if (baseName is Word.Style) return (Word.Style)baseName;
                string name = baseName as string;
                if (string.IsNullOrEmpty(name)) return null;
                object key = name;
                return _doc.Styles[ref key];
            }
            catch (COMException) { return null; }
        }

        public Word.Style TableTextStyle()
        {
            try { object key = TableTextStyleName; return _doc.Styles[ref key]; }
            catch (COMException)
            {
                object type = Word.WdStyleType.wdStyleTypeParagraph;
                var s = _doc.Styles.Add(TableTextStyleName, ref type);
                object normal = Builtin(Word.WdBuiltinStyle.wdStyleNormal);
                s.set_BaseStyle(ref normal);
                return s;
            }
        }
    }
}
```

- [ ] **Step 4: Write `DocumentReader`**

`LLDOCX/LLDOCX/Formatting/DocumentReader.cs`:

```csharp
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class ReadParagraph
    {
        public Word.Paragraph Paragraph { get; set; }
        public ParagraphFacts Facts { get; set; }
        public Word.Style Style { get; set; }
        /// <summary>True when the paragraph's numbering comes from its style, so the style must not change.</summary>
        public bool NumberingFromStyle { get; set; }
    }

    static class DocumentReader
    {
        const int WordTrue = -1;

        public static List<ReadParagraph> ReadParagraphs(Word.Document doc, WordStyles styles)
        {
            var result = new List<ReadParagraph>();
            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                bool inTable = (bool)p.Range.get_Information(Word.WdInformation.wdWithInTable);
                result.Add(Read(p, inTable ? ParagraphLocation.Table : ParagraphLocation.Body, styles));
            }
            foreach (Word.Footnote fn in doc.Footnotes)
                foreach (Word.Paragraph p in fn.Range.Paragraphs)
                    result.Add(Read(p, ParagraphLocation.Footnote, styles));
            foreach (Word.Endnote en in doc.Endnotes)
                foreach (Word.Paragraph p in en.Range.Paragraphs)
                    result.Add(Read(p, ParagraphLocation.Endnote, styles));
            return result;
        }

        static ReadParagraph Read(Word.Paragraph p, ParagraphLocation location, WordStyles styles)
        {
            var range = p.Range;
            var style = p.get_Style() as Word.Style;
            var list = range.ListFormat;
            bool numbered = list.ListType != Word.WdListType.wdListNoNumbering;
            return new ReadParagraph
            {
                Paragraph = p,
                Style = style,
                NumberingFromStyle = numbered && style != null && style.ListTemplate != null,
                Facts = new ParagraphFacts
                {
                    Text = Clean(range.Text),
                    Location = location,
                    Style = styles.Resolve(style),
                    OutlineLevel = (int)p.OutlineLevel,
                    ListString = numbered ? list.ListString : null,
                    Centered = p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    AllBold = range.Font.Bold == WordTrue,
                    AllCapsFormatting = range.Font.AllCaps == WordTrue,
                    LeftIndent = p.LeftIndent,
                    RightIndent = p.RightIndent,
                },
            };
        }

        /// <summary>Paragraph text without the paragraph mark or table cell mark.</summary>
        static string Clean(string text)
        {
            return (text ?? "").TrimEnd('\r', '\a', '\n');
        }

        public static Word.HeaderFooter Area(Word.Section section, AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                case AreaKind.Footer: return section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                case AreaKind.FirstPageHeader: return section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                default: return section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
            }
        }

        /// <summary>For each area, the first section's content that isn't linked to the previous section and isn't empty.</summary>
        public static List<ExistingArea> ReadAreas(Word.Document doc)
        {
            var areas = new List<ExistingArea>();
            foreach (AreaKind kind in System.Enum.GetValues(typeof(AreaKind)))
            {
                var area = new ExistingArea { Kind = kind, Text = "" };
                foreach (Word.Section section in doc.Sections)
                {
                    var hf = Area(section, kind);
                    if (!hf.Exists || (section.Index > 1 && hf.LinkToPrevious)) continue;
                    var r = hf.Range;
                    var candidate = new ExistingArea
                    {
                        Kind = kind,
                        Text = Clean(r.Text).Trim(),
                        HasPicture = r.InlineShapes.Count > 0 || r.ShapeRange.Count > 0,
                    };
                    if (!candidate.IsEmpty) { area = candidate; break; }
                }
                areas.Add(area);
            }
            return areas;
        }
    }
}
```

- [ ] **Step 5: Write `FormatController` (preview version)**

`LLDOCX/LLDOCX/Formatting/FormatController.cs`:

```csharp
using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class FormatController
    {
        readonly Word.Application _app;

        public FormatController(Word.Application app) { _app = app; }

        public void Apply(string formatId)
        {
            var format = FormatPaths.CreateStore().LoadAll().Formats
                .FirstOrDefault(f => string.Equals(f.Id, formatId, StringComparison.OrdinalIgnoreCase));
            if (format == null)
            {
                Show("That format is no longer available. Open the menu again to see the current list.", MessageBoxIcon.Warning);
                return;
            }
            // Files can be edited by hand, so check the format before using it.
            var errors = FormatValidator.Validate(format, null, null).Where(p => p.Severity == ProblemSeverity.Error).ToList();
            if (errors.Count > 0)
            {
                Show("The format \"" + format.Name + "\" has a problem: " + errors[0].Message + " Open Manage formats to fix it.", MessageBoxIcon.Warning);
                return;
            }
            Word.Document doc;
            string reason = CheckDocument(_app, out doc);
            if (reason != null) { Show(reason, MessageBoxIcon.Warning); return; }
            try
            {
                RunApply(doc, format);
            }
            catch (Exception ex)
            {
                Show("Formatting failed: " + ex.Message, MessageBoxIcon.Error);
            }
        }

        /// <summary>Preview only (Task 9). Tasks 10 and 11 replace this method.</summary>
        void RunApply(Word.Document doc, DocumentFormat format)
        {
            var styles = new WordStyles(doc);
            var paragraphs = DocumentReader.ReadParagraphs(doc, styles);
            var roles = RoleClassifier.Classify(paragraphs.Select(p => p.Facts).ToList(), format.DetectUnstyledHeadings);
            var summary = new ApplySummary();
            foreach (var role in roles) summary.Count(role);
            Show("Preview only; nothing was changed." + Environment.NewLine + summary.ToText(), MessageBoxIcon.Information);
        }

        public void ManageFormats()
        {
            Show("Manage formats is not available yet.", MessageBoxIcon.Information);
        }

        /// <summary>Null when the active document can be formatted; otherwise the reason it can't.</summary>
        public static string CheckDocument(Word.Application app, out Word.Document doc)
        {
            doc = null;
            try { doc = app.ActiveDocument; }
            catch (COMException)
            {
                bool protectedView = false;
                try { protectedView = app.ProtectedViewWindows.Count > 0; } catch (COMException) { }
                return protectedView
                    ? "This document is in Protected View. Click Enable Editing, then try again."
                    : "Open a document first.";
            }
            if (doc.ReadOnly) return "This document is read-only. Save a copy, then try again.";
            if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
                return "This document is protected. Remove the protection, then try again.";
            if (doc.Final) return "This document is marked as final. Click Edit Anyway, then try again.";
            return null;
        }

        static void Show(string message, MessageBoxIcon icon)
        {
            MessageBox.Show(message, LLDocxConstant.AppName, MessageBoxButtons.OK, icon);
        }
    }
}
```

- [ ] **Step 6: Add the ribbon menu**

In `LLDOCX/LLDOCX/RibbonExplorer.xml`, after the `btnPanel` toggle button, add:

```xml
          <dynamicMenu id="mnuFormat" label="Format Document" size="large" imageMso="FormatPainter"
                       getContent="GetFormatMenuContent" getEnabled="GetFormatEnabled" invalidateContentOnDrop="true"
                       screentip="Format Document" supertip="Apply an organization format or one of your own to this document."/>
```

In `LLDOCX/LLDOCX/RibbonExplorer.cs`:
- add `using System.Security;` and `using LLDOCX.Formatting;`;
- add these members inside the `Ribbon Callbacks` region, after `ShowSetting`.

```csharp
        public void Invalidate()
        {
            ribbon?.Invalidate();
        }

        public bool GetFormatEnabled(Office.IRibbonControl control)
        {
            try { return Globals.ThisAddIn.Application.Documents.Count > 0; }
            catch (COMException) { return false; }
        }

        public string GetFormatMenuContent(Office.IRibbonControl control)
        {
            var formats = LLDOCX.Formatter.FormatPaths.CreateStore().LoadAll().Formats;
            var xml = new StringBuilder("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");
            int n = 0;
            AppendGroup(xml, "sepOrg", "Organization formats", formats.Where(f => f.Source == FormatSource.Organization), ref n);
            AppendGroup(xml, "sepMine", "My formats", formats.Where(f => f.Source == FormatSource.Personal), ref n);
            xml.Append("<menuSeparator id=\"sepManage\"/>");
            xml.Append("<button id=\"btnManageFormats\" label=\"Manage formats…\" onAction=\"OnManageFormats\"/>");
            xml.Append("</menu>");
            return xml.ToString();
        }

        static void AppendGroup(StringBuilder xml, string id, string title, IEnumerable<DocumentFormat> formats, ref int n)
        {
            var list = formats.ToList();
            if (list.Count == 0) return;
            xml.Append("<menuSeparator id=\"").Append(id).Append("\" title=\"").Append(SecurityElement.Escape(title)).Append("\"/>");
            foreach (var f in list)
            {
                xml.Append("<button id=\"fmt").Append(n++).Append("\" tag=\"").Append(SecurityElement.Escape(f.Id))
                   .Append("\" label=\"").Append(SecurityElement.Escape(f.Name))
                   .Append("\" screentip=\"").Append(SecurityElement.Escape(f.Name))
                   .Append("\" supertip=\"").Append(SecurityElement.Escape(f.Description ?? ""))
                   .Append("\" onAction=\"OnApplyFormat\"/>");
            }
        }

        public void OnApplyFormat(Office.IRibbonControl control)
        {
            new LLDOCX.Formatter.FormatController(Globals.ThisAddIn.Application).Apply(control.Tag);
        }

        public void OnManageFormats(Office.IRibbonControl control)
        {
            new LLDOCX.Formatter.FormatController(Globals.ThisAddIn.Application).ManageFormats();
        }
```

`System.Linq`, `System.Text`, `System.Collections.Generic` and `System.Runtime.InteropServices` are already imported in this file.

- [ ] **Step 7: Refresh the ribbon when documents change**

In `LLDOCX/LLDOCX/ThisAddIn.cs`:
- add the property `public RibbonExplorer Ribbon { get; private set; }`;
- in `ThisAddIn_Startup`, add `Application.DocumentChange += () => Ribbon?.Invalidate();`;
- replace `CreateRibbonExtensibilityObject` with:

```csharp
        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            Ribbon = new RibbonExplorer();
            return Ribbon;
        }
```

- [ ] **Step 8: Build and check in Word**

Build the solution in Visual Studio (Ctrl+Shift+B). Expected: no errors. Then press F5 to start Word with the add-in, and check:
- [ ] With no document open (File > Close), **Format Document** is greyed out. Opening a document enables it.
- [ ] The menu shows "Organization formats" with Letter, Memo, US Patent Application and USPTO Response, then **Manage formats…**. Hovering over a format shows its description.
- [ ] `bin\Debug\Formats` holds the four JSON files.
- [ ] On a patent application using Heading styles and `[0001]` paragraph numbers, choosing US Patent Application shows "Preview only" with sensible counts: `[0001]` paragraphs count as body, and automatically numbered claims as list.
- [ ] On a letter with "VIA EMAIL" and "RE:" lines, choosing Letter counts no headings.
- [ ] A read-only document, a protected document, one marked final, and one in Protected View each give their message.
- [ ] Copying a format JSON into `%APPDATA%\LL-Docx\Formats` with a new `id` and `name` makes it appear under "My formats" the next time the menu opens, without restarting Word.

- [ ] **Step 9: Commit**

```bash
git add LLDOCX/LLDOCX.csproj LLDOCX/Formatting LLDOCX/RibbonExplorer.xml LLDOCX/RibbonExplorer.cs LLDOCX/ThisAddIn.cs
git commit -m "feat(formatter): add Format Document menu and read document structure

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 10: Text formatting through styles

**Prerequisite:** Task 1 passed.

**Files:**
- Create: `LLDOCX/LLDOCX/Formatting/StyleWriter.cs`
- Create: `LLDOCX/LLDOCX/Formatting/CharacterPreserver.cs`
- Create: `LLDOCX/LLDOCX/Formatting/FormatApplier.cs`
- Modify: `LLDOCX/LLDOCX/Formatting/WordStyles.cs` (add `DerivesFromNormal`)
- Modify: `LLDOCX/LLDOCX/Formatting/FormatController.cs` (`RunApply`)
- Modify: `LLDOCX/LLDOCX/LLDOCX.csproj` (three `Compile` items)

**Interfaces:**
- Consumes:
  - from Task 9: `WordStyles` (`Builtin`, `Resolve`, `TableTextStyle`), `ReadParagraph`, `DocumentReader.ReadParagraphs`, `FormatController`;
  - from the library: `RoleSettings`, `BorderSettings`, `FormatRole`, `ApplySummary`.
- Produces:
  - `static class StyleWriter` with `int ToWordColor(string hex)`, `void WriteFont(Word.Font font, RoleSettings r, bool includeBoldItalic)`, `void WriteParagraph(Word.ParagraphFormat pf, RoleSettings r)` and `void WriteBorders(Word.Borders borders, BorderSettings b)`
  - `sealed class CharacterPreserver` with `void Capture(Word.Range paragraphRange, bool wholeParagraphBoldItalicFollowsRole)`, `void Restore()` and `static readonly string[] ProtectedFonts`
  - `static class FormatApplier` with `void ApplyText(Word.Document doc, DocumentFormat format, WordStyles styles, IList<ReadParagraph> paragraphs, IList<FormatRole?> roles, ApplySummary summary, Action<int, int> progress)`
  - `bool WordStyles.DerivesFromNormal(Word.Style style)`

**How text formatting is applied** (spec, "Styles" and "What is cleared and what is kept"):
1. If Body has settings, record the look of every in-use paragraph style that derives from Normal, write Body to Normal, then put the recorded looks back.
2. Write each other role's settings to its style.
3. For each paragraph whose role has settings:
   - record its kept character formatting;
   - set its style, unless the numbering comes from its style, in which case write the role to that style instead;
   - set the role's paragraph and font properties directly, which clears conflicting manual formatting;
   - put the kept character formatting back.

- [ ] **Step 1: Add `DerivesFromNormal` to `WordStyles`**

In `LLDOCX/LLDOCX/Formatting/WordStyles.cs`, add after `Resolve`:

```csharp
        /// <summary>True when Normal is one of this style's base styles (not the style itself).</summary>
        public bool DerivesFromNormal(Word.Style style)
        {
            var normal = Builtin(Word.WdBuiltinStyle.wdStyleNormal);
            if (normal == null || style == null || style.NameLocal == normal.NameLocal) return false;
            Word.Style current = BaseOf(style);
            for (int depth = 0; current != null && depth < MaxBaseDepth; depth++)
            {
                if (current.NameLocal == normal.NameLocal) return true;
                current = BaseOf(current);
            }
            return false;
        }
```

- [ ] **Step 2: Write `StyleWriter`**

`LLDOCX/LLDOCX/Formatting/StyleWriter.cs`:

```csharp
using System;
using System.Globalization;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    /// <summary>Writes RoleSettings to a Word style or paragraph. Null settings are left untouched.</summary>
    static class StyleWriter
    {
        const int WordTrue = -1, WordFalse = 0;

        /// <summary>#RRGGBB to Word's BGR color number.</summary>
        public static int ToWordColor(string hex)
        {
            int r = int.Parse(hex.Substring(1, 2), NumberStyles.HexNumber);
            int g = int.Parse(hex.Substring(3, 2), NumberStyles.HexNumber);
            int b = int.Parse(hex.Substring(5, 2), NumberStyles.HexNumber);
            return r + (g << 8) + (b << 16);
        }

        public static void WriteFont(Word.Font font, RoleSettings r, bool includeBoldItalic)
        {
            if (!string.IsNullOrEmpty(r.FontName)) font.Name = r.FontName;
            if (r.FontSize != null) font.Size = (float)r.FontSize.Value;
            if (!string.IsNullOrEmpty(r.Color)) font.Color = (Word.WdColor)ToWordColor(r.Color);
            if (r.AllCaps != null) font.AllCaps = r.AllCaps.Value ? WordTrue : WordFalse;
            if (!includeBoldItalic) return;
            if (r.Bold != null) font.Bold = r.Bold.Value ? WordTrue : WordFalse;
            if (r.Italic != null) font.Italic = r.Italic.Value ? WordTrue : WordFalse;
        }

        public static void WriteParagraph(Word.ParagraphFormat pf, RoleSettings r)
        {
            if (r.Alignment != null) pf.Alignment = ToWord(r.Alignment.Value);
            if (r.LineSpacing != null)
            {
                switch (r.LineSpacing.Value)
                {
                    case LineSpacingRule.Single: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle; break;
                    case LineSpacingRule.OnePointFive: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpace1pt5; break;
                    case LineSpacingRule.Double: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble; break;
                    case LineSpacingRule.Multiple:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                        pf.LineSpacing = (float)(r.LineSpacingValue.Value * 12); // Word measures multiples in points of 12
                        break;
                    case LineSpacingRule.Exactly:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                        pf.LineSpacing = (float)r.LineSpacingValue.Value;
                        break;
                    case LineSpacingRule.AtLeast:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceAtLeast;
                        pf.LineSpacing = (float)r.LineSpacingValue.Value;
                        break;
                }
            }
            if (r.SpaceBefore != null) pf.SpaceBefore = (float)r.SpaceBefore.Value;
            if (r.SpaceAfter != null) pf.SpaceAfter = (float)r.SpaceAfter.Value;
            if (r.LeftIndent != null) pf.LeftIndent = (float)r.LeftIndent.Value;
            if (r.RightIndent != null) pf.RightIndent = (float)r.RightIndent.Value;
            if (r.FirstLineIndent != null) pf.FirstLineIndent = (float)r.FirstLineIndent.Value;
            if (r.KeepWithNext != null) pf.KeepWithNext = r.KeepWithNext.Value ? WordTrue : WordFalse;
            if (r.Border != null) WriteBorders(pf.Borders, r.Border);
        }

        public static void WriteBorders(Word.Borders borders, BorderSettings b)
        {
            WriteSide(borders, Word.WdBorderType.wdBorderTop, (b.Sides & BorderSides.Top) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderBottom, (b.Sides & BorderSides.Bottom) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderLeft, (b.Sides & BorderSides.Left) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderRight, (b.Sides & BorderSides.Right) != 0, b);
        }

        static void WriteSide(Word.Borders borders, Word.WdBorderType side, bool on, BorderSettings b)
        {
            var border = borders[side];
            if (!on) { border.LineStyle = Word.WdLineStyle.wdLineStyleNone; return; }
            border.LineStyle = ToWord(b.Line);
            border.LineWidth = ToWordWidth(b.Width);
            border.Color = (Word.WdColor)ToWordColor(b.Color);
        }

        static Word.WdParagraphAlignment ToWord(TextAlignment a)
        {
            switch (a)
            {
                case TextAlignment.Center: return Word.WdParagraphAlignment.wdAlignParagraphCenter;
                case TextAlignment.Right: return Word.WdParagraphAlignment.wdAlignParagraphRight;
                case TextAlignment.Justified: return Word.WdParagraphAlignment.wdAlignParagraphJustify;
                default: return Word.WdParagraphAlignment.wdAlignParagraphLeft;
            }
        }

        static Word.WdLineStyle ToWord(BorderLine line)
        {
            switch (line)
            {
                case BorderLine.Double: return Word.WdLineStyle.wdLineStyleDouble;
                case BorderLine.Dotted: return Word.WdLineStyle.wdLineStyleDot;
                case BorderLine.Dashed: return Word.WdLineStyle.wdLineStyleDashSmallGap;
                default: return Word.WdLineStyle.wdLineStyleSingle;
            }
        }

        static Word.WdLineWidth ToWordWidth(double width)
        {
            if (width <= 0.25) return Word.WdLineWidth.wdLineWidth025pt;
            if (width <= 0.5) return Word.WdLineWidth.wdLineWidth050pt;
            if (width <= 0.75) return Word.WdLineWidth.wdLineWidth075pt;
            if (width <= 1) return Word.WdLineWidth.wdLineWidth100pt;
            if (width <= 1.5) return Word.WdLineWidth.wdLineWidth150pt;
            if (width <= 2.25) return Word.WdLineWidth.wdLineWidth225pt;
            if (width <= 3) return Word.WdLineWidth.wdLineWidth300pt;
            if (width <= 4.5) return Word.WdLineWidth.wdLineWidth450pt;
            return Word.WdLineWidth.wdLineWidth600pt;
        }
    }
}
```

- [ ] **Step 3: Write `CharacterPreserver`**

This records the character formatting Apply must keep, and puts it back after the style change. It reads word by word, and drops to single characters only inside words with mixed formatting, which keeps long documents fast.

`LLDOCX/LLDOCX/Formatting/CharacterPreserver.cs`:

```csharp
using System;
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    sealed class CharacterPreserver
    {
        public static readonly string[] ProtectedFonts =
            { "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "MT Extra", "Marlett", "Cambria Math" };

        const int WordTrue = -1;
        const int Undefined = 9999999; // wdUndefined: the range has mixed values

        sealed class Look
        {
            public int Underline, Strike, DoubleStrike, Superscript, Subscript, Highlight, Bold, Italic;
            public string ProtectedFont;

            public bool IsPlain
            {
                get
                {
                    return Underline == 0 && Strike != WordTrue && DoubleStrike != WordTrue && Superscript != WordTrue
                        && Subscript != WordTrue && Highlight == 0 && Bold != WordTrue && Italic != WordTrue && ProtectedFont == null;
                }
            }

            public bool IsMixed
            {
                get
                {
                    return Underline == Undefined || Strike == Undefined || DoubleStrike == Undefined || Superscript == Undefined
                        || Subscript == Undefined || Highlight == Undefined || Bold == Undefined || Italic == Undefined || ProtectedFont == "";
                }
            }

            public bool SameAs(Look o)
            {
                return Underline == o.Underline && Strike == o.Strike && DoubleStrike == o.DoubleStrike && Superscript == o.Superscript
                    && Subscript == o.Subscript && Highlight == o.Highlight && Bold == o.Bold && Italic == o.Italic
                    && ProtectedFont == o.ProtectedFont;
            }
        }

        readonly List<KeyValuePair<Word.Range, Look>> _spans = new List<KeyValuePair<Word.Range, Look>>();

        /// <summary>
        /// Records the kept character formatting in a paragraph. When wholeParagraphBoldItalicFollowsRole is true
        /// (Title and Heading paragraphs), bold or italics covering the whole paragraph are not recorded.
        /// </summary>
        public void Capture(Word.Range paragraphRange, bool wholeParagraphBoldItalicFollowsRole)
        {
            _spans.Clear();
            var whole = Read(paragraphRange);
            // Bold or italics covering a whole Title/Heading paragraph follow the role, so they are never recorded.
            _dropBold = wholeParagraphBoldItalicFollowsRole && whole.Bold == WordTrue;
            _dropItalic = wholeParagraphBoldItalicFollowsRole && whole.Italic == WordTrue;
            Drop(whole);
            if (whole.IsPlain) return;
            if (!whole.IsMixed) { Add(paragraphRange, whole); return; }

            foreach (Word.Range word in paragraphRange.Words)
            {
                var look = Read(word);
                if (!look.IsMixed) { Add(word, look); continue; }
                foreach (Word.Range ch in word.Characters) Add(ch, Read(ch));
            }
        }

        bool _dropBold, _dropItalic;

        void Drop(Look look)
        {
            if (_dropBold) look.Bold = 0;
            if (_dropItalic) look.Italic = 0;
        }

        void Add(Word.Range range, Look look)
        {
            Drop(look);
            if (look.IsPlain) return;
            if (_spans.Count > 0)
            {
                var last = _spans[_spans.Count - 1];
                if (last.Key.End == range.Start && last.Value.SameAs(look)) { last.Key.End = range.End; return; }
            }
            _spans.Add(new KeyValuePair<Word.Range, Look>(range.Duplicate, look));
        }

        public void Restore()
        {
            foreach (var span in _spans)
            {
                var r = span.Key;
                var look = span.Value;
                var font = r.Font;
                if (look.Underline != 0 && look.Underline != Undefined) font.Underline = (Word.WdUnderline)look.Underline;
                if (look.Strike == WordTrue) font.StrikeThrough = WordTrue;
                if (look.DoubleStrike == WordTrue) font.DoubleStrikeThrough = WordTrue;
                if (look.Superscript == WordTrue) font.Superscript = WordTrue;
                if (look.Subscript == WordTrue) font.Subscript = WordTrue;
                if (look.Bold == WordTrue) font.Bold = WordTrue;
                if (look.Italic == WordTrue) font.Italic = WordTrue;
                if (look.Highlight != 0 && look.Highlight != Undefined) r.HighlightColorIndex = (Word.WdColorIndex)look.Highlight;
                if (!string.IsNullOrEmpty(look.ProtectedFont)) font.Name = look.ProtectedFont;
            }
            _spans.Clear();
        }

        static Look Read(Word.Range r)
        {
            var f = r.Font;
            string name = f.Name ?? "";
            string protectedFont = null;
            if (name.Length == 0) protectedFont = ""; // mixed fonts: look closer
            else if (Array.IndexOf(ProtectedFonts, name) >= 0) protectedFont = name;
            return new Look
            {
                Underline = (int)f.Underline,
                Strike = f.StrikeThrough,
                DoubleStrike = f.DoubleStrikeThrough,
                Superscript = f.Superscript,
                Subscript = f.Subscript,
                Highlight = (int)r.HighlightColorIndex,
                Bold = f.Bold,
                Italic = f.Italic,
                ProtectedFont = protectedFont,
            };
        }
    }
}
```

`Read` reports a single character in an ordinary font with `ProtectedFont == null`. Only a range with several fonts returns `""`, which counts as mixed, so the character loop always terminates.

- [ ] **Step 4: Write `FormatApplier`**

`LLDOCX/LLDOCX/Formatting/FormatApplier.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Drawing.Text;
using System.Linq;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    static class FormatApplier
    {
        sealed class StyleLook
        {
            public string FontName; public float Size; public Word.WdColor Color; public int Bold, Italic, AllCaps;
            public Word.WdParagraphAlignment Alignment; public Word.WdLineSpacing LineRule; public float LineSpacing;
            public float SpaceBefore, SpaceAfter, LeftIndent, RightIndent, FirstLineIndent;
        }

        public static void ApplyText(Word.Document doc, DocumentFormat format, WordStyles styles,
            IList<ReadParagraph> paragraphs, IList<FormatRole?> roles, ApplySummary summary, Action<int, int> progress)
        {
            ReportMissingFonts(format, summary);

            // 1. Body -> Normal, keeping the look of styles based on Normal.
            var body = format.GetRole(FormatRole.Body);
            var normal = styles.Builtin(Word.WdBuiltinStyle.wdStyleNormal);
            if (body != null && normal != null)
            {
                var looks = RecordDerivedStyles(doc, styles);
                StyleWriter.WriteFont(normal.Font, body, includeBoldItalic: true);
                StyleWriter.WriteParagraph(normal.ParagraphFormat, body);
                foreach (var pair in looks) PutBack(pair.Key, pair.Value);
            }

            // 2. Other roles -> their styles.
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                if (role == FormatRole.Body) continue;
                var settings = format.GetRole(role);
                if (settings == null) continue;
                foreach (var style in TargetStyles(role, styles))
                {
                    StyleWriter.WriteFont(style.Font, settings, includeBoldItalic: true);
                    StyleWriter.WriteParagraph(style.ParagraphFormat, settings);
                }
            }

            // 3. Paragraphs.
            var preserver = new CharacterPreserver();
            var numberingStylesDone = new HashSet<string>();
            for (int i = 0; i < paragraphs.Count; i++)
            {
                if (progress != null && i % 25 == 0) progress(i, paragraphs.Count);
                var role = roles[i];
                var settings = role == null ? null : format.GetRole(role.Value);
                if (settings == null) { summary.Count(null); continue; }

                var read = paragraphs[i];
                var p = read.Paragraph;
                bool headingLike = role == FormatRole.Title || role == FormatRole.Heading1
                    || role == FormatRole.Heading2 || role == FormatRole.Heading3;

                preserver.Capture(p.Range, wholeParagraphBoldItalicFollowsRole: headingLike);

                if (read.NumberingFromStyle)
                {
                    if (read.Style != null && numberingStylesDone.Add(read.Style.NameLocal))
                    {
                        StyleWriter.WriteFont(read.Style.Font, settings, includeBoldItalic: true);
                        StyleWriter.WriteParagraph(read.Style.ParagraphFormat, settings);
                    }
                }
                else
                {
                    var target = TargetStyle(role.Value, read.Facts.Location, styles);
                    if (target != null && (read.Style == null || read.Style.NameLocal != target.NameLocal))
                    {
                        object s = target;
                        p.set_Style(ref s);
                    }
                }

                StyleWriter.WriteParagraph(p.Format, settings);
                StyleWriter.WriteFont(p.Range.Font, settings, includeBoldItalic: headingLike);
                preserver.Restore();
                summary.Count(role);
            }
            if (progress != null) progress(paragraphs.Count, paragraphs.Count);
        }

        static IEnumerable<Word.Style> TargetStyles(FormatRole role, WordStyles styles)
        {
            if (role == FormatRole.Footnote)
                return new[] { styles.Builtin(Word.WdBuiltinStyle.wdStyleFootnoteText), styles.Builtin(Word.WdBuiltinStyle.wdStyleEndnoteText) }
                    .Where(s => s != null);
            var one = TargetStyle(role, ParagraphLocation.Body, styles);
            return one == null ? new Word.Style[0] : new[] { one };
        }

        static Word.Style TargetStyle(FormatRole role, ParagraphLocation location, WordStyles styles)
        {
            switch (role)
            {
                case FormatRole.Title: return styles.Builtin(Word.WdBuiltinStyle.wdStyleTitle);
                case FormatRole.Heading1: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading1);
                case FormatRole.Heading2: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading2);
                case FormatRole.Heading3: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading3);
                case FormatRole.Body: return styles.Builtin(Word.WdBuiltinStyle.wdStyleNormal);
                case FormatRole.BlockQuote: return styles.Builtin(Word.WdBuiltinStyle.wdStyleBlockQuotation);
                case FormatRole.List: return styles.Builtin(Word.WdBuiltinStyle.wdStyleListParagraph);
                case FormatRole.Footnote:
                    return styles.Builtin(location == ParagraphLocation.Endnote
                        ? Word.WdBuiltinStyle.wdStyleEndnoteText : Word.WdBuiltinStyle.wdStyleFootnoteText);
                default: return styles.TableTextStyle();
            }
        }

        static List<KeyValuePair<Word.Style, StyleLook>> RecordDerivedStyles(Word.Document doc, WordStyles styles)
        {
            var looks = new List<KeyValuePair<Word.Style, StyleLook>>();
            foreach (Word.Style s in doc.Styles)
            {
                if (s.Type != Word.WdStyleType.wdStyleTypeParagraph || !s.InUse || !styles.DerivesFromNormal(s)) continue;
                var f = s.Font;
                var pf = s.ParagraphFormat;
                looks.Add(new KeyValuePair<Word.Style, StyleLook>(s, new StyleLook
                {
                    FontName = f.Name, Size = f.Size, Color = f.Color, Bold = f.Bold, Italic = f.Italic, AllCaps = f.AllCaps,
                    Alignment = pf.Alignment, LineRule = pf.LineSpacingRule, LineSpacing = pf.LineSpacing,
                    SpaceBefore = pf.SpaceBefore, SpaceAfter = pf.SpaceAfter,
                    LeftIndent = pf.LeftIndent, RightIndent = pf.RightIndent, FirstLineIndent = pf.FirstLineIndent,
                }));
            }
            return looks;
        }

        static void PutBack(Word.Style s, StyleLook look)
        {
            var f = s.Font;
            var pf = s.ParagraphFormat;
            if (f.Name != look.FontName) f.Name = look.FontName;
            if (f.Size != look.Size) f.Size = look.Size;
            if (f.Color != look.Color) f.Color = look.Color;
            if (f.Bold != look.Bold) f.Bold = look.Bold;
            if (f.Italic != look.Italic) f.Italic = look.Italic;
            if (f.AllCaps != look.AllCaps) f.AllCaps = look.AllCaps;
            if (pf.Alignment != look.Alignment) pf.Alignment = look.Alignment;
            if (pf.LineSpacingRule != look.LineRule) pf.LineSpacingRule = look.LineRule;
            if (pf.LineSpacing != look.LineSpacing) pf.LineSpacing = look.LineSpacing;
            if (pf.SpaceBefore != look.SpaceBefore) pf.SpaceBefore = look.SpaceBefore;
            if (pf.SpaceAfter != look.SpaceAfter) pf.SpaceAfter = look.SpaceAfter;
            if (pf.LeftIndent != look.LeftIndent) pf.LeftIndent = look.LeftIndent;
            if (pf.RightIndent != look.RightIndent) pf.RightIndent = look.RightIndent;
            if (pf.FirstLineIndent != look.FirstLineIndent) pf.FirstLineIndent = look.FirstLineIndent;
        }

        static void ReportMissingFonts(DocumentFormat format, ApplySummary summary)
        {
            HashSet<string> installed;
            using (var fonts = new InstalledFontCollection())
                installed = new HashSet<string>(fonts.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);
            foreach (var r in format.Roles.Values)
                if (r != null && !string.IsNullOrEmpty(r.FontName) && !installed.Contains(r.FontName))
                    summary.MissingFonts.Add(r.FontName);
        }
    }
}
```

`PutBack` compares before writing, so styles whose look didn't change are left alone.

- [ ] **Step 5: Use the applier in `RunApply`**

In `LLDOCX/LLDOCX/Formatting/FormatController.cs`, replace the whole `RunApply` method with:

```csharp
        /// <summary>Text formatting only (Task 10). Task 11 replaces this method with the full Apply.</summary>
        void RunApply(Word.Document doc, DocumentFormat format)
        {
            var styles = new WordStyles(doc);
            var paragraphs = DocumentReader.ReadParagraphs(doc, styles);
            var roles = RoleClassifier.Classify(paragraphs.Select(p => p.Facts).ToList(), format.DetectUnstyledHeadings);
            var summary = new ApplySummary();
            _app.ScreenUpdating = false;
            _app.UndoRecord.StartCustomRecord("LL-Docx: Apply format");
            try
            {
                FormatApplier.ApplyText(doc, format, styles, paragraphs, roles, summary,
                    (done, total) => SetStatus("LL-Docx: formatting paragraph " + done + " of " + total));
            }
            finally
            {
                _app.UndoRecord.EndCustomRecord();
                _app.ScreenUpdating = true;
                SetStatus("");
            }
            Show(summary.ToText(), MessageBoxIcon.Information);
        }

        void SetStatus(string text)
        {
            try { _app.StatusBar = text; } catch (COMException) { }
        }
```

In `LLDOCX/LLDOCX/LLDOCX.csproj`, add next to the other `Formatting\` items:

```xml
    <Compile Include="Formatting\StyleWriter.cs" />
    <Compile Include="Formatting\CharacterPreserver.cs" />
    <Compile Include="Formatting\FormatApplier.cs" />
```

- [ ] **Step 6: Build and check in Word**

Build: expected no errors. Press F5. Prepare test documents, then check each item. Undo with one Ctrl+Z after each check.
- [ ] **Unstyled patent application** (Calibri 11, single spacing; all-caps section headings; `[0001]` auto-numbered paragraphs; auto-numbered claims), formatted with US Patent Application:
  - body and claims become Times New Roman 12, double-spaced;
  - all-caps headings become bold Heading 1;
  - `[0001]` numbers and claim numbers are unchanged;
  - one Ctrl+Z restores everything.
- [ ] **Claim amendments** with USPTO Response:
  - a claim with underlined added words and struck-through deleted words keeps them exactly;
  - a wholly underlined new claim stays underlined;
  - a paragraph that is more than half bold keeps its bold.
- [ ] **Equations, symbols, superscripts and footnotes:**
  - an equation keeps Cambria Math;
  - a Wingdings check mark and a Symbol α keep their fonts;
  - footnote markers stay superscript;
  - footnote text becomes Times New Roman 12, single-spaced.
- [ ] **Tables:** table cells use the new `LL Table Text` style, single-spaced.
- [ ] **Headers:** header text keeps its original font after Body changes Normal, because the Header style derives from Normal.
- [ ] **Letter:** on a letter with a Title-styled line, Title is unchanged because the role is *Don't change*.
- [ ] **Speed:** a 100-page document finishes within 60 seconds. Record the time.

- [ ] **Step 7: Commit**

```bash
git add LLDOCX/LLDOCX.csproj LLDOCX/Formatting
git commit -m "feat(formatter): apply text formatting through styles, keeping amendment marks

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 11: Page setup, headers and footers, questions and the full Apply

**Prerequisite:** Task 1 passed.

**Files:**
- Create: `LLDOCX/LLDOCX/Formatting/PageApplier.cs`
- Create: `LLDOCX/LLDOCX/Formatting/ApplyOptionsDialog.cs`
- Modify: `LLDOCX/LLDOCX/Formatting/FormatController.cs` (`RunApply` and new helpers)
- Modify: `LLDOCX/LLDOCX/LLDOCX.csproj` (two `Compile` items; the dialog is code-only, so there is no `.resx`)

**Interfaces:**
- Consumes:
  - from the library: `PageSettings`, `PaperSizes.Portrait`, `HeaderText.TryParse`, `HeaderText.SlotText`, `ApplyPlanner` (`GetQuestions`, `ShouldReplace`, `AreaName`), `ApplyAnswers`, `ApplyQuestions`, `FormatValidator.CheckFitsPaper`, `ApplySummary`;
  - from Tasks 9–10: `DocumentReader` (`ReadParagraphs`, `ReadAreas`, `Area`), `StyleWriter.WriteBorders`, `FormatApplier.ApplyText`.
- Produces:
  - `static class PageApplier` with `void ApplyPage(Word.Document doc, PageSettings page, ApplySummary summary)` and `void ApplyAreas(Word.Document doc, DocumentFormat format, IList<ExistingArea> existing, ApplyAnswers answers, ApplySummary summary)`
  - `sealed class ApplyOptionsDialog : Form` with `ApplyOptionsDialog(string formatName, ApplyQuestions questions)` and `ApplyAnswers Answers`
  - `const string FormatController.MarkerName = "LLDocxFormatted"`, which Task 13 uses

- [ ] **Step 1: Write `PageApplier`**

`LLDOCX/LLDOCX/Formatting/PageApplier.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Globalization;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    static class PageApplier
    {
        const int WordTrue = -1, WordFalse = 0;
        static readonly Slot[] Slots = { Slot.Left, Slot.Center, Slot.Right };

        public static void ApplyPage(Word.Document doc, PageSettings page, ApplySummary summary)
        {
            bool single = doc.Sections.Count == 1;
            if (page.Orientation != null && !single)
                summary.Skipped.Add("Page orientation was not changed because the document has several sections.");

            foreach (Word.Section section in doc.Sections)
            {
                var ps = section.PageSetup;
                if (page.Orientation != null && single)
                    ps.Orientation = page.Orientation == PageOrientation.Landscape
                        ? Word.WdOrientation.wdOrientLandscape : Word.WdOrientation.wdOrientPortrait;
                if (page.Paper != null)
                {
                    double w, h;
                    PaperSizes.Portrait(page.Paper.Value, out w, out h);
                    bool landscape = ps.Orientation == Word.WdOrientation.wdOrientLandscape;
                    ps.PageWidth = (float)(landscape ? h : w);
                    ps.PageHeight = (float)(landscape ? w : h);
                }
                if (page.MarginTop != null) ps.TopMargin = (float)page.MarginTop.Value;
                if (page.MarginBottom != null) ps.BottomMargin = (float)page.MarginBottom.Value;
                if (page.MarginLeft != null) ps.LeftMargin = (float)page.MarginLeft.Value;
                if (page.MarginRight != null) ps.RightMargin = (float)page.MarginRight.Value;
                if (page.PageBorder != null) StyleWriter.WriteBorders(section.Borders, page.PageBorder);

                var numbers = section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers;
                if (page.PageNumberStyle != null) numbers.NumberStyle = ToWord(page.PageNumberStyle.Value);
                if (page.StartingPageNumber != null)
                {
                    if (section.Index == 1)
                    {
                        numbers.RestartNumberingAtSection = true;
                        numbers.StartingNumber = page.StartingPageNumber.Value;
                    }
                    else numbers.RestartNumberingAtSection = false;
                }
            }
        }

        public static void ApplyAreas(Word.Document doc, DocumentFormat format, IList<ExistingArea> existing,
            ApplyAnswers answers, ApplySummary summary)
        {
            var page = format.Page;
            var first = doc.Sections[1];

            // Turning on "different first page": copy the existing header/footer to first-page areas left as is,
            // so letterhead stays on page one.
            if (page.DifferentFirstPage == true && first.PageSetup.DifferentFirstPageHeaderFooter == WordFalse)
            {
                if (page.FirstPageHeader.Mode == AreaMode.LeaveAsIs)
                    DocumentReader.Area(first, AreaKind.FirstPageHeader).Range.FormattedText =
                        DocumentReader.Area(first, AreaKind.Header).Range.FormattedText;
                if (page.FirstPageFooter.Mode == AreaMode.LeaveAsIs)
                    DocumentReader.Area(first, AreaKind.FirstPageFooter).Range.FormattedText =
                        DocumentReader.Area(first, AreaKind.Footer).Range.FormattedText;
                first.PageSetup.DifferentFirstPageHeaderFooter = WordTrue;
            }
            else if (page.DifferentFirstPage == false)
                first.PageSetup.DifferentFirstPageHeaderFooter = WordFalse;

            var body = format.GetRole(FormatRole.Body);
            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                if (page.GetArea(kind).Mode != AreaMode.Replace) continue;
                if (!ApplyPlanner.ShouldReplace(format, kind, existing, answers))
                {
                    summary.AreaNotes.Add(ApplyPlanner.AreaName(kind) + " kept.");
                    continue;
                }
                var slots = new string[3];
                for (int i = 0; i < 3; i++) slots[i] = HeaderText.SlotText(page, kind, Slots[i]);

                bool firstPageArea = kind == AreaKind.FirstPageHeader || kind == AreaKind.FirstPageFooter;
                foreach (Word.Section section in doc.Sections)
                {
                    if (firstPageArea && section.Index > 1) break;
                    var hf = DocumentReader.Area(section, kind);
                    if (section.Index > 1 && hf.LinkToPrevious) continue;
                    Write(doc, section, hf, slots, body, answers);
                    if (!firstPageArea && section.PageSetup.OddAndEvenPagesHeaderFooter == WordTrue)
                    {
                        var even = kind == AreaKind.Header
                            ? section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages]
                            : section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages];
                        Write(doc, section, even, slots, body, answers);
                    }
                }
                summary.AreaNotes.Add(ApplyPlanner.AreaName(kind) + " replaced.");
            }
        }

        static void Write(Word.Document doc, Word.Section section, Word.HeaderFooter hf, string[] slots,
            RoleSettings body, ApplyAnswers answers)
        {
            var all = hf.Range;
            for (int i = all.ShapeRange.Count; i >= 1; i--)
            {
                object index = i;
                all.ShapeRange.Item(ref index).Delete();
            }
            all.Text = "";

            var r = hf.Range;
            var pf = r.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0;
            pf.FirstLineIndent = 0;
            pf.TabStops.ClearAll();
            var ps = section.PageSetup;
            float textWidth = ps.PageWidth - ps.LeftMargin - ps.RightMargin;
            object center = Word.WdTabAlignment.wdAlignTabCenter, right = Word.WdTabAlignment.wdAlignTabRight, missing = Type.Missing;
            pf.TabStops.Add(textWidth / 2, ref center, ref missing);
            pf.TabStops.Add(textWidth, ref right, ref missing);
            if (body != null)
            {
                if (!string.IsNullOrEmpty(body.FontName)) r.Font.Name = body.FontName;
                if (body.FontSize != null) r.Font.Size = (float)body.FontSize.Value;
            }

            for (int i = 0; i < 3; i++)
            {
                if (i > 0) InsertText(hf, "\t");
                List<TextPart> parts;
                string error;
                if (!HeaderText.TryParse(slots[i], out parts, out error)) continue; // FormatController.Apply rejects formats with malformed codes
                foreach (var part in parts) InsertPart(doc, hf, part, answers);
            }
        }

        static void InsertPart(Word.Document doc, Word.HeaderFooter hf, TextPart part, ApplyAnswers answers)
        {
            switch (part.Kind)
            {
                case TokenKind.Text: InsertText(hf, part.Value); break;
                case TokenKind.Date: InsertText(hf, DateTime.Now.ToString("MMMM d, yyyy", CultureInfo.GetCultureInfo("en-US"))); break;
                case TokenKind.Field:
                    string value;
                    InsertText(hf, answers.FieldValues.TryGetValue(part.Value, out value) ? value ?? "" : "");
                    break;
                case TokenKind.Page: InsertField(doc, hf, Word.WdFieldType.wdFieldPage); break;
                case TokenKind.Pages: InsertField(doc, hf, Word.WdFieldType.wdFieldNumPages); break;
                case TokenKind.FileName: InsertField(doc, hf, Word.WdFieldType.wdFieldFileName); break;
            }
        }

        /// <summary>A collapsed range just before the area's final paragraph mark.</summary>
        static Word.Range EndOf(Word.HeaderFooter hf)
        {
            var r = hf.Range;
            int end = Math.Max(r.Start, r.End - 1);
            r.SetRange(end, end);
            return r;
        }

        static void InsertText(Word.HeaderFooter hf, string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            EndOf(hf).InsertAfter(text);
        }

        static void InsertField(Word.Document doc, Word.HeaderFooter hf, Word.WdFieldType type)
        {
            object fieldType = type, text = Type.Missing, preserve = false;
            doc.Fields.Add(EndOf(hf), ref fieldType, ref text, ref preserve);
        }

        static Word.WdPageNumberStyle ToWord(PageNumberStyle style)
        {
            switch (style)
            {
                case PageNumberStyle.LowerRoman: return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman;
                case PageNumberStyle.UpperRoman: return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman;
                case PageNumberStyle.LowerLetter: return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseLetter;
                case PageNumberStyle.UpperLetter: return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseLetter;
                default: return Word.WdPageNumberStyle.wdPageNumberStyleArabic;
            }
        }
    }
}
```

Note: `doc.Fields.Add` on a header range adds the field to that header's story. `Document.Fields` is only the collection used to call `Add`.

- [ ] **Step 2: Write `ApplyOptionsDialog`**

`LLDOCX/LLDOCX/Formatting/ApplyOptionsDialog.cs`:

```csharp
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Asks everything Apply needs before anything changes. Cancel changes nothing.</summary>
    sealed class ApplyOptionsDialog : Form
    {
        readonly Dictionary<string, TextBox> _fields = new Dictionary<string, TextBox>();
        readonly Dictionary<AreaKind, RadioButton> _replace = new Dictionary<AreaKind, RadioButton>();
        RadioButton _trackFormatting;

        public ApplyAnswers Answers { get; } = new ApplyAnswers();

        public ApplyOptionsDialog(string formatName, ApplyQuestions questions)
        {
            Text = LLDocxConstant.AppName + ": Apply \"" + formatName + "\"";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MinimizeBox = MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Width = 520;

            var flow = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true,
                Dock = DockStyle.Fill, Padding = new Padding(12),
            };

            foreach (var label in questions.FieldLabels)
            {
                flow.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(0, 6, 0, 2) });
                var box = new TextBox { Width = 460 };
                _fields[label] = box;
                flow.Controls.Add(box);
            }

            if (questions.AskTrackChanges)
            {
                var group = new GroupBox { Text = "Track Changes is on", Width = 470, Height = 75 };
                var pause = new RadioButton { Text = "Pause it while formatting (recommended)", Checked = true, Left = 10, Top = 20, Width = 440 };
                _trackFormatting = new RadioButton { Text = "Track the formatting changes", Left = 10, Top = 44, Width = 440 };
                group.Controls.Add(pause);
                group.Controls.Add(_trackFormatting);
                flow.Controls.Add(group);
            }

            foreach (var conflict in questions.Conflicts)
            {
                var group = new GroupBox { Text = ApplyPlanner.AreaName(conflict.Kind) + " already has content", Width = 470, Height = 140 };
                group.Controls.Add(new TextBox
                {
                    Text = conflict.CurrentText, ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical,
                    Left = 10, Top = 20, Width = 445, Height = 60,
                });
                var keep = new RadioButton { Text = "Keep it", Checked = true, Left = 10, Top = 88, Width = 200 };
                var replace = new RadioButton { Text = "Replace it with the format's text", Left = 10, Top = 110, Width = 300 };
                group.Controls.Add(keep);
                group.Controls.Add(replace);
                _replace[conflict.Kind] = replace;
                flow.Controls.Add(group);
            }

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8) };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var ok = new Button { Text = "Apply", DialogResult = DialogResult.OK };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            AcceptButton = ok;
            CancelButton = cancel;

            Controls.Add(flow);
            Controls.Add(buttons);
            Height = System.Math.Min(640, 140 + flow.Controls.Count * 40 + questions.Conflicts.Count * 100);
            FormClosing += (s, e) => { if (DialogResult == DialogResult.OK) Collect(); };
        }

        void Collect()
        {
            foreach (var pair in _fields) Answers.FieldValues[pair.Key] = pair.Value.Text.Trim();
            Answers.TrackFormatting = _trackFormatting != null && _trackFormatting.Checked;
            foreach (var pair in _replace) if (pair.Value.Checked) Answers.ReplaceConfirmed.Add(pair.Key);
        }
    }
}
```

- [ ] **Step 3: Write the full `RunApply`**

In `LLDOCX/LLDOCX/Formatting/FormatController.cs`:
- add `using System.Collections.Generic;` and `using Office = Microsoft.Office.Core;` to the usings;
- add `public const string MarkerName = "LLDocxFormatted";` as the first member of the class;
- replace the whole `RunApply` method (keep `SetStatus`) with:

```csharp
        void RunApply(Word.Document doc, DocumentFormat format)
        {
            var styles = new WordStyles(doc);
            var paragraphs = DocumentReader.ReadParagraphs(doc, styles);
            var roles = RoleClassifier.Classify(paragraphs.Select(p => p.Facts).ToList(), format.DetectUnstyledHeadings);
            var existing = DocumentReader.ReadAreas(doc);

            string fit = CheckPaper(doc, format.Page);
            if (fit != null) { Show(fit + " Nothing was changed.", MessageBoxIcon.Warning); return; }

            var questions = ApplyPlanner.GetQuestions(format, existing, doc.TrackRevisions);
            var answers = new ApplyAnswers();
            if (questions.HasAny)
            {
                using (var dialog = new ApplyOptionsDialog(format.Name, questions))
                {
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    answers = dialog.Answers;
                }
            }

            var summary = new ApplySummary();
            NoteSkippedContent(doc, summary);
            bool trackWas = doc.TrackRevisions;
            bool screenWas = _app.ScreenUpdating;
            bool recording = false;
            try
            {
                _app.ScreenUpdating = false;
                if (trackWas && !answers.TrackFormatting) doc.TrackRevisions = false;
                _app.UndoRecord.StartCustomRecord("LL-Docx: Apply format");
                recording = true;

                PageApplier.ApplyPage(doc, format.Page, summary);
                FormatApplier.ApplyText(doc, format, styles, paragraphs, roles, summary,
                    (done, total) => SetStatus("LL-Docx: formatting paragraph " + done + " of " + total));
                PageApplier.ApplyAreas(doc, format, existing, answers, summary);
                SetMarker(doc);

                _app.UndoRecord.EndCustomRecord();
                recording = false;
            }
            catch (Exception ex)
            {
                if (recording) _app.UndoRecord.EndCustomRecord();
                string undoError = UndoApply(doc);
                Show("Formatting failed: " + ex.Message + Environment.NewLine + Environment.NewLine +
                     (undoError == null
                        ? "The document was put back as it was."
                        : "LL-Docx could not undo the partial changes (" + undoError + "). Close the document without saving."),
                     MessageBoxIcon.Error);
                return;
            }
            finally
            {
                doc.TrackRevisions = trackWas;
                _app.ScreenUpdating = screenWas;
                SetStatus("");
            }
            Show(summary.ToText(), MessageBoxIcon.Information);
        }

        /// <summary>
        /// Undoes the "LL-Docx: Apply format" record. It is called only after StartCustomRecord, and ApplyPage
        /// changes the document first, so the top undo entry is Apply's.
        /// </summary>
        static string UndoApply(Word.Document doc)
        {
            try { object times = 1; doc.Undo(ref times); return null; }
            catch (Exception ex) { return ex.Message; }
        }

        static string CheckPaper(Word.Document doc, PageSettings page)
        {
            var ps = doc.Sections[1].PageSetup;
            double width = ps.PageWidth, height = ps.PageHeight;
            if (page.Paper != null)
            {
                PaperSizes.Portrait(page.Paper.Value, out width, out height);
                bool landscape = page.Orientation == null
                    ? ps.Orientation == Word.WdOrientation.wdOrientLandscape
                    : page.Orientation == PageOrientation.Landscape;
                if (landscape) { double t = width; width = height; height = t; }
            }
            return FormatValidator.CheckFitsPaper(page, width, height, ps.TopMargin, ps.BottomMargin, ps.LeftMargin, ps.RightMargin);
        }

        static void SetMarker(Word.Document doc)
        {
            foreach (Word.Variable v in doc.Variables)
                if (v.Name == MarkerName) { v.Value = "1"; return; }
            object value = "1";
            doc.Variables.Add(MarkerName, ref value);
        }

        static void NoteSkippedContent(Word.Document doc, ApplySummary summary)
        {
            foreach (Word.Shape shape in doc.Shapes)
                if (shape.Type == Office.MsoShapeType.msoTextBox)
                {
                    summary.Skipped.Add("Text in text boxes was not changed.");
                    return;
                }
        }
```

- [ ] **Step 4: Add the files to the project**

In `LLDOCX/LLDOCX/LLDOCX.csproj`, add next to the other `Formatting\` items:

```xml
    <Compile Include="Formatting\PageApplier.cs" />
    <Compile Include="Formatting\ApplyOptionsDialog.cs">
      <SubType>Form</SubType>
    </Compile>
```

- [ ] **Step 5: Build and check in Word**

Build: expected no errors. Press F5 and check each item. Undo with one Ctrl+Z after each.
- [ ] **US Patent Application on an unstyled 12-page draft with 1.25" margins:**
  - margins become 1";
  - the footer shows centered page numbers starting at 1;
  - one Ctrl+Z restores margins, styles, footer and text;
  - the Undo list shows one "LL-Docx: Apply format" entry.
- [ ] **USPTO Response:**
  - the dialog asks for Application No. and Docket No.;
  - the header shows both;
  - the footer shows "Page 1 of N" with working fields.
- [ ] **Existing header:** on a document whose header says "Smith Matter":
  - USPTO Response shows its text with Keep selected;
  - Keep leaves it, and the summary says "Header kept.";
  - running it again and choosing Replace replaces it.
- [ ] **Picture in the header:** the dialog shows "[picture]", and Replace removes the picture.
- [ ] **Letter on a single-page-header letter with a letterhead logo:**
  - page one still shows the letterhead;
  - page two shows recipient, today's date and "Page 2".
- [ ] **Track Changes on:**
  - with Pause, there are no new revisions, and Track Changes is on again afterwards;
  - with Track, the formatting revisions appear;
  - existing tracked changes are still there in both cases.
- [ ] **Several sections, one of them landscape:**
  - the landscape section stays landscape;
  - margins apply to all sections;
  - the summary notes that orientation wasn't changed.
- [ ] **Odd and even headers on:** both get the replacement.
- [ ] **Bad margins:** a personal format with left and right margins of 4" on a Letter document gives "The margins leave less than 1 inch…" and changes nothing.
- [ ] **Forced failure:**
  - temporarily add `throw new InvalidOperationException("test");` after `FormatApplier.ApplyText(...)`, then build and Apply;
  - the error says the document was put back, and margins, styles and text are as before;
  - remove the line.
- [ ] **Marker:** after Apply, `ActiveDocument.Variables("LLDocxFormatted").Value` in the VBA Immediate window is `1`.
- [ ] **Text box:** a document with a text box gets the "text boxes" note.
- [ ] **Speed:** a 100-page document still finishes within 60 seconds.

- [ ] **Step 6: Commit**

```bash
git add LLDOCX/LLDOCX.csproj LLDOCX/Formatting
git commit -m "feat(formatter): apply page setup, headers and footers in one undoable step

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 12: Manage formats window and format editor

**Files:**
- Create: `LLDOCX/LLDOCX.Formatting/FieldText.cs`
- Test: `LLDOCX/LLDOCX.Formatting.Tests/FieldTextTests.cs`
- Create: `LLDOCX/LLDOCX/Formatting/EditorControls.cs`
- Create: `LLDOCX/LLDOCX/Formatting/BorderEditor.cs`
- Create: `LLDOCX/LLDOCX/Formatting/RoleSettingsPanel.cs`
- Create: `LLDOCX/LLDOCX/Formatting/FormatEditorForm.cs`
- Create: `LLDOCX/LLDOCX/Formatting/ManageFormatsForm.cs`
- Modify: `LLDOCX/LLDOCX/Formatting/FormatController.cs` (`ManageFormats`)
- Modify: `LLDOCX/LLDOCX/LLDOCX.csproj`

**Interfaces:**
- Consumes: `FormatStore` (`LoadAll`, `CreateNew`, `Copy`, `Save`, `Delete`), `FormatSerializer.Clone`/`ToJson`, `FormatValidator` (`Validate`, `HasErrors`, `AllowedBorderWidths`), `FormatProblem`, `ProblemSeverity`, and every model type
- Produces:
  - `static class FieldText` (library) with:
    - `const double PointsPerInch = 72`
    - `bool TryParseOptional(string text, double pointsPerUnit, CultureInfo culture, out double? points)`: empty means null; the result is in points
    - `string FormatOptional(double? points, double pointsPerUnit, CultureInfo culture)`: at most 3 decimals, empty for null
    - `bool TryParseOptionalInt(string text, CultureInfo culture, out int? value)`
  - add-in:
    - `sealed class Choice`;
    - `static class EditorControls`;
    - `sealed class BorderEditor : UserControl` with `void ShowBorder(BorderSettings)` and `BorderSettings Collect(List<FormatProblem> problems, string field)`;
    - `sealed class RoleSettingsPanel : UserControl` with `void ShowRole(RoleSettings)`, `RoleSettings Collect(List<FormatProblem> problems, string prefix)`, `Control ControlFor(string property)` and `bool ReadOnly`;
    - `sealed class FormatEditorForm : Form` with `FormatEditorForm(DocumentFormat format, FormatStore store, IList<DocumentFormat> allFormats, bool readOnly)`;
    - `sealed class ManageFormatsForm : Form` with `ManageFormatsForm(FormatStore store)`

- [ ] **Step 1: Write the failing `FieldText` tests**

`LLDOCX/LLDOCX.Formatting.Tests/FieldTextTests.cs`:

```csharp
using System.Globalization;
using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FieldTextTests
{
    static readonly CultureInfo Us = CultureInfo.GetCultureInfo("en-US");
    static readonly CultureInfo German = CultureInfo.GetCultureInfo("de-DE");

    [TestMethod]
    public void Empty_is_dont_change()
    {
        Assert.IsTrue(FieldText.TryParseOptional("  ", FieldText.PointsPerInch, Us, out var v));
        Assert.IsNull(v);
        Assert.AreEqual("", FieldText.FormatOptional(null, FieldText.PointsPerInch, Us));
    }

    [TestMethod]
    public void Inches_become_points_and_back()
    {
        Assert.IsTrue(FieldText.TryParseOptional("1.25", FieldText.PointsPerInch, Us, out var v));
        Assert.AreEqual(90.0, v);
        Assert.AreEqual("1.25", FieldText.FormatOptional(90, FieldText.PointsPerInch, Us));
        Assert.AreEqual("0.333", FieldText.FormatOptional(24, FieldText.PointsPerInch, Us));
    }

    [TestMethod]
    public void Points_stay_points_and_negative_is_allowed()
    {
        Assert.IsTrue(FieldText.TryParseOptional("-0.5", FieldText.PointsPerInch, Us, out var v));
        Assert.AreEqual(-36.0, v);
        Assert.IsTrue(FieldText.TryParseOptional("12", 1, Us, out v));
        Assert.AreEqual(12.0, v);
    }

    [TestMethod]
    public void Uses_the_given_culture()
    {
        Assert.IsTrue(FieldText.TryParseOptional("1,5", 1, German, out var v));
        Assert.AreEqual(1.5, v);
        Assert.AreEqual("1,5", FieldText.FormatOptional(1.5, 1, German));
    }

    [DataTestMethod]
    [DataRow("abc")]
    [DataRow("1 inch")]
    [DataRow("NaN")]
    public void Rejects_non_numbers(string text)
    {
        Assert.IsFalse(FieldText.TryParseOptional(text, 1, Us, out _));
    }

    [TestMethod]
    public void Whole_numbers()
    {
        Assert.IsTrue(FieldText.TryParseOptionalInt("", Us, out var n));
        Assert.IsNull(n);
        Assert.IsTrue(FieldText.TryParseOptionalInt(" 3 ", Us, out n));
        Assert.AreEqual(3, n);
        Assert.IsFalse(FieldText.TryParseOptionalInt("2.5", Us, out _));
    }
}
```

Run: `dotnet test LLDOCX.Formatting.Tests --filter FieldTextTests`
Expected: build FAILS, because `FieldText` doesn't exist.

- [ ] **Step 2: Write `FieldText`**

`LLDOCX/LLDOCX.Formatting/FieldText.cs`:

```csharp
using System;
using System.Globalization;

namespace LLDOCX.Formatting
{
    /// <summary>Converts editor text to optional values in points. Empty text means "Don't change".</summary>
    public static class FieldText
    {
        public const double PointsPerInch = 72;

        public static bool TryParseOptional(string text, double pointsPerUnit, CultureInfo culture, out double? points)
        {
            points = null;
            string t = (text ?? "").Trim();
            if (t.Length == 0) return true;
            double value;
            if (!double.TryParse(t, NumberStyles.Float, culture, out value) || double.IsNaN(value) || double.IsInfinity(value))
                return false;
            points = value * pointsPerUnit;
            return true;
        }

        public static string FormatOptional(double? points, double pointsPerUnit, CultureInfo culture)
        {
            if (points == null) return "";
            return Math.Round(points.Value / pointsPerUnit, 3).ToString("0.###", culture);
        }

        public static bool TryParseOptionalInt(string text, CultureInfo culture, out int? value)
        {
            value = null;
            string t = (text ?? "").Trim();
            if (t.Length == 0) return true;
            int n;
            if (!int.TryParse(t, NumberStyles.Integer, culture, out n)) return false;
            value = n;
            return true;
        }
    }
}
```

Run: `dotnet test LLDOCX.Formatting.Tests --filter FieldTextTests`
Expected: PASS.

- [ ] **Step 3: Write `EditorControls`**

`LLDOCX/LLDOCX/Formatting/EditorControls.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class Choice
    {
        public Choice(string text, object value) { Text = text; Value = value; }
        public string Text { get; private set; }
        public object Value { get; private set; }
        public override string ToString() { return Text; }
    }

    /// <summary>Shared helpers for the editor. "Don't change" is always the first choice and means null.</summary>
    static class EditorControls
    {
        public const string DontChange = "(Don't change)";
        public static readonly CultureInfo Culture = CultureInfo.CurrentCulture;

        public static ComboBox Combo(int width, IEnumerable<Choice> choices)
        {
            var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = width };
            c.Items.AddRange(choices.Cast<object>().ToArray());
            c.SelectedIndex = 0;
            return c;
        }

        public static IEnumerable<Choice> EnumChoices<T>(Func<T, string> text) where T : struct
        {
            yield return new Choice(DontChange, null);
            foreach (T value in Enum.GetValues(typeof(T))) yield return new Choice(text(value), value);
        }

        public static void Select(ComboBox c, object value)
        {
            for (int i = 0; i < c.Items.Count; i++)
                if (Equals(((Choice)c.Items[i]).Value, value)) { c.SelectedIndex = i; return; }
            c.SelectedIndex = 0;
        }

        public static object Selected(ComboBox c)
        {
            var choice = c.SelectedItem as Choice;
            return choice == null ? null : choice.Value;
        }

        public static CheckBox TriState(string text)
        {
            return new CheckBox { Text = text, ThreeState = true, CheckState = CheckState.Indeterminate, AutoSize = true };
        }

        public static void SetTri(CheckBox c, bool? value)
        {
            c.CheckState = value == null ? CheckState.Indeterminate : value.Value ? CheckState.Checked : CheckState.Unchecked;
        }

        public static bool? GetTri(CheckBox c)
        {
            if (c.CheckState == CheckState.Indeterminate) return null;
            return c.CheckState == CheckState.Checked;
        }

        public static TableLayoutPanel Grid()
        {
            var t = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Top, Padding = new Padding(6) };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            return t;
        }

        public static void AddRow(TableLayoutPanel grid, string label, Control control)
        {
            grid.RowCount++;
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(0, 7, 8, 0) });
            grid.Controls.Add(control);
        }

        public static void SetNumber(TextBox box, double? points, double pointsPerUnit)
        {
            box.Text = FieldText.FormatOptional(points, pointsPerUnit, Culture);
        }

        public static double? GetNumber(TextBox box, double pointsPerUnit, string field, List<FormatProblem> problems)
        {
            double? value;
            if (FieldText.TryParseOptional(box.Text, pointsPerUnit, Culture, out value)) return value;
            problems.Add(new FormatProblem(field, "Enter a number, or leave it empty for \"Don't change\".", ProblemSeverity.Error));
            return null;
        }

        /// <summary>Disables every input in the control tree but keeps tabs and lists browsable.</summary>
        public static void MakeReadOnly(Control root)
        {
            foreach (Control c in root.Controls)
            {
                if (c is TextBox) ((TextBox)c).ReadOnly = true;
                else if (c is ComboBox || c is CheckBox || c is Button || c is RadioButton) c.Enabled = false;
                MakeReadOnly(c);
            }
        }
    }
}
```

- [ ] **Step 4: Write `BorderEditor`**

`LLDOCX/LLDOCX/Formatting/BorderEditor.cs`:

```csharp
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Sides, line, width and color. "Don't change" in Sides means the whole border is null.</summary>
    sealed class BorderEditor : UserControl
    {
        readonly ComboBox _sides, _line, _width;
        readonly TextBox _color = new TextBox { Width = 70 };

        public BorderEditor()
        {
            AutoSize = true;
            _sides = EditorControls.Combo(120, new[]
            {
                new Choice(EditorControls.DontChange, null),
                new Choice("None", BorderSides.None),
                new Choice("Box", BorderSides.All),
                new Choice("Top", BorderSides.Top),
                new Choice("Bottom", BorderSides.Bottom),
                new Choice("Top and bottom", BorderSides.Top | BorderSides.Bottom),
                new Choice("Left and right", BorderSides.Left | BorderSides.Right),
            });
            _line = EditorControls.Combo(80, Enum<BorderLine>());
            _width = EditorControls.Combo(70, FormatValidator.AllowedBorderWidths.Select(w => new Choice(w.ToString(CultureInfo.CurrentCulture) + " pt", w)));
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            row.Controls.AddRange(new Control[] { _sides, _line, _width, new Label { Text = "Color", AutoSize = true, Margin = new Padding(6, 7, 2, 0) }, _color });
            Controls.Add(row);
            _sides.SelectedIndexChanged += (s, e) => UpdateEnabled();
            UpdateEnabled();
        }

        static IEnumerable<Choice> Enum<T>() where T : struct
        {
            return System.Enum.GetValues(typeof(T)).Cast<T>().Select(v => new Choice(v.ToString(), v));
        }

        void UpdateEnabled()
        {
            var sides = EditorControls.Selected(_sides);
            bool on = sides != null && (BorderSides)sides != BorderSides.None;
            _line.Enabled = _width.Enabled = _color.Enabled = on;
        }

        public void ShowBorder(BorderSettings b)
        {
            if (b == null) { _sides.SelectedIndex = 0; _color.Text = ""; UpdateEnabled(); return; }
            EditorControls.Select(_sides, b.Sides);
            EditorControls.Select(_line, b.Line);
            EditorControls.Select(_width, b.Width);
            _color.Text = b.Color;
            UpdateEnabled();
        }

        public BorderSettings Collect(List<FormatProblem> problems, string field)
        {
            var sides = EditorControls.Selected(_sides);
            if (sides == null) return null;
            return new BorderSettings
            {
                Sides = (BorderSides)sides,
                Line = (BorderLine)(EditorControls.Selected(_line) ?? BorderLine.Single),
                Width = (double)(EditorControls.Selected(_width) ?? 0.5),
                Color = string.IsNullOrWhiteSpace(_color.Text) ? "#000000" : _color.Text.Trim(),
            };
        }
    }
}
```

`_line` and `_width` have no "Don't change" choice. They start on their first item (Single, 0.25 pt), and `ShowBorder` selects the stored values.

- [ ] **Step 5: Write `RoleSettingsPanel`**

`LLDOCX/LLDOCX/Formatting/RoleSettingsPanel.cs`:

```csharp
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Edits one role. Empty boxes, "(Don't change)" and grey checkboxes all mean "Don't change".</summary>
    sealed class RoleSettingsPanel : UserControl
    {
        readonly ComboBox _font = new ComboBox { Width = 200, DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        readonly TextBox _size = new TextBox { Width = 60 }, _color = new TextBox { Width = 70 };
        readonly CheckBox _bold = EditorControls.TriState("Bold"), _italic = EditorControls.TriState("Italic"),
            _caps = EditorControls.TriState("All caps"), _keep = EditorControls.TriState("Keep with next");
        readonly ComboBox _align, _spacing;
        readonly TextBox _spacingValue = new TextBox { Width = 60 }, _before = new TextBox { Width = 60 }, _after = new TextBox { Width = 60 },
            _left = new TextBox { Width = 60 }, _right = new TextBox { Width = 60 }, _firstLine = new TextBox { Width = 60 };
        readonly BorderEditor _border = new BorderEditor();
        readonly Dictionary<string, Control> _byProperty;

        public RoleSettingsPanel()
        {
            AutoSize = true;
            _font.Items.Add("");
            using (var fonts = new InstalledFontCollection())
                _font.Items.AddRange(fonts.Families.Select(f => (object)f.Name).ToArray());
            _align = EditorControls.Combo(110, EditorControls.EnumChoices<TextAlignment>(a => a.ToString()));
            _spacing = EditorControls.Combo(110, EditorControls.EnumChoices<LineSpacingRule>(SpacingName));
            _spacing.SelectedIndexChanged += (s, e) => UpdateSpacingValue();

            var colorButton = new Button { Text = "…", Width = 28 };
            colorButton.Click += (s, e) => PickColor();
            var colorRow = Row(_color, colorButton);
            var styleRow = Row(_bold, _italic, _caps);

            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Font (empty = don't change)", _font);
            EditorControls.AddRow(grid, "Size (pt)", _size);
            EditorControls.AddRow(grid, "Color (#RRGGBB)", colorRow);
            EditorControls.AddRow(grid, "Style", styleRow);
            EditorControls.AddRow(grid, "Alignment", _align);
            EditorControls.AddRow(grid, "Line spacing", Row(_spacing, _spacingValue));
            EditorControls.AddRow(grid, "Space before / after (pt)", Row(_before, _after));
            EditorControls.AddRow(grid, "Left / right indent (in)", Row(_left, _right));
            EditorControls.AddRow(grid, "First line (in; negative = hanging)", _firstLine);
            EditorControls.AddRow(grid, "", _keep);
            EditorControls.AddRow(grid, "Border", _border);
            Controls.Add(grid);

            _byProperty = new Dictionary<string, Control>
            {
                { "fontName", _font }, { "fontSize", _size }, { "color", _color }, { "lineSpacingValue", _spacingValue },
                { "spaceBefore", _before }, { "spaceAfter", _after }, { "leftIndent", _left }, { "rightIndent", _right },
                { "firstLineIndent", _firstLine }, { "border", _border },
            };
            UpdateSpacingValue();
        }

        static FlowLayoutPanel Row(params Control[] controls)
        {
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
            row.Controls.AddRange(controls);
            return row;
        }

        static string SpacingName(LineSpacingRule r)
        {
            switch (r)
            {
                case LineSpacingRule.OnePointFive: return "1.5 lines";
                case LineSpacingRule.Multiple: return "Multiple (lines)";
                case LineSpacingRule.Exactly: return "Exactly (pt)";
                case LineSpacingRule.AtLeast: return "At least (pt)";
                default: return r.ToString();
            }
        }

        void UpdateSpacingValue()
        {
            var rule = EditorControls.Selected(_spacing);
            _spacingValue.Enabled = rule != null && ((LineSpacingRule)rule == LineSpacingRule.Multiple
                || (LineSpacingRule)rule == LineSpacingRule.Exactly || (LineSpacingRule)rule == LineSpacingRule.AtLeast);
            if (!_spacingValue.Enabled) _spacingValue.Text = "";
        }

        void PickColor()
        {
            using (var dialog = new ColorDialog())
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var c = dialog.Color;
                _color.Text = "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
            }
        }

        public Control ControlFor(string property)
        {
            Control c;
            return _byProperty.TryGetValue(property, out c) ? c : this;
        }

        public void ShowRole(RoleSettings r)
        {
            r = r ?? new RoleSettings();
            _font.Text = r.FontName ?? "";
            EditorControls.SetNumber(_size, r.FontSize, 1);
            _color.Text = r.Color ?? "";
            EditorControls.SetTri(_bold, r.Bold);
            EditorControls.SetTri(_italic, r.Italic);
            EditorControls.SetTri(_caps, r.AllCaps);
            EditorControls.SetTri(_keep, r.KeepWithNext);
            EditorControls.Select(_align, r.Alignment);
            EditorControls.Select(_spacing, r.LineSpacing);
            UpdateSpacingValue();
            EditorControls.SetNumber(_spacingValue, r.LineSpacingValue, 1);
            EditorControls.SetNumber(_before, r.SpaceBefore, 1);
            EditorControls.SetNumber(_after, r.SpaceAfter, 1);
            EditorControls.SetNumber(_left, r.LeftIndent, FieldText.PointsPerInch);
            EditorControls.SetNumber(_right, r.RightIndent, FieldText.PointsPerInch);
            EditorControls.SetNumber(_firstLine, r.FirstLineIndent, FieldText.PointsPerInch);
            _border.ShowBorder(r.Border);
        }

        /// <summary>The role's settings, or null when everything is "Don't change".</summary>
        public RoleSettings Collect(List<FormatProblem> problems, string prefix)
        {
            var r = new RoleSettings
            {
                FontName = string.IsNullOrWhiteSpace(_font.Text) ? null : _font.Text.Trim(),
                FontSize = EditorControls.GetNumber(_size, 1, prefix + "fontSize", problems),
                Color = string.IsNullOrWhiteSpace(_color.Text) ? null : _color.Text.Trim(),
                Bold = EditorControls.GetTri(_bold),
                Italic = EditorControls.GetTri(_italic),
                AllCaps = EditorControls.GetTri(_caps),
                KeepWithNext = EditorControls.GetTri(_keep),
                Alignment = (TextAlignment?)EditorControls.Selected(_align),
                LineSpacing = (LineSpacingRule?)EditorControls.Selected(_spacing),
                LineSpacingValue = EditorControls.GetNumber(_spacingValue, 1, prefix + "lineSpacingValue", problems),
                SpaceBefore = EditorControls.GetNumber(_before, 1, prefix + "spaceBefore", problems),
                SpaceAfter = EditorControls.GetNumber(_after, 1, prefix + "spaceAfter", problems),
                LeftIndent = EditorControls.GetNumber(_left, FieldText.PointsPerInch, prefix + "leftIndent", problems),
                RightIndent = EditorControls.GetNumber(_right, FieldText.PointsPerInch, prefix + "rightIndent", problems),
                FirstLineIndent = EditorControls.GetNumber(_firstLine, FieldText.PointsPerInch, prefix + "firstLineIndent", problems),
                Border = _border.Collect(problems, prefix + "border"),
            };
            return r.IsEmpty() ? null : r;
        }

        public bool ReadOnly
        {
            set { if (value) EditorControls.MakeReadOnly(this); }
        }
    }
}
```

---
- [ ] **Step 6: Write `FormatEditorForm`**

`LLDOCX/LLDOCX/Formatting/FormatEditorForm.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Edits a copy of a format; nothing is saved until Save succeeds.</summary>
    sealed class FormatEditorForm : Form
    {
        static readonly AreaKind[] Areas = { AreaKind.Header, AreaKind.Footer, AreaKind.FirstPageHeader, AreaKind.FirstPageFooter };
        static readonly Slot[] Slots = { Slot.Left, Slot.Center, Slot.Right };

        readonly DocumentFormat _original;
        readonly FormatStore _store;
        readonly IList<DocumentFormat> _all;
        readonly bool _readOnly;
        readonly HashSet<string> _installedFonts;
        readonly ErrorProvider _errors = new ErrorProvider { BlinkStyle = ErrorBlinkStyle.NeverBlink };
        readonly Dictionary<string, Control> _fields = new Dictionary<string, Control>();
        string _savedJson;

        readonly TabControl _tabs = new TabControl { Dock = DockStyle.Fill };
        readonly TabPage _generalTab = new TabPage("General"), _pageTab = new TabPage("Page"), _textTab = new TabPage("Text");

        readonly TextBox _name = new TextBox { Width = 320 }, _description = new TextBox { Width = 320, Height = 60, Multiline = true },
            _type = new TextBox { Width = 200 };
        readonly CheckBox _detect = new CheckBox { Text = "Detect headings in text without heading styles", AutoSize = true };

        ComboBox _paper, _orientation, _pageNumber, _numberStyle;
        readonly TextBox _top = new TextBox { Width = 60 }, _bottom = new TextBox { Width = 60 }, _left = new TextBox { Width = 60 },
            _right = new TextBox { Width = 60 }, _start = new TextBox { Width = 60 };
        readonly BorderEditor _pageBorder = new BorderEditor();
        readonly CheckBox _firstPage = EditorControls.TriState("Different first page");
        readonly Dictionary<AreaKind, ComboBox> _areaModes = new Dictionary<AreaKind, ComboBox>();
        readonly Dictionary<AreaKind, TextBox[]> _areaSlots = new Dictionary<AreaKind, TextBox[]>();
        TextBox _lastSlot;

        readonly ListBox _roles = new ListBox();
        readonly RoleSettingsPanel _rolePanel = new RoleSettingsPanel();
        readonly Dictionary<FormatRole, RoleSettings> _roleEdits = new Dictionary<FormatRole, RoleSettings>();
        FormatRole _currentRole = FormatRole.Title;
        bool _switchingRole;

        public FormatEditorForm(DocumentFormat format, FormatStore store, IList<DocumentFormat> allFormats, bool readOnly)
        {
            _original = format;
            _store = store;
            _all = allFormats;
            _readOnly = readOnly;
            using (var fonts = new InstalledFontCollection())
                _installedFonts = new HashSet<string>(fonts.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);

            Text = LLDocxConstant.AppName + ": " + (readOnly ? "View format" : "Edit format");
            Size = new Size(820, 660);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;

            BuildGeneral();
            BuildPage();
            BuildText();
            _tabs.TabPages.AddRange(new[] { _generalTab, _pageTab, _textTab });

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8) };
            var close = new Button { Text = readOnly ? "Close" : "Cancel", DialogResult = DialogResult.Cancel };
            buttons.Controls.Add(close);
            CancelButton = close;
            if (!readOnly)
            {
                var save = new Button { Text = "Save" };
                save.Click += (s, e) => { if (TrySave()) { DialogResult = DialogResult.OK; Close(); } };
                buttons.Controls.Add(save);
            }
            Controls.Add(_tabs);
            Controls.Add(buttons);

            ShowFormat(format);
            _savedJson = FormatSerializer.ToJson(Collect(new List<FormatProblem>()));
            if (readOnly)
            {
                EditorControls.MakeReadOnly(_generalTab);
                EditorControls.MakeReadOnly(_pageTab);
                _rolePanel.ReadOnly = true;
            }
            FormClosing += OnClosing;
        }

        void BuildGeneral()
        {
            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Name", _name);
            EditorControls.AddRow(grid, "Description", _description);
            EditorControls.AddRow(grid, "Document type (a label only)", _type);
            EditorControls.AddRow(grid, "", _detect);
            _generalTab.Controls.Add(grid);
            _fields["name"] = _name;
        }

        void BuildPage()
        {
            _paper = EditorControls.Combo(110, EditorControls.EnumChoices<PaperSize>(p => p.ToString()));
            _orientation = EditorControls.Combo(110, EditorControls.EnumChoices<PageOrientation>(o => o.ToString()));
            _numberStyle = EditorControls.Combo(110, EditorControls.EnumChoices<PageNumberStyle>(StyleName));
            var positions = new List<Choice> { new Choice("None", null) };
            foreach (var area in new[] { AreaKind.Header, AreaKind.Footer })
                foreach (var slot in Slots)
                    positions.Add(new Choice(area + ", " + slot.ToString().ToLowerInvariant(), area + "|" + slot));
            _pageNumber = EditorControls.Combo(150, positions);

            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Paper", _paper);
            EditorControls.AddRow(grid, "Orientation", _orientation);
            EditorControls.AddRow(grid, "Margins (in): top, bottom, left, right", Row(_top, _bottom, _left, _right));
            EditorControls.AddRow(grid, "Page border", _pageBorder);
            EditorControls.AddRow(grid, "", _firstPage);
            EditorControls.AddRow(grid, "Page number position", _pageNumber);
            EditorControls.AddRow(grid, "Number style, start at", Row(_numberStyle, _start));

            var insert = new Button { Text = "Insert code ▾", AutoSize = true };
            var menu = new ContextMenuStrip();
            foreach (var pair in new[] { Tuple.Create("Page number", "{page}"), Tuple.Create("Number of pages", "{pages}"),
                Tuple.Create("Date", "{date}"), Tuple.Create("File name", "{filename}"), Tuple.Create("Fill-in field", "{field:Label}") })
            {
                string code = pair.Item2;
                menu.Items.Add(pair.Item1, null, (s, e) => InsertCode(code));
            }
            insert.Click += (s, e) => menu.Show(insert, new Point(0, insert.Height));
            EditorControls.AddRow(grid, "Header and footer text", insert);

            foreach (var kind in Areas)
            {
                var mode = EditorControls.Combo(100, new[] { new Choice("Leave as is", AreaMode.LeaveAsIs), new Choice("Replace", AreaMode.Replace) });
                var boxes = Slots.Select(slot => new TextBox { Width = 160 }).ToArray();
                for (int i = 0; i < 3; i++)
                {
                    var box = boxes[i];
                    box.Enter += (s, e) => _lastSlot = box;
                    _fields["page." + AreaField(kind) + "." + Slots[i].ToString().ToLowerInvariant()] = box;
                }
                _areaModes[kind] = mode;
                _areaSlots[kind] = boxes;
                EditorControls.AddRow(grid, ApplyPlanner.AreaName(kind) + " (left, center, right)", Row(new Control[] { mode }.Concat(boxes).ToArray()));
            }
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            scroll.Controls.Add(grid);
            _pageTab.Controls.Add(scroll);

            _fields["page.marginTop"] = _top; _fields["page.marginBottom"] = _bottom;
            _fields["page.marginLeft"] = _left; _fields["page.marginRight"] = _right; _fields["page.margins"] = _left;
            _fields["page.pageBorder"] = _pageBorder; _fields["page.startingPageNumber"] = _start;
            _fields["page.pageNumberPosition"] = _pageNumber;
        }

        void BuildText()
        {
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole))) _roles.Items.Add(new Choice(RoleName(role), role));
            _roles.SelectedIndexChanged += (s, e) => OnRoleChanged();
            _roles.Dock = DockStyle.Fill;

            var copyFrom = new Button { Text = "Copy settings from…", Dock = DockStyle.Bottom, Height = 30, Enabled = !_readOnly };
            var copyMenu = new ContextMenuStrip();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var source = role;
                copyMenu.Items.Add(RoleName(role), null, (s, e) => CopyRole(source));
            }
            copyFrom.Click += (s, e) => copyMenu.Show(copyFrom, new Point(0, copyFrom.Height));

            var left = new Panel { Dock = DockStyle.Left, Width = 160 };
            left.Controls.Add(_roles);
            left.Controls.Add(copyFrom);
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            scroll.Controls.Add(_rolePanel);
            _textTab.Controls.Add(scroll);
            _textTab.Controls.Add(left);
        }

        static FlowLayoutPanel Row(params Control[] controls)
        {
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
            row.Controls.AddRange(controls);
            return row;
        }

        void InsertCode(string code)
        {
            var box = _lastSlot;
            if (box == null || box.ReadOnly)
            {
                MessageBox.Show(this, "Click in a header or footer box first.", LLDocxConstant.AppName);
                return;
            }
            int at = box.SelectionStart;
            box.Text = box.Text.Insert(at, code);
            box.Focus();
            if (code == "{field:Label}") box.Select(at + 7, 5); // select "Label" so the user types over it
            else box.Select(at + code.Length, 0);
        }

        // ---- format <-> controls ----

        void ShowFormat(DocumentFormat f)
        {
            _name.Text = f.Name ?? "";
            _description.Text = f.Description ?? "";
            _type.Text = f.DocumentType ?? "";
            _detect.Checked = f.DetectUnstyledHeadings;

            var p = f.Page;
            EditorControls.Select(_paper, p.Paper);
            EditorControls.Select(_orientation, p.Orientation);
            EditorControls.SetNumber(_top, p.MarginTop, FieldText.PointsPerInch);
            EditorControls.SetNumber(_bottom, p.MarginBottom, FieldText.PointsPerInch);
            EditorControls.SetNumber(_left, p.MarginLeft, FieldText.PointsPerInch);
            EditorControls.SetNumber(_right, p.MarginRight, FieldText.PointsPerInch);
            _pageBorder.ShowBorder(p.PageBorder);
            EditorControls.SetTri(_firstPage, p.DifferentFirstPage);
            EditorControls.Select(_pageNumber, p.PageNumberPosition == null ? null : p.PageNumberPosition.Area + "|" + p.PageNumberPosition.Slot);
            EditorControls.Select(_numberStyle, p.PageNumberStyle);
            _start.Text = p.StartingPageNumber == null ? "" : p.StartingPageNumber.Value.ToString(EditorControls.Culture);
            foreach (var kind in Areas)
            {
                var area = p.GetArea(kind);
                EditorControls.Select(_areaModes[kind], area.Mode);
                for (int i = 0; i < 3; i++) _areaSlots[kind][i].Text = area.GetSlot(Slots[i]) ?? "";
            }

            // Work on a private copy of the roles so Cancel leaves the format untouched.
            var copy = FormatSerializer.Clone(f);
            _roleEdits.Clear();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var r = copy.GetRole(role);
                if (r != null) _roleEdits[role] = r;
            }
            _currentRole = FormatRole.Title;
            SelectRoleSilently(_currentRole);
            _rolePanel.ShowRole(Role(_currentRole));
        }

        RoleSettings Role(FormatRole role)
        {
            RoleSettings r;
            return _roleEdits.TryGetValue(role, out r) ? r : null;
        }

        void Store(FormatRole role, RoleSettings settings)
        {
            if (settings == null) _roleEdits.Remove(role); else _roleEdits[role] = settings;
        }

        void OnRoleChanged()
        {
            if (_switchingRole || _roles.SelectedItem == null) return;
            if (!_readOnly)
            {
                var problems = new List<FormatProblem>();
                var edited = _rolePanel.Collect(problems, "roles." + _currentRole + ".");
                if (problems.Count > 0)
                {
                    SelectRoleSilently(_currentRole);
                    ShowProblems(problems);
                    return;
                }
                Store(_currentRole, edited);
            }
            _currentRole = (FormatRole)((Choice)_roles.SelectedItem).Value;
            _rolePanel.ShowRole(Role(_currentRole));
        }

        void SelectRoleSilently(FormatRole role)
        {
            _switchingRole = true;
            _roles.SelectedIndex = (int)role; // the list is filled in enum order
            _switchingRole = false;
        }

        void CopyRole(FormatRole source)
        {
            if (_readOnly || source == _currentRole) return;
            var from = Role(source);
            RoleSettings copy = null;
            if (from != null)
            {
                var holder = new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "x" };
                holder.Roles[source] = from;
                copy = FormatSerializer.Clone(holder).Roles[source];
            }
            Store(_currentRole, copy);
            _rolePanel.ShowRole(copy);
        }

        DocumentFormat Collect(List<FormatProblem> problems)
        {
            var f = FormatSerializer.Clone(_original);
            f.Name = _name.Text.Trim();
            f.Description = string.IsNullOrWhiteSpace(_description.Text) ? null : _description.Text.Trim();
            f.DocumentType = string.IsNullOrWhiteSpace(_type.Text) ? null : _type.Text.Trim();
            f.DetectUnstyledHeadings = _detect.Checked;

            var p = new PageSettings
            {
                Paper = (PaperSize?)EditorControls.Selected(_paper),
                Orientation = (PageOrientation?)EditorControls.Selected(_orientation),
                MarginTop = EditorControls.GetNumber(_top, FieldText.PointsPerInch, "page.marginTop", problems),
                MarginBottom = EditorControls.GetNumber(_bottom, FieldText.PointsPerInch, "page.marginBottom", problems),
                MarginLeft = EditorControls.GetNumber(_left, FieldText.PointsPerInch, "page.marginLeft", problems),
                MarginRight = EditorControls.GetNumber(_right, FieldText.PointsPerInch, "page.marginRight", problems),
                PageBorder = _pageBorder.Collect(problems, "page.pageBorder"),
                DifferentFirstPage = EditorControls.GetTri(_firstPage),
                PageNumberStyle = (PageNumberStyle?)EditorControls.Selected(_numberStyle),
            };
            int? start;
            if (FieldText.TryParseOptionalInt(_start.Text, EditorControls.Culture, out start)) p.StartingPageNumber = start;
            else problems.Add(new FormatProblem("page.startingPageNumber", "Enter a whole number, or leave it empty.", ProblemSeverity.Error));

            var position = EditorControls.Selected(_pageNumber) as string;
            if (position != null)
            {
                var parts = position.Split('|');
                p.PageNumberPosition = new PageNumberPosition
                {
                    Area = (AreaKind)Enum.Parse(typeof(AreaKind), parts[0]),
                    Slot = (Slot)Enum.Parse(typeof(Slot), parts[1]),
                };
            }
            foreach (var kind in Areas)
            {
                var boxes = _areaSlots[kind];
                var area = new HeaderFooterArea
                {
                    Mode = (AreaMode)EditorControls.Selected(_areaModes[kind]),
                    Left = EmptyToNull(boxes[0].Text), Center = EmptyToNull(boxes[1].Text), Right = EmptyToNull(boxes[2].Text),
                };
                switch (kind)
                {
                    case AreaKind.Header: p.Header = area; break;
                    case AreaKind.Footer: p.Footer = area; break;
                    case AreaKind.FirstPageHeader: p.FirstPageHeader = area; break;
                    default: p.FirstPageFooter = area; break;
                }
            }
            f.Page = p;

            if (!_readOnly) Store(_currentRole, _rolePanel.Collect(problems, "roles." + _currentRole + "."));
            f.Roles = new Dictionary<FormatRole, RoleSettings>();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var r = Role(role);
                if (r != null) f.Roles[role] = r;
            }
            return f;
        }

        static string EmptyToNull(string text)
        {
            return string.IsNullOrEmpty(text) ? null : text;
        }

        // ---- saving ----

        bool TrySave()
        {
            _errors.Clear();
            var problems = new List<FormatProblem>();
            var f = Collect(problems);
            problems.AddRange(FormatValidator.Validate(f, _all, name => _installedFonts.Contains(name)));
            if (FormatValidator.HasErrors(problems)) { ShowProblems(problems); return false; }

            var warnings = problems.Where(x => x.Severity == ProblemSeverity.Warning).Select(x => x.Message).ToList();
            if (warnings.Count > 0 && MessageBox.Show(this,
                    string.Join(Environment.NewLine, warnings) + Environment.NewLine + Environment.NewLine + "Save anyway?",
                    LLDocxConstant.AppName, MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) != DialogResult.OK)
                return false;
            try
            {
                _store.Save(f);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be saved: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            _savedJson = FormatSerializer.ToJson(f);
            return true;
        }

        void ShowProblems(List<FormatProblem> problems)
        {
            var errors = problems.Where(p => p.Severity == ProblemSeverity.Error).ToList();
            if (errors.Count == 0) return;
            var first = ControlFor(errors[0].Field, select: true);
            foreach (var e in errors)
            {
                var control = ControlFor(e.Field, select: false);
                if (control != null && string.IsNullOrEmpty(_errors.GetError(control))) _errors.SetError(control, e.Message);
            }
            if (first != null) first.Focus();
            MessageBox.Show(this, string.Join(Environment.NewLine, errors.Take(10).Select(e => "• " + e.Message)),
                LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>The control for a FormatProblem field. With select, also shows its tab and, for roles, the role.</summary>
        Control ControlFor(string field, bool select)
        {
            Control c;
            if (_fields.TryGetValue(field, out c))
            {
                if (select) _tabs.SelectedTab = field == "name" ? _generalTab : _pageTab;
                return c;
            }
            var parts = field.Split('.');
            FormatRole role;
            if (parts.Length == 3 && parts[0] == "roles" && Enum.TryParse(parts[1], out role))
            {
                if (select)
                {
                    _tabs.SelectedTab = _textTab;
                    if (role != _currentRole)
                    {
                        SelectRoleSilently(role);
                        _currentRole = role;
                        _rolePanel.ShowRole(Role(role));
                    }
                }
                return role == _currentRole ? _rolePanel.ControlFor(parts[2]) : null;
            }
            return null;
        }

        void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (_readOnly || DialogResult == DialogResult.OK) return;
            var problems = new List<FormatProblem>();
            string json = FormatSerializer.ToJson(Collect(problems));
            if (json == _savedJson && problems.Count == 0) return;
            var answer = MessageBox.Show(this, "Save changes to this format?", LLDocxConstant.AppName,
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) { e.Cancel = true; return; }
            if (answer == DialogResult.Yes)
            {
                if (TrySave()) DialogResult = DialogResult.OK;
                else e.Cancel = true;
            }
        }

        static string AreaField(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "header";
                case AreaKind.Footer: return "footer";
                case AreaKind.FirstPageHeader: return "firstPageHeader";
                default: return "firstPageFooter";
            }
        }

        static string StyleName(PageNumberStyle s)
        {
            switch (s)
            {
                case PageNumberStyle.LowerRoman: return "i, ii, iii";
                case PageNumberStyle.UpperRoman: return "I, II, III";
                case PageNumberStyle.LowerLetter: return "a, b, c";
                case PageNumberStyle.UpperLetter: return "A, B, C";
                default: return "1, 2, 3";
            }
        }

        static string RoleName(FormatRole role)
        {
            switch (role)
            {
                case FormatRole.Heading1: return "Heading 1";
                case FormatRole.Heading2: return "Heading 2";
                case FormatRole.Heading3: return "Heading 3";
                case FormatRole.BlockQuote: return "Block quote";
                case FormatRole.TableText: return "Table text";
                default: return role.ToString();
            }
        }
    }
}
```

In read-only mode the role list stays usable, so organization formats can be browsed role by role, while every input is disabled.

- [ ] **Step 7: Write `ManageFormatsForm`**

`LLDOCX/LLDOCX/Formatting/ManageFormatsForm.cs`:

```csharp
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class ManageFormatsForm : Form
    {
        readonly FormatStore _store;
        readonly ListView _list = new ListView { View = View.Details, FullRowSelect = true, MultiSelect = false, HideSelection = false, Dock = DockStyle.Fill };
        readonly Button _new = new Button { Text = "New", Width = 110 }, _copy = new Button { Text = "Copy", Width = 110 },
            _open = new Button { Text = "View", Width = 110 }, _rename = new Button { Text = "Rename", Width = 110 },
            _delete = new Button { Text = "Delete", Width = 110 }, _close = new Button { Text = "Close", Width = 110, DialogResult = DialogResult.Cancel };
        readonly LinkLabel _problems = new LinkLabel { Dock = DockStyle.Bottom, Height = 24, Visible = false };
        List<DocumentFormat> _formats = new List<DocumentFormat>();
        List<FormatLoadProblem> _loadProblems = new List<FormatLoadProblem>();

        public ManageFormatsForm(FormatStore store)
        {
            _store = store;
            Text = LLDocxConstant.AppName + ": Manage formats";
            Size = new Size(640, 420);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = MaximizeBox = false;
            CancelButton = _close;

            _list.Columns.Add("Name", 260);
            _list.Columns.Add("Kind", 110);
            _list.Columns.Add("Document type", 150);
            _list.SelectedIndexChanged += (s, e) => UpdateButtons();
            _list.DoubleClick += (s, e) => OpenSelected();

            var side = new FlowLayoutPanel { Dock = DockStyle.Right, Width = 130, FlowDirection = FlowDirection.TopDown, Padding = new Padding(8) };
            side.Controls.AddRange(new Control[] { _new, _copy, _open, _rename, _delete, _close });
            _new.Click += (s, e) => Edit(_store.CreateNew(), false);
            _copy.Click += (s, e) => { var f = Selected; if (f != null) Edit(_store.Copy(f, _formats), false); };
            _open.Click += (s, e) => OpenSelected();
            _rename.Click += (s, e) => RenameSelected();
            _delete.Click += (s, e) => DeleteSelected();
            _problems.LinkClicked += (s, e) => MessageBox.Show(this,
                string.Join(Environment.NewLine, _loadProblems.Select(p => Path.GetFileName(p.FilePath) + ": " + p.Reason)),
                LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);

            Controls.Add(_list);
            Controls.Add(side);
            Controls.Add(_problems);
            Reload(null);
        }

        DocumentFormat Selected
        {
            get { return _list.SelectedItems.Count == 0 ? null : (DocumentFormat)_list.SelectedItems[0].Tag; }
        }

        void Reload(string selectId)
        {
            var result = _store.LoadAll();
            _formats = result.Formats;
            _loadProblems = result.Problems;
            _list.Items.Clear();
            foreach (var f in _formats)
            {
                var item = new ListViewItem(new[] { f.Name, f.Source == FormatSource.Organization ? "Organization" : "Mine", f.DocumentType ?? "" }) { Tag = f };
                _list.Items.Add(item);
                if (selectId != null && f.Id == selectId) item.Selected = true;
            }
            _problems.Visible = _loadProblems.Count > 0;
            _problems.Text = (_loadProblems.Count == 1 ? "1 format file couldn't be loaded." : _loadProblems.Count + " format files couldn't be loaded.") + " Details";
            UpdateButtons();
        }

        void UpdateButtons()
        {
            var f = Selected;
            bool mine = f != null && f.Source == FormatSource.Personal;
            _copy.Enabled = _open.Enabled = f != null;
            _open.Text = mine ? "Edit" : "View";
            _rename.Enabled = _delete.Enabled = mine;
        }

        void OpenSelected()
        {
            var f = Selected;
            if (f != null) Edit(FormatSerializer.Clone(f), f.Source == FormatSource.Organization);
        }

        void Edit(DocumentFormat format, bool readOnly)
        {
            using (var editor = new FormatEditorForm(format, _store, _formats, readOnly))
                if (editor.ShowDialog(this) == DialogResult.OK) Reload(format.Id);
        }

        void RenameSelected()
        {
            var f = Selected;
            if (f == null || f.Source != FormatSource.Personal) return;
            string name = AskName(f.Name);
            if (name == null) return;
            var renamed = FormatSerializer.Clone(f);
            renamed.Name = name;
            var nameProblem = FormatValidator.Validate(renamed, _formats, null).FirstOrDefault(p => p.Field == "name");
            if (nameProblem != null)
            {
                MessageBox.Show(this, nameProblem.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try { _store.Save(renamed); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be saved: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Reload(f.Id);
        }

        void DeleteSelected()
        {
            var f = Selected;
            if (f == null || f.Source != FormatSource.Personal) return;
            if (MessageBox.Show(this, "Delete the format \"" + f.Name + "\"? This can't be undone.", LLDocxConstant.AppName,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            try { _store.Delete(f); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be deleted: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Reload(null);
        }

        string AskName(string current)
        {
            using (var form = new Form
            {
                Text = "Rename format", Size = new Size(380, 140), FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false,
            })
            {
                var box = new TextBox { Text = current, Left = 12, Top = 14, Width = 340 };
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Left = 196, Top = 50 };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Left = 277, Top = 50 };
                form.Controls.AddRange(new Control[] { box, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                return form.ShowDialog(this) == DialogResult.OK ? box.Text.Trim() : null;
            }
        }
    }
}
```

- [ ] **Step 8: Open the window from the ribbon and add the files**

In `LLDOCX/LLDOCX/Formatting/FormatController.cs`, replace `ManageFormats` with:

```csharp
        public void ManageFormats()
        {
            using (var form = new ManageFormatsForm(FormatPaths.CreateStore())) form.ShowDialog();
        }
```

In `LLDOCX/LLDOCX/LLDOCX.csproj`, add next to the other `Formatting\` items:

```xml
    <Compile Include="Formatting\EditorControls.cs" />
    <Compile Include="Formatting\BorderEditor.cs">
      <SubType>UserControl</SubType>
    </Compile>
    <Compile Include="Formatting\RoleSettingsPanel.cs">
      <SubType>UserControl</SubType>
    </Compile>
    <Compile Include="Formatting\FormatEditorForm.cs">
      <SubType>Form</SubType>
    </Compile>
    <Compile Include="Formatting\ManageFormatsForm.cs">
      <SubType>Form</SubType>
    </Compile>
```

- [ ] **Step 9: Build and check in Word**

Run `dotnet test LLDOCX.Formatting.Tests`: expected PASS. Build the solution: expected no errors. Press F5 and use **Format Document > Manage formats…**:
- [ ] **The list:**
  - it shows the four organization formats as "Organization";
  - selecting one enables Copy and View, and disables Rename and Delete.
- [ ] **View** on Letter:
  - all three tabs show the values from `letter.json`;
  - roles can be browsed but nothing can be edited;
  - Close doesn't ask anything.
- [ ] **Copy** of Letter opens the editor named "Copy of Letter". Then:
  - change Body size to 11 and save; it appears as "Mine";
  - its file is in `%APPDATA%\LL-Docx\Formats`;
  - `letter.json` is unchanged.
- [ ] **Edit** the copy:
  - set left margin to `abc` and Save: the margin box is flagged with "Enter a number…", on the Page tab;
  - set the name to "letter" and Save: "Another format is already called…".
- [ ] **New format:**
  - New starts with every setting empty or "(Don't change)";
  - Save without a name says "Enter a name.";
  - name it "Test", set the footer to Replace, choose Page number position "Footer, center", and save;
  - it appears under **My formats** in the ribbon menu;
  - applying it to a document adds centered page numbers and changes nothing else.
- [ ] **Page number on a slot with text:** footer Replace with center text "Draft", and the page number at Footer, center. Save says "already has text".
- [ ] **Insert code:**
  - click in the header left box, then use Insert code > Fill-in field; `{field:Label}` is inserted with "Label" selected;
  - type "Client" and save;
  - applying asks for "Client".
- [ ] **Copy settings from:** on the Text tab, select List, choose Copy settings from… > Body, and save. List now matches Body.
- [ ] **Role errors:** on the Text tab, type `x` in Body's size and click another role. The error is shown, and Body stays selected.
- [ ] **Missing font:**
  - set Body font to "No Such Font" and Save: a warning appears, and "OK" saves;
  - applying names the font in the summary.
- [ ] **Unsaved changes:**
  - change something and press Cancel; "Save changes to this format?" appears, and Cancel keeps the editor open;
  - reopening a format and pressing Cancel without changes doesn't ask.
- [ ] **Rename** "Test" to "Test 2": the list updates.
- [ ] **Delete** "Test 2": it asks first, then the file is gone.
- [ ] **Damaged file:** copy a damaged JSON file into the personal folder; the window shows "1 format file couldn't be loaded. Details", with the reason.

- [ ] **Step 10: Commit**

```bash
git add LLDOCX.Formatting/FieldText.cs LLDOCX.Formatting.Tests/FieldTextTests.cs LLDOCX/LLDOCX.csproj LLDOCX/Formatting
git commit -m "feat(formatter): add Manage formats window and format editor

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 13: Changes to Scan

**Files:**
- Modify: `LLDOCX/LLDOCX/Helpers/WordDocumentHelper.cs` (`ValidatePageSize`, `ValidateFont`, plus a new helper)

**Interfaces:**
- Consumes: `PaperSizes.Identify` (Task 4) and `FormatController.MarkerName` (Task 11)
- Produces: no new interfaces

- [ ] **Step 1: Accept Letter as well as A4**

In `LLDOCX/LLDOCX/Helpers/WordDocumentHelper.cs`, replace the condition in `ValidatePageSize`:

```csharp
            if (pageSetup.PaperSize != Word.WdPaperSize.wdPaperA4)
```

with:

```csharp
            var paper = LLDOCX.Formatting.PaperSizes.Identify(pageSetup.PageWidth, pageSetup.PageHeight);
            if (paper != LLDOCX.Formatting.PaperSize.Letter && paper != LLDOCX.Formatting.PaperSize.A4)
```

The message and the offer to switch to A4 stay as they are.

- [ ] **Step 2: Offer to keep fonts set by the formatter**

In the same file, replace `ValidateFont` with:

```csharp
        private static void ValidateFont(Word.Document document, SettingOption option)
        {
            bool keepFonts = HasFormatterMarker(document) && MessageBox.Show(
                "This document was formatted with LL-Docx. Keep its fonts?", LLDocxConstant.AppName,
                MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1) == DialogResult.Yes;
            if (!keepFonts)
            {
                Word.Font font = document.Content.Font;
                font.Size = 12;
                font.Color = Word.WdColor.wdColorBlack;
                font.Name = option.DefaultFontName;
            }
            document.Content.HighlightColorIndex = Word.WdColorIndex.wdNoHighlight;
            ClearBackgroundColor(document);
        }

        private static bool HasFormatterMarker(Word.Document document)
        {
            foreach (Word.Variable variable in document.Variables)
                if (variable.Name == LLDOCX.Formatter.FormatController.MarkerName) return true;
            return false;
        }
```

This drops the old method's duplicate `font.Color` line. Behavior is otherwise unchanged when the marker is absent or the user answers No.

- [ ] **Step 3: Build and check in Word**

Build: expected no errors. Press F5 and check:
- [ ] **Scan on a US Letter document** with only the page-size check on: no page-size prompt. Before this change it offered A4.
- [ ] **Scan on an A4 document:** no prompt.
- [ ] **Scan on a Legal document:** the prompt appears as before.
- [ ] **Scan on a new, unformatted document** with the font check on: fonts become 12 pt black in the default font, with no question.
- [ ] **Apply then Scan, answering Yes:**
  - apply US Patent Application, then Scan with the font check on;
  - "Keep its fonts?" appears, and Yes leaves Times New Roman 12, headings and colors as formatted;
  - highlighting is still cleared.
- [ ] **Apply then Scan, answering No:** Scan behaves as before.

- [ ] **Step 4: Commit**

```bash
git add LLDOCX/Helpers/WordDocumentHelper.cs
git commit -m "fix(scan): accept Letter paper and offer to keep fonts set by the formatter

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 14: Installer and release check

**Files:**
- Modify: `LLDOCX/LLDOCXSetup/Product.wxs`

**Interfaces:**
- Consumes: the add-in's Release output in `LLDOCX/LLDOCX/bin/Release/`, including the `Formats` folder (Task 9)
- Produces: an MSI that installs the formatter and the organization formats

- [ ] **Step 1: See which DLLs the add-in now needs**

Build the add-in in **Release**, then run from `Tools/LLDOCX/`:

```bash
ls LLDOCX/bin/Release/*.dll LLDOCX/bin/Release/LLDOCX.dll.config LLDOCX/bin/Release/Formats
```

Expected:
- `LLDOCX.Formatting.dll`, `System.Text.Json.dll` and its dependencies, for example `Microsoft.Bcl.AsyncInterfaces.dll`, `System.Buffers.dll`, `System.IO.Pipelines.dll`, `System.Memory.dll`, `System.Numerics.Vectors.dll`, `System.Runtime.CompilerServices.Unsafe.dll`, `System.Text.Encodings.Web.dll` and `System.Threading.Tasks.Extensions.dll`;
- `LLDOCX.dll.config`;
- the four JSON files.

Use the list the folder actually shows in Step 2.

- [ ] **Step 2: Add the DLLs and the binding redirects**

In `LLDOCX/LLDOCXSetup/Product.wxs`, inside `<ComponentGroup Id="ProductComponents" Directory="INSTALLFOLDER">`:
- add one component per new DLL from Step 1, following this pattern. Make each `Id` unique, and replace `.` and `-` with `_`;
- replace the commented-out `LLDOCX_dll.config_Component` block with the active component below. It carries the binding redirects that `System.Text.Json` needs on .NET Framework.

```xml
			<Component Id="LLDOCX_Formatting_dll_Component">
				<File Id="LLDOCX_Formatting_dll" KeyPath="yes" Name="LLDOCX.Formatting.dll" Source="$(var.AddinFiles)" />
			</Component>
			<Component Id="System_Text_Json_dll_Component">
				<File Id="System_Text_Json_dll" KeyPath="yes" Name="System.Text.Json.dll" Source="$(var.AddinFiles)" />
			</Component>
```

```xml
			<Component Id="LLDOCX_dll_config_Component">
				<File Id="LLDOCX_dll_config" KeyPath="yes" Name="LLDOCX.dll.config" Source="$(var.AddinFiles)" />
			</Component>
```

- [ ] **Step 3: Install the organization formats**

Replace:

```xml
				<Directory Id="INSTALLFOLDER" Name="LLDOCX" />
```

with:

```xml
				<Directory Id="INSTALLFOLDER" Name="LLDOCX">
					<Directory Id="FORMATSFOLDER" Name="Formats" />
				</Directory>
```

Add a new fragment before `</Wix>`:

```xml
	<Fragment>
		<ComponentGroup Id="OrganizationFormats" Directory="FORMATSFOLDER">
			<Component Id="Format_UsPatentApplication">
				<File Id="Format_UsPatentApplication_json" KeyPath="yes" Name="us-patent-application.json" Source="$(var.AddinFiles)Formats\" />
			</Component>
			<Component Id="Format_UsptoResponse">
				<File Id="Format_UsptoResponse_json" KeyPath="yes" Name="uspto-response.json" Source="$(var.AddinFiles)Formats\" />
			</Component>
			<Component Id="Format_Letter">
				<File Id="Format_Letter_json" KeyPath="yes" Name="letter.json" Source="$(var.AddinFiles)Formats\" />
			</Component>
			<Component Id="Format_Memo">
				<File Id="Format_Memo_json" KeyPath="yes" Name="memo.json" Source="$(var.AddinFiles)Formats\" />
			</Component>
		</ComponentGroup>
	</Fragment>
```

In `<Feature Id="ProductFeature" …>`, add `<ComponentGroupRef Id="OrganizationFormats" />` after `<ComponentGroupRef Id="ProductComponents" />`.

- [ ] **Step 4: Increase the version**

In `<Product …>`, change `Version="1.0.0.3"` to `Version="1.1.0.0"`. The existing `MajorUpgrade` element then replaces the old installation, including the organization formats.

- [ ] **Step 5: Build the MSI and run the release check**

Build `LLDOCXSetup` in Release. Expected: no errors and no ICE validation errors. Then, on a clean test VM with Word:
- [ ] **Fresh install of the MSI:**
  - Word shows **Format Document** with the four organization formats;
  - `C:\Program Files (x86)\LLDOCX\Formats` holds the four files.
- [ ] **Apply** US Patent Application to a sample document. It works, which shows that `System.Text.Json` and the binding redirects load.
- [ ] **Create a personal format,** then install a copy of the MSI rebuilt with a higher version and one organization format's description changed:
  - the personal format is still there;
  - the changed description shows.
- [ ] **Uninstall:**
  - the add-in and the `Formats` folder are gone;
  - `%APPDATA%\LL-Docx\Formats` still holds the personal format.
- [ ] **Spec checklist:** repeat the manual checklists from Tasks 10–13 once on the installed build, not under the debugger.

- [ ] **Step 6: Commit**

```bash
git add LLDOCXSetup/Product.wxs
git commit -m "build(installer): ship the document formatter and organization formats

Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

## Notes for reviewers

- **Namespaces:** the add-in's Word layer uses namespace `LLDOCX.Formatter`, not `LLDOCX.Formatting.Word`. A namespace ending in `.Word` would hide the `Word = Microsoft.Office.Interop.Word` alias that every add-in file uses.
- **Organization format values** are drafts, as the spec says. Review them with lozaip.com before release.
- **Text boxes** are reported in the summary but not reformatted. That is spec scope.

## Changes made during execution (Tasks 2–8)

The library code in the repository supersedes the Task 2–8 code above where they differ:
- **Saving and deleting personal formats (user decision):** `FormatStore.Save` and `Delete` use the file a personal format was loaded from when its `FilePath` lies in the personal folder. New formats and copies still get `<id>.json`.
- **Word separators (user-confirmed fix):** `RoleClassifier` splits words on every whitespace character (`Split((char[])null, …)`), so non-breaking spaces (U+00A0, U+2007, U+202F) separate words.
- **Stricter file reading (final review):**
  - `FormatSerializer` reads `schemaVersion` before anything else, so newer files say "made by a newer version".
  - It rejects numeric enum values, matches property names ignoring case, and gives plain-language parse errors.
  - `FormatValidator` reports undefined enum values.
  - `FormatStore.LoadAll` reports an unreadable folder instead of throwing.
- **Apply validates the format first (Task 9):** `FormatController.Apply` runs `FormatValidator.Validate` and refuses a format with errors, because format files can be edited by hand.
