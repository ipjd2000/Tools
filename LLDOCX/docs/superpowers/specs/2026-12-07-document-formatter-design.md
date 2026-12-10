# Document Formatter — Design

**Date:** 2026-12-07
**Status:** Design approved in discussion; written spec pending review
**Component:** LLDOCX Word add-in (VSTO, C#)
**Depends on:** nothing unbuilt. The Sign-In Gate (`2026-10-31-lldocx-sign-in-gate-design.md`) will cover this tool once it is connected to the add-in

## Purpose

Add a tool to LLDOCX that applies a named format to the open Word document in one step. A format defines the page setup, headers and footers, page numbering, and the look of each kind of paragraph. The organization supplies a standard set, and users can create their own.

## Decisions

| Topic | Decision |
|---|---|
| Trigger | The user picks a format from the ribbon. Nothing is detected or applied when a document opens |
| Organization formats | Bundled with the installer or an update, and read-only to users |
| Personal formats | Created from scratch or by copying any format; stored in the user's profile |
| Granularity | By paragraph role. No patent-section rules |
| Existing headers and footers | Each format says *Leave as is* or *Replace*. Replacing existing content needs the user's confirmation |
| How formatting is applied | Through Word styles, then clearing manual formatting that conflicts |
| First organization set | US Patent Application, USPTO Response, Letter, Memo |

## Architecture

```
Ribbon (Home > LL-Docx): [Scan] [Settings] [Format Document ▾]
                                            │
                    ┌───────────────────────┴──────────┐
                    │ choose a format                  │ Manage formats…
                    ▼                                  ▼
        FormatController (add-in)          ManageFormatsForm, FormatEditorForm (add-in)
          DocumentReader: Word → facts                 │
          RoleClassifier: facts → roles                │
          ApplyOptionsDialog                           │
          FormatApplier: changes Word                  │
                    │                                  │
                    └───────────────┬──────────────────┘
                                    ▼
        LLDOCX.Formatting (new library, no Office references)
        DocumentFormat · FormatValidator · FormatStore · RoleClassifier
```

### Projects

- **LLDOCX.Formatting** (new, netstandard2.0, C# 7.3): the format model, validation, storage and role detection. It uses `System.Text.Json`, at the version `LLDOCX.DeepCheck` uses. It must not reference Office or WinForms.
- **LLDOCX.Formatting.Tests** (new, MSTest, net10.0): runs with `dotnet test`.
- **LLDOCX** (existing add-in, .NET Framework 4.7.2): the ribbon menu, windows and all Word access.
- **LLDOCXSetup** (existing installer): ships the new library, its dependencies and the organization formats.

### Components

| Component | Project | Responsibility |
|---|---|---|
| `DocumentFormat`, `PageSettings`, `RoleSettings` | LLDOCX.Formatting | The format model |
| `FormatValidator` | LLDOCX.Formatting | Returns a list of problems, each with the field it concerns |
| `FormatStore` | LLDOCX.Formatting | Loads both folders; saves, copies and deletes personal formats. Folder paths are passed in, so tests use temporary folders |
| `RoleClassifier` | LLDOCX.Formatting | Pure function from paragraph facts to a role |
| `DocumentReader` | LLDOCX | Reads paragraph facts and existing headers and footers from Word |
| `FormatApplier` | LLDOCX | Changes the document |
| `FormatController` | LLDOCX | Runs the Apply steps in order and handles failure |
| `ApplyOptionsDialog`, `ManageFormatsForm`, `FormatEditorForm` | LLDOCX | WinForms windows |

## Format model

Every setting under Page and Roles is optional. An absent setting means **Don't change**. Measurements are stored in points. The editor shows margins and indents in inches, and font sizes and spacing in points.

**Details**
- `schemaVersion` (1), `id` (a GUID that never changes), `name`, `description`
- `documentType`: a free-text label with no effect on behavior
- `detectUnstyledHeadings` (default true): whether the text cues in "Role detection" may mark unstyled text as Title or Heading

**Page**
- Paper size (Letter, Legal, A4), orientation, four margins
- Page border: line style, width, color
- Different first page: on or off
- Four areas: header, footer, first-page header, first-page footer. Each has a mode, *Leave as is* (default) or *Replace*, and left, center and right text
- Page number: position (header or footer; left, center or right), number style (1, i, I, a, A) and starting number

**Roles:** Title, Heading 1, Heading 2, Heading 3, Body, Block quote, List, Footnote, Table text. Each has:
- font, size, color, bold, italic, all caps
- alignment (left, center, right, justified)
- line spacing (single, 1.5, double, multiple, exactly, at least)
- space before and after
- left, right and first-line or hanging indent
- keep with next
- paragraph border: sides, line style, width, color

### Header and footer text

| Token | Result |
|---|---|
| `{page}`, `{pages}` | Word fields that update |
| `{filename}` | A Word field that updates |
| `{date}` | The date of Apply, as fixed text, so a letter's date never changes later |
| `{field:Label}` | A value the user types at Apply. A label used twice is asked for once. Values are not saved in the format |

- Inserted text uses the Body role's font and size.
- The page number position is a shortcut for a `{page}` token in an empty slot. Validation rejects a position whose slot already has text, or whose area is set to *Leave as is*. For "Page 2 of 5", use tokens instead.

### Validation

**Errors** block saving:
- a missing name, or one already used by another format (ignoring case);
- a font size outside 1–1638 pt, or negative space before or after;
- margins that leave no room for text on the chosen paper. When the paper size or orientation is *Don't change*, this is checked at Apply against the document's own paper;
- an unknown or malformed token;
- a page number position conflict, as described above.

**Warning:** the font isn't installed on this PC. Saving and applying are still allowed.

## Storage

| | Organization formats | My formats |
|---|---|---|
| Folder | `Formats` beside the installed add-in | `%APPDATA%\LL-Docx\Formats` |
| Changed by | Installer or update only | The user, in the editor |
| On update | Replaced with the new set | Never touched |

- Each format is one UTF-8 JSON file named `<id>.json`.
- Saving writes a temporary file and then swaps it in, so an interrupted save can't damage an existing format.
- Copying creates a new ID. The copy is independent, so updating an organization format doesn't change copies made from it.
- A file is skipped, and listed with the reason in Manage formats, when it is damaged, was made by a newer version of LL-Docx, or repeats an ID already loaded. Organization formats load first. Other files still load.
- An update may bring an organization format with the same name as a personal one. Both stay available, because the menu groups them separately.
- The add-in finds its install folder from the assembly's `CodeBase`, not `Location`, because VSTO may run the add-in from a shadow copy.
- The formatter does not use the existing `SettingOption` file.

**Adding an organization format:** someone builds it as a personal format, and its JSON file is added to the installer's format set for the next release.

## Ribbon

- **Format Document** is a large `dynamicMenu` in the existing LL-Docx group. It is rebuilt each time it opens (`invalidateContentOnDrop`).
- The menu lists Organization formats, then My formats, each alphabetically, then **Manage formats…**. A format's description is its tooltip. Names and descriptions are escaped, because the menu is built as XML.
- The button is disabled when no document is open. The ribbon is refreshed on Word's document-change event.
- Once the sign-in gate is connected, the button uses the same `getEnabled` check as the other LL-Docx buttons.

## Manage formats and editor

| Action | Organization formats | My formats |
|---|---|---|
| New (from scratch) | – | Yes |
| Copy | Yes, into My formats | Yes |
| View | Yes, read-only | Yes |
| Edit, Rename | No | Yes |
| Delete | No | Yes, after confirmation |

The editor has three tabs:
- **General:** name, description, document type and the unstyled-heading option.
- **Page:** the Page settings, with an **Insert** button for tokens.
- **Text:** a list of roles on the left and the selected role's settings on the right. **Copy settings from…** copies another role's values.

A new format starts with every Page and Role setting on *Don't change*. Save is blocked while there are errors, and the first problem field is highlighted. Closing with unsaved changes asks first. There is no live preview.

## Applying a format

1. **Check the document.** Stop with an explanation, changing nothing, if it is in Protected View, read-only, protected or marked final, or if the format's margins don't fit its paper.
2. **Read and classify.** Read each paragraph's facts once, then run `RoleClassifier`.
3. **Ask everything up front,** in one dialog, shown only if there is something to ask:
   - values for fill-in fields. A value may be left blank, and nothing is inserted for it;
   - if Track Changes is on: *Pause while formatting* (default) or *Track the formatting*;
   - for each header or footer that would be replaced and isn't empty: its current text, and *Keep* (default) or *Replace*. Pictures count as content and are shown as "[picture]".

   Cancel changes nothing.
4. **Apply** inside one Word `UndoRecord`, with screen updating off and a progress indicator.
5. **Show a summary:** paragraphs per role, what happened to headers and footers, and anything skipped.

Track Changes and screen updating are restored whether Apply succeeds or fails. Existing tracked changes are neither accepted nor rejected. Apply never saves the document itself.

### Role detection

The first matching rule wins.

| # | Condition | Role |
|---|---|---|
| 1 | Table of contents, caption, Subtitle or Heading 4–9 style | None; left alone |
| 2 | Footnote or endnote | Footnote |
| 3 | Automatic number in patent form, such as `[0001]` | Body |
| 4 | Title, Heading 1–3, quote or list style, or a custom style based on one | That role |
| 5 | Outline level 1–3 set on the paragraph | Heading 1–3 |
| 6 | Inside a table | Table text |
| 7 | Any other automatic number or bullet | List |
| 8 | Left and right indents both at least 0.4" | Block quote |
| 9 | *Cue:* the first non-empty paragraph, centered, at most 20 words, no closing period, and bold or all caps | Title |
| 10 | *Cue:* at most 12 words, all caps, not ending in a period, comma or semicolon | Heading 1 |
| 11 | *Cue:* at most 12 words, entirely bold, not ending in a period, comma or semicolon | Heading 2 |
| 12 | Anything else | Body |

- Rule 3 comes before rule 4 because Word often gives automatically numbered paragraphs a list style.
- Rules 9–11 run only when `detectUnstyledHeadings` is on. It is off for letters, where lines such as "VIA EMAIL" would otherwise become headings.
- Rules 10 and 11 need at least one word of three or more letters.
- Underlining is never a cue, because it marks added text in claim amendments.

### Styles

| Role | Word style |
|---|---|
| Title, Heading 1–3 | Title, Heading 1–3 |
| Body | Normal |
| Block quote | Block Text |
| List | List Paragraph |
| Footnote | Footnote Text and Endnote Text |
| Table text | `LL Table Text`, a new style based on Normal |

- Built-in styles are found by Word's built-in identifiers, not by name, so non-English Word works.
- A role with every setting on *Don't change* is skipped: its paragraphs keep their styles.
- **Numbering from a style.** If a paragraph's numbering comes from its current style, it keeps that style, and the role's settings are applied to that style instead. Changing the style would remove the numbers.
- **Styles based on Normal.** Most Word styles inherit from Normal, so changing Normal would also change headers, captions, skipped roles and other text that should be left alone. Before changing it, the applier records the current values of the in-use styles that inherit from it and then sets those values on them explicitly.

### What is cleared and what is kept

Only properties the role sets are cleared from a paragraph's manual formatting. *Don't change* properties keep their current appearance.

**Always kept:**
- the text itself, fields, bookmarks, comments, hyperlinks, images and equations;
- underlining, strikethrough, superscript, subscript and highlighting, even when they cover a whole paragraph. In USPTO responses, underlining and strikethrough show claim amendments;
- bold and italics, with one exception: in Title and Heading paragraphs, bold or italics covering the whole paragraph follow the role's setting;
- symbol fonts (such as Symbol and Wingdings), because changing the font would change the characters;
- list numbering.

Word can drop character formatting when a style is applied to a paragraph that is mostly bold or underlined. The applier therefore records this formatting before changing a style and restores it afterward.

### Page setup, headers and footers

- Page settings apply to every section. In a document with several sections, landscape sections stay landscape.
- The starting number applies to the first section, and later sections continue from it.
- Different first page applies to the first section only.
- **Turning on Different first page:** the document's existing header and footer are first copied to any first-page area set to *Leave as is*. Otherwise letterhead would disappear from page one.
- If the document uses different odd and even pages, replacement content goes on both.
- If the user keeps an existing header or footer, the format's page number for that area isn't added either, and the summary says so.

### Failure and Undo

- If a step fails, the applier closes the undo record, undoes it and reports the error. If that undo also fails, the message tells the user to close the document without saving.
- After a successful Apply, one Undo reverses all the formatting. The hidden marker described under "Changes to Scan" may remain. Its only effect is that Scan asks about fonts when it didn't need to.

**This depends on Word undoing style, page and header changes together.** The first build step is a short trial to confirm it. If Word doesn't do so reliably, work stops and the failure design is revisited with the user.

## Changes to Scan

1. **Fonts.** After a successful Apply, the document gets a document variable, `LLDocxFormatted` = `1`. It holds no format, client or user name. When Scan's font check is on and the marker is present, Scan asks "This document was formatted with LL-Docx. Keep its fonts?" *Yes* (default) skips changes to font name, size and color. *No* behaves as today. Highlighting and background are cleared either way, as today.
2. **Page size.** Scan now accepts Letter and A4. Today it flags everything except A4, although its message says "exceeds Letter or A4".

Scan is otherwise unchanged.

## Organization formats: starting values

These are drafts for lozaip.com to review before release. All use Letter paper, portrait and 1" margins. Every role uses black Times New Roman 12 pt, except roles marked *Don't change*. Indents and anything not listed are *Don't change*.

| | US Patent Application | USPTO Response | Letter | Memo |
|---|---|---|---|---|
| Body and List spacing | Double | 1.5 | Single, 12 pt after | Single, 12 pt after |
| Body alignment | Left | Left | Left | Left |
| Title | Centered, bold | Centered, bold | Don't change | Centered, bold |
| Headings 1–3 | Bold, left, keep with next | Bold, left, keep with next | Don't change | Bold, left, keep with next |
| Block quote, Footnote, Table text | Single | Single | Single | Single |
| Header | Leave as is | Replace. Left: `Application No. {field:Application No.}`. Right: `Docket No. {field:Docket No.}` | Replace. Left: `{field:Recipient}`. Center: `{date}`. Right: `Page {page}` | Leave as is |
| Footer | Replace. Page number centered, starting at 1 | Replace. Center: `Page {page} of {pages}` | Leave as is | Replace. Page number centered |
| Different first page | Don't change | Don't change | On; first-page areas left as is | Don't change |
| Detect unstyled headings | On | On | Off | On |

The patent application values are intended to satisfy 37 CFR 1.52 on paper size, margins, line spacing, font and page numbering, and should be checked against the current rule during review. The tool does not check compliance. It also doesn't put the claims or the abstract on separate pages, because patent-section rules are out of scope.

## Installer

- Add `LLDOCX.Formatting.dll`, `System.Text.Json` and its dependencies, with any binding redirects the add-in needs.
- Add the `Formats` folder with the four organization formats, and increase the product version.
- An upgrade replaces the organization formats. Neither upgrading nor uninstalling touches personal formats.

## Error handling

| Situation | Behavior |
|---|---|
| Organization folder missing | Show My formats only; Manage formats reports the problem |
| Personal folder missing | Create it on the first save |
| A format file is unreadable | Skip it and list it in Manage formats |
| Saving fails (disk full, no access) | Show the error and keep the editor open with the user's changes |
| The chosen format was deleted since the menu opened | Message; nothing changes |
| The format's font isn't installed | Apply it anyway, and name the font in the summary |
| Margins don't fit the document's paper | Stop before changing anything |
| A step fails during Apply | Undo and report, as described above |

## Testing

**Automated (LLDOCX.Formatting.Tests)**
- Round trip of a full format and of one with every setting on *Don't change*
- Damaged files, newer schema versions, duplicate IDs, missing folders and interrupted saves
- Copy creates an independent format, and organization formats can't be saved or deleted
- Every validation rule
- Every role detection rule and their order, including `[0001]` paragraphs with a list style, underlined claims, "VIA EMAIL" with detection off, and lines at the word limits
- Every bundled organization format loads without errors

**Manual, in Word.** The add-in can't be built on the current development machine, which has only Visual Studio Build Tools. The Undo trial and this checklist need Visual Studio 2022 with the Office development workload.
- One Undo restores styles, page setup, headers and text
- A forced failure partway restores the document
- Track Changes on, both choices, and a document with existing tracked changes
- Claim amendments: whole paragraphs and single words, underlined and struck through
- Mostly bold or mostly underlined paragraphs keep their formatting
- Numbered headings, automatically numbered claims and `[0001]` paragraphs keep their numbers
- Footnotes, tables, equations, symbols and images
- Several sections, including landscape; odd and even pages; linked headers
- Letterhead kept on page one by the Letter format
- Header with text and a picture: Keep and Replace
- Read-only, protected, final and Protected View documents
- Scan after Apply, both answers, and Scan on Letter and A4 documents
- A 100-page document finishes within 60 seconds
- Install, upgrade and uninstall, with personal formats surviving

## Out of scope

- Detecting document type, or applying a format when a document opens
- Patent-section rules, such as claims on a new page or adding paragraph numbers
- Formatting only a selection, and text in text boxes
- Central sharing of personal formats, or import and export commands
- Live preview
- Checking compliance with USPTO or court rules
- Word for Mac and Word on the web
