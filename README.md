# Split Documents into Page Chunks for RAG Pipelines in C#

[![Product Page](https://img.shields.io/badge/Product%20Page-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.com/merger/net/) 
[![Docs](https://img.shields.io/badge/Docs-2865E0?style=for-the-badge&logo=Hugo&logoColor=white)](https://docs.groupdocs.com/merger/net/) 
[![Blog](https://img.shields.io/badge/Blog-2865E0?style=for-the-badge&logo=WordPress&logoColor=white)](https://blog.groupdocs.com/categories/groupdocs.merger-product-family/) 
[![Free Support](https://img.shields.io/badge/Free%20Support-2865E0?style=for-the-badge&logo=Discourse&logoColor=white)](https://forum.groupdocs.com/c/merger/) 
[![Temporary License](https://img.shields.io/badge/Temporary%20License-2865E0?style=for-the-badge&logo=rocket&logoColor=white)](https://purchase.groupdocs.com/temporary-license)

## Overview

`split-documents-into-page-chunks-for-rag-dotnet` is a runnable .NET console project that cuts Word and PowerPoint files into page-level chunks for retrieval-augmented generation (RAG) ingestion, using GroupDocs.Merger for .NET 26.11. It reads a page count with `GetDocumentInfo`, cuts a document with `Split` in `SplitMode.Interval` or `SplitMode.Pages`, and keeps only the pages one question needs with `ExtractPages`. It is written for C# developers whose RAG pipelines or AI tools accept a limited number of pages or a limited upload size per document.

### When should I split by pages instead of by text length?

Split by pages when a tool limits uploads per page count, or when you want every chunk to stay a real DOCX or PPTX file that you can open, cite and show to a user. A page chunk keeps its source format and its layout, and an answer can point at a page number. Text-length chunking remains a separate step you can still run on each page afterwards.

## Technology Stack

- **Platform**: .NET 8.0 (`net8.0` console application)
- **Product**: GroupDocs.Merger for .NET 26.11.0
- **Language**: C# with implicit usings and nullable reference types enabled
- **Input formats**: DOCX and PPTX, written back in their own format

## Problem Statement

Developers who feed documents to a RAG pipeline often face a hard budget: an ingestion service, an AI tool or an upload form accepts only so many pages per file. A 15-page spare-parts catalogue with 420 table rows does not fit a 4-page budget, and a 6-slide deck does not fit a 2-slide one. Cutting the file by hand does not scale, and cutting it by character count discards the page numbers that make an answer easy to check.

Pages are also harder to find in a Word file than they look. A DOCX stores paragraphs and tables, and the page boundaries exist only once the layout is calculated. The [26.11 release notes](https://releases.groupdocs.com/merger/net/release-notes/2026/groupdocs-merger-for-net-26-11-release-notes/) cover how GroupDocs.Merger now takes Word pages from the real layout, tables that span pages included, and what the earlier behaviour was.

## Solution Overview

GroupDocs.Merger for .NET addresses this with a small page API that reads and writes DOCX and PPTX in their own format. Key technical features include:

- **`GetDocumentInfo().PageCount`**: reads the page or slide count before any cut, so the chunk plan is calculated from the real document.
- **`SplitMode.Interval`**: cuts at the page numbers you list and writes the parts as numbered chunk files.
- **`SplitMode.Pages`**: the default mode writes one file per listed page.
- **`ExtractPages`**: keeps only the pages that answer one question and drops the rest.
- **One API for Word and PowerPoint**: the same `SplitOptions` call cuts a catalogue, a handbook and a slide deck.

## Prerequisites

Before running these examples, ensure you have:

- **Runtime** – .NET 8 SDK or later
- **Package** – GroupDocs.Merger for .NET 26.11.0, restored from NuGet by the project file
- **Licence** – a temporary or full licence file; without one the library runs in evaluation mode and evaluation limits apply, so it reads only the first pages of a document
- **Input files** – the three documents in `resources/`: `parts-catalogue.docx`, `handbook.docx` and `deck.pptx`

## Getting Started

### Installation

**Using the .NET CLI:**

```bash
dotnet add package GroupDocs.Merger --version 26.11.0
```

**Manual Installation:**

Download the package from [GroupDocs.Merger on NuGet](https://www.nuget.org/packages/GroupDocs.Merger/) and reference the DLL from your project. The sample project in this repository already contains the `PackageReference`, so `dotnet run` restores everything.

### Configuration

1. Request a temporary licence from the Temporary License badge above, or use your full licence.
2. Set `licensePath` in `ApplyLicense` in `Program.cs` to the path of your `.lic` file. The sample prints `[license] applied` when the file is found and a line naming evaluation mode when it is not.
3. Keep the `resources` folder beside the project; the project file copies it to the build output. Results are written to an `output` folder.

## Repository Structure

```
split-documents-into-page-chunks-for-rag-dotnet/
│
├── PageChunksForRag.csproj
├── Program.cs
└── resources/
    ├── deck.pptx
    ├── handbook.docx
    └── parts-catalogue.docx
```

### File Descriptions

- **PageChunksForRag.csproj** – net8.0 console project that references GroupDocs.Merger 26.11.0 and copies `resources` to the output folder.
- **Program.cs** – holds the three documented methods below, a licence helper and the `Main` that runs four scenarios and prints the result of each.
- **resources/parts-catalogue.docx** – a 15-page spare-parts catalogue with 420 table rows and repeated table header rows.
- **resources/handbook.docx** – the 10-page Word sample file from the GroupDocs.Merger examples.
- **resources/deck.pptx** – the 6-slide PowerPoint sample file from the GroupDocs.Merger examples.

## Code Implementation

### Implementation: Split a Document into Page-Budget Chunks

The method reads the page count with `GetDocumentInfo` and passes the first page of every chunk after the first to `SplitOptions` with `SplitMode.Interval`. A document that already fits the budget is saved as one chunk instead.

```csharp
private static int SplitIntoPageBudget(string sourcePath, int maxPages,
    string outputPattern)
{
    using var merger = new Merger(sourcePath);
    var info = merger.GetDocumentInfo();
    Console.WriteLine($"   pages in {Path.GetFileName(sourcePath)}: {info.PageCount}");

    int[] chunkStarts = Enumerable.Range(1, (info.PageCount - 1) / maxPages)
        .Select(chunk => chunk * maxPages + 1)
        .ToArray();
    if (chunkStarts.Length == 0)
    {
        string extension = info.Type.Extension.TrimStart('.');
        merger.Save(string.Format(outputPattern, 0, extension));
        return 1;
    }

    merger.Split(new SplitOptions(outputPattern, chunkStarts, SplitMode.Interval));
    Console.WriteLine($"   chunks start at pages: {string.Join(", ", chunkStarts)}");
    return chunkStarts.Length + 1;
}
```

#### Technical Details

`chunkStarts` holds the first page of every chunk after the first, and `SplitMode.Interval` cuts at exactly those pages. In the output pattern `{0}` is the chunk index and `{1}` the file extension. The catalogue run with a budget of 4 pages printed the starts 5, 9 and 13 and wrote `catalogue-chunk_0.docx` to `catalogue-chunk_3.docx`; the same method wrote three PPTX files from the 6-slide deck with a budget of 2.

**Key Components:**
- `Merger.GetDocumentInfo()`: returns the page count and the file type of the loaded document.
- `SplitOptions` with `SplitMode.Interval`: every listed number starts a new part.
- `Merger.Save`: writes the whole document as the single chunk when it fits the budget.

**Parameters:**
- `sourcePath`: the DOCX or PPTX to cut.
- `maxPages`: the page budget of one chunk.
- `outputPattern`: the output path format with `{0}` for the chunk index and `{1}` for the extension.

**Output:** the number of chunks written, 4 for the catalogue and 3 for the deck.

---

### Implementation: Split a Document into One File per Page

Page-level retrieval needs a file for every page. The method lists every page number and lets the default `SplitMode.Pages` write each one to its own file.

```csharp
private static int SplitIntoSinglePages(string sourcePath, string outputPattern)
{
    using var merger = new Merger(sourcePath);
    int pageCount = merger.GetDocumentInfo().PageCount;
    int[] everyPage = Enumerable.Range(1, pageCount).ToArray();

    merger.Split(new SplitOptions(outputPattern, everyPage));
    return everyPage.Length;
}
```

#### Technical Details

`SplitOptions` without a mode argument uses `SplitMode.Pages`, which writes one file per listed page. Because the files are named by page number, the 10-page handbook becomes `handbook-page_1.docx` to `handbook-page_10.docx`, and a file name tells you which page it came from. Since 26.11 the pages of a Word document come from its real layout, so a table that runs across pages is cut where Word breaks the page.

**Key Components:**
- `SplitOptions(outputPattern, everyPage)`: the constructor that defaults to `SplitMode.Pages`.
- `Enumerable.Range(1, pageCount)`: builds the list of every page number.

**Parameters:**
- `sourcePath`: the document to cut.
- `outputPattern`: the output path format, here `output/handbook-page_{0}.{1}`.

**Output:** the number of files written, 10 for the handbook.

---

### Implementation: Extract the Pages That Answer One Question

When retrieval already knows which pages matter, the model needs only those. The method keeps the listed pages, drops the rest and reopens the result to report its page count.

```csharp
private static int ExtractPagesForQuestion(string sourcePath, int[] pageNumbers,
    string outputPath)
{
    using (var merger = new Merger(sourcePath))
    {
        merger.ExtractPages(new ExtractOptions(pageNumbers));
        merger.Save(outputPath);
    }

    using var extract = new Merger(outputPath);
    return extract.GetDocumentInfo().PageCount;
}
```

#### Technical Details

`ExtractPages` followed by `Save` writes the result in the source format, so a retrieval step can hand a short, focused DOCX to the model instead of the whole document. With the page numbers 6 and 7 the catalogue extract has 2 pages. Reopening the saved file is a cheap check that the extract holds what you asked for.

**Key Components:**
- `ExtractOptions(pageNumbers)`: lists the pages to keep.
- `Merger.ExtractPages`: removes every page that is not listed.

**Parameters:**
- `sourcePath`: the document to read.
- `pageNumbers`: the 1-based page numbers to keep.
- `outputPath`: where the extract is saved.

**Output:** the page count of the extract, 2 for pages 6 and 7.

## Best Practices

When implementing page chunking for RAG ingestion, consider these best practices:

- **Read the page count first**: plan chunks from `GetDocumentInfo().PageCount` instead of a constant, because documents differ in length.
- **List chunk starts, not lengths**: pass the first page of each new part to `SplitMode.Interval`.
- **Keep a short document whole**: a file that already fits the budget is saved as one chunk instead of being split.
- **Check the result**: count the written files and open an extract with `GetDocumentInfo`, as the sample does, before the files enter an index.

When we ran the sample with a licence, the four 4-page chunks of the catalogue held all 420 rows, each row exactly once and in order.

Next step: set `licensePath`, run `dotnet run`, and compare the printed chunk counts with your own page budget.

## Additional Resources

For more in-depth information about splitting documents into page chunks for RAG pipelines, explore these technical resources:

* **Split Word and PowerPoint Files into Page Chunks for RAG in C#** – the step-by-step use case guide in the GroupDocs.Merger for .NET documentation: [Read the article →](https://docs.groupdocs.com/merger/net/getting-started/use-cases/split-documents-into-page-chunks-for-rag/)

* **Page Chunks for RAG Ingestion: Splitting Word and PowerPoint with GroupDocs.Merger for .NET** – the in-depth blog article about this project: [Read the article →](https://blog.groupdocs.com/merger/split-documents-into-page-chunks-for-rag-net/)

* **Split a Document with GroupDocs.Merger for .NET** – split options, page numbers and split modes in the documentation: [Read the article →](https://docs.groupdocs.com/merger/net/split-document/)

* **Extract Pages with GroupDocs.Merger for .NET** – keep selected pages of a document: [Read the article →](https://docs.groupdocs.com/merger/net/extract-pages/)

## Keywords

`GroupDocs.Merger`, `.NET`, `C#`, `split documents for RAG`, `page chunks`, `chunk Word documents`, `split PowerPoint slides`, `SplitMode.Interval`, `GetDocumentInfo`, `extract pages`, `RAG ingestion`, `LLM upload limits`, `DOCX`, `PPTX`, `retrieval-augmented generation`, `SplitOptions`, `ExtractOptions`, `document chunking`, `page-level chunks`

## Support

For technical support, visit:
- [Free Support Forum](https://forum.groupdocs.com/c/merger/)
- [Product Documentation](https://docs.groupdocs.com/merger/net/)
- [Get Temporary License](https://purchase.groupdocs.com/temporary-license)
