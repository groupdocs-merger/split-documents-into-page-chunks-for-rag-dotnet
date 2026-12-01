// Topic: Split Word documents and PowerPoint decks into page chunks for RAG pipelines.
// Uses GroupDocs.Merger for .NET 26.11: GetDocumentInfo, Split with SplitMode.Interval and
// SplitMode.Pages, and ExtractPages.

using GroupDocs.Merger;
using GroupDocs.Merger.Domain.Options;

namespace Demo.PageChunks;

internal static class Program
{
    private const string InputFolder = "resources";
    private const string ResultFolder = "output";

    private static readonly string Catalogue =
        Path.Combine(InputFolder, "parts-catalogue.docx");
    private static readonly string Handbook = Path.Combine(InputFolder, "handbook.docx");
    private static readonly string Deck = Path.Combine(InputFolder, "deck.pptx");

    private static int Main()
    {
        Directory.CreateDirectory(ResultFolder);
        ApplyLicense();

        foreach (string input in new[] { Catalogue, Handbook, Deck })
        {
            if (!File.Exists(input))
            {
                Console.Error.WriteLine($"Missing input: {Path.GetFullPath(input)}");
                return 1;
            }
        }

        Console.WriteLine("1. Catalogue with long tables split into chunks of 4 pages:");
        int catalogueChunks = SplitIntoPageBudget(
            Catalogue, 4, ResultPath("catalogue-chunk_{0}.{1}"));
        Console.WriteLine($"   chunks: {catalogueChunks}");

        Console.WriteLine("2. Presentation split into chunks of 2 slides:");
        int deckChunks = SplitIntoPageBudget(Deck, 2, ResultPath("deck-chunk_{0}.{1}"));
        Console.WriteLine($"   chunks: {deckChunks}");

        Console.WriteLine("3. Handbook split into one file per page:");
        int handbookPages = SplitIntoSinglePages(
            Handbook, ResultPath("handbook-page_{0}.{1}"));
        Console.WriteLine($"   files: {handbookPages}");

        Console.WriteLine("4. Pages 6 and 7 of the catalogue extracted for one question:");
        int extracted = ExtractPagesForQuestion(
            Catalogue, new[] { 6, 7 }, ResultPath("catalogue-pages-6-7.docx"));
        Console.WriteLine($"   pages in the extract: {extracted}");

        Console.WriteLine($"Output folder: {Path.GetFullPath(ResultFolder)}");
        bool asExpected = catalogueChunks > 0 && deckChunks > 0 && handbookPages > 0
            && extracted > 0;
        return asExpected ? 0 : 2;
    }

    private static string ResultPath(string fileName) =>
        Path.Combine(ResultFolder, fileName);

    private static void ApplyLicense()
    {
        // Point this at your .lic file to remove evaluation limits.
        // Get a free temporary licence: https://purchase.groupdocs.com/temporary-license
        const string licensePath = "REPLACE_WITH_YOUR_LICENSE_PATH";
        if (File.Exists(licensePath))
        {
            new License().SetLicense(licensePath);
            Console.WriteLine("[license] applied");
        }
        else
        {
            Console.WriteLine("[license] no licence set - running in evaluation mode");
        }
    }

    /// <summary>
    /// Splits a document into chunks of at most maxPages pages each.
    /// </summary>
    /// <remarks>
    /// GetDocumentInfo reports the page count. The first page of every chunk after the
    /// first is passed to SplitOptions with SplitMode.Interval, so the numbers 5, 9 and 13
    /// cut a 15-page document into pages 1-4, 5-8, 9-12 and 13-15. In the output pattern
    /// {0} is the chunk index and {1} the file extension. A document that already fits the
    /// budget is saved as one chunk. Returns the number of chunks written.
    /// </remarks>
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

    /// <summary>
    /// Splits a document into one file per page for page-level retrieval.
    /// </summary>
    /// <remarks>
    /// SplitOptions with a list of page numbers and the default SplitMode.Pages writes
    /// every listed page to a file of its own. Since version 26.11 the pages of a Word
    /// document are taken from its real layout, so a table that runs across pages is cut
    /// where Word breaks the page. Returns the number of files written.
    /// </remarks>
    private static int SplitIntoSinglePages(string sourcePath, string outputPattern)
    {
        using var merger = new Merger(sourcePath);
        int pageCount = merger.GetDocumentInfo().PageCount;
        int[] everyPage = Enumerable.Range(1, pageCount).ToArray();

        merger.Split(new SplitOptions(outputPattern, everyPage));
        return everyPage.Length;
    }

    /// <summary>
    /// Extracts only the pages that answer one question into a new document.
    /// </summary>
    /// <remarks>
    /// ExtractPages keeps the listed pages and drops the rest; Save writes the result in
    /// the source format, so a retrieval step can pass a short, focused file to the model
    /// instead of the whole document. Returns the page count of the extracted document.
    /// </remarks>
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
}
