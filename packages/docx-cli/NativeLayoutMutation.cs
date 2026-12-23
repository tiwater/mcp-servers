using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace Dockit.Docx;

public static class NativeLayoutMutation
{
    public const string Command = "docx_set_layout";

    [JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
    public sealed record Change(DocxObjectAddress Target, string? Alignment = null, string? Color = null,
        int? HorizontalInsetChars = null, bool? AutoHeight = null, bool? BottomBorder = null,
        bool? RepeatHeader = null);
    public sealed record Request(string Input, IReadOnlyList<Change> Changes, string Output, string ReceiptOutput);

    public static int Run(string[] args)
    {
        if (args.Length != 1) throw new InvalidOperationException($"{Command} requires <request.json>");
        var request = JsonSerializer.Deserialize<Request>(File.ReadAllText(args[0]), Json.Options)
            ?? throw new InvalidOperationException("layout-request-invalid");
        Apply(request);
        Console.WriteLine(JsonSerializer.Serialize(new {
            tool = Command, receipt = NativeMutationSupport.Describe(request.ReceiptOutput),
            output = NativeMutationSupport.Describe(request.Output),
            summary = new { pass = true, operationCount = request.Changes.Count, appliedCount = request.Changes.Count }
        }, Json.CamelCaseOptions));
        return 0;
    }

    public static void Apply(Request request)
    {
        if (request.Changes.Count == 0 || request.Changes.DistinctBy(c => c.Target).Count() != request.Changes.Count)
            throw new InvalidOperationException("empty-or-duplicate-layout-targets");
        using var paths = NativeMutationSupport.Paths(request.Input, request.Output, request.ReceiptOutput);
        var resolved = Observation.ResolveAddresses(paths.Input, request.Changes.Select(c => c.Target).ToArray(), "changes.target");
        IReadOnlyDictionary<string, int> baseline;
        using (var input = WordprocessingDocument.Open(paths.Input, false))
            baseline = NativeMutationSupport.ValidationIssueCounts(input);
        var temp = paths.Output + ".tmp-" + Guid.NewGuid().ToString("N");
        try
        {
            Tiwater.Office.WritableFileCopy.Copy(paths.Input, temp);
            using (var output = WordprocessingDocument.Open(temp, true))
            {
                foreach (var (item, change) in resolved.Zip(request.Changes))
                {
                    var target = Observation.ResolveNativePath(output, item.StoryPart, item.NativePath);
                    Set(target, change);
                }
                output.Save();
                NativeMutationSupport.RejectAddedValidationIssues(output, baseline);
            }
            using (var saved = WordprocessingDocument.Open(temp, false))
                foreach (var (item, change) in resolved.Zip(request.Changes))
                {
                    var target = Observation.ResolveNativePath(saved, item.StoryPart, item.NativePath);
                    if (!Matches(target, change)) throw new InvalidOperationException($"layout-readback-mismatch:{item.NativePath}");
                }
            NativeMutationSupport.Commit(temp, paths);
            File.WriteAllText(paths.Receipt, JsonSerializer.Serialize(new {
                schema = "tiwater.docx-set-layout-receipt/v1", provider = "tiwater.docx.cli",
                toolVersion = RuntimeIdentity.Version, changes = request.Changes, output = paths.Output
            }, Json.CamelCaseOptions));
        }
        catch
        {
            NativeMutationSupport.CleanupFailure(temp, paths);
            throw;
        }
    }

    private static JustificationValues Alignment(string name) => name switch
    {
        "left" => JustificationValues.Left, "center" => JustificationValues.Center,
        "right" => JustificationValues.Right, _ => throw new InvalidOperationException("layout-alignment-invalid")
    };

    private static IEnumerable<Run> Runs(Paragraph p) =>
        p.Descendants<Run>().Where(r => r.Ancestors<Paragraph>().First() == p);

    private static void Set(OpenXmlElement target, Change c)
    {
        bool paragraph = c.Alignment != null || c.Color != null || c.HorizontalInsetChars != null;
        bool row = c.AutoHeight == true || c.RepeatHeader == true;
        if (paragraph != (target is Paragraph) || row != (target is TableRow) ||
            (c.BottomBorder == true) != (target is TableCell) || (!paragraph && !row && c.BottomBorder != true) ||
            c.AutoHeight == false || c.RepeatHeader == false || c.BottomBorder == false)
            throw new InvalidOperationException("layout-property-target-mismatch");
        if (target is Paragraph p)
        {
            var props = p.ParagraphProperties ?? p.PrependChild(new ParagraphProperties());
            if (c.Alignment != null) props.Justification = new Justification { Val = Alignment(c.Alignment) };
            if (c.HorizontalInsetChars is int inset)
            {
                if (inset is < -100 or > 1000) throw new InvalidOperationException("layout-inset-out-of-range");
                var indent = props.Indentation ??= new Indentation();
                indent.Left = indent.Right = null;
                indent.LeftChars = inset;
                indent.RightChars = inset;
            }
            if (c.Color is string color)
            {
                if (!Regex.IsMatch(color, @"\A[0-9A-Fa-f]{6}\z")) throw new InvalidOperationException("layout-color-invalid");
                foreach (var run in Runs(p))
                    (run.RunProperties ?? run.PrependChild(new RunProperties())).Color = new Color { Val = color };
            }
        }
        else if (target is TableRow tr)
        {
            var props = tr.TableRowProperties ?? tr.PrependChild(new TableRowProperties());
            if (c.AutoHeight == true) props.RemoveAllChildren<TableRowHeight>();
            if (c.RepeatHeader == true)
            {
                props.RemoveAllChildren<TableHeader>();
                props.AddChild(new TableHeader { Val = OnOffOnlyValues.On }, true);
            }
        }
        else if (target is TableCell cell)
        {
            var props = cell.TableCellProperties ?? cell.PrependChild(new TableCellProperties());
            var edges = props.TableCellBorders ??= new TableCellBorders();
            edges.BottomBorder = new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "000000" };
        }
    }

    private static bool Matches(OpenXmlElement target, Change c) => target switch
    {
        Paragraph p => (c.Alignment == null || p.ParagraphProperties?.Justification?.Val?.Value == Alignment(c.Alignment))
            && (c.Color == null || Runs(p).All(r => r.RunProperties?.Color?.Val?.Value == c.Color))
            && (c.HorizontalInsetChars == null || (p.ParagraphProperties?.Indentation?.LeftChars?.Value == c.HorizontalInsetChars
                && p.ParagraphProperties?.Indentation?.RightChars?.Value == c.HorizontalInsetChars)),
        TableRow row => (c.AutoHeight != true || row.TableRowProperties?.GetFirstChild<TableRowHeight>() == null)
            && (c.RepeatHeader != true || row.TableRowProperties?.GetFirstChild<TableHeader>()?.Val?.Value == OnOffOnlyValues.On),
        TableCell cell => cell.TableCellProperties?.TableCellBorders?.BottomBorder?.Val?.Value == BorderValues.Single,
        _ => false
    };
}
