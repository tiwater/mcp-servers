using System.IO.Packaging;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Dockit.Docx;

// Read-only source access. A broken preview must never cause a rewrite of
// the upload, a substitute picture, or repair of an unrelated missing part.
internal static class DocxSource
{
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace R = Relationships;
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace O = "urn:schemas-microsoft-com:office:office";
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    public static WordprocessingDocument Open(string path) => Open(path, out _);

    public static WordprocessingDocument Open(string path, out int missingPreviews)
    {
        missingPreviews = 0;
        WordprocessingDocument? document = null;
        try
        {
            document = WordprocessingDocument.Open(path, false);
            _ = document.MainDocumentPart?.Document; // force lazy relationship loading
            return document;
        }
        catch (InvalidOperationException)
        {
            document?.Dispose();
            var buffer = new MemoryStream();
            using (var input = File.OpenRead(path)) input.CopyTo(buffer);
            buffer.Position = 0;
            using (var package = Package.Open(buffer, FileMode.Open, FileAccess.ReadWrite))
            {
                var main = package.GetRelationshipsByType(Relationships + "/officeDocument").SingleOrDefault();
                if (main is null || main.TargetMode != TargetMode.Internal) throw;
                var uri = PackUriHelper.ResolvePartUri(main.SourceUri, main.TargetUri);
                if (!package.PartExists(uri)) throw;
                var part = package.GetPart(uri);
                if (!RemoveBrokenPreviewRelationships(package, part, out missingPreviews)) throw;
            }
            buffer.Position = 0;
            return WordprocessingDocument.Open(buffer, false);
        }
        catch
        {
            document?.Dispose();
            throw;
        }
    }

    private static bool RemoveBrokenPreviewRelationships(Package package, PackagePart part, out int count)
    {
        var broken = part.GetRelationshipsByType(Relationships + "/image")
            .Where(rel => rel.TargetMode == TargetMode.Internal &&
                !package.PartExists(PackUriHelper.ResolvePartUri(part.Uri, rel.TargetUri))).ToArray();
        count = 0;
        if (broken.Length == 0) return false;
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var xml = XDocument.Load(stream);
        foreach (var rel in broken)
        {
            var uses = xml.Descendants().Attributes()
                .Where(a => a.Name.Namespace == R && a.Value == rel.Id).ToArray();
            if (uses.Any(a => !IsEmbeddedPreview(a, package, part)))
                throw new InvalidDataException("docx-missing-image-part");
            // Keep all original markup, including image references. Native
            // copy preflight must still reject selecting an unresolved image.
            part.DeleteRelationship(rel.Id);
            count += uses.Length;
        }
        return true;
    }

    private static bool IsEmbeddedPreview(XAttribute reference, Package package, PackagePart part)
    {
        if (reference.Name != R + "id" || reference.Parent?.Name != V + "imagedata") return false;
        var shape = reference.Parent.Parent;
        if (shape?.Name != V + "shape" || shape.Parent?.Name != W + "object") return false;
        var shapeId = (string?)shape.Attribute("id");
        if (string.IsNullOrEmpty(shapeId)) return false;
        var objects = shape.Parent.Elements(O + "OLEObject")
            .Where(obj => (string?)obj.Attribute("ShapeID") == shapeId && (string?)obj.Attribute("Type") == "Embed").ToArray();
        if (objects.Length != 1 || (string?)objects[0].Attribute(R + "id") is not string id || !part.RelationshipExists(id)) return false;
        var rel = part.GetRelationship(id);
        if (rel.TargetMode != TargetMode.Internal || rel.RelationshipType != Relationships + "/oleObject") return false;
        var target = PackUriHelper.ResolvePartUri(part.Uri, rel.TargetUri);
        if (!package.PartExists(target)) return false;
        using var content = package.GetPart(target).GetStream(FileMode.Open, FileAccess.Read);
        return content.ReadByte() != -1;
    }
}
