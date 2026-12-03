using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using MetaCleaner.Core;

namespace MetaCleaner.Tests;

/// <summary>Минимальные документы Word и PowerPoint в памяти для проверки правки текста.</summary>
static class Docs
{
    public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    const string WNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                       "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    /// <summary>Абзац Word из одного прогона; font — шрифт прогона (для проверки кода).</summary>
    public static string WPara(string text, string? font = null, string? style = null)
    {
        var pPr = style == null ? "" : $"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>";
        var rPr = font == null ? "" : $"<w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/></w:rPr>";
        return $"<w:p>{pPr}<w:r>{rPr}<w:t xml:space=\"preserve\">{Esc(text)}</w:t></w:r></w:p>";
    }

    public static string Esc(string s) => s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    public static OoxmlPackage Word(params string[] paragraphsXml)
    {
        var body = string.Concat(paragraphsXml);
        var files = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
                "</Types>",
            ["_rels/.rels"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                "</Relationships>",
            ["word/_rels/document.xml.rels"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "</Relationships>",
            // идентификаторы как в русском Word: «1», «a3», «a4»
            ["word/styles.xml"] =
                $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:styles {WNs}>" +
                "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"1\"><w:name w:val=\"heading 1\"/></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"2\"><w:name w:val=\"heading 2\"/></w:style>" +
                "<w:style w:type=\"character\" w:styleId=\"a3\"><w:name w:val=\"Hyperlink\"/></w:style>" +
                "<w:style w:type=\"table\" w:styleId=\"a4\"><w:name w:val=\"Table Grid\"/></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"HTML\"><w:name w:val=\"HTML Preformatted\"/></w:style>" +
                "</w:styles>",
            ["word/document.xml"] =
                $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document {WNs}><w:body>{body}" +
                "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"850\" w:bottom=\"1134\" w:left=\"1701\"/></w:sectPr>" +
                "</w:body></w:document>",
        };
        return Pack(files);
    }

    public static OoxmlPackage Slide(params string[] paragraphs)
    {
        var paras = string.Concat(paragraphs.Select(t => $"<a:p><a:r><a:rPr lang=\"ru-RU\" dirty=\"0\"/><a:t>{Esc(t)}</a:t></a:r></a:p>"));
        var files = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "</Types>",
            ["_rels/.rels"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>",
            ["ppt/slides/_rels/slide1.xml.rels"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout2.xml\"/>" +
                "</Relationships>",
            ["ppt/slides/slide1.xml"] =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<p:sld xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"><p:cSld><p:spTree>" +
                "<p:sp><p:txBody><a:bodyPr/><a:lstStyle/>" + paras + "</p:txBody></p:sp>" +
                "</p:spTree></p:cSld></p:sld>",
        };
        return Pack(files);
    }

    static OoxmlPackage Pack(Dictionary<string, string> files)
    {
        using var ms = new MemoryStream();
        using (var z = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
            foreach (var (name, text) in files)
            {
                using var s = z.CreateEntry(name).Open();
                s.Write(Encoding.UTF8.GetBytes(text));
            }
        return OoxmlPackage.Load(ms.ToArray());
    }

    public static XDocument Body(OoxmlPackage p) => p.Xml("word/document.xml")!;
    public static XDocument SlideXml(OoxmlPackage p) => p.Xml("ppt/slides/slide1.xml")!;

    public static List<string> WordParagraphs(OoxmlPackage p) =>
        Body(p).Descendants(W + "body").Single().Elements(W + "p")
            .Select(x => string.Concat(x.Descendants(W + "t").Select(t => t.Value))).Where(s => s != "").ToList();

    public static TextFixReport Fix(OoxmlPackage p, DocKind kind, TextFixOptions o)
    {
        var rep = new TextFixReport();
        TextFixer.Apply(p, kind, new DocProps(), o, rep);
        // результат должен оставаться корректным пакетом
        OoxmlPackage.Validate(p.ToBytes(true));
        return rep;
    }

    public static TextFixOptions Markdown => new() { RemoveMarkdown = true };
    public static TextFixOptions Chat => new() { RemoveChatPhrases = true };
}
