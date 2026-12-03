using System.Text;
using System.Xml.Linq;
using MetaCleaner.Core;
using Xunit;
using static MetaCleaner.Tests.Docs;

namespace MetaCleaner.Tests;

public class ExtraPartsTests
{
    const string ChartXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:chart><c:title><c:tx><c:rich>" +
        "<a:bodyPr/><a:p><a:r><a:rPr lang=\"ru-RU\"/><a:t>Рост — по годам</a:t></a:r></a:p>" +
        "</c:rich></c:tx></c:title></c:chart></c:chartSpace>";

    const string SmartArtXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<dgm:dataModel xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><dgm:ptLst><dgm:pt modelId=\"1\"><dgm:t>" +
        "<a:bodyPr/><a:p><a:r><a:t>Шаг 1 — **анализ**</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>";

    static OoxmlPackage SlideWithExtras()
    {
        var p = Slide("Текст слайда — с тире");
        p.Set("ppt/charts/chart1.xml", Encoding.UTF8.GetBytes(ChartXml));
        p.Set("ppt/diagrams/data1.xml", Encoding.UTF8.GetBytes(SmartArtXml));
        return p;
    }

    static int DashFinding(OoxmlPackage p, DocKind kind)
    {
        var r = new InspectResult { Kind = kind };
        Inspector.Inspect(p, r);
        var f = r.Findings.FirstOrDefault(x => x.Message.StartsWith("Длинных тире"));
        return f == null ? 0 : int.Parse(f.Message.Split(':')[1].Trim().Split(' ', ',')[0]);
    }

    [Fact]
    public void ChartAndSmartArt_DashesAndMarkdownAreFixed()
    {
        var p = SlideWithExtras();
        Assert.Equal(3, DashFinding(p, DocKind.PowerPoint));

        Fix(p, DocKind.PowerPoint, new TextFixOptions { FixDashes = true, RemoveMarkdown = true });

        Assert.Contains("Рост – по годам", Encoding.UTF8.GetString(p.Get("ppt/charts/chart1.xml")!));
        var sm = p.Xml("ppt/diagrams/data1.xml")!;
        Assert.Equal("Шаг 1 – анализ", string.Concat(sm.Descendants(A + "t").Select(t => t.Value)));
        Assert.Equal("1", (string?)sm.Descendants(A + "r").Single(r => r.Element(A + "t")!.Value == "анализ").Element(A + "rPr")!.Attribute("b"));
        Assert.Equal(0, DashFinding(p, DocKind.PowerPoint)); // после чистки проверка молчит
    }

    [Fact]
    public void DashesInCode_AreNotCounted()
    {
        var p = Word(WPara("a — b", font: "Consolas"), WPara("текст — тире"));
        Assert.Equal(1, DashFinding(p, DocKind.Word));
        Fix(p, DocKind.Word, new TextFixOptions { FixDashes = true });
        Assert.Equal(0, DashFinding(p, DocKind.Word));
        Assert.Equal(new[] { "a — b", "текст – тире" }, WordParagraphs(p));
    }

    [Fact]
    public void ChatPhrases_InCharts_AreLeftAlone()
    {
        var p = SlideWithExtras();
        p.Set("ppt/charts/chart2.xml", Encoding.UTF8.GetBytes(ChartXml.Replace("Рост — по годам", "Надеюсь, это поможет")));
        Fix(p, DocKind.PowerPoint, Chat);
        Assert.Contains("Надеюсь, это поможет", Encoding.UTF8.GetString(p.Get("ppt/charts/chart2.xml")!));
    }
}

public class TracesTests
{
    static OoxmlPackage WordWithTraces()
    {
        var p = Word(WPara("Текст"));
        const string WNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                           "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        p.Set("word/settings.xml", Encoding.UTF8.GetBytes(
            $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:settings {WNs}>" +
            "<w:zoom w:percent=\"100\"/><w:attachedTemplate r:id=\"rId1\"/><w:defaultTabStop w:val=\"708\"/></w:settings>"));
        p.Set("word/_rels/settings.xml.rels", Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate\" " +
            "Target=\"file:///C:\\Users\\Ruslan\\AppData\\Roaming\\Microsoft\\Templates\\Normal.dotm\" TargetMode=\"External\"/>" +
            "</Relationships>"));

        // настройки печати: DEVMODE начинается с имени принтера в UTF-16
        var dev = new byte[200];
        Encoding.Unicode.GetBytes("HP LaserJet Kafedra").CopyTo(dev, 0);
        p.Set("word/printerSettings/printerSettings1.bin", dev);
        var doc = p.Xml("word/document.xml")!;
        var sect = doc.Descendants(W + "sectPr").Single();
        sect.Add(new XElement(W + "printerSettings", new XAttribute(R + "id", "rId9")));
        p.SetXml("word/document.xml", doc);
        var rels = p.Xml("word/_rels/document.xml.rels")!;
        rels.Root!.Add(new XElement(XName.Get("Relationship", OoxmlPackage.NsRel), new XAttribute("Id", "rId9"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"),
            new XAttribute("Target", "printerSettings/printerSettings1.bin")));
        p.SetXml("word/_rels/document.xml.rels", rels);
        return p;
    }

    [Fact]
    public void Inspect_FindsTemplatePathAndPrinter()
    {
        var r = new InspectResult { Kind = DocKind.Word };
        Traces.Inspect(WordWithTraces(), r);
        Assert.Contains(r.Findings, f => f.Message.Contains("Ruslan") && f.Severity == Severity.Medium);
        Assert.Contains(r.Findings, f => f.Message.Contains("HP LaserJet Kafedra"));
    }

    [Fact]
    public void Clean_RemovesTemplatePathAndPrinterSettings()
    {
        var p = WordWithTraces();
        var done = Traces.Clean(p);
        Assert.Equal(2, done.Count);

        Assert.Null(p.Xml("word/settings.xml")!.Root!.Element(W + "attachedTemplate"));
        Assert.NotNull(p.Xml("word/settings.xml")!.Root!.Element(W + "defaultTabStop"));
        Assert.DoesNotContain("Ruslan", Encoding.UTF8.GetString(p.Get("word/_rels/settings.xml.rels")!));
        Assert.False(p.Has("word/printerSettings/printerSettings1.bin"));
        Assert.DoesNotContain("printerSettings", Encoding.UTF8.GetString(p.Get("word/_rels/document.xml.rels")!));
        Assert.Empty(Body(p).Descendants(W + "printerSettings"));
        Assert.NotNull(Body(p).Descendants(W + "pgSz").SingleOrDefault());
        OoxmlPackage.Validate(p.ToBytes(true));

        var r = new InspectResult { Kind = DocKind.Word };
        Traces.Inspect(p, r);
        Assert.Empty(r.Findings);
    }

    [Fact]
    public void PrinterName_IsReadFromDevmode()
    {
        var dev = new byte[100];
        Encoding.Unicode.GetBytes("Canon").CopyTo(dev, 0);
        Assert.Equal("Canon", Traces.PrinterName(dev));
        Assert.Equal("", Traces.PrinterName(new byte[10]));
    }
}
