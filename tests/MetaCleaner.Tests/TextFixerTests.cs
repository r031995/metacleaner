using System.Xml.Linq;
using MetaCleaner.Core;
using Xunit;
using static MetaCleaner.Tests.Docs;

namespace MetaCleaner.Tests;

public class ChatPhraseTests
{
    // Обычный текст лекций и заданий: раньше эти абзацы удалялись целиком.
    [Theory]
    [InlineData("Если нужно сделать резервную копию, используйте команду backup.")]
    [InlineData("Вот итоговая схема алгоритма:")]
    [InlineData("Напишите, когда закончите упражнение.")]
    [InlineData("Сообщите, если заметите ошибку в формуле.")]
    [InlineData("Если потребуется помощь, обратитесь к преподавателю.")]
    [InlineData("Хотите, чтобы программа работала быстрее? Используйте кэш.")]
    [InlineData("Безусловно, вот здесь и кроется главная ошибка студентов.")]
    public void LectureText_IsNotChat(string text)
    {
        Assert.Null(TextFixer.WholeChatPhrase(text));
        Assert.Null(TextFixer.TrailingChatPhrase(text));
    }

    [Theory]
    [InlineData("Конечно! Вот обновлённый вариант текста с учётом ваших замечаний.")]
    [InlineData("Вот исправленная версия лекции:")]
    [InlineData("Надеюсь, это поможет в подготовке к занятию!")]
    [InlineData("Если хотите, я могу добавить ещё примеры.")]
    [InlineData("Если нужно, могу подготовить версию для презентации.")]
    [InlineData("Хотите, я сделаю краткий конспект?")]
    [InlineData("Дайте знать, если нужно что-то изменить.")]
    [InlineData("Let me know if you need anything else.")]
    public void ChatText_IsDetected(string text) => Assert.NotNull(TextFixer.WholeChatPhrase(text));

    [Fact]
    public void TrailingOffer_OnlyWithAssistantWords()
    {
        Assert.Equal("Если хотите, могу также добавить задачи.",
            TextFixer.TrailingChatPhrase("Ряд сходится. Если хотите, могу также добавить задачи."));
        Assert.Null(TextFixer.TrailingChatPhrase("Ряд сходится. Если нужно больше примеров, см. главу 3."));
    }

    [Fact]
    public void KeepPhrases_AreNotRemoved()
    {
        var p = Word(WPara("Введение."), WPara("Если хотите, я могу добавить ещё примеры."), WPara("Надеюсь, это поможет!"));
        var o = Chat;
        o.KeepPhrases.Add("Если хотите, я могу добавить ещё примеры.");
        var rep = Fix(p, DocKind.Word, o);
        Assert.Equal(new[] { "Введение.", "Если хотите, я могу добавить ещё примеры." }, WordParagraphs(p));
        Assert.Equal(new[] { "Надеюсь, это поможет!" }, rep.RemovedParagraphs);
    }

    [Fact]
    public void FindChatPhrases_ListsWhatWillBeRemoved()
    {
        var p = Word(WPara("Конечно! Вот обновлённый вариант:"), WPara("Если нужно сделать копию, используйте backup."));
        Assert.Equal(new[] { "Конечно! Вот обновлённый вариант:" }, TextFixer.FindChatPhrases(p, DocKind.Word));
    }
}

public class MarkdownCodeTests
{
    [Theory]
    [InlineData("def __init__(self):")]
    [InlineData("x = 2**10 + 3**2")]
    [InlineData("print(__name__)")]
    [InlineData("def f(*args, **kwargs): pass")]
    [InlineData("a ** b ** c")]
    public void CodeLikeText_IsUnchanged(string text)
    {
        var p = Word(WPara(text));
        Fix(p, DocKind.Word, Markdown);
        Assert.Equal(text, WordParagraphs(p).Single());
    }

    [Fact]
    public void MonospaceRuns_AreUnchanged()
    {
        const string code = "result = **kwargs — `x` # не заголовок";
        var p = Word(WPara(code, font: "Consolas"), WPara("## Пример", style: "HTML"));
        Fix(p, DocKind.Word, new TextFixOptions { RemoveMarkdown = true, FixDashes = true });
        Assert.Equal(new[] { code, "## Пример" }, WordParagraphs(p));
    }

    [Fact]
    public void Slide_CodeLikeText_IsUnchanged()
    {
        var p = Slide("x = 2**10 + 3**2", "def __init__(self):");
        Fix(p, DocKind.PowerPoint, Markdown);
        Assert.Equal(new[] { "x = 2**10 + 3**2", "def __init__(self):" },
            SlideXml(p).Descendants(A + "p").Select(x => string.Concat(x.Descendants(A + "t").Select(t => t.Value))));
    }
}

public class MarkdownFormattingTests
{
    static XElement Run(XDocument d, string text) =>
        d.Descendants(W + "r").Single(r => string.Concat(r.Elements(W + "t").Select(t => t.Value)) == text);

    [Fact]
    public void Bold_BecomesBoldRun()
    {
        var p = Word(WPara("Это **ключевой** вывод"));
        Fix(p, DocKind.Word, Markdown);
        var d = Body(p);
        Assert.Equal("Это ключевой вывод", WordParagraphs(p).Single());
        Assert.NotNull(Run(d, "ключевой").Element(W + "rPr")?.Element(W + "b"));
        Assert.Null(Run(d, "Это ").Element(W + "rPr")?.Element(W + "b"));
        Assert.Null(Run(d, " вывод").Element(W + "rPr")?.Element(W + "b"));
    }

    [Fact]
    public void Bold_KeepsRunFormattingAndSchemaOrder()
    {
        var p = Word("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Arial\"/><w:i/><w:sz w:val=\"28\"/></w:rPr>" +
                     "<w:t>**Важно**</w:t></w:r></w:p>");
        Fix(p, DocKind.Word, Markdown);
        var rPr = Run(Body(p), "Важно").Element(W + "rPr")!;
        Assert.Equal(new[] { "rFonts", "b", "bCs", "i", "sz" }, rPr.Elements().Select(e => e.Name.LocalName));
    }

    [Fact]
    public void InlineCode_BecomesMonospace()
    {
        var p = Word(WPara("Вызовите `print()` в конце"));
        Fix(p, DocKind.Word, Markdown);
        Assert.Equal("Вызовите print() в конце", WordParagraphs(p).Single());
        Assert.Equal("Consolas", (string?)Run(Body(p), "print()").Element(W + "rPr")!.Element(W + "rFonts")!.Attribute(W + "ascii"));
    }

    [Fact]
    public void Heading_GetsWordHeadingStyle()
    {
        var p = Word(WPara("## Введение"));
        Fix(p, DocKind.Word, Markdown);
        var para = Body(p).Descendants(W + "p").First();
        Assert.Equal("Введение", WordParagraphs(p).Single());
        Assert.Equal("2", (string?)para.Element(W + "pPr")!.Element(W + "pStyle")!.Attribute(W + "val"));
    }

    [Fact]
    public void Link_BecomesHyperlinkWithRelationship()
    {
        var p = Word(WPara("Источник: [ЦБ](https://cbu.uz/ru/) — данные"));
        Fix(p, DocKind.Word, Markdown);
        Assert.Equal("Источник: ЦБ — данные", WordParagraphs(p).Single());
        var h = Body(p).Descendants(W + "hyperlink").Single();
        Assert.Equal("ЦБ", string.Concat(h.Descendants(W + "t").Select(t => t.Value)));
        Assert.Equal("a3", (string?)h.Descendants(W + "rStyle").Single().Attribute(W + "val"));
        var id = (string)h.Attribute(R + "id")!;
        var rel = p.Xml("word/_rels/document.xml.rels")!.Root!.Elements().Single(r => (string?)r.Attribute("Id") == id);
        Assert.Equal("https://cbu.uz/ru/", (string?)rel.Attribute("Target"));
        Assert.Equal("External", (string?)rel.Attribute("TargetMode"));
    }

    [Fact]
    public void Table_BecomesWordTable()
    {
        var p = Word(WPara("Перед таблицей"), WPara("| Метод | Сложность |"), WPara("|---|:---:|"),
            WPara("| Пузырёк | **O(n²)** |"), WPara("| Быстрая | O(n log n) |"), WPara("После таблицы"));
        var rep = Fix(p, DocKind.Word, Markdown);
        Assert.Equal(1, rep.Tables);
        var tbl = Body(p).Descendants(W + "tbl").Single();
        Assert.Equal("a4", (string?)tbl.Element(W + "tblPr")!.Element(W + "tblStyle")!.Attribute(W + "val"));
        var rows = tbl.Elements(W + "tr").Select(tr => tr.Elements(W + "tc")
            .Select(tc => string.Concat(tc.Descendants(W + "t").Select(t => t.Value))).ToArray()).ToList();
        Assert.Equal(new[] { "Метод", "Сложность" }, rows[0]);
        Assert.Equal(new[] { "Пузырёк", "O(n²)" }, rows[1]);
        Assert.Equal(new[] { "Быстрая", "O(n log n)" }, rows[2]);
        Assert.NotNull(Run(Body(p), "O(n²)").Element(W + "rPr")?.Element(W + "b")); // ** внутри ячейки
        Assert.Equal(new[] { "Перед таблицей", "После таблицы" }, WordParagraphs(p));
    }

    [Fact]
    public void TextWithoutSeparator_IsNotTable()
    {
        var p = Word(WPara("| a | b |"), WPara("| c | d |"));
        var rep = Fix(p, DocKind.Word, Markdown);
        Assert.Equal(0, rep.Tables);
        Assert.Empty(Body(p).Descendants(W + "tbl"));
    }

    [Fact]
    public void Slide_BoldAndLink()
    {
        var p = Slide("Это **важно**", "См. [документацию](https://docs.python.org/3/)");
        Fix(p, DocKind.PowerPoint, Markdown);
        var d = SlideXml(p);
        var bold = d.Descendants(A + "r").Single(r => r.Element(A + "t")!.Value == "важно");
        Assert.Equal("1", (string?)bold.Element(A + "rPr")!.Attribute("b"));
        var link = d.Descendants(A + "r").Single(r => r.Element(A + "t")!.Value == "документацию");
        var id = (string?)link.Element(A + "rPr")!.Element(A + "hlinkClick")!.Attribute(R + "id");
        var rel = p.Xml("ppt/slides/_rels/slide1.xml.rels")!.Root!.Elements().Single(r => (string?)r.Attribute("Id") == id);
        Assert.Equal("https://docs.python.org/3/", (string?)rel.Attribute("Target"));
    }

    [Fact]
    public void Bold_AcrossSeveralRuns()
    {
        var p = Word("<w:p><w:r><w:t xml:space=\"preserve\">Это **клю</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>чевой** вывод</w:t></w:r></w:p>");
        Fix(p, DocKind.Word, Markdown);
        Assert.Equal("Это ключевой вывод", WordParagraphs(p).Single());
        var boldText = string.Concat(Body(p).Descendants(W + "r").Where(r => r.Element(W + "rPr")?.Element(W + "b") != null)
            .Select(r => r.Element(W + "t")!.Value));
        Assert.Equal("ключевой", boldText);
    }
}
