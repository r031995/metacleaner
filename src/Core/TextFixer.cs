using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MetaCleaner.Core;

public sealed class TextFixOptions
{
    /// <summary>Заменять длинное тире «—».</summary>
    public bool FixDashes { get; set; }
    /// <summary>На что заменять: «–» (короткое тире, как автозамена Word) или «-».</summary>
    public string DashReplacement { get; set; } = "–";
    /// <summary>Заменять длинное тире и в имени файла.</summary>
    public bool RenameFiles { get; set; }
    /// <summary>Превращать разметку Markdown в оформление документа (жирный, заголовки, ссылки, таблицы).</summary>
    public bool RemoveMarkdown { get; set; }
    public bool RemoveChatPhrases { get; set; }
    public bool FillPlaceholders { get; set; }
    public bool CleanAltText { get; set; }
    /// <summary>
    /// Найденные фразы чата, которые пользователь решил оставить. Сравнение — с текстом
    /// из <see cref="TextFixer.FindChatPhrases(OoxmlPackage, DocKind)"/>.
    /// </summary>
    public HashSet<string> KeepPhrases { get; set; } = new(StringComparer.Ordinal);

    public bool AnyText => FixDashes || RemoveMarkdown || RemoveChatPhrases || FillPlaceholders;
}

/// <summary>Как размечен текст в части: Word (w:p), DrawingML (a:p — слайды, диаграммы, SmartArt), ячейки Excel.</summary>
public enum TextSyntax { Word, Drawing, Sheet }

/// <summary>Абзац текста для проверки: Main — основной текст (тело, слайды, ячейки).</summary>
public sealed record TextParagraph(string Text, bool[] Mono, bool Main, string Part)
{
    /// <summary>Длинные тире, которые программа заменит (в коде моноширинным шрифтом — нет).</summary>
    public int FixableDashes
    {
        get
        {
            int n = 0;
            for (int i = 0; i < Text.Length; i++) if (Text[i] == '—' && !Mono[i]) n++;
            return n;
        }
    }
}

public sealed class TextFixReport
{
    public int Dashes, Markdown, Placeholders, AltTexts, Tables;
    public List<string> RemovedParagraphs { get; } = new();
    public List<string> Unfilled { get; } = new();
}

/// <summary>
/// Правка текста внутри документа без потери форматирования: изменения применяются
/// к исходным текстовым узлам (прогонам) абзаца, а не к абзацу целиком.
/// Разметка Markdown не просто удаляется, а превращается в оформление:
/// **жирный** → полужирный, `код` → моноширинный шрифт, # Заголовок → стиль заголовка,
/// [текст](адрес) → гиперссылка, таблица из строк «| a | b |» → таблица Word.
/// Абзацы, набранные моноширинным шрифтом или стилем кода, не трогаются: там «**» и «__» — часть кода.
/// </summary>
public static class TextFixer
{
    static readonly XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static readonly XNamespace rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XName XmlSpace = XNamespace.Xml + "space";
    const string RelHyperlink = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    const RegexOptions O = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled;
    static readonly Regex MdHeading = new(@"^\s*(#{1,6})\s+", O);
    // Только «**», и только на границе слова: «2**10», «**kwargs», «__init__» — не разметка.
    static readonly Regex MdBold = new(@"(?<![\w*\\])\*\*(?=[^\s*])(.+?)(?<=[^\s*\\])\*\*(?![\w*])", O);
    static readonly Regex MdCode = new(@"(?<![`\w])`(?=\S)([^`\n]+?)(?<=\S)`(?![`\w])", O);
    static readonly Regex MdLink = new(@"\[([^\]\n]+)\]\((https?://[^)\s]+)\)", O);
    static readonly Regex MdBullet = new(@"^\s*[*+]\s+", O);
    static readonly Regex MdOnly = new(@"^\s*(```[\w-]*|-{3,}|\*{3,}|_{3,})\s*$", O);
    static readonly Regex MdTableRow = new(@"^\s*\|.*\|\s*$", O);
    static readonly Regex MdTableSep = new(@"^\s*\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$", O);

    /// <summary>Моноширинные шрифты: текст ими — это код, разметку в нём не трогаем.</summary>
    static readonly Regex MonoFont = new(
        @"consolas|courier|lucida console|lucida sans typewriter|cascadia|jetbrains|fira (?:code|mono)|source code|" +
        @"menlo|monaco|inconsolata|\bmono\b|\bhack\b", O);
    static readonly Regex CodeStyle = new(@"code|html|source|listing|код|листинг", O);

    enum EditKind { Dash, Markdown, Placeholder, Chat }
    readonly record struct Edit(int Start, int Length, string Replacement, EditKind Kind);

    enum FmtKind { Bold, Code, Link }
    /// <summary>Оформление для отрезка текста [Start, End) в координатах исходной строки абзаца.</summary>
    readonly record struct Fmt(int Start, int End, FmtKind Kind, string? Url = null);

    /// <summary>Части документа, в которых лежит текст.</summary>
    public static bool IsTextPart(string name, DocKind kind)
    {
        var n = name.ToLowerInvariant();
        if (!n.EndsWith(".xml")) return false;
        return kind switch
        {
            DocKind.Word => n.StartsWith("word/") &&
                            (n.Contains("document") || n.Contains("header") || n.Contains("footer") ||
                             n.Contains("footnotes") || n.Contains("endnotes") || n.EndsWith("comments.xml")),
            DocKind.PowerPoint => n.StartsWith("ppt/slides/slide") || n.StartsWith("ppt/notesslides/"),
            _ => n == "xl/sharedstrings.xml" || n.StartsWith("xl/comments"),
        };
    }

    /// <summary>
    /// Части с текстом и то, как в них устроен текст. Основные — тело документа, слайды, заметки,
    /// ячейки: там правится всё. Дополнительные — диаграммы, SmartArt, макеты и образцы слайдов,
    /// примечания PowerPoint, фигуры на листах Excel: там заменяются тире и убирается Markdown,
    /// а фразы чата и шаблоны [Ваше имя] не трогаются.
    /// Проверка (Inspector) смотрит ровно эти же части, поэтому после чистки не остаётся
    /// предупреждений о том, что программа и не пыталась исправить.
    /// </summary>
    public static (TextSyntax Syntax, bool Main)? ClassifyPart(string name, DocKind kind)
    {
        var n = name.ToLowerInvariant();
        if (!n.EndsWith(".xml")) return null;
        if (IsTextPart(name, kind))
            return (kind switch { DocKind.Word => TextSyntax.Word, DocKind.PowerPoint => TextSyntax.Drawing, _ => TextSyntax.Sheet }, true);
        string[] extra = kind switch
        {
            DocKind.Word => new[] { "word/charts/chart", "word/diagrams/data", "word/diagrams/drawing" },
            DocKind.PowerPoint => new[] { "ppt/charts/chart", "ppt/diagrams/data", "ppt/diagrams/drawing", "ppt/slidelayouts/slidelayout",
                                          "ppt/slidemasters/slidemaster", "ppt/notesmasters/notesmaster", "ppt/comments/modernComment".ToLowerInvariant() },
            _ => new[] { "xl/charts/chart", "xl/diagrams/data", "xl/diagrams/drawing", "xl/drawings/drawing" },
        };
        return extra.Any(n.StartsWith) && !n.Contains("/_rels/") ? (TextSyntax.Drawing, false) : null;
    }

    /// <summary>
    /// Текст всех частей (основных и дополнительных) по абзацам — для проверки.
    /// Mono — символы, набранные моноширинным шрифтом (код): тире и разметку в них программа не правит.
    /// </summary>
    public static List<TextParagraph> ReadText(OoxmlPackage p, DocKind kind)
    {
        var list = new List<TextParagraph>();
        foreach (var e in p.Entries.ToList())
        {
            if (ClassifyPart(e.Name, kind) is not { } cls) continue;
            XDocument? doc;
            try { doc = p.Xml(e.Name); } catch { continue; }
            if (doc?.Root == null) continue;
            var syn = Syntax(cls.Syntax);
            foreach (var (para, nodes) in Paragraphs(doc, syn))
            {
                var texts = nodes.Select(n => n.Value).ToArray();
                list.Add(new TextParagraph(string.Concat(texts), MonoMask(para, nodes, syn, texts), cls.Main, e.Name));
            }
        }
        return list;
    }

    /// <summary>Внутренние функции различают разметку по DocKind: Word — w:, PowerPoint — DrawingML a:, Excel — ячейки.</summary>
    static DocKind Syntax(TextSyntax s) => s switch
    {
        TextSyntax.Word => DocKind.Word, TextSyntax.Drawing => DocKind.PowerPoint, _ => DocKind.Excel,
    };

    public static string FixFileName(string fileName, TextFixOptions o) =>
        o.FixDashes && o.RenameFiles && o.DashReplacement != "—" ? fileName.Replace("—", o.DashReplacement) : fileName;

    // ---------------- фразы чата ----------------

    /// <summary>Абзац целиком — служебная фраза чата? Возвращает её текст (обрезанный) или null.</summary>
    public static string? WholeChatPhrase(string paragraph)
    {
        var t = paragraph.Trim();
        return t.Length > 0 && t.Length < 400 && Signatures.ChatPreamble.IsMatch(t) ? t : null;
    }

    /// <summary>Последнее предложение абзаца — предложение чат-бота продолжить работу? Возвращает его текст или null.</summary>
    public static string? TrailingChatPhrase(string paragraph)
    {
        var m = Signatures.TrailingOffer.Match(paragraph);
        return m.Success ? m.Groups[1].Value.Trim() : null;
    }

    /// <summary>
    /// Что будет удалено как служебные фразы чата — чтобы показать пользователю до сохранения.
    /// Тексты из списка можно передать в <see cref="TextFixOptions.KeepPhrases"/>, чтобы их оставить.
    /// </summary>
    public static List<string> FindChatPhrases(OoxmlPackage p, DocKind kind)
    {
        var list = new List<string>();
        foreach (var e in p.Entries.ToList())
        {
            if (!IsTextPart(e.Name, kind)) continue;
            XDocument? doc;
            try { doc = p.Xml(e.Name); } catch { continue; }
            if (doc?.Root == null) continue;
            foreach (var (_, nodes) in Paragraphs(doc, kind))
            {
                var full = string.Concat(nodes.Select(n => n.Value));
                var hit = WholeChatPhrase(full) ?? TrailingChatPhrase(full);
                if (hit != null) list.Add(hit);
            }
        }
        return list;
    }

    public static List<string> FindChatPhrases(string path)
    {
        var kind = Fields.KindFromPath(path) ?? throw new InvalidOperationException("неподдерживаемый тип файла");
        return FindChatPhrases(OoxmlPackage.Load(path), kind);
    }

    static XName ParaName(DocKind kind) => kind switch { DocKind.Word => w + "p", DocKind.PowerPoint => a + "p", _ => x + "si" };
    static XName TextName(DocKind kind) => kind switch { DocKind.Word => w + "t", DocKind.PowerPoint => a + "t", _ => x + "t" };

    static IEnumerable<(XElement Para, List<XElement> Nodes)> Paragraphs(XDocument doc, DocKind kind)
    {
        XName pName = ParaName(kind), tName = TextName(kind);
        var paras = kind == DocKind.Excel
            ? doc.Root!.Descendants().Where(el => el.Name == x + "si" || (el.Name == x + "text" && el.Parent?.Name == x + "comment")).ToList()
            : doc.Root!.Descendants(pName).ToList();
        foreach (var para in paras)
        {
            if (para.Document == null) continue; // уже удалён вместе с родителем
            var nodes = kind == DocKind.Excel
                ? para.Descendants(tName).ToList()
                : para.Descendants(tName).Where(t => t.Ancestors(pName).First() == para).ToList();
            if (nodes.Count == 0) continue;
            yield return (para, nodes);
        }
    }

    // ---------------- основной проход ----------------

    public static void Apply(OoxmlPackage p, DocKind kind, DocProps props, TextFixOptions o, TextFixReport rep)
    {
        if (o.CleanAltText) rep.AltTexts += CleanAlt(p);
        if (!o.AnyText) return;

        var styles = kind == DocKind.Word ? WordStyles.Load(p) : null;
        var docKind = kind;

        foreach (var e in p.Entries.ToList())
        {
            if (ClassifyPart(e.Name, docKind) is not { } cls) continue;
            // дальше «kind» — синтаксис части: диаграмма в документе Word размечена как DrawingML
            kind = Syntax(cls.Syntax);
            bool main = cls.Main;
            XName pName = ParaName(kind);
            XDocument? doc;
            try { doc = p.Xml(e.Name); } catch { continue; }
            if (doc?.Root == null) continue;

            var rels = new PartRels(p, e.Name);
            bool changed = false;

            if (kind == DocKind.Word && main && o.RemoveMarkdown)
            {
                int t = ConvertTables(doc, styles!);
                if (t > 0) { rep.Tables += t; changed = true; }
            }

            foreach (var (para, nodes) in Paragraphs(doc, kind).ToList())
            {
                if (para.Document == null) continue;
                var texts = nodes.Select(n => n.Value).ToArray();
                var full = string.Concat(texts);
                if (full.Trim().Length == 0) continue;
                var mono = MonoMask(para, nodes, kind, texts);
                bool allMono = mono.All(m => m);

                // 1. абзац целиком — служебная фраза чата
                if (main && o.RemoveChatPhrases && WholeChatPhrase(full) is { } phrase && !o.KeepPhrases.Contains(phrase))
                {
                    rep.RemovedParagraphs.Add(phrase);
                    RemoveParagraph(para, nodes, kind, pName);
                    changed = true;
                    continue;
                }
                // 2. абзац целиком — разделитель Markdown (```, ---, ***)
                if (o.RemoveMarkdown && !allMono && MdOnly.IsMatch(full))
                {
                    rep.Markdown++;
                    RemoveParagraph(para, nodes, kind, pName);
                    changed = true;
                    continue;
                }

                // 3. точечные правки
                var edits = new List<Edit>();
                var fmts = new List<Fmt>();
                int heading = 0;
                if (main && o.RemoveChatPhrases)
                {
                    var tail = Signatures.TrailingOffer.Match(full);
                    if (tail.Success && !o.KeepPhrases.Contains(tail.Groups[1].Value.Trim()))
                    {
                        rep.RemovedParagraphs.Add(tail.Groups[1].Value.Trim());
                        TryAdd(edits, new Edit(tail.Index, full.Length - tail.Index, "", EditKind.Chat));
                    }
                }
                if (o.RemoveMarkdown) heading = CollectMarkdown(full, mono, kind, edits, fmts, links: main);
                if (main && o.FillPlaceholders) CollectPlaceholders(full, props, edits, rep);
                if (o.FixDashes && o.DashReplacement != "—")
                    for (int i = 0; i < full.Length; i++)
                        if (full[i] == '—' && !mono[i]) TryAdd(edits, new Edit(i, 1, o.DashReplacement, EditKind.Dash));
                if (edits.Count == 0 && fmts.Count == 0 && heading == 0) continue;

                var result = ApplyEdits(texts, edits);
                for (int i = 0; i < nodes.Count; i++)
                {
                    if (nodes[i].Value == result[i]) continue;
                    nodes[i].Value = result[i];
                    if (kind == DocKind.Word) Preserve(nodes[i]);
                    else if (kind == DocKind.Excel && result[i].Length > 0 &&
                             (char.IsWhiteSpace(result[i][0]) || char.IsWhiteSpace(result[i][^1])))
                        nodes[i].SetAttributeValue(XmlSpace, "preserve");
                }
                rep.Dashes += edits.Count(ed => ed.Kind == EditKind.Dash);
                rep.Markdown += edits.Count(ed => ed.Kind == EditKind.Markdown);
                rep.Placeholders += edits.Count(ed => ed.Kind == EditKind.Placeholder);

                if (kind != DocKind.Excel)
                {
                    var work = nodes.ToList();
                    foreach (var f in fmts)
                    {
                        int s = MapPos(f.Start, edits), en = MapPos(f.End, edits);
                        if (en <= s) continue;
                        ApplyFormat(work, s, en, f, kind, styles, rels);
                    }
                    if (heading > 0) ApplyHeading(para, work, heading, kind, main ? styles : null);
                }
                changed = true;
            }
            if (changed)
            {
                p.SetXml(e.Name, doc);
                rels.Save();
            }
        }
    }

    // ---------------- код и моноширинный шрифт ----------------

    /// <summary>Для каждого символа абзаца: набран ли он моноширинным шрифтом или стилем кода.</summary>
    static bool[] MonoMask(XElement para, List<XElement> nodes, DocKind kind, string[] texts)
    {
        var mask = new bool[texts.Sum(t => t.Length)];
        if (kind == DocKind.Excel) return mask;

        bool paraCode = false;
        if (kind == DocKind.Word)
        {
            var ps = (string?)para.Element(w + "pPr")?.Element(w + "pStyle")?.Attribute(w + "val");
            paraCode = ps != null && CodeStyle.IsMatch(ps);
        }
        int pos = 0;
        for (int i = 0; i < nodes.Count; i++)
        {
            bool m = paraCode || IsMonoRun(nodes[i].Parent, kind);
            for (int j = 0; j < texts[i].Length; j++) mask[pos++] = m;
        }
        return mask;
    }

    static bool IsMonoRun(XElement? run, DocKind kind)
    {
        if (run == null) return false;
        if (kind == DocKind.Word)
        {
            var rPr = run.Element(w + "rPr");
            if (rPr == null) return false;
            var rs = (string?)rPr.Element(w + "rStyle")?.Attribute(w + "val");
            if (rs != null && CodeStyle.IsMatch(rs)) return true;
            var f = rPr.Element(w + "rFonts");
            var font = (string?)f?.Attribute(w + "ascii") ?? (string?)f?.Attribute(w + "hAnsi");
            return font != null && MonoFont.IsMatch(font);
        }
        var tf = (string?)run.Element(a + "rPr")?.Element(a + "latin")?.Attribute("typeface");
        return tf != null && MonoFont.IsMatch(tf);
    }

    // ---------------- Markdown ----------------

    static bool AnyMono(bool[] mono, int start, int len)
    {
        for (int i = start; i < start + len && i < mono.Length; i++) if (mono[i]) return true;
        return false;
    }

    /// <summary>Собирает правки и оформление. Возвращает уровень заголовка (0 — не заголовок).</summary>
    static int CollectMarkdown(string s, bool[] mono, DocKind kind, List<Edit> edits, List<Fmt> fmts, bool links)
    {
        int heading = 0;
        var h = MdHeading.Match(s);
        if (h.Success && !AnyMono(mono, h.Index, h.Length))
        {
            TryAdd(edits, new Edit(h.Index, h.Length, "", EditKind.Markdown));
            heading = h.Groups[1].Length;
        }
        var b = MdBullet.Match(s);
        if (b.Success && heading == 0 && !AnyMono(mono, b.Index, b.Length))
            TryAdd(edits, new Edit(b.Index, b.Length, "– ", EditKind.Markdown));

        foreach (Match m in MdLink.Matches(s))
        {
            if (AnyMono(mono, m.Index, m.Length)) continue;
            // [текст](адрес) → текст-гиперссылка; в Excel — «текст (адрес)»
            int tail = m.Groups[1].Index + m.Groups[1].Length;
            var url = m.Groups[2].Value;
            if (Overlaps(edits, m.Index, 1) || Overlaps(edits, tail, m.Index + m.Length - tail)) continue;
            TryAdd(edits, new Edit(m.Index, 1, "", EditKind.Markdown));
            // гиперссылку можно сделать только в основном тексте; в диаграммах и ячейках — «текст (адрес)»
            bool asLink = links && kind != DocKind.Excel;
            TryAdd(edits, new Edit(tail, m.Index + m.Length - tail, asLink ? "" : $" ({url})", EditKind.Markdown));
            if (asLink) fmts.Add(new Fmt(m.Groups[1].Index, tail, FmtKind.Link, url));
        }
        foreach (Match m in MdBold.Matches(s))
        {
            const int mk = 2;
            if (AnyMono(mono, m.Index, mk) || AnyMono(mono, m.Index + m.Length - mk, mk)) continue;
            if (Overlaps(edits, m.Index, mk) || Overlaps(edits, m.Index + m.Length - mk, mk)) continue;
            TryAdd(edits, new Edit(m.Index, mk, "", EditKind.Markdown));
            TryAdd(edits, new Edit(m.Index + m.Length - mk, mk, "", EditKind.Markdown));
            fmts.Add(new Fmt(m.Index + mk, m.Index + m.Length - mk, FmtKind.Bold));
        }
        foreach (Match m in MdCode.Matches(s))
        {
            if (AnyMono(mono, m.Index, m.Length)) continue;
            if (Overlaps(edits, m.Index, 1) || Overlaps(edits, m.Index + m.Length - 1, 1)) continue;
            TryAdd(edits, new Edit(m.Index, 1, "", EditKind.Markdown));
            TryAdd(edits, new Edit(m.Index + m.Length - 1, 1, "", EditKind.Markdown));
            fmts.Add(new Fmt(m.Index + 1, m.Index + m.Length - 1, FmtKind.Code));
        }
        return heading;
    }

    // ---------------- шаблоны [Ваше имя] ----------------

    static readonly Regex PhName = new(@"имя|фио|автор|преподавател|студент|name|author", O);
    static readonly Regex PhOrg = new(@"организац|компани|вуз|университет|кафедр|учрежден|company|organi[sz]ation|university", O);
    static readonly Regex PhDate = new(@"дат|число|date", O);

    static void CollectPlaceholders(string s, DocProps props, List<Edit> edits, TextFixReport rep)
    {
        foreach (Match m in Signatures.Placeholder.Matches(s))
        {
            var inner = m.Value;
            string? value = null;
            if (PhDate.IsMatch(inner)) value = DateFor(props);
            else if (PhOrg.IsMatch(inner)) value = props.Get(Fields.Company).Trim();
            else if (PhName.IsMatch(inner)) value = props.Get(Fields.Creator).Trim();
            if (string.IsNullOrEmpty(value)) { rep.Unfilled.Add(m.Value); continue; }
            TryAdd(edits, new Edit(m.Index, m.Length, value, EditKind.Placeholder));
        }
    }

    static string DateFor(DocProps props)
    {
        if (Fields.TryParseLocal(props.Get(Fields.Modified), out var utc))
            return utc.ToLocalTime().ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        return DateTime.Now.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
    }

    // ---------------- применение правок ----------------

    static bool Overlaps(List<Edit> edits, int start, int len) =>
        edits.Any(e => start < e.Start + e.Length && e.Start < start + len);

    static void TryAdd(List<Edit> edits, Edit e)
    {
        if (e.Length <= 0 || Overlaps(edits, e.Start, e.Length)) return;
        edits.Add(e);
    }

    /// <summary>Позиция в строке после правок: учитываются правки, закончившиеся не позже pos.</summary>
    static int MapPos(int pos, List<Edit> edits) =>
        pos + edits.Where(e => e.Start + e.Length <= pos).Sum(e => e.Replacement.Length - e.Length);

    /// <summary>
    /// Применяет правки к строке, склеенной из текстов узлов, и раскладывает результат обратно
    /// по тем же узлам: текст замены попадает в узел, где начинается правка.
    /// </summary>
    static string[] ApplyEdits(string[] texts, List<Edit> edits)
    {
        var full = string.Concat(texts);
        var owner = new int[full.Length];
        for (int i = 0, pos = 0; i < texts.Length; i++)
            for (int j = 0; j < texts[i].Length; j++) owner[pos++] = i;

        var outp = texts.Select(_ => new StringBuilder()).ToArray();
        var sorted = edits.OrderBy(e => e.Start).ToList();
        int k = 0;
        for (int pos = 0; pos < full.Length;)
        {
            if (k < sorted.Count && sorted[k].Start == pos)
            {
                var e = sorted[k++];
                outp[owner[pos]].Append(e.Replacement);
                pos += e.Length;
                continue;
            }
            outp[owner[pos]].Append(full[pos]);
            pos++;
        }
        return outp.Select(sb => sb.ToString()).ToArray();
    }

    static void Preserve(XElement t)
    {
        var v = t.Value;
        if (v.Length > 0 && (char.IsWhiteSpace(v[0]) || char.IsWhiteSpace(v[^1]))) t.SetAttributeValue(XmlSpace, "preserve");
    }

    static readonly HashSet<string> KeepMarkers = new()
    {
        "sectPr", "commentRangeStart", "commentRangeEnd", "commentReference", "bookmarkStart", "bookmarkEnd",
        "ins", "del", "footnoteReference", "endnoteReference", "fldChar", "fldSimple", "drawing", "pict", "object",
    };

    /// <summary>Удаляет абзац, а если это небезопасно (единственный в ячейке, есть закладки и т.п.) — только его текст.</summary>
    static void RemoveParagraph(XElement para, List<XElement> nodes, DocKind kind, XName pName)
    {
        bool canRemove = kind != DocKind.Excel
                         && para.Parent != null
                         && para.Parent.Elements(pName).Count() > 1
                         && !para.Descendants().Any(d => KeepMarkers.Contains(d.Name.LocalName));
        if (canRemove) para.Remove();
        else foreach (var n in nodes) n.Value = "";
    }

    // ---------------- разбиение прогонов и оформление ----------------

    /// <summary>
    /// Делит текстовые узлы так, чтобы границы s и e совпали с границами узлов, и выделяет
    /// каждый узел внутри [s, e) в собственный прогон. Возвращает эти прогоны по порядку
    /// или null, если структура абзаца не позволяет (текст не в прогоне w:r / a:r).
    /// </summary>
    static List<XElement>? IsolateRange(List<XElement> nodes, int s, int e, DocKind kind)
    {
        if (!SplitAt(nodes, s, kind) || !SplitAt(nodes, e, kind)) return null;
        var runs = new List<XElement>();
        int pos = 0;
        foreach (var t in nodes.ToList())
        {
            int len = t.Value.Length;
            if (pos >= s && pos + len <= e && len > 0)
            {
                if (t.Parent?.Name.LocalName != "r") return null;
                runs.Add(IsolateRun(t));
            }
            pos += len;
        }
        return runs;
    }

    static bool SplitAt(List<XElement> nodes, int off, DocKind kind)
    {
        int pos = 0;
        for (int i = 0; i < nodes.Count; i++)
        {
            var t = nodes[i];
            int len = t.Value.Length;
            if (off > pos && off < pos + len)
            {
                if (t.Parent?.Name.LocalName != "r") return false;
                var head = t.Value[..(off - pos)];
                var tail = t.Value[(off - pos)..];
                t.Value = head;
                var t2 = new XElement(t.Name, tail);
                t.AddAfterSelf(t2);
                if (kind == DocKind.Word) { Preserve(t); Preserve(t2); }
                nodes.Insert(i + 1, t2);
                return true;
            }
            pos += len;
        }
        return true;
    }

    /// <summary>Выносит текстовый узел в отдельный прогон с тем же оформлением.</summary>
    static XElement IsolateRun(XElement t)
    {
        var run = t.Parent!;
        var rPr = run.Elements().FirstOrDefault(el => el.Name.LocalName == "rPr");

        XElement NewRun() => new(run.Name, run.Attributes(), rPr == null ? null : new XElement(rPr));

        var before = t.NodesBeforeSelf().Where(n => n != rPr).ToList();
        if (before.Any(n => n is XElement))
        {
            var r0 = NewRun();
            foreach (var n in before) { n.Remove(); r0.Add(n); }
            run.AddBeforeSelf(r0);
        }
        var after = t.NodesAfterSelf().ToList();
        if (after.Any(n => n is XElement))
        {
            var r2 = NewRun();
            foreach (var n in after) { n.Remove(); r2.Add(n); }
            run.AddAfterSelf(r2);
        }
        return run;
    }

    static void ApplyFormat(List<XElement> nodes, int s, int e, Fmt f, DocKind kind, WordStyles? styles, PartRels rels)
    {
        var runs = IsolateRange(nodes, s, e, kind);
        if (runs == null || runs.Count == 0)
        {
            // не получилось оформить — хотя бы не потерять адрес ссылки
            if (f.Kind == FmtKind.Link) AppendAt(nodes, e, $" ({f.Url})", kind);
            return;
        }
        switch (f.Kind)
        {
            case FmtKind.Bold:
                foreach (var r in runs) SetBold(r, kind);
                break;
            case FmtKind.Code:
                foreach (var r in runs) SetMono(r, kind);
                break;
            case FmtKind.Link:
                if (!MakeLink(runs, f.Url!, kind, styles, rels)) AppendAt(nodes, e, $" ({f.Url})", kind);
                break;
        }
    }

    static void AppendAt(List<XElement> nodes, int pos, string text, DocKind kind)
    {
        int cur = 0;
        foreach (var t in nodes)
        {
            cur += t.Value.Length;
            if (cur >= pos && t.Value.Length > 0)
            {
                t.Value += text;
                if (kind == DocKind.Word) Preserve(t);
                return;
            }
        }
    }

    static readonly string[] WordRPrOrder =
    {
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
        "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
        "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
        "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
    };

    static readonly string[] DrawingRPrOrder =
    {
        "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag",
        "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick",
        "hlinkMouseOver", "rtl", "extLst",
    };

    /// <summary>Вставляет элемент на место, которого требует схема (порядок дочерних элементов важен для Office).</summary>
    static XElement InsertOrdered(XElement parent, XElement el, string[] order)
    {
        var existing = parent.Element(el.Name);
        if (existing != null) return existing;
        int idx = Array.IndexOf(order, el.Name.LocalName);
        var next = parent.Elements().FirstOrDefault(c =>
        {
            int ci = Array.IndexOf(order, c.Name.LocalName);
            return ci < 0 || ci > idx;
        });
        if (next != null) next.AddBeforeSelf(el); else parent.Add(el);
        return el;
    }

    static XElement EnsureFirst(XElement parent, XName name)
    {
        var el = parent.Element(name);
        if (el != null) return el;
        el = new XElement(name);
        parent.AddFirst(el);
        return el;
    }

    static void SetBold(XElement run, DocKind kind)
    {
        if (kind == DocKind.Word)
        {
            var rPr = EnsureFirst(run, w + "rPr");
            foreach (var n in new[] { "b", "bCs" })
                InsertOrdered(rPr, new XElement(w + n), WordRPrOrder).Attribute(w + "val")?.Remove();
        }
        else EnsureFirst(run, a + "rPr").SetAttributeValue("b", "1");
    }

    const string CodeFont = "Consolas";

    static void SetMono(XElement run, DocKind kind)
    {
        if (kind == DocKind.Word)
        {
            var rPr = EnsureFirst(run, w + "rPr");
            var f = InsertOrdered(rPr, new XElement(w + "rFonts"), WordRPrOrder);
            foreach (var n in new[] { "asciiTheme", "hAnsiTheme", "cstheme" }) f.Attribute(w + n)?.Remove();
            f.SetAttributeValue(w + "ascii", CodeFont);
            f.SetAttributeValue(w + "hAnsi", CodeFont);
            f.SetAttributeValue(w + "cs", CodeFont);
        }
        else
        {
            var rPr = EnsureFirst(run, a + "rPr");
            InsertOrdered(rPr, new XElement(a + "latin"), DrawingRPrOrder).SetAttributeValue("typeface", CodeFont);
        }
    }

    static bool MakeLink(List<XElement> runs, string url, DocKind kind, WordStyles? styles, PartRels rels)
    {
        if (kind == DocKind.PowerPoint)
        {
            var id = rels.AddHyperlink(url);
            foreach (var r in runs)
            {
                var rPr = EnsureFirst(r, a + "rPr");
                InsertOrdered(rPr, new XElement(a + "hlinkClick"), DrawingRPrOrder).SetAttributeValue(rNs + "id", id);
            }
            return true;
        }

        // Word: прогоны оборачиваются в w:hyperlink — только если у них общий родитель-абзац
        var parent = runs[0].Parent;
        if (parent == null || parent.Name != w + "p" || runs.Any(r => r.Parent != parent)) return false;
        var rid = rels.AddHyperlink(url);
        var h = new XElement(w + "hyperlink", new XAttribute(rNs + "id", rid), new XAttribute(w + "history", "1"));
        runs[0].AddBeforeSelf(h);
        var last = runs[^1];
        XNode? cur = runs[0];
        while (cur != null)
        {
            var next = cur.NextNode;
            cur.Remove();
            h.Add(cur);
            if (cur == last) break;
            cur = next;
        }
        foreach (var r in runs)
        {
            var rPr = EnsureFirst(r, w + "rPr");
            if (styles?.Hyperlink != null)
                InsertOrdered(rPr, new XElement(w + "rStyle"), WordRPrOrder).SetAttributeValue(w + "val", styles.Hyperlink);
            else
            {
                InsertOrdered(rPr, new XElement(w + "color"), WordRPrOrder).SetAttributeValue(w + "val", "0563C1");
                InsertOrdered(rPr, new XElement(w + "u"), WordRPrOrder).SetAttributeValue(w + "val", "single");
            }
        }
        return true;
    }

    static void ApplyHeading(XElement para, List<XElement> nodes, int level, DocKind kind, WordStyles? styles)
    {
        if (kind == DocKind.Word && styles != null && styles.Heading(level) is { } id)
        {
            var pPr = EnsureFirst(para, w + "pPr");
            EnsureFirst(pPr, w + "pStyle").SetAttributeValue(w + "val", id);
            return;
        }
        // стиля заголовка нет (или это слайд) — выделяем абзац полужирным
        foreach (var r in nodes.Select(t => t.Parent).Where(r => r?.Name.LocalName == "r").Distinct())
            SetBold(r!, kind);
    }

    // ---------------- таблицы Markdown → таблицы Word ----------------

    static List<string> SplitRow(string row)
    {
        var s = row.Trim();
        if (s.StartsWith('|')) s = s[1..];
        if (s.EndsWith('|') && !s.EndsWith("\\|")) s = s[..^1];
        var cells = new List<string>();
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] == '\\' && i + 1 < s.Length && s[i + 1] == '|') { sb.Append('|'); i++; continue; }
            if (s[i] == '|') { cells.Add(sb.ToString().Trim()); sb.Clear(); continue; }
            sb.Append(s[i]);
        }
        cells.Add(sb.ToString().Trim());
        return cells;
    }

    static string ParaText(XElement p) =>
        string.Concat(p.Descendants(w + "t").Where(t => t.Ancestors(w + "p").First() == p).Select(t => t.Value));

    static bool TableCandidate(XElement p)
    {
        if (p.Name != w + "p") return false;
        if (p.Descendants().Any(d => KeepMarkers.Contains(d.Name.LocalName) && d.Name.LocalName != "bookmarkStart" &&
                                     d.Name.LocalName != "bookmarkEnd")) return false;
        var ps = (string?)p.Element(w + "pPr")?.Element(w + "pStyle")?.Attribute(w + "val");
        if (ps != null && CodeStyle.IsMatch(ps)) return false;
        return MdTableRow.IsMatch(ParaText(p));
    }

    /// <summary>Подряд идущие абзацы «| a | b |» с разделителем «|---|---|» превращает в таблицу Word.</summary>
    static int ConvertTables(XDocument doc, WordStyles styles)
    {
        int count = 0;
        var containers = doc.Root!.Descendants().Where(el => el.Elements(w + "p").Skip(1).Any()).ToList();
        foreach (var parent in containers)
        {
            var kids = parent.Elements().ToList();
            for (int i = 0; i < kids.Count; i++)
            {
                if (!TableCandidate(kids[i])) continue;
                int j = i;
                while (j < kids.Count && TableCandidate(kids[j])) j++;
                var block = kids.GetRange(i, j - i);
                i = j - 1;
                if (block.Count < 2 || !MdTableSep.IsMatch(ParaText(block[1]))) continue;

                var header = SplitRow(ParaText(block[0]));
                int cols = header.Count;
                var aligns = SplitRow(ParaText(block[1])).Select(c =>
                    c.StartsWith(':') && c.EndsWith(':') ? "center" : c.EndsWith(':') ? "right" : null).ToList();
                var rows = new List<List<string>> { header };
                rows.AddRange(block.Skip(2).Select(p => SplitRow(ParaText(p))));

                var sampleRun = block[0].Descendants(w + "r").FirstOrDefault(r => r.Element(w + "t") != null);
                var rPr = sampleRun?.Element(w + "rPr");
                var tbl = BuildTable(rows, cols, aligns, rPr, styles, TextWidth(doc));
                block[0].AddBeforeSelf(tbl);
                foreach (var p in block) p.Remove();
                var nextEl = tbl.ElementsAfterSelf().FirstOrDefault();
                if (nextEl == null || nextEl.Name == w + "sectPr") tbl.AddAfterSelf(new XElement(w + "p"));
                count++;
            }
        }
        return count;
    }

    /// <summary>Ширина текста на странице в twips (для ширины столбцов).</summary>
    static int TextWidth(XDocument doc)
    {
        var sect = doc.Root!.Descendants(w + "sectPr").LastOrDefault();
        int Val(XElement? el, string attr, int def) =>
            int.TryParse((string?)el?.Attribute(w + attr), out var v) ? v : def;
        int page = Val(sect?.Element(w + "pgSz"), "w", 11906);
        var mar = sect?.Element(w + "pgMar");
        int width = page - Val(mar, "left", 1701) - Val(mar, "right", 850);
        return width > 1000 ? width : 9355;
    }

    static XElement BuildTable(List<List<string>> rows, int cols, List<string?> aligns, XElement? rPr, WordStyles styles, int width)
    {
        int colW = width / Math.Max(1, cols);
        var tblPr = new XElement(w + "tblPr");
        if (styles.TableGrid != null) tblPr.Add(new XElement(w + "tblStyle", new XAttribute(w + "val", styles.TableGrid)));
        tblPr.Add(new XElement(w + "tblW", new XAttribute(w + "w", "0"), new XAttribute(w + "type", "auto")));
        if (styles.TableGrid == null)
        {
            XElement B(string side) => new(w + side, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", "4"),
                new XAttribute(w + "space", "0"), new XAttribute(w + "color", "auto"));
            tblPr.Add(new XElement(w + "tblBorders", B("top"), B("left"), B("bottom"), B("right"), B("insideH"), B("insideV")));
        }
        tblPr.Add(new XElement(w + "tblLook", new XAttribute(w + "val", "04A0"), new XAttribute(w + "firstRow", "1"),
            new XAttribute(w + "lastRow", "0"), new XAttribute(w + "firstColumn", "1"), new XAttribute(w + "lastColumn", "0"),
            new XAttribute(w + "noHBand", "0"), new XAttribute(w + "noVBand", "1")));

        var tbl = new XElement(w + "tbl", tblPr,
            new XElement(w + "tblGrid", Enumerable.Range(0, cols).Select(_ => new XElement(w + "gridCol", new XAttribute(w + "w", colW)))));

        for (int ri = 0; ri < rows.Count; ri++)
        {
            var tr = new XElement(w + "tr");
            if (ri == 0) tr.Add(new XElement(w + "trPr", new XElement(w + "tblHeader")));
            for (int c = 0; c < cols; c++)
            {
                var text = c < rows[ri].Count ? rows[ri][c] : "";
                var p = new XElement(w + "p");
                var align = c < aligns.Count ? aligns[c] : null;
                if (align != null) p.Add(new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", align))));
                if (text != "")
                {
                    var runPr = rPr == null ? new XElement(w + "rPr") : new XElement(rPr);
                    if (ri == 0)
                        foreach (var n in new[] { "b", "bCs" }) InsertOrdered(runPr, new XElement(w + n), WordRPrOrder);
                    var t = new XElement(w + "t", text);
                    Preserve(t);
                    p.Add(new XElement(w + "r", runPr.HasElements || runPr.HasAttributes ? runPr : null, t));
                }
                tr.Add(new XElement(w + "tc",
                    new XElement(w + "tcPr", new XElement(w + "tcW", new XAttribute(w + "w", colW), new XAttribute(w + "type", "dxa"))),
                    p));
            }
            tbl.Add(tr);
        }
        return tbl;
    }

    // ---------------- стили Word и связи части ----------------

    sealed class WordStyles
    {
        readonly Dictionary<int, string> headings = new();
        public string? Hyperlink, TableGrid;

        public string? Heading(int level) => headings.TryGetValue(level, out var id) ? id : null;

        /// <summary>Ищет стили по встроенным английским именам («heading 1», «Hyperlink», «Table Grid»):
        /// в русском Word идентификаторы другие («1», «a3»), а имена — те же.</summary>
        public static WordStyles Load(OoxmlPackage p)
        {
            var s = new WordStyles();
            XDocument? doc;
            try { doc = p.Xml("word/styles.xml"); } catch { return s; }
            if (doc?.Root == null) return s;
            foreach (var st in doc.Root.Elements(w + "style"))
            {
                var id = (string?)st.Attribute(w + "styleId");
                var name = ((string?)st.Element(w + "name")?.Attribute(w + "val") ?? "").Trim().ToLowerInvariant();
                if (id == null) continue;
                if (name.StartsWith("heading ") && int.TryParse(name[8..], out var lvl) && !s.headings.ContainsKey(lvl))
                    s.headings[lvl] = id;
                else if (name == "hyperlink") s.Hyperlink ??= id;
                else if (name == "table grid") s.TableGrid ??= id;
            }
            return s;
        }
    }

    /// <summary>Файл связей части (например, word/_rels/document.xml.rels): добавление внешних ссылок.</summary>
    sealed class PartRels
    {
        readonly OoxmlPackage p;
        readonly string name;
        XDocument? doc;
        bool dirty;

        public PartRels(OoxmlPackage p, string partName)
        {
            this.p = p;
            int slash = partName.LastIndexOf('/');
            name = (slash >= 0 ? partName[..(slash + 1)] : "") + "_rels/" + partName[(slash + 1)..] + ".rels";
        }

        public string AddHyperlink(string url)
        {
            doc ??= p.Xml(name) ?? new XDocument(new XElement(XName.Get("Relationships", OoxmlPackage.NsRel)));
            var rel = XName.Get("Relationship", OoxmlPackage.NsRel);
            var existing = doc.Root!.Elements(rel).FirstOrDefault(r =>
                (string?)r.Attribute("Type") == RelHyperlink && (string?)r.Attribute("Target") == url);
            if (existing != null) return (string)existing.Attribute("Id")!;
            var ids = doc.Root.Elements(rel).Select(r => (string?)r.Attribute("Id")).ToHashSet();
            int n = 1;
            while (ids.Contains("rIdMc" + n)) n++;
            var id = "rIdMc" + n;
            doc.Root.Add(new XElement(rel, new XAttribute("Id", id), new XAttribute("Type", RelHyperlink),
                new XAttribute("Target", url), new XAttribute("TargetMode", "External")));
            dirty = true;
            return id;
        }

        public void Save()
        {
            if (!dirty || doc == null) return;
            p.EnsureDefault("rels", "application/vnd.openxmlformats-package.relationships+xml");
            p.SetXml(name, doc);
            dirty = false;
        }
    }

// ---------------- alt-текст и имена картинок ----------------

    public static bool IsSuspiciousName(string v) =>
        Signatures.PathLike.IsMatch(v) || Signatures.ImageName.IsMatch(v) || Signatures.Ai.IsMatch(v);

    public static bool IsAltPart(string name)
    {
        var n = name.ToLowerInvariant();
        return n.EndsWith(".xml") && (n.StartsWith("word/") || n.StartsWith("ppt/slides/") ||
               n.StartsWith("ppt/slidelayouts/") || n.StartsWith("ppt/slidemasters/") ||
               n.StartsWith("ppt/notesslides/") || n.StartsWith("xl/drawings/"));
    }

    static int CleanAlt(OoxmlPackage p)
    {
        int count = 0;
        foreach (var e in p.Entries.Where(en => IsAltPart(en.Name)).ToList())
        {
            if (!OoxmlPackage.ContainsAscii(e.Data, "descr=") && !OoxmlPackage.ContainsAscii(e.Data, "name=")) continue;
            var doc = p.Xml(e.Name);
            if (doc?.Root == null) continue;
            bool changed = false;
            foreach (var el in doc.Root.Descendants().Where(d => d.Name.LocalName is "docPr" or "cNvPr"))
            {
                foreach (var attr in new[] { "descr", "title" })
                {
                    var v = (string?)el.Attribute(attr);
                    if (string.IsNullOrEmpty(v) || !IsSuspiciousName(v)) continue;
                    el.Attribute(attr)!.Remove();
                    changed = true;
                    count++;
                }
                var name = (string?)el.Attribute("name");
                if (!string.IsNullOrEmpty(name) && IsSuspiciousName(name))
                {
                    el.SetAttributeValue("name", "Рисунок " + ((string?)el.Attribute("id") ?? "1"));
                    changed = true;
                    count++;
                }
            }
            if (changed) p.SetXml(e.Name, doc);
        }
        return count;
    }
}
