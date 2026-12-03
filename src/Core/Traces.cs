using System.Text;
using System.Xml.Linq;

namespace MetaCleaner.Core;

/// <summary>
/// Следы компьютера и организации вне свойств документа: путь к шаблону Word
/// (часто «C:\Users\Имя\…»), имя принтера в настройках печати, ссылки на локальные файлы,
/// метки конфиденциальности Microsoft Purview, данные SharePoint, надстройки Office.
/// </summary>
public static class Traces
{
    static readonly XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XName Rel = XName.Get("Relationship", OoxmlPackage.NsRel);
    const string RelTemplate = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate";
    const string BibliographyNs = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";

    const string Auto = "Авто", Manual = "Вручную";

    // ---------------- проверка ----------------

    public static void Inspect(OoxmlPackage p, InspectResult r)
    {
        void Add(Severity s, string msg, string fix) =>
            r.Findings.Add(new Finding { Severity = s, Category = "Компьютер", Message = msg, Fix = fix });

        var template = TemplatePath(p);
        if (template != null)
            Add(LooksPersonal(template) ? Severity.Medium : Severity.Low, $"Путь к шаблону Word: {Trunc(template, 90)}", Auto);

        var printers = PrinterParts(p).Select(n => PrinterName(p.Get(n)!)).Where(n => n != "").Distinct().ToList();
        int printerParts = PrinterParts(p).Count;
        if (printerParts > 0)
            Add(Severity.Low, "Настройки печати" + (printers.Count > 0 ? $" с именем принтера: {string.Join(", ", printers.Take(3))}" : ""), Auto);

        var local = LocalLinks(p).Where(t => t != template).Distinct().ToList();
        if (local.Count > 0)
            Add(local.Any(LooksPersonal) ? Severity.Medium : Severity.Low,
                $"Ссылки на файлы на компьютере ({local.Count}): {string.Join(", ", local.Take(2).Select(t => Trunc(t, 70)))}", Manual);

        if (p.Has("docMetadata/LabelInfo.xml"))
            Add(Severity.Info, "Метка конфиденциальности Microsoft 365 (содержит идентификатор организации)", Manual);

        var custom = CustomXmlKinds(p);
        if (custom.Count > 0)
            Add(Severity.Info, $"Служебные данные customXml: {string.Join(", ", custom.Take(3))}", Manual);

        int addins = p.Entries.Count(e => e.Name.Contains("webextensions/webextension", StringComparison.OrdinalIgnoreCase) &&
                                          e.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
        if (addins > 0) Add(Severity.Info, $"Сведения о надстройках Office: {addins}", Manual);
    }

    // ---------------- чистка ----------------

    /// <summary>Убирает путь к шаблону и настройки печати. Возвращает описание сделанного.</summary>
    public static List<string> Clean(OoxmlPackage p)
    {
        var done = new List<string>();

        // путь к шаблону: <w:attachedTemplate r:id="…"/> в settings.xml + связь в settings.xml.rels
        var settings = p.Xml("word/settings.xml");
        var at = settings?.Root?.Element(w + "attachedTemplate");
        if (at != null)
        {
            var id = (string?)at.Attribute(rNs + "id");
            at.Remove();
            p.SetXml("word/settings.xml", settings!);
            var rels = p.Xml("word/_rels/settings.xml.rels");
            var rel = rels?.Root?.Elements(Rel).FirstOrDefault(e => (string?)e.Attribute("Id") == id ||
                                                                     (string?)e.Attribute("Type") == RelTemplate);
            if (rel != null) { rel.Remove(); p.SetXml("word/_rels/settings.xml.rels", rels!); }
            done.Add("убран путь к шаблону Word");
        }

        var printers = PrinterParts(p);
        foreach (var part in printers) RemovePart(p, part);
        if (printers.Count > 0) done.Add($"удалены настройки печати (имя принтера): {printers.Count}");
        return done;
    }

    /// <summary>Удаляет часть пакета вместе со всеми связями на неё и её типом содержимого.</summary>
    public static void RemovePart(OoxmlPackage p, string part)
    {
        p.Remove(part);
        p.RemoveOverride("/" + part);
        foreach (var e in p.Entries.Where(e => e.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if (!OoxmlPackage.ContainsAscii(e.Data, Path.GetFileName(part))) continue;
            var x = p.Xml(e.Name);
            if (x?.Root == null) continue;
            var dead = x.Root.Elements(Rel).Where(rel => (string?)rel.Attribute("TargetMode") != "External" &&
                string.Equals(Resolve(e.Name, (string?)rel.Attribute("Target") ?? ""), part, StringComparison.OrdinalIgnoreCase)).ToList();
            if (dead.Count == 0) continue;
            var ids = dead.Select(d => (string?)d.Attribute("Id")).ToHashSet();
            dead.ForEach(d => d.Remove());
            p.SetXml(e.Name, x);
            RemoveIdRefs(p, SourceOf(e.Name), ids);
        }
    }

    /// <summary>Убирает из части-источника элементы, ссылающиеся на удалённые связи (например, w:printerSettings r:id).</summary>
    static void RemoveIdRefs(OoxmlPackage p, string source, HashSet<string?> ids)
    {
        if (source == "" || !p.Has(source)) return;
        var x = p.Xml(source);
        if (x?.Root == null) return;
        var refs = x.Root.Descendants().Where(el => ids.Contains((string?)el.Attribute(rNs + "id"))).ToList();
        if (refs.Count == 0) return;
        // w:printerSettings — только ссылка, её убираем целиком; у pageSetup в Excel остальные
        // параметры печати (ориентация, масштаб) нужны, поэтому снимается только атрибут
        foreach (var el in refs)
            if (el.Name.LocalName == "printerSettings") el.Remove();
            else el.Attribute(rNs + "id")!.Remove();
        p.SetXml(source, x);
    }

    // ---------------- вспомогательное ----------------

    static string? TemplatePath(OoxmlPackage p)
    {
        var rels = p.Xml("word/_rels/settings.xml.rels");
        var t = (string?)rels?.Root?.Elements(Rel).FirstOrDefault(e => (string?)e.Attribute("Type") == RelTemplate)?.Attribute("Target");
        return string.IsNullOrEmpty(t) ? null : Uri.UnescapeDataString(t);
    }

    static List<string> PrinterParts(OoxmlPackage p) =>
        p.Entries.Where(e => e.Name.Contains("/printerSettings/", StringComparison.OrdinalIgnoreCase)).Select(e => e.Name).ToList();

    /// <summary>Имя принтера — первые 32 символа UTF-16 структуры DEVMODE.</summary>
    public static string PrinterName(byte[] data)
    {
        if (data.Length < 64) return "";
        var s = Encoding.Unicode.GetString(data, 0, 64);
        int z = s.IndexOf('\0');
        s = (z >= 0 ? s[..z] : s).Trim();
        return s.All(c => !char.IsControl(c)) ? s : "";
    }

    static IEnumerable<string> LocalLinks(OoxmlPackage p)
    {
        foreach (var e in p.Entries.Where(e => e.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            if (!OoxmlPackage.ContainsAscii(e.Data, "External")) continue;
            var x = p.Xml(e.Name);
            foreach (var rel in x?.Root?.Elements(Rel) ?? Enumerable.Empty<XElement>())
            {
                if ((string?)rel.Attribute("TargetMode") != "External") continue;
                var t = Uri.UnescapeDataString((string?)rel.Attribute("Target") ?? "");
                if (t.StartsWith("file:", StringComparison.OrdinalIgnoreCase) || Signatures.PathLike.IsMatch(t)) yield return t;
            }
        }
    }

    static bool LooksPersonal(string path) =>
        path.Contains("users", StringComparison.OrdinalIgnoreCase) || path.Contains("/home/", StringComparison.OrdinalIgnoreCase) ||
        path.Contains("documents and settings", StringComparison.OrdinalIgnoreCase);

    static List<string> CustomXmlKinds(OoxmlPackage p)
    {
        var kinds = new List<string>();
        foreach (var e in p.Entries.Where(e => e.Name.StartsWith("customXml/item", StringComparison.OrdinalIgnoreCase) &&
                                               !e.Name.Contains("Props", StringComparison.OrdinalIgnoreCase) &&
                                               e.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            XDocument? x;
            try { x = p.Xml(e.Name); } catch { continue; }
            var ns = x?.Root?.Name.NamespaceName ?? "";
            if (ns == BibliographyNs) continue; // список литературы Word — обычное дело
            var root = x?.Root?.Name.LocalName ?? "";
            kinds.Add(ns.Contains("sharepoint", StringComparison.OrdinalIgnoreCase) || root == "properties" ? "свойства SharePoint" : root);
        }
        return kinds.Distinct().ToList();
    }

    /// <summary>Часть, которой принадлежит файл связей: «word/_rels/settings.xml.rels» → «word/settings.xml».</summary>
    static string SourceOf(string relsName)
    {
        int i = relsName.IndexOf("_rels/", StringComparison.OrdinalIgnoreCase);
        if (i < 0) return "";
        return relsName[..i] + relsName[(i + 6)..^5];
    }

    /// <summary>Путь части по цели связи (относительной к папке источника или абсолютной).</summary>
    static string Resolve(string relsName, string target)
    {
        if (target.StartsWith('/')) return target.TrimStart('/');
        int i = relsName.IndexOf("_rels/", StringComparison.OrdinalIgnoreCase);
        var baseDir = i < 0 ? "" : relsName[..i];
        var parts = new List<string>(baseDir.Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var seg in target.Split('/'))
        {
            if (seg == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (seg != "." && seg != "") parts.Add(seg);
        }
        return string.Join('/', parts);
    }

    static string Trunc(string s, int n) => s.Length > n ? s[..n] + "…" : s;
}
