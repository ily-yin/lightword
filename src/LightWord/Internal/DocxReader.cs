using System.IO.Compression;
using System.Xml.Linq;
using LightWord.Models;

namespace LightWord.Internal;

/// <summary>
/// 把 .docx 解析回 WordDocument 对象模型，基于 System.Xml.Linq，零第三方依赖。
/// </summary>
internal static class DocxReader
{
    private static readonly XNamespace W = Ooxml.W;
    private static readonly XNamespace Dc = Ooxml.Dc;
    private static readonly XNamespace Cp = Ooxml.Cp;
    private static readonly XNamespace DcTerms = Ooxml.DcTerms;

    public static WordDocument Load(Stream stream)
    {
        var doc = new WordDocument();
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

        ReadCoreProperties(zip, doc.Properties);

        var documentEntry = zip.GetEntry("word/document.xml")
            ?? throw new InvalidDataException("不是有效的 .docx：缺少 word/document.xml。");

        using var docStream = documentEntry.Open();
        var xml = XDocument.Load(docStream);
        var body = xml.Root?.Element(W + "body")
            ?? throw new InvalidDataException("document.xml 结构无效：缺少 w:body。");

        foreach (var node in body.Elements())
        {
            if (node.Name == W + "p")
                doc.Elements.Add(ReadParagraph(node));
            else if (node.Name == W + "tbl")
                doc.Elements.Add(ReadTable(node));
        }
        return doc;
    }

    private static void ReadCoreProperties(ZipArchive zip, CoreProperties props)
    {
        var entry = zip.GetEntry("docProps/core.xml");
        if (entry is null) return;

        using var s = entry.Open();
        var xml = XDocument.Load(s);
        var root = xml.Root;
        if (root is null) return;

        props.Title = Value(root, Dc + "title");
        props.Author = Value(root, Dc + "creator");
        props.LastModifiedBy = Value(root, Cp + "lastModifiedBy");
    }

    private static string Value(XElement root, XName name)
        => root.Element(name)?.Value ?? string.Empty;

    private static Paragraph ReadParagraph(XElement p)
    {
        var para = new Paragraph();
        var pPr = p.Element(W + "pPr");
        var style = pPr?.Element(W + "pStyle")?.Attribute(W + "val")?.Value;
        if (!string.IsNullOrEmpty(style))
            para.StyleName = style!;

        foreach (var r in p.Elements(W + "r"))
        {
            var run = new TextRun();
            var rPr = r.Element(W + "rPr");
            if (rPr is not null)
                ApplyRunStyle(rPr, run.Style);

            var text = ReadRunText(r);
            if (text.Length > 0)
            {
                run.Text = text;
                para.Runs.Add(run);
            }
        }

        // 兜底：若段落无 w:r 但有其他文本节点（如 hyperlink 内的 run）
        if (para.Runs.Count == 0)
        {
            var text = string.Concat(p.Descendants(W + "t").Select(t => t.Value));
            if (text.Length > 0) para.Runs.Add(new TextRun(text));
        }
        return para;
    }

    private static string ReadRunText(XElement run)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var child in run.Elements())
        {
            if (child.Name == W + "t")
                sb.Append(child.Value);
            else if (child.Name == W + "br" || child.Name == W + "cr")
                sb.Append('\n');
            else if (child.Name == W + "tab")
                sb.Append('\t');
        }
        return sb.ToString();
    }

    private static void ApplyRunStyle(XElement rPr, RunStyle style)
    {
        style.Bold = rPr.Element(W + "b") is not null;
        style.Italic = rPr.Element(W + "i") is not null;
        style.Underline = rPr.Element(W + "u") is not null;

        var fonts = rPr.Element(W + "rFonts");
        style.FontName = fonts?.Attribute(W + "ascii")?.Value
            ?? fonts?.Attribute(W + "hAnsi")?.Value;

        style.Color = rPr.Element(W + "color")?.Attribute(W + "val")?.Value;

        var sz = rPr.Element(W + "sz")?.Attribute(W + "val")?.Value;
        if (sz is not null && int.TryParse(sz, out var half))
            style.FontSize = half / 2.0;
    }

    private static WordTable ReadTable(XElement tbl)
    {
        var table = new WordTable();
        var rows = tbl.Elements(W + "tr").ToList();

        table.HasHeaderRow = rows.FirstOrDefault()?
            .Element(W + "trPr")?.Element(W + "tblHeader") is not null;

        foreach (var tr in rows)
        {
            var cells = new List<string>();
            foreach (var tc in tr.Elements(W + "tc"))
            {
                var cellText = string.Concat(
                    tc.Descendants(W + "t").Select(t => t.Value));
                cells.Add(cellText);
            }
            table.Rows.Add(cells);
        }
        return table;
    }
}
