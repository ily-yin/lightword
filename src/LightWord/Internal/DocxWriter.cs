using System.IO.Compression;
using System.Text;
using LightWord.Models;

namespace LightWord.Internal;

/// <summary>
/// 把 WordDocument 序列化为符合 OOXML 规范的 .docx（本质是 ZIP 包）。
/// 完全基于 BCL，不依赖任何 Office 组件或第三方库。
/// </summary>
internal static class DocxWriter
{
    public static void Write(WordDocument doc, Stream stream)
    {
        // leaveOpen=true：由调用方负责关闭传入的流
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);

        WriteEntry(zip, "[Content_Types].xml", BuildContentTypes());
        WriteEntry(zip, "_rels/.rels", BuildRootRels());
        WriteEntry(zip, "docProps/core.xml", BuildCore(doc.Properties));
        WriteEntry(zip, "docProps/app.xml", BuildApp());
        WriteEntry(zip, "word/_rels/document.xml.rels", BuildDocumentRels());
        WriteEntry(zip, "word/styles.xml", BuildStyles());
        WriteEntry(zip, "word/document.xml", BuildDocument(doc));
    }

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(content);
    }

    private static string BuildContentTypes() =>
        $"{Ooxml.XmlHeader}" +
        $"<Types xmlns=\"{Ooxml.ContentTypes}\">" +
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
        "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
        "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
        "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>" +
        "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>" +
        "</Types>";

    private static string BuildRootRels() =>
        $"{Ooxml.XmlHeader}" +
        $"<Relationships xmlns=\"{Ooxml.PackageRel}\">" +
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" +
        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>" +
        "</Relationships>";

    private static string BuildDocumentRels() =>
        $"{Ooxml.XmlHeader}" +
        $"<Relationships xmlns=\"{Ooxml.PackageRel}\">" +
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
        "</Relationships>";

    private static string BuildCore(CoreProperties p)
    {
        var now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
        return $"{Ooxml.XmlHeader}" +
            $"<cp:coreProperties xmlns:cp=\"{Ooxml.Cp}\" xmlns:dc=\"{Ooxml.Dc}\" xmlns:dcterms=\"{Ooxml.DcTerms}\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
            $"<dc:title>{Ooxml.Escape(p.Title)}</dc:title>" +
            $"<dc:creator>{Ooxml.Escape(p.Author)}</dc:creator>" +
            $"<cp:lastModifiedBy>{Ooxml.Escape(p.LastModifiedBy)}</cp:lastModifiedBy>" +
            $"<dcterms:created xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:created>" +
            $"<dcterms:modified xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:modified>" +
            "</cp:coreProperties>";
    }

    private static string BuildApp() =>
        $"{Ooxml.XmlHeader}" +
        "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" " +
        "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
        "<Application>LightWord</Application>" +
        "</Properties>";

    private static string BuildStyles()
    {
        var sb = new StringBuilder();
        sb.Append(Ooxml.XmlHeader);
        sb.Append($"<w:styles xmlns:w=\"{Ooxml.W}\">");

        // docDefaults：默认字体与字号
        sb.Append("<w:docDefaults><w:rPrDefault><w:rPr>");
        sb.Append("<w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:eastAsia=\"SimSun\" w:cs=\"Calibri\"/>");
        sb.Append("<w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/>");
        sb.Append("</w:rPr></w:rPrDefault></w:docDefaults>");

        AppendParagraphStyle(sb, "Normal", "Normal", isDefault: true,
            "<w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/>", null);

        AppendParagraphStyle(sb, "Title", "Title", isDefault: false,
            "<w:b/><w:sz w:val=\"52\"/><w:szCs w:val=\"52\"/>",
            "<w:spacing w:after=\"200\"/>");

        AppendParagraphStyle(sb, "Heading1", "heading 1", isDefault: false,
            "<w:b/><w:sz w:val=\"32\"/><w:szCs w:val=\"32\"/><w:color w:val=\"2F5496\"/>",
            "<w:spacing w:before=\"240\" w:after=\"120\"/><w:outlineLvl w:val=\"0\"/>");

        AppendParagraphStyle(sb, "Heading2", "heading 2", isDefault: false,
            "<w:b/><w:sz w:val=\"26\"/><w:szCs w:val=\"26\"/><w:color w:val=\"2F5496\"/>",
            "<w:spacing w:before=\"200\" w:after=\"100\"/><w:outlineLvl w:val=\"1\"/>");

        AppendParagraphStyle(sb, "Heading3", "heading 3", isDefault: false,
            "<w:b/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/><w:color w:val=\"1F3763\"/>",
            "<w:spacing w:before=\"160\" w:after=\"80\"/><w:outlineLvl w:val=\"2\"/>");

        sb.Append("</w:styles>");
        return sb.ToString();
    }

    private static void AppendParagraphStyle(StringBuilder sb, string id, string name,
        bool isDefault, string rPr, string? pPr)
    {
        sb.Append($"<w:style w:type=\"paragraph\" w:styleId=\"{id}\"");
        if (isDefault) sb.Append(" w:default=\"1\"");
        sb.Append(">");
        sb.Append($"<w:name w:val=\"{Ooxml.EscapeAttribute(name)}\"/>");
        sb.Append("<w:qFormat/>");
        if (pPr is not null) sb.Append($"<w:pPr>{pPr}</w:pPr>");
        sb.Append($"<w:rPr>{rPr}</w:rPr>");
        sb.Append("</w:style>");
    }

    private static string BuildDocument(WordDocument doc)
    {
        var sb = new StringBuilder();
        sb.Append(Ooxml.XmlHeader);
        sb.Append($"<w:document xmlns:w=\"{Ooxml.W}\" xmlns:r=\"{Ooxml.R}\">");
        sb.Append("<w:body>");

        foreach (var element in doc.Elements)
        {
            switch (element)
            {
                case Paragraph p:
                    AppendParagraph(sb, p);
                    break;
                case WordTable t:
                    AppendTable(sb, t);
                    break;
            }
        }

        // 节属性：A4 页面 + 常规页边距
        sb.Append("<w:sectPr>" +
            "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" " +
            "w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
            "</w:sectPr>");

        sb.Append("</w:body></w:document>");
        return sb.ToString();
    }

    private static void AppendParagraph(StringBuilder sb, Paragraph p)
    {
        sb.Append("<w:p>");
        if (!string.Equals(p.StyleName, "Normal", StringComparison.OrdinalIgnoreCase))
            sb.Append($"<w:pPr><w:pStyle w:val=\"{Ooxml.EscapeAttribute(p.StyleName)}\"/></w:pPr>");

        if (p.Runs.Count == 0)
        {
            sb.Append("<w:r><w:t xml:space=\"preserve\"></w:t></w:r>");
        }
        else
        {
            foreach (var run in p.Runs)
                AppendRun(sb, run);
        }
        sb.Append("</w:p>");
    }

    private static void AppendRun(StringBuilder sb, TextRun run)
    {
        sb.Append("<w:r>");
        var s = run.Style;

        var rPr = new StringBuilder();
        if (s.Bold) rPr.Append("<w:b/>");
        if (s.Italic) rPr.Append("<w:i/>");
        if (s.Underline) rPr.Append("<w:u w:val=\"single\"/>");
        if (!string.IsNullOrWhiteSpace(s.FontName))
        {
            var f = Ooxml.EscapeAttribute(s.FontName);
            rPr.Append($"<w:rFonts w:ascii=\"{f}\" w:hAnsi=\"{f}\" w:eastAsia=\"{f}\" w:cs=\"{f}\"/>");
        }
        if (!string.IsNullOrWhiteSpace(s.Color))
            rPr.Append($"<w:color w:val=\"{Ooxml.EscapeAttribute(s.Color!.TrimStart('#'))}\"/>");
        if (s.FontSize.HasValue)
        {
            var half = Ooxml.ToHalfPoints(s.FontSize.Value);
            rPr.Append($"<w:sz w:val=\"{half}\"/><w:szCs w:val=\"{half}\"/>");
        }
        if (rPr.Length > 0) sb.Append($"<w:rPr>{rPr}</w:rPr>");

        AppendRunText(sb, run.Text);
        sb.Append("</w:r>");
    }

    /// <summary>把文本写入 w:t，换行转换为 w:br，保留首尾空格。</summary>
    private static void AppendRunText(StringBuilder sb, string text)
    {
        var normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
        var lines = normalized.Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0) sb.Append("<w:br/>");
            sb.Append($"<w:t xml:space=\"preserve\">{Ooxml.Escape(lines[i])}</w:t>");
        }
    }

    private static void AppendTable(StringBuilder sb, WordTable table)
    {
        sb.Append("<w:tbl>");
        sb.Append("<w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>");
        sb.Append("<w:tblBorders>");
        foreach (var edge in new[] { "top", "left", "bottom", "right", "insideH", "insideV" })
            sb.Append($"<w:{edge} w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>");
        sb.Append("</w:tblBorders></w:tblPr>");

        var cols = Math.Max(1, table.ColumnCount);
        sb.Append("<w:tblGrid>");
        for (int c = 0; c < cols; c++)
            sb.Append($"<w:gridCol w:w=\"{(int)(9360.0 / cols)}\"/>");
        sb.Append("</w:tblGrid>");

        for (int r = 0; r < table.Rows.Count; r++)
        {
            sb.Append("<w:tr>");
            if (table.HasHeaderRow && r == 0)
                sb.Append("<w:trPr><w:tblHeader/></w:trPr>");

            var row = table.Rows[r];
            for (int c = 0; c < cols; c++)
            {
                var cellText = c < row.Count ? row[c] : string.Empty;
                var isHeader = table.HasHeaderRow && r == 0;
                sb.Append("<w:tc><w:tcPr><w:tcW w:w=\"0\" w:type=\"auto\"/></w:tcPr>");
                sb.Append("<w:p>");
                if (isHeader)
                    sb.Append("<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>");
                sb.Append("<w:r>");
                if (isHeader) sb.Append("<w:rPr><w:b/></w:rPr>");
                AppendRunText(sb, cellText);
                sb.Append("</w:r></w:p></w:tc>");
            }
            sb.Append("</w:tr>");
        }
        sb.Append("</w:tbl>");
    }
}
