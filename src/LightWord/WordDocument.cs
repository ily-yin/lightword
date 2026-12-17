using LightWord.Internal;
using LightWord.Models;

namespace LightWord;

/// <summary>
/// Word 文档对象模型入口。可在无 Office 环境下创建、保存 .docx 文件。
/// </summary>
public sealed class WordDocument
{
    /// <summary>正文元素，按加入顺序排列（段落与表格可交错）。</summary>
    public List<DocumentElement> Elements { get; } = new();

    /// <summary>所有段落（按出现顺序）。</summary>
    public IEnumerable<Paragraph> Paragraphs => Elements.OfType<Paragraph>();

    /// <summary>所有表格（按出现顺序）。</summary>
    public IEnumerable<WordTable> Tables => Elements.OfType<WordTable>();

    /// <summary>文档核心属性。</summary>
    public CoreProperties Properties { get; set; } = new();

    /// <summary>追加一个普通段落，返回该段落以便进一步设置 Runs。</summary>
    public Paragraph AddParagraph(string text, RunStyle? style = null)
    {
        var p = new Paragraph(text, style);
        Elements.Add(p);
        return p;
    }

    /// <summary>追加一个空段落。</summary>
    public Paragraph AddParagraph()
    {
        var p = new Paragraph();
        Elements.Add(p);
        return p;
    }

    /// <summary>追加标题段落，level 取值 1~3。</summary>
    public Paragraph AddHeading(string text, int level = 1, RunStyle? style = null)
    {
        if (level < 1 || level > 3)
            throw new ArgumentOutOfRangeException(nameof(level), "标题级别仅支持 1~3。");

        var p = new Paragraph(text, $"Heading{level}", style);
        Elements.Add(p);
        return p;
    }

    /// <summary>追加标题样式段落（Title）。</summary>
    public Paragraph AddTitle(string text, RunStyle? style = null)
    {
        var p = new Paragraph(text, "Title", style);
        Elements.Add(p);
        return p;
    }

    /// <summary>追加表格。</summary>
    public WordTable AddTable(IEnumerable<IEnumerable<string>> rows, bool hasHeaderRow = true)
    {
        var table = new WordTable(rows, hasHeaderRow);
        Elements.Add(table);
        return table;
    }

    /// <summary>保存为 .docx 文件。</summary>
    public void Save(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            throw new ArgumentException("路径不能为空。", nameof(path));

        using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
        Save(fs);
    }

    /// <summary>把 .docx 写入任意流。</summary>
    public void Save(Stream stream)
    {
        DocxWriter.Write(this, stream);
    }

    /// <summary>从 .docx 文件加载文档。</summary>
    public static WordDocument Load(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            throw new ArgumentException("路径不能为空。", nameof(path));

        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return Load(fs);
    }

    /// <summary>从流加载 .docx 文档。</summary>
    public static WordDocument Load(Stream stream)
    {
        return DocxReader.Load(stream);
    }
}
