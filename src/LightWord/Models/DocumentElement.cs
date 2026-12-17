namespace LightWord.Models;

/// <summary>文档正文元素的抽象基类，用于保持段落与表格的交错顺序。</summary>
public abstract class DocumentElement
{
}

/// <summary>
/// 段落。对应 OOXML 中的 w:p。
/// </summary>
public sealed class Paragraph : DocumentElement
{
    /// <summary>段落样式名：Normal / Title / Heading1..Heading3。</summary>
    public string StyleName { get; set; } = "Normal";

    public List<TextRun> Runs { get; } = new();

    /// <summary>拼接该段落所有文本运行的纯文本。</summary>
    public string Text => string.Concat(Runs.Select(r => r.Text));

    public Paragraph() { }

    public Paragraph(string text, RunStyle? style = null)
    {
        Runs.Add(new TextRun(text, style));
    }

    public Paragraph(string text, string styleName, RunStyle? runStyle = null)
    {
        StyleName = styleName;
        Runs.Add(new TextRun(text, runStyle));
    }
}

/// <summary>
/// 表格。对应 OOXML 中的 w:tbl。
/// </summary>
public sealed class WordTable : DocumentElement
{
    public List<List<string>> Rows { get; } = new();

    /// <summary>是否把第一行标记为表头（跨页重复）。</summary>
    public bool HasHeaderRow { get; set; }

    public int ColumnCount => Rows.Count == 0 ? 0 : Rows.Max(r => r.Count);

    public WordTable() { }

    public WordTable(IEnumerable<IEnumerable<string>> rows, bool hasHeaderRow = true)
    {
        HasHeaderRow = hasHeaderRow;
        foreach (var row in rows)
            Rows.Add(row.Select(c => c ?? string.Empty).ToList());
    }
}

/// <summary>文档核心属性（作者、标题等）。</summary>
public sealed class CoreProperties
{
    public string Title { get; set; } = string.Empty;
    public string Author { get; set; } = string.Empty;
    public string LastModifiedBy { get; set; } = string.Empty;
}
