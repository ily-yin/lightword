namespace LightWord.Models;

/// <summary>
/// 一段具有相同格式的连续文本。对应 OOXML 中的 w:r。
/// </summary>
public sealed class TextRun
{
    public string Text { get; set; } = string.Empty;
    public RunStyle Style { get; set; } = new();

    public TextRun() { }

    public TextRun(string text, RunStyle? style = null)
    {
        Text = text;
        if (style is not null)
            Style = style.Clone();
    }
}
