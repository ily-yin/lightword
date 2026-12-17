namespace LightWord.Models;

/// <summary>
/// 文本运行样式。对应 OOXML 中的 w:rPr。
/// </summary>
public sealed class RunStyle
{
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }

    /// <summary>字号（磅）。null 表示继承默认样式。</summary>
    public double? FontSize { get; set; }

    /// <summary>字体名，例如 "Arial"、"微软雅黑"。</summary>
    public string? FontName { get; set; }

    /// <summary>十六进制颜色，形如 "FF0000"（不带 #）。</summary>
    public string? Color { get; set; }

    public RunStyle Clone() => new()
    {
        Bold = Bold,
        Italic = Italic,
        Underline = Underline,
        FontSize = FontSize,
        FontName = FontName,
        Color = Color
    };
}
