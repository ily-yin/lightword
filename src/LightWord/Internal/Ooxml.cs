using System.Security;

namespace LightWord.Internal;

/// <summary>OOXML 命名空间常量与 XML 辅助方法。</summary>
internal static class Ooxml
{
    public const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    public const string ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    public const string Dc = "http://purl.org/dc/elements/1.1/";
    public const string DcTerms = "http://purl.org/dc/terms/";
    public const string Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    public const string Xml = "http://www.w3.org/XML/1998/namespace";

    public const string XmlHeader = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    /// <summary>转义 XML 文本节点中的特殊字符。</summary>
    public static string Escape(string? value)
        => string.IsNullOrEmpty(value) ? string.Empty : SecurityElement.Escape(value)!;

    /// <summary>转义 XML 属性值中的特殊字符（引号也要转义）。</summary>
    public static string EscapeAttribute(string? value)
        => Escape(value).Replace("\"", "&quot;");

    /// <summary>把磅值转换成 OOXML 的半磅单位（w:sz）。</summary>
    public static string ToHalfPoints(double points)
        => ((int)Math.Round(points * 2)).ToString(System.Globalization.CultureInfo.InvariantCulture);
}
