using LightWord;
using LightWord.Models;

var output = Path.Combine(AppContext.BaseDirectory, "demo.docx");

// ---------- 1. 生成 ----------
var doc = new WordDocument();
doc.Properties.Title = "LightWord 演示文档";
doc.Properties.Author = "女王大人";
doc.Properties.LastModifiedBy = "LightWord";

doc.AddTitle("LightWord 生成演示");
doc.AddParagraph("这是一段普通文字，验证中英文与特殊字符：<>&\"' 均正确转义。");

var styled = doc.AddParagraph();
styled.Runs.Add(new TextRun("加粗", new RunStyle { Bold = true }));
styled.Runs.Add(new TextRun("斜体", new RunStyle { Italic = true }));
styled.Runs.Add(new TextRun("下划线", new RunStyle { Underline = true }));
styled.Runs.Add(new TextRun("红色20磅", new RunStyle { Color = "FF0000", FontSize = 20 }));
styled.Runs.Add(new TextRun("微软雅黑", new RunStyle { FontName = "微软雅黑" }));

doc.AddHeading("一级标题", 1);
doc.AddHeading("二级标题", 2);
doc.AddHeading("三级标题", 3);

doc.AddParagraph("第一行\n第二行（换行测试）");

doc.AddTable(new[]
{
    new[] { "姓名", "年龄", "城市" },
    new[] { "张三", "18", "北京" },
    new[] { "李四", "20", "上海" }
}, hasHeaderRow: true);

doc.Save(output);
Console.WriteLine($"[生成] 已保存: {output}  ({new FileInfo(output).Length} bytes)");

// ---------- 2. 加载 ----------
var loaded = WordDocument.Load(output);
Console.WriteLine($"[加载] 正文元素数: {loaded.Elements.Count}");
Console.WriteLine($"[加载] 标题: {loaded.Properties.Title} | 作者: {loaded.Properties.Author}");

// ---------- 3. 断言 ----------
var failures = new List<string>();
void Check(bool cond, string msg)
{
    Console.WriteLine($"  {(cond ? "PASS" : "FAIL")}  {msg}");
    if (!cond) failures.Add(msg);
}

var paragraphs = loaded.Elements.OfType<Paragraph>().ToList();
var tables = loaded.Elements.OfType<WordTable>().ToList();

Check(loaded.Properties.Title == "LightWord 演示文档", "核心属性-Title 往返一致");
Check(loaded.Properties.Author == "女王大人", "核心属性-Author 往返一致");
Check(paragraphs.Count >= 7, $"段落数量 >= 7 (实际 {paragraphs.Count})");
Check(tables.Count == 1, $"表格数量 == 1 (实际 {tables.Count})");

Check(paragraphs[0].StyleName == "Title" && paragraphs[0].Text == "LightWord 生成演示", "Title 样式与文本");
Check(paragraphs.Any(p => p.Text.Contains("<>&\"'")), "特殊字符正确往返");
Check(paragraphs.Any(p => p.Runs.Any(r => r.Style.Bold && r.Text == "加粗")), "加粗样式往返");
Check(paragraphs.Any(p => p.Runs.Any(r => r.Style.Italic && r.Text == "斜体")), "斜体样式往返");
Check(paragraphs.Any(p => p.Runs.Any(r => r.Style.Color == "FF0000" && r.Style.FontSize == 20)), "颜色与字号往返");
Check(paragraphs.Any(p => p.Text.Contains('\n')), "换行往返");

Check(paragraphs.Any(p => p.StyleName == "Heading1" && p.Text == "一级标题"), "Heading1 往返");
Check(paragraphs.Any(p => p.StyleName == "Heading3" && p.Text == "三级标题"), "Heading3 往返");

var t = tables[0];
Check(t.Rows.Count == 3 && t.ColumnCount == 3, "表格结构 3x3");
Check(t.HasHeaderRow, "表头标记往返");
Check(t.Rows[1][0] == "张三" && t.Rows[2][2] == "上海", "表格单元格内容往返");

Console.WriteLine();
if (failures.Count == 0)
    Console.WriteLine("=== 全部断言通过 ✅ 生成→加载→解析 闭环验证成功 ===");
else
{
    Console.WriteLine($"=== {failures.Count} 项断言失败 ❌ ===");
    Environment.ExitCode = 1;
}
