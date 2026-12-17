// 模拟外部用户：仅通过 NuGet 包引用 LightWord，验证 API 可用
using LightWord;
using LightWord.Models;

var doc = new WordDocument();
doc.Properties.Title = "NuGet 消费验证";
doc.Properties.Author = "External Consumer";

doc.AddHeading("来自 NuGet 包的文档", 1);
var p = doc.AddParagraph();
p.Runs.Add(new TextRun("包引用成功！", new RunStyle { Bold = true, Color = "007ACC", FontSize = 18 }));
doc.AddTable(new[] { new[] { "A", "B" }, new[] { "1", "2" } });

var path = Path.Combine(AppContext.BaseDirectory, "nuget-consumed.docx");
doc.Save(path);

var loaded = WordDocument.Load(path);
var ok = loaded.Properties.Title == "NuGet 消费验证"
      && loaded.Elements.OfType<Paragraph>().Any(x => x.Text == "来自 NuGet 包的文档")
      && loaded.Elements.OfType<WordTable>().Count() == 1;

Console.WriteLine($"[NuGet 消费] 包还原成功，文档大小 {new FileInfo(path).Length} bytes");
Console.WriteLine($"[NuGet 消费] 回读元素数: {loaded.Elements.Count}");
Console.WriteLine(ok ? "=== NuGet 包引用验证通过 ✅ ===" : "=== 验证失败 ❌ ===");
if (!ok) Environment.ExitCode = 1;
