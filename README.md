# LightWord

> 零依赖的轻量 Word（.docx）读写库 · A lightweight, zero-dependency Word (.docx) reader/writer for .NET

无需安装 Microsoft Office，纯 BCL 实现 OOXML 打包与解析。docx 本质是 ZIP + XML，LightWord 直接手写最小合格 OOXML 包，不依赖任何 Office COM 组件或第三方库。

No Microsoft Office required. Built entirely on the .NET Base Class Library — LightWord writes a minimal valid OOXML package (ZIP + XML) from scratch, with zero third-party dependencies.

## ✨ 特性 / Features

| 特性 Feature | 状态 Status |
|---|---|
| 生成 .docx（段落、标题、表格）Generate documents | ✅ |
| 读取/解析 .docx（文本、样式、表格、核心属性）Read & parse | ✅ |
| 文本样式（粗体/斜体/下划线/字号/字体/颜色）Text styling | ✅ |
| 核心属性（标题/作者）Core properties | ✅ |
| 特殊字符转义、换行处理 XML escaping & line breaks | ✅ |
| 多目标框架 netstandard2.0 + net10.0 Multi-targeting | ✅ |
| 零第三方依赖 Zero dependencies | ✅ |
| 编辑已有文档 / 模板填充 Editing & template fill | 🚧 计划中 Planned |
| 图片 / 页眉页脚 Images, headers & footers | 🚧 计划中 Planned |

## 📦 安装 / Install

```bash
dotnet add package LightWord --version 1.0.0
```

兼容目标框架 / Supported target frameworks：
- `netstandard2.0`（.NET Framework 4.6.1+ / .NET Core 2.0+ / .NET 5+）
- `net10.0`

## 🚀 快速开始 / Quick Start

### 生成文档 / Create a document

```csharp
using LightWord;
using LightWord.Models;

var doc = new WordDocument();
doc.Properties.Title = "演示文档";
doc.Properties.Author = "Author";

doc.AddTitle("LightWord 演示");
doc.AddHeading("一级标题", 1);

var p = doc.AddParagraph();
p.Runs.Add(new TextRun("加粗", new RunStyle { Bold = true }));
p.Runs.Add(new TextRun("红色20磅", new RunStyle { Color = "FF0000", FontSize = 20 }));

doc.AddTable(new[]
{
    new[] { "姓名", "年龄" },
    new[] { "张三", "18" }
}, hasHeaderRow: true);

doc.Save("output.docx");
```

### 读取文档 / Read a document

```csharp
var doc = WordDocument.Load("output.docx");

Console.WriteLine(doc.Properties.Title);
foreach (var p in doc.Paragraphs)
    Console.WriteLine(p.Text);
foreach (var t in doc.Tables)
    foreach (var row in t.Rows)
        Console.WriteLine(string.Join(" | ", row));
```

## 📖 API 概览 / API Overview

| 方法 Method | 说明 Description |
|---|---|
| `WordDocument.AddParagraph(text, style)` | 添加段落 Add a paragraph |
| `WordDocument.AddHeading(text, level)` | 添加标题（1~3）Add a heading |
| `WordDocument.AddTitle(text)` | 添加文档标题 Add a title |
| `WordDocument.AddTable(rows, hasHeaderRow)` | 添加表格 Add a table |
| `WordDocument.Save(path)` / `Save(stream)` | 保存为 .docx Save to .docx |
| `WordDocument.Load(path)` / `Load(stream)` | 加载 .docx Load a .docx |
| `RunStyle` | 粗体/斜体/下划线/字号/字体/颜色 Styling options |

## 🏗️ 项目结构 / Project Structure

```
LightWord/
├── src/LightWord/          # 类库源码 / library source
│   ├── WordDocument.cs     # 公开 API 门面 / public facade
│   ├── Models/             # 数据模型 / data models
│   └── Internal/           # OOXML 打包与解析 / writer & reader
├── samples/                # 示例 / samples
├── consumer-test/          # NuGet 包消费验证 / package consumption test
└── .github/workflows/      # CI 自动打包 / CI auto-pack
```

## 🔨 本地构建 / Build Locally

```bash
dotnet build LightWord.sln -c Release
dotnet pack src/LightWord/LightWord.csproj -c Release -o ./nupkg
dotnet run --project samples/LightWord.Sample/LightWord.Sample.csproj
```

## 📄 License

MIT
