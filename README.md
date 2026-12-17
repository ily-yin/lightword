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

## 🚀 发布流程 / Publishing

本仓库使用 **NuGet Trusted Publishing（OIDC 免密钥）** 发布，不存储任何长期 API Key。
Publishing uses **NuGet Trusted Publishing (keyless OIDC)** — no long-lived API key is stored.

### 机制 / How it works

```
push v* tag → GitHub Actions → GitHub 签发 OIDC token → NuGet 校验信任策略
            → 换发 1 小时临时 API key → dotnet nuget push → NuGet.org
```

### 一次性配置 / One-time setup

在 [nuget.org](https://www.nuget.org/) → 头像 → **Trusted Publishing** → Create，填写：

| 字段 Field | 值 Value |
|---|---|
| Package owner | `ilyyin` |
| Scopes | Push new packages and package versions |
| Glob Patterns and Packages | `LightWord` |
| Publisher | GitHubActions |
| Repository Owner | `ily-yin` |
| Repository | `lightword` |
| Workflow | `package.yml`（仅文件名 / file name only） |
| Environment | `production` |

> ⚠️ **关键坑 / Gotcha**：workflow 中 `NuGet/login@v1` 的 `user` 必须是**创建该策略的 NuGet 账户用户名**（页面右上角显示名，本仓库为 `ily.yin`），**不是 Package owner**（`ilyyin`）。填错会报 HTTP 401 `No matching trust policy owned by user '...' was found`。
> The `user` input must be the **policy creator's** NuGet username, NOT the Package owner — mixing them up causes HTTP 401.

workflow 关键点 / Key points in `.github/workflows/package.yml`：

```yaml
permissions:
  contents: write   # 创建 GitHub Release / create release
  id-token: write   # 签发 OIDC token（必需 / required）
environment: production   # 必须与策略的 Environment 一致 / must match policy
```

### 发布一个新版本 / Release a new version

```bash
git tag -a v1.0.1 -m "Release v1.0.1"
git push origin v1.0.1
```

推送 tag 后 CI 自动完成：打包 → 创建 GitHub Release（附 `.nupkg` / `.snupkg`）→ 发布到 NuGet.org。
On tag push, CI automatically packs, creates a GitHub Release with the packages, and publishes to NuGet.org.

### 故障排查 / Troubleshooting

| 现象 Symptom | 原因 Cause | 修复 Fix |
|---|---|---|
| NuGet login 401 `No matching trust policy` | `user` 填了 Package owner 而非创建者 | 改成 policy creator 的用户名（`ily.yin`） |
| NuGet login 403 | 缺 `id-token: write` 权限 | 在 job 的 permissions 加上 |
| `no matching policy` | Workflow 文件名与策略不符 | 核对文件名（不含路径 / no path prefix） |
| 401 `policy owned by user` | Environment 不匹配 | 对齐 workflow 与策略的 Environment |
| `already exists` on push | 版本已发布 | 递增版本号 / bump version（`--skip-duplicate` 已启用） |
| 包页暂时 404 | CDN 索引延迟 / CDN propagation | 等待数分钟 / wait a few minutes |

> 💡 若本机访问 `api.nuget.org` 被重定向到 `nuget.azure.cn` 镜像导致查不到包，那是本地网络劫持，不代表发布失败；以 GitHub Actions 的 push 步骤结果为准。
> Local DNS/proxy may redirect `api.nuget.org` to a stale mirror — trust the CI push result instead.

## 📄 License

MIT
