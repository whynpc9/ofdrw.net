# Ofdrw.Net

Ofdrw.Net 是一套面向 .NET 的 OFD 开发工具，包含 SDK 和 `ofdrw` 命令行工具。你可以用它生成、读取、编辑和转换 OFD 文档，检查签名完整性；针对归档和电子病历场景，还提供 OFD-A 只读评估与 OFD-H 支持。

**[项目文档](https://whynpc9.github.io/ofdrw.net/)** · [快速开始](https://whynpc9.github.io/ofdrw.net/getting-started/quickstart/) · [安装与包选择](https://whynpc9.github.io/ofdrw.net/getting-started/installation/) · [能力矩阵](https://whynpc9.github.io/ofdrw.net/reference/feature-parity/)

## 核心能力

- **格式转换**：DOCX → OFD/PDF、PDF → OFD、OFD → PDF/SVG/静态 HTML，以及 OFD 与 PNG/JPEG 图片之间的转换。
- **生成与排版**：通过流式排版 API 创建段落、表格、图片和矢量图形，处理折行、分页与页面布局。
- **读取与文档工具**：提取文本，重排、合并或拆分页面，添加水印，管理附件。CLI 也可输出带对象 ID 的文本、标引和 OFD-H 评估 JSON。
- **签名与专用场景**：检查签名结构和摘要完整性；按需使用 OFD-A 只读归档评估和 OFD-H 电子病历写出配置、只读条款评估。

不同能力的实现范围和限制并不相同，具体以[能力矩阵](https://whynpc9.github.io/ofdrw.net/reference/feature-parity/)和[转换约定](https://whynpc9.github.io/ofdrw.net/reference/conversion-contracts/)为准。

## 安装

以下命令安装 **0.5.2**。

```sh
# 在 .NET 项目中使用 DOCX、PDF 和 SVG 转换
dotnet add package Ofdrw.Net.Converter --version 0.5.2

# 安装命令行工具，需要 .NET 10
dotnet tool install --global Ofdrw.Net.Cli --version 0.5.2
```

普通 SDK 包（包括 Archival 和 Medical）面向 `netstandard2.0` / `netstandard2.1`。同系列包使用精确的同批版本依赖，升级时请将项目中的 `Ofdrw.Net.*` 包一起升级。

## 快速上手

安装 `Ofdrw.Net.Converter` 后，用几行代码即可将 DOCX 转为 OFD：

```csharp
using Ofdrw.Net.Converter.Docx.Converters;

await using var input = File.OpenRead("input.docx");
await using var output = File.Create("output.ofd");
await new DocxToOfdConverter().ConvertAsync(input, output);
```

DOCX 转换默认使用 **Native** 模式，直接从 OpenXML 保留原文，不经过 PDF。转换完成后，建议同时核对提取文本和实际页面；文件生成成功并不代表复杂版式一定完全保真。

继续查看[快速开始](https://whynpc9.github.io/ofdrw.net/getting-started/quickstart/)，了解 OFD → PDF、文本提取和代码生成 OFD。命令行工具的完整用法见 [CLI 参考](https://whynpc9.github.io/ofdrw.net/reference/cli/)。

## 按场景选择包

| 场景 | NuGet 包 |
| --- | --- |
| DOCX、PDF、SVG 转换 | `Ofdrw.Net.Converter` |
| 流式排版、表格、绘图和页面编辑 | `Ofdrw.Net.Layout` |
| 写出 OFD 包 | `Ofdrw.Net.Packaging` |
| 读取 OFD、提取文本 | `Ofdrw.Net.Reader` |
| 签名结构和摘要完整性检查 | `Ofdrw.Net.Signatures` |
| 只读归档评估 | `Ofdrw.Net.Archival` |
| OFD-H 写出配置和只读条款评估 | `Ofdrw.Net.Medical` |

完整的包列表和主要 API 入口见[安装与包选择](https://whynpc9.github.io/ofdrw.net/getting-started/installation/)。Archival 和 Medical 需要显式安装；Skia、PDF Vector、SES 和 Password 等仍是独立源码扩展，不在默认 NuGet 发布集合中。

## OFD-H 电子病历

`Ofdrw.Net.Medical` 面向 GB/T 48666-2026《电子病历版式文档技术要求》，提供两部分能力：

- **写出配置**：设置 OFD-H 声明、命名空间、目录结构、压缩与条目顺序，以及患者、文件类型和密级等元数据。
- **只读评估**：按条款检查现有 OFD-H 文件，并给出通过、失败、未知或不适用的结果及原因。

```sh
dotnet add package Ofdrw.Net.Medical --version 0.5.2
```

普通 DOCX 转换仍生成普通 OFD；需要 OFD-H 时，应通过 `MedicalDocumentProfile` 显式应用写出配置。该包提供实现辅助和检查信息，不签发标准符合性结论，也不验证签名的密码学有效性。用法和限制见[电子病历 OFD-H 指南](https://whynpc9.github.io/ofdrw.net/guides/medical-ofd-h/)。

## 从源码开始

仓库使用 Git LFS 管理测试样例和验收资料。克隆后可只拉取开发与测试所需的载荷：

```sh
GIT_LFS_SKIP_SMUDGE=1 git clone --depth 1 https://github.com/whynpc9/ofdrw.net.git
cd ofdrw.net
git lfs pull --include="e2e/**,tests/**" --exclude=""
```

历史证据默认保留为 LFS 指针，可按需下载具体目录。日常构建产物放在已忽略的 `artifacts/`。提交前请暂存变更并运行：

```sh
python3 scripts/check-repository-storage.py
```

开发相关说明：

- [工程与文档维护](https://github.com/whynpc9/ofdrw.net/blob/main/docs/engineering/documentation.md)
- [仓库存储规则](https://github.com/whynpc9/ofdrw.net/blob/main/docs/engineering/repository-storage.md)
- [发布门禁](https://github.com/whynpc9/ofdrw.net/blob/main/docs/engineering/release-gates.md)

## 版本与项目资料

- [0.5.2 发布说明](https://whynpc9.github.io/ofdrw.net/releases/052/)与[已知问题](https://whynpc9.github.io/ofdrw.net/troubleshooting/known-issues/)
- [项目路线图](https://github.com/whynpc9/ofdrw.net/blob/main/docs/engineering/roadmap.md)
- [验收资料](https://github.com/whynpc9/ofdrw.net/tree/main/docs/validation/)与[必要证据](https://github.com/whynpc9/ofdrw.net/tree/main/docs/evidence/)

## 许可与使用边界

Ofdrw.Net 是独立的 .NET 实现，模块划分和目标参考了 Java 项目 [ofdrw/ofdrw](https://github.com/ofdrw/ofdrw)。项目代码采用 [MIT 许可](LICENSE)，第三方依赖和字体遵循各自许可，详见 [THIRD-PARTY-NOTICES](THIRD-PARTY-NOTICES.md)。

实际转换和显示效果会受到输入文件、字体、转换方式及阅读器的影响。本项目不承诺完整的国家或行业标准符合性、厂商互认、签章法律效力，也不承诺任意复杂 Word 文档的完全保真。用于生产环境前，请使用实际文件和目标阅读器验证结果。
