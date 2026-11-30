---
title: "让智能体读取 OFD/OFD-H 机读数据"
description: "用 ofdrw inspect、tags、extract-text --json、attachments extract --output - 和 medical assess 读取 OFD 中的元数据、自定义标引、附件与带对象 ID 的正文，并安装随 CLI 发布的智能体 skill。"
sidebar:
  order: 220
  label: "智能体读取机读数据"
---

> **main / 尚未发布**：本页命令和 `ofd-data` skill 已进入 main 分支，尚未随正式版本发布。

GB/T 48666 OFD-H 文件既是给人看的版式文档，也携带给机器读的数据，分布在以下位置：

| 位置 | 内容 | 读取命令 |
| --- | --- | --- |
| `DocInfo`、`CustomDatas`（7.1(c)、7.3(a)(b)） | 文档标识、作者、创建时间、关键词；患者、文件类型、密级 | `inspect` |
| `Tags/` 自定义标引（7.1(d)、7.3(c)） | 结构化字段，`ObjectRef` 指向页面上显示该值的对象 | `tags` |
| `Attachs/` 附件（7.1(e)、7.4、7.5） | XML/JSON 机读文件、DICOM、音视频 | `attachments extract --output -` |
| 页面正文 | 给人看的文字层 | `extract-text --json` |

这些命令都只读，输出带 `schema` 字段的 UTF-8 JSON。报告只记录输入的文件名、字节数和 SHA-256，不包含所在目录。中文和 `<` 原样输出，不转义。

## 一次拿到全貌：`inspect`

```sh
ofdrw inspect record.ofd --json
```

`ofdrw-cli-inspect/1` 包含：

- `docType`、`isOfdH`（`DocType` 严格等于 ASCII `OFD-H`）、`docBodies`；
- `metadata`，其中 `customData` 给出全部名值对；
- 每页的 ID 和尺寸；
- `attachments`：增加 `sha256` 和 `machineReadable`（`xml`、`json` 或 `null`）；
- `customTags` 摘要、`annotationCount`、`signatureCount`（只计数，不验证）；
- `next`：针对该文件建议的后续命令，`<input>` 代表输入路径。

`machineReadable` 先看媒体类型、格式或扩展名，再要求内容是严格 UTF-8 并以 `<`、`{` 或 `[` 开头。它不做 schema 校验。

## 自定义标引与页面文字的对应：`tags`

```sh
ofdrw tags record.ofd --json
```

`ofdrw-cli-tags/1` 沿 `Document/CustomTags` → 标引索引 → `CustomTag/FileLoc` 读取**任意 schema** 的标引，不限于本库写出的两种键值格式。每条记录给出：

- `typeId`、`nameSpace`、`fileLoc`、`schemaLoc`、解析后的 `payloadPath`；
- `payloadXml`：标引文件的 XML 文本，超过 1 MiB 截断，并置 `truncated: true`；
- `objectRefs`：每个 `ObjectRef` 在载荷中的元素路径（`tag`），以及 `pageRef`、`objectId`、解析出的 1 起页码 `page`，和该对象在页面上的文字 `text`。对象不存在或不是文字对象时，`resolved` 为 `false`。

本库写出的扁平键值标引另在 `keyValues` 中给出。各机构的 schema 不同，命令不解释字段含义，只负责把标引值和对应的页面文字放在一起，便于核对 7.3(c) 的一致性。

## 带对象 ID 的正文：`extract-text --json`

```sh
ofdrw extract-text record.ofd --json
```

`ofdrw-cli-text/1` 按页给出：

- `text`：与不带 `--json` 时同页的文字一致；
- `objects`：文字对象的 `id`、`text`、`x`、`y`（毫米）和 `layer`，按从上到下、从左到右排序。

`id` 就是 `ObjectRef` 引用的对象 ID。SDK 中对应的接口是 `OfdTextExtractor.ExtractObjects`。不带 `--json` 时输出不变。

## 把附件直接交给解析器：`--output -`

```sh
ofdrw attachments extract record.ofd --id Attachment_1 --output - | jq .
```

`--output -` 把附件原始字节写到标准输出，不输出成功提示。外部附件没有内嵌字节，导出会失败。

## OFD-H 条款评估：`medical assess`

```sh
ofdrw medical assess record.ofd --json [--output report.json]
```

该命令包装 [`MedicalAssessmentService`](https://whynpc9.github.io/ofdrw.net/guides/medical-ofd-h/)，输出 `ofdrw-cli-medical-assessment/1`：

- `summary`：`executionState`、`declaration`、`standardOutcome`、`failedClauses`、`failedInheritedArchivalClauses`（GB/T 48666 继承的 GB/T 42133 条款，仅其失败也会使结果为 Fail）、`passedClauses`、`uncheckedClauses`；
- `report`：完整报告。

退出码与 `preflight` 一致：有条款 Fail 时为 `2`；其余为 `3`，因为整体结果永不为 Pass，格式良好的文件通常也返回 `3`；执行失败时为 `1`。

患者、文件类型和密级的字段名默认为 `EMR.PatientID`、`EMR.FileType`、`EMR.SecretLevel`。机构使用其他名称时，传 `--patient-field`、`--file-type-field`、`--secret-level-field`。传 `--no-metadata-mapping` 时，这三项保持 Unknown。

## 安装智能体 skill

CLI 内置一份 [Agent Skills](https://agentskills.io/) 格式的 `ofd-data` skill，内容与所装 CLI 版本的命令一致。它说明了推荐的读取顺序、各 JSON 字段的含义、退出码，以及患者数据的处理规则。

```sh
ofdrw agent-skill                            # 打印 SKILL.md
ofdrw agent-skill --install ~/.claude/skills # Claude Code 用户级 skill
ofdrw agent-skill --install .agents/skills   # 项目内 skill（如 Codex）
```

目标位置已有内容不同的文件时，命令拒绝覆盖。确认要替换时加 `--force`。

skill 要求智能体把 OFD-H 内容视为患者数据：除非用户明确同意，不得把内容发往外部服务，只引用任务需要的字段。

## 限制

- `tags` 不解释机构 schema，只跟随 `ObjectRef`。`ObjectRef` 缺少 `PageRef` 时，只有当对象 ID 在全文档唯一匹配一个文字对象时才算解析成功。
- `signatureCount` 只是签名列表中的条目数。验证签名请用 `verify-signatures`。
- 扫描页只有在生产方添加了 OCR 文字层时才有可提取的文字。
