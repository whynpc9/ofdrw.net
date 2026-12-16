# Q-01～Q-05 发布工程闸门

本文件描述可重复执行的检查及其边界。

**0.5.3 已发布。** 标签 `v0.5.3` 指向 `35584064f89f8343219102a26afacf63c10869a5`。[Q05 验收记录](../validation/releases/0.5.3-acceptance.json)绑定固定 DOCX 两种 Native 入口各两页。公开包、功能及实际视觉范围见[发布验收](../validation/0.5.3-publication-2026-12-16.md)。

**0.5.2 已发布。** 标签 `v0.5.2` 指向 `c4859d0d684fd5d3a96d98334c62edbe5639e2a3`。[Q05 验收记录](../validation/releases/0.5.2-acceptance.json)绑定固定 DOCX 的显式 Native 与默认模式各两页。公开包和实际视觉范围见[发布验收](../validation/0.5.2-publication-2026-12-09.md)。

**0.5.1 已发布。** 标签 `v0.5.1` 指向 `ab01d8711e0e37374925681798cf1bcf3b065e23`。[Q05 记录](../validation/releases/0.5.1-acceptance.json)绑定固定 DOCX 的显式 Native 与默认模式各两页。14 个公开包的签名、独立消费和视觉范围见[发布记录](../validation/0.5.1-publication-2026-11-24.md)。

**0.5.0 已发布。** 标签 `v0.5.0` 指向 `94b55b7d68e7f00fa2f3b6e2a52f22a80c4fb344`。[Q05 记录](../validation/releases/0.5.0-acceptance.json)绑定固定物理字体 DOCX 的显式 Native 与默认模式各两页。独立评审还检查了 OFD-H 四页、Native RequireEmbedded 两页和对应十张 PNG。14 个公开包的签名与独立消费见[0.5.0 发布记录](../validation/0.5.0-publication-2026-11-18.md)。

**0.4.0 已发布。** [本版 Q05 记录](../validation/releases/0.4.0-acceptance.json)绑定 `v0.4.0` 的物理字体 DOCX 验收树。公开包、签名和独立消费见[发布记录](../validation/0.4.0-publication-2026-11-16.md)。

**0.3.1 已发布。** [本版 Q05 记录](../validation/releases/0.3.1-acceptance.json)绑定标签 `v0.3.1` 的固定 DOCX 验收树。公开包签名及独立消费结果见[0.3.1 发布记录](../validation/0.3.1-publication-2026-11-10.md)。

**0.3.0 已发布。** [该版本的 Q05 记录](../validation/releases/0.3.0-acceptance.json)绑定固定物理 Regular/Bold DOCX、显式 Native 与默认模式各两页的 macOS Preview 验收；[0.3.0 发布记录](../validation/0.3.0-publication-2026-11-07.md)记录标签、公开包和消费回读。标签 `v0.3.0` 指向 `daf8b852d9ad670dccff09f1b910526f53728995`。发布后文档提交改变 main 的当前指纹，历史 Q05 只对该不可变发布标签成立。

**0.2.0 已发布。** [该版本的 Q05 记录](../validation/releases/0.2.0-acceptance.json)绑定固定 DOCX 及两模式各两页的 Preview 验收。公开发布证据见[0.2.0 发布记录](../validation/0.2.0-publication-2026-11-05.md)。

**2026-11-02 发布状态：**`0.1.0-preview.10` 已公开，成功发布、签名与公开消费证据见[最终发布记录](../validation/preview10-publication-2026-11-02.md)。现有 [Q05 accepted 记录](../validation/releases/preview10-acceptance.json)已更新为 preview.10 的 `cn-en-physical-cjk-400-700-v1`，由用户授权的 `gpt-6.1-terra` High AI reviewer 检查，不称人工签收；只覆盖 F01 显式 native/default 各两页。其生产者为 `cb6e71df`，产品标签源码为 `8f27f92`，控制器为 `3568c00`，详见发布记录中的身份区分。

2026-11-01 复核时该 JSON 尚为 preview.9 历史 accepted；[N12 发布工程预检](https://github.com/whynpc9/ofdrw.net/blob/8f27f92b51b70a9b01082da35ff1cfe989d46123/docs/validation/cn-en-release-n12-preflight.md)保留该时间点及其待办，不再表示当前发布状态。旧版本/旧产物或预检不能放行新候选。本次发布后的文档收尾不更新 accepted JSON 或重绑指纹，后续 main 文档树不能声称与已发布标签指纹相同；新产品/新版本仍须按准确源码与实际产物重新完成门禁。

源码指纹按路径绑定普通跟踪文件的当前字节；LFS 路径按已暂存的合法 pointer 的 oid/size 规范化，并严格核对工作树 pointer 身份或已下载载荷的大小/SHA-256。同一 LFS 身份的指针/载荷状态不改变指纹；篡改载荷、未暂存的新 LFS 身份、非法 pointer 和冲突路径都会失败。新增 LFS 文件或属性变更先暂存，再生成最终指纹；普通源码的未暂存变动仍改变指纹。

| 闸门 | 自动化入口 | 判定与留存 |
| --- | --- | --- |
| Q-01 许可与第三方声明 | `python3 scripts/verify-package-artifacts.py --notices-only`；`scripts/run-converter-package-e2e.sh <version>` | 仓库 MIT 与 nuspec MIT 表达式一致；每个直接 NuGet 依赖的版本、许可、来源与还原的包元数据相符；当前受审清单的 40 个直接及传递依赖的许可元数据与受审查清单一致；12 个同批包内声明与仓库一致，消费前后包 SHA256 不变。 |
| Q-02 视觉语料 | 同批包消费 E2E 中的 `ValidateVisualCorpusAsync` | 票据、发票、模板样式、有效异常布局四个合成无隐私单页 OFD，均经 OFD→PDF→144 DPI PNG，与固定 golden 的全页及标题/正文区域分别比较 RMSE ≤ 0.035；保留实际 OFD/PDF/PNG、差图和 CSV 指标。此门不代替 Preview。 |
| Q-03 坏包与结构 | `dotnet test tests/Ofdrw.Net.Packaging.Tests/...` | 固定坏包覆盖 `..`/反斜杠/绝对路径、重复条目、条目数、总展开量、压缩比、无效 ZIP；恰好等于预算的有效对照必须接受。低预算模拟炸弹，不创建巨大载荷。 |
| Q-04 XML 文档 | `python3 scripts/check-public-api-docs.py` | 开启 CS1591，按源码路径和公开成员符号对比历史清单。新增缺文档成员使 CI 与 tag workflow 失败；旧债减少可直接通过。 |
| Q-05 Preview | `docs/engineering/templates/preview-acceptance.md`；tag workflow 的 `scripts/verify-preview-record.py` | 候选需有实际逐页查看记录，分别包含本次显式 native 与默认模式 OFD→PDF→macOS Preview、哈希、检查人、页码、缺陷；检查人须如实具名，AI reviewer 不称人工签收。模板使用 `not-reviewed`；现存 preview.10 `accepted` 只绑定其具名配置/实际页及源码身份，不能放行任意新候选。脚本仅校验证据字段和源码绑定，不能证明实际查看行为。 |

## preview.10 的 profile-qualified Q-05

用户 2026-11-02 选择限定真实 Regular/Bold，并明列 Preview 搜索兼容性与原始 Copy 未完成。新候选 `cn-en-physical-cjk-400-700-v1` 的准确字体/参数见[受限发布配置](../content/reference/release-profile-cn-en.md)。固定原 DOCX 不变；Q05 的实际验收 OFD/PDF 必须来自该 profile 的本次精确候选包，两模式各两页均逐页 PNG/Preview 通过。不得用旧物理配置 PDF、直接 DOCX→PDF 或 Regular-only 输出充当该记录。现有 Q02 golden、RMSE 阈值、完整回归及其它发布门保持原样。

在原核心 JSON 字段之外，preview.10 记录须包含以下声明（现存记录已填写；核心 validator 不变；附加字段由协调者/Astra 复核，脚本不证明其内容或查看行为）：

- `release_profile`：对象，包含 `id=cn-en-physical-cjk-400-700-v1`、明确 `scope`、实际 font-directory/manifest 及字体 SHA-256、`NativeEmbeddedBoldBehavior=Throw`、两模式及其独立产物证据位置。仅有配置名称不证明实际选中了目标 face，须链接输出资源身份收据。
- `known_limitations`：分别保留 `legacy-regular-synthetic-bold`（旧视觉 FAIL）、`macos-preview-find`（macOS 26.6.2/25G83 已观察 Find FAIL、根因未定）、`raw-unicode-copy-unverified`（原始 Unicode 剪贴板字节未验证）。每项含原结论/证据、影响边界及用户 2026-11-02 范围决定；不写成已通过。
- 原 `open_findings` 继续表示**该明确 profile 内的开放视觉缺陷**，只有全部实际必验页面通过才可为空。新候选的功能/原文完整性/重复文本和强制门仍必过；不得把新的 profile 内失败移到 `known_limitations` 来绕过门禁。

因此记录中的 `status=accepted` 仅表示具名配置和实际页范围的 Q05 视觉接受，不能表述为 Regular-only、Preview 搜索或原始 Copy 已通过，也不单独表示所有发行工程门或公开发布已完成。preview.10 的实际发布与公开回读由最终发布记录另证；本次文档不改 JSON。历史 Regular-only FAIL、旧矩阵及此前“未达到可发布验收”结论不重标。

## Q-04 历史 CS1591 清理顺序

当前历史清单在 `docs/engineering/baselines/public-api-cs1591.json`，按成员符号而非行号记录，包含两个 SDK 目标框架去重后的 273 项。依次清理：

1. `Converter.Abstractions` 与 `Layout` 的公共入口；
2. `Converter.Docx`、`Converter.Pdf`、`Converter.Svg` 的选项和结果；
3. `Reader` 与 `Packaging` 的读取、资源预算和错误契约；
4. `Core` 模型和 `Signatures`；
5. CLI 中可见的公共成员。

历史成员补完文档后**不要重新生成基线**；检查器会逐项报告减少的旧债。最后一项旧债清理完毕时，须经审查将基线更新为空数组，避免“没有捕获 CS1591”与“全部文档已补齐”无法区分。仅在审查确实需要调整基线时运行 `python3 scripts/check-public-api-docs.py --update-baseline` 并审查差异。

## Q-01 依赖许可复核

`docs/engineering/baselines/third-party-dependencies.json` 当前固定 40 个直接/传递包的版本、nuspec 许可类型与值、项目 URL，以及以文件声明许可的内容哈希。旧版仅提供 `licenseUrl` 的条目保留原 URL，不把它自动推断为 SPDX 结论。依赖图变化会阻断检查；审核新增包的真实许可和分发影响后，才运行 `python3 scripts/verify-package-artifacts.py --update-dependency-baseline` 并审查清单差异。CI 安装的字体与外部 LibreOffice/Word 不在 NuGet 发布载荷内，其授权与来源按 `THIRD-PARTY-NOTICES.md` 分别说明。

`Directory.Build.targets` 将同系列 `Ofdrw.Net.*` 包依赖打包为精确版本范围 `[x.y.z]`；`scripts/verify-package-artifacts.py` 拒绝默认发布包中任何未精确锁定到本批版本的同系列依赖。

## 发布候选顺序

1. 准备候选提交后，先运行 `python3 scripts/release/preflight.py <package-version> --print-fingerprint` 一次性核对版本号、`Directory.Build.props`、`ci.yml`、`ci-plan.py`、`README.md` 及已物化的 `e2e/`、`tests/` LFS 样例，避免后续因漏改文件或未拉取 LFS 导致候选作废返工。随后从固定提交运行 Python 检查、.NET 全套测试（非沙箱环境可用 `python3 scripts/run-solution-tests.py --no-build --no-restore --parallel` 两桶并行）和同批包消费 E2E。保存包 manifest、OFD、PDF、PNG、日志。
2. 使用 macOS Preview 分别打开**本次**显式 Native 与默认模式的 PDF，两种模式各逐页核对源 DOCX。既有消费目录通常命名为 `generated-docx-native.pdf` / `generated-docx-default.pdf`；preview.10 必须选择来自上述严格物理 profile 的实际产物并记录准确路径/哈希，不能因沿用文件名而误签 Regular-only 对照。检查后填写 `artifacts/<candidate>/preview-acceptance.md`，记录问题和体积变化。直接 `generated-docx.pdf` 不属于 Native 链路。
3. 只有明确 release profile 内两种模式均无遗留视觉问题且各两页均已检查，才用 `python3 scripts/release/record_preview.py <package-version> ...` 生成并校验 `docs/validation/releases/<package-version>-acceptance.json`（保留 preview.10 的历史文件），并填写候选 `package_version`；preview.10 必须同时附上上述 `release_profile`、`known_limitations`，而不是隐藏范围外失败或未完成的语义验收。`source_fingerprint` 用 `python3 scripts/verify-preview-record.py --print-fingerprint <package-version>` 获取；五个 SHA256 分别来自样例 DOCX、显式 Native 与默认模式的 OFD 和各自导出的 PDF。指纹仅排除当前版本自己的验收 JSON；其余跟踪文件（含历史验收记录）先冻结，再构建和验收；改动其他跟踪文件或改用新版本后必须重做候选绑定及必要验证，不能沿用旧 fingerprint。PDF/OFD 哈希是本机实际查看的证据；因生成文件可含时间元数据，不要求另一台 CI runner 的重建 ZIP/PDF 与本机逐字节相同。
4. 对该记录提交打 tag。发布工作流先由 `resolve` 要求该提交在 `main` 推送运行中的 `CI complete` 检查通过；SES 包消费已并入该检查（Linux `package-e2e`）。若检出的发布提交仍含 `.github/workflows/ses-interop.yml`（SES 并入 `ci.yml` 之前的旧 tag，例如手动恢复），仍另外要求该工作流的 `ses-interop` 检查。`CI complete` 可能来自已验证树的跳过计划（`reused`/`docs-only`，见 [CI 说明](ci.md)），发布工作流随后仍会并行对发布提交执行构建/打包/消费、托管测试、Office/受信任字体测试并校验验收记录，最后由独立的 `publish` 任务下载已验证的包，重新核对清单和哈希、输出 `SHA256SUMS` 并并行推送 NuGet。发布后可用 `python3 scripts/release/verify_public_packages.py`（直接读取轻量 `release-checksums-*` 产物并流水线回读公开包）与 `python3 scripts/release/verify_published_site.py`（核验 GitHub Pages 与 Pagefind）完成公开验证。产品修复后使用新提交、新版本重新验收，不覆盖同版本包。preview.10 的首次凭据失败确认零上传后，经 PR96/PR97 的 main 手动恢复入口，对原不可变 tag 源码重新执行全部门禁并使用 Trusted Publishing；原 tag 未移动，控制器与产品提交分别记录。此恢复不豁免门禁，也不授权覆盖已有包。公开源安装回读与下游生产环境签收仍需另行记录。

`.NET` 命令遵守根 `AGENTS.md` 的 `DOTNET_CLI_HOME`、首次体验/遥测变量与单节点 flags。preview.10 的限定 Preview 验收和公开消费页面检查已完成；功能绿测、Q05、公开发布、下游生产签收仍是不同结论，不能相互替代。
