# 上游 2026-12 · M09 原生渐变 SVG 验收

关联 [issue #154](https://github.com/whynpc9/ofdrw.net/issues/154)（[处置决定](https://github.com/whynpc9/ofdrw.net/issues/154#issuecomment-7539057352)）。本记录只覆盖首个实施切片：M09 原生渐变的独立 SVG 出口，以及 SVG 画布回归。M12、M06、M08 按处置决定不在本期实施。基线为 main `39484aad1eedba815f93ba175ff33270a0ad5f91`，实现提交见对应 PR。

## 接纳范围

普通图层（含模板图层）`PathObject` 的 `FillColor` 恰含一个同命名空间的 `AxialShd` 或 `RadialShd`，且满足：

| 项 | 接纳值 | 其他值 |
|---|---|---|
| `RadialShd` 几何 | `StartPoint` = `EndPoint`（同心），`StartRadius` 缺省或 0，`EndRadius` > 0，`Eccentricity`、`Angle` 缺省或 0 | 明确拒绝（Eccentric / StartRadius / Elliptical） |
| `AxialShd` 几何 | `StartPoint` ≠ `EndPoint` | 重合时拒绝 |
| `MapType` / `MapUnit` | `Direct` 或缺省；无 `MapUnit` | 拒绝 |
| `Extend` | `3`（两侧延伸，对应 SVG `spreadMethod="pad"`） | 缺省（0）、1、2 拒绝 |
| `Segment` | 2–256 个，`Position` 全有（0..1，不减）或全无（均分），各含一个 `Color` | 混合、越界、递减拒绝 |
| 色标颜色 | 经 Reader 解析 `ColorSpace`/调色板/CMYK 为 RGB，`Alpha` 写为 `stop-opacity` | 嵌套颜色族拒绝 |
| 外层 `FillColor` | `Value` 仅作回退被忽略；`Alpha` 缺省或 255 | 其他 `Alpha` 拒绝 |

几何坐标按 OFDRW 2.5.3 `AWTMaker`/`ShadingRenderer` 约定解释：单位为毫米，原点为对象 `Boundary` 左上角，不受对象自身 `CTM` 影响。SVG 以 `gradientUnits="userSpaceOnUse"` 和逆 `CTM` 的 `gradientTransform` 写出，非等比 `CTM` 下圆仍为圆。

仍拒绝：PDF、HTML（含其内嵌 SVG）、PNG 出口；`StrokeColor` 渐变；文字渐变；`PageBlock` 与复合图元子项中的渐变；跨文档闭合转移中的渐变路径；图案及其他颜色族。

## 功能测试

环境：Ubuntu 24.04.5 LTS（WSL2，x86_64），.NET SDK 10.0.401，Python 3.11.5，Pillow 10.1.0，librsvg `rsvg-convert` 2.58.0。

- `Upstream202612GradientTests` 13/13 通过：径向/轴向结构断言（唯一引用的 `defs` 定义、中心半径、色标顺序与颜色、调色板色标、`stop-opacity`、逆 CTM），平坦填充对照，PDF/HTML/PNG 拒绝且无输出，6 类 profile 外径向渐变拒绝并给出对应诊断，`StrokeColor`/外层 `Alpha`/`PageBlock` 拒绝，以及 210×140 mm 画布、零起点 `viewBox`、严格 UTF-8 无 BOM。
- 原有 `UnsupportedPaintFailsBeforeHtmlOutput` 4/4 继续通过。
- 全套 `dotnet test Ofdrw.Net.sln`：13 个测试程序集中 12 个全部通过（Converter.Pdf 1279 通过/17 跳过，Layout 443，Core 180，Packaging 1818，CLI 416/1 跳过等）。Docx 1 项失败：`BuiltInPdfItalicRendererTests.DifferentPageSizesKeepHeadersFieldsTablesAndImagesThroughDrawingSeam` 期望 98.5816、实得 98.5815。**未修改的 main 在同一环境中同样失败**，与本改动无关，未在此处理。
- 发现：SVG 输出不含 XML 声明（`XDocument.ToString()` 不写声明），字节为 UTF-8，符合 XML 缺省编码。issue 中“显式 UTF-8 声明”的描述不准确；本期不改输出字节，测试要求若将来写声明则必须为 UTF-8。

## 自动渲染与像素检查

链路：测试 fixture OFD → 本分支 CLI `ofd-to-svg` → `rsvg-convert`（独立渲染器，8 px/mm）→ PNG → [`check-gradient-svg.py`](../../scripts/validation/upstream-2026-12/check-gradient-svg.py) 在像素中心与手算色阶比较，叠加到白底后比较 RGB。

| 样例 | 采样 | 结果 |
|---|---|---|
| 径向：`Boundary` 10 10 40 30，`CTM` 0.5 倍，中心 (20,15) 半径 12，3 色标（第二个为调色板，第三个 Alpha 128） | 3 个 t<0.5 点（避开 alpha 插值段）、延伸区、路径外、平坦对照 | 最大误差 0.3；延伸区 (127,127,255) 精确；路径外白；对照 (10,20,30) 精确。证明半径未随 CTM 缩放 |
| 轴向：x 0→40，3 个无 `Position` 色标 | t = 0.125/0.375/0.75/0.95，路径外 | 最大误差 0.5，路径外白 |

## 上游真实样例交叉验证

样例为 [OFDRW 2.5.3 `testPathClip.ofd`](https://github.com/ofdrw/ofdrw/blob/2.5.3/ofdrw-converter/src/test/resources/testPathClip.ofd)，784,902 字节，SHA-256 `ecfb92f9ab4d394cd574713f5efe2b8836d9ad60de616c043e7b4c702244f87e`，与 issue 记录一致。按 issue 约束，样例及其派生文件**不进入仓库**。

- 其唯一渐变为模板 `PathObject` ID 26：同心 `RadialShd`，`Extend="3"`，3 色标，`CTM` 0.3528，带 `Clips`，恰好落在本 profile 内。
- main 与本分支对整份样例都不能导出 SVG。main 首个拒绝为渐变；本分支越过渐变后依次遇到与 M09 无关的既有边界：`Alpha="0"` 的 `CompositeObject`（“Composite opacity…outside the render profile”）、带 CGTransform 的文字、`PublicRes` 中缺 `cmap` 的字体、`Clips TransFlag="false"`（“exactly one Path Area per Clip”，任何 `TransFlag` 均被拒绝，即使是规范缺省值 false）。这些不在本期范围。
- 为隔离验证，在临时目录派生一份只保留 ID 26（含其裁剪）、去掉字体资源和与缺省等价的 `TransFlag="false"` 的样例（派生 OFD SHA-256 `ec5ccbbd101b89333a41ba59dfb34b58215302c304500d4d78ae09c22a6b7e26`）。main 仍以渐变拒绝；本分支输出含唯一 `radialGradient`（cx 15.1228、cy 14.5169、r 60.134，逆 CTM `matrix(2.834467120181406 0 0 2.834467120181406 0 0)`）。
- 像素：对象 `Boundary` 内 3×3 邻域全不透明的 179,638 个像素全部与手算色阶相符，最大误差 0.5；R 通道在 172–217 之间变化，排除单色退化。`Boundary` 外（排除页面注释二维码）无渐变绘制。
- 页面 PNG 视觉复查：红色徽面形状完整，中心偏左上较亮、向边缘渐暗，与色标方向一致；裁切边缘无溢出。上游 CI 只以“红色像素 > 20,000”判定，这里的逐像素比较更严格，但仍只覆盖该对象，不代表整页或国徽其他部件。

## 视觉验收状态

| 项 | 状态 |
|---|---|
| 功能测试 | 完成（见上；Docx 1 项为 main 既有失败） |
| 自动渲染检查 | 完成：rsvg-convert 像素检查全部通过 |
| PNG 视觉复查 | 完成：径向、轴向合成页及真实样例隔离对象逐页查看 |
| macOS Preview / 浏览器验收 | **未完成**：本环境为无 GUI 的 Linux。需在桌面环境用浏览器打开证据包中的 SVG 补验；补验前本项保持未完成 |

## 证据

[`m09-gradient-svg.zip`](../evidence/upstream-2026-12/m09-gradient-svg.zip)，17,896 字节，SHA-256 `0340e9e553b419a2c8cc3fa55876709931cb01531d1e90f8b3e75eb7a91119a0`。内含两个合成输入 OFD、SVG、rsvg PNG（透明与白底）、`check.json`（含真实样例的统计数值）及 `SHA256SUMS`。真实样例派生 SVG（SHA-256 `fa997bb08e69d25af258eda85cc22fbda726e03f465a27f0bbd41d77637dc3cb`）仅保留在本地 `artifacts/`。

复现：

```sh
OFDRW_TEST_ARTIFACTS="$RUN/fixtures" dotnet test tests/Ofdrw.Net.Converter.Pdf.Tests \
  --filter "FullyQualifiedName~Upstream202612GradientTests" -m:1 /nodeReuse:false /p:UseSharedCompilation=false
# 将 RadialFill / AxialFill fixture 分别复制为 $RUN/radial.ofd、$RUN/axial.ofd 后：
ofdrw ofd-to-svg --input "$RUN/radial.ofd" --output "$RUN/radial.svg"
ofdrw ofd-to-svg --input "$RUN/axial.ofd" --output "$RUN/axial.svg"
python3 -I scripts/validation/upstream-2026-12/check-gradient-svg.py "$RUN"
```

## 后续候选（未立项）

- PDF/PNG 出口：上游 `ShadingRenderer` 已用 PDF Type 2/3 shading，需按本 profile 单独验收。
- HTML 预览：需处理多页 ID 前缀后单独验收。
- `PageBlock`/复合图元中的渐变：需按投影后坐标重新映射 `Boundary` 原点。
- `Clips TransFlag="false"`：与缺省等价，可考虑接纳；真实样例因此被拒绝。
- `Alpha="0"` 的 `CompositeObject`：可视为不可见，需单独定义。
