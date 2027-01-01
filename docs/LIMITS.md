# 限额档案、解码器对齐与旧版格式

本分支在原有只读预览 SDK 上增加了三项能力：可配置的规模限额（大文件支持）、扩展的全文检索、以及旧版 `.doc` / `.xls` / `.ppt` 的直接预览。段落文字编辑已从 Android 层移除，`core/src/edit.rs` 保留但不再对外暴露。文档模型仍为 `schemaVersion = 9`，新增字段全部可选，鸿蒙与 macOS 端不做改造也能继续解析。

## 1. 限额档案

Rust 核心 `core/src/limits.rs` 定义了 `Profile` 与三套 `Limits` 常量；Android 端 `OfficeLimits` 使用完全相同的数值，二者必须同档切换。

| 维度 | `Standard` | `Large`（默认） | `Extreme` |
| --- | --- | --- | --- |
| 输入文件 | 128 MiB | 1 GiB | 2 GiB |
| 整包解压预算 | 256 MiB | 2 GiB | 8 GiB |
| 单个 XML 部件 | 4 MiB / 6 万节点 | 256 MiB / 200 万节点 | 1 GiB / 800 万节点 |
| 工作表数量 | 32 | 255 | 1024 |
| 单表行列 | 10,000 × 256 | 1,048,576 × 16,384 | 1,048,576 × 16,384 |
| 全工作簿单元格 | 5 万 | 200 万 | 2000 万 |
| 合并区域（每表） | 1,000 | 10 万 | 100 万 |
| DOCX 正文块 | 5,000（超限报错） | 30 万（超限截断并告警） | 200 万（截断并告警） |
| DOCX 页眉/页脚块 | 500 | 2 万 | 10 万 |
| DOCX 表格 | 500 行 × 32 列 × 5,000 单元格 | 10 万行 × 256 列 × 200 万单元格 | 100 万行 × 1024 列 × 1000 万单元格 |
| PPTX 页数 | 100 | 2,000 | 10,000 |
| 大纲条目 | 500 | 2 万 | 10 万 |
| 检索命中上限 | 1,000 | 10 万 | 100 万 |
| 单元格预览码元 | 4,096 | 32,768 | 65,536 |
| 样式表条目 | 2,048 | 8,192 | 32,768 |

`Standard` 保留历史行为：超限直接返回 `Error::Limit`。`Large` / `Extreme` 在 DOCX 正文块超限时改为截断并给出一次告警，其它维度仍是硬上限。

### 切换方式

```java
// Android：进程级切换，之后新的解析与解码都使用该档案
OfficeLimits.setProfile(OfficeLimits.Profile.LARGE);   // 默认值
String json = NativeCore.parseWithProfile(path, OfficeLimits.profile().key());
OfficeDocument document = DocumentDecoder.decode(json);
```

```rust
// Rust / 其它平台：显式包裹解析调用
let json = jz_office_core::parse_path_scoped_to_json_with_profile(
    path, jz_office_core::Scope::Full, jz_office_core::Profile::Large)?;
```

线程局部生效：`with_profile` 只影响当前线程，解析结束后自动恢复原档案。

## 2. 全文检索扩展

核心原有 SMS 索引与 `SearchMatch`（页码、元素、段落、行列、命中区间、片段）保持不变，新增：

- `SearchOptions { case_sensitive, whole_word, max_matches }`；
- 命中上限随档案放大（默认 10 万条），索引缓存预算同步放大；
- 整词匹配对拉丁文本按「前后非字母数字下划线」判定，对中日韩文本退化为子串匹配，避免中文整词无法命中。

Android 侧新增 `OfficePreviewView.search(query, caseSensitive, wholeWord, maxMatches, callback)`；`OfficeSearchBar` 内置 `Aa`（区分大小写）与 `ab`（整词匹配）两个开关。

## 3. 解码器上限与核心对齐

`DocumentDecoder` 历史上的行/列/单元格/样式上限是写死的（10,000 行 / 256 列 / 5 万单元格 / 2,048 样式 / 32 表），档案放大后会出现「核心解析成功、平台层拒绝解码」的错配，表现为 `Invalid core display model: ...`。现在这些上限全部改走 `OfficeLimits`（`maxRows` / `maxColumns` / `maxCells` / `maxMerges` / `maxCellStyles` / `maxSheets`），与 Rust 侧同一档案一一对应。

一个典型的踩坑文件：只有 5 列数据，但带着 `<cols><col min="1" max="16384" width="12"/></cols>`（Excel / WPS 给整表设列宽时就会写成这样）。旧的核心实现在 `column_styles` 上用固定 256 长度数组，`max="16384"` 直接越界 panic（`index out of bounds: the len is 256 but the index is 256`）；解码器则因为它展开出 16,385 个列宽而报 `Invalid sheet dimensions`。现在列样式按实际列数动态增长，两边上限也都跟随档案。

## 4. 旧版二进制格式## 4. 旧版二进制格式

`core/src/legacy/` 自研解析器，不引入 `calamine` 等新依赖：

| 格式 | 解析路径 | 输出 |
| --- | --- | --- |
| `.xls` | OLE2 复合文件 → `Workbook`/`Book` 流 → BIFF8（BOUNDSHEET、SST+CONTINUE、LABELSST/LABEL/NUMBER/RK/MULRK/FORMULA、MERGEDCELLS、ROW、COLINFO） | `Kind::XLSX`：多工作表、单元格文本与数值、合并区域、行高列宽、列宽换算 |
| `.doc` | FIB → `fWhichTblStm` 选择 `0Table`/`1Table` → Clx/PlcPcd 分片表取正文（含 cp1252 压缩片段），失败时按 `fcMin..fcMac` 兜底 | `Kind::DOCX`：595×842 页面、72pt 页边距、段落逐段排布（11pt 单 run） |
| `.ppt` | `PowerPoint Document` 记录树 → DocumentAtom 取页面尺寸 → SlideListWithText（4080/instance 0）取每页标题与正文 | `Kind::PPTX`：按页简化版式（标题 + 正文） |

识别顺序：先按流名（`WordDocument` / `Workbook|Book` / `PowerPoint Document`）再按扩展名；`Package` 的 ZIP 校验不参与旧版分支。`metadata_path_to_json` 同样支持旧版，可用于列表页与封面。恢复明文的能力有限：公式取缓存值、忽略宏与加密、旧版嵌入对象不渲染。

测试固件在 `core/tests/legacy_formats.rs` 内按规范手工构造（自写 CFB 写入器 + BIFF8 / FIB / PPT 记录树），不依赖任何二进制样例。

## 5. 验证

```sh
cargo fmt --all -- --check
cargo clippy --workspace --all-targets --locked -- -D warnings
cargo test --workspace --locked

# 纯 JVM：解码器上限（Standard 档案）
javac --release 11 -Xlint:all -Werror -d /tmp/jz-check \
  viewer/src/main/java/cn/jingzhuan/lib/office/{OfficeDocument,SpreadsheetDocument,OfficeLimits,DocumentDecoder,SheetLayout}.java \
  scripts/tests/DocumentDecoderChecks.java
java -cp /tmp/jz-check cn.jingzhuan.lib.office.DocumentDecoderChecks
```
