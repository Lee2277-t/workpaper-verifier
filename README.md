# Workpaper Verifier · 底稿验收门禁

**中文** · [English](README.en.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Release](https://img.shields.io/github/v/release/Lee2277-t/workpaper-verifier?label=release)](https://github.com/Lee2277-t/workpaper-verifier/releases/latest)

![Workpaper Verifier architecture](assets/workflow.svg)

本地离线检查 Excel 审计工作底稿（`.xlsx` / `.xlsm`）的命令行工具。交付前一次性扫描公式保真、宏是否还在、Excel 错误值、`SUM` 区间截断、模板占位符、硬编码旧年份、空白区未来日期，以及可选的勾稽核平。

全部在本机完成：不上传文件、不联网、不调用模型。输出是一份 JSON 和退出码，适合直接接进交付流程或批处理。

## 它检查什么

| 检查项 | 说明 | 失败/告警 |
|---|---|---|
| 公式保真 | 比对模板公式与交付文件的公式 | 模板公式被删除/覆盖为失败；公式文本变化为告警 |
| VBA 宏保留 | `.xlsm` 或模板含宏时，检查交付文件仍有 `xl/vbaProject.bin` | 宏丢失为失败 |
| Excel 错误值 | `#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`、`#NUM!`、`#NULL!`、`#SPILL!`、`#CALC!`，以及公式里直接写出的错误常量 | 失败 |
| `SUM` / `SUBTOTAL` 截断 | 检查同一列被求和/小计覆盖的行之后是否还有连续数据行漏在区间外 | 失败 |
| 占位符残留 | 如 `XXXX`、模板说明性占位文字等（可用 `--allow-placeholders` 放开） | 失败 |
| 硬编码旧年份 | 单元格值或公式文本里的旧年份，如未更新的 `2024` | 失败 |
| 空白区未来日期 | 数据区之后空白区域误拖出的基准日之后日期；数据行内的未来日期只提示告警 | 失败/告警 |
| 勾稽核平（可选） | 按 JSON 规则用 `Decimal` 精确到分核对左右两侧或多项加减 | 失败 |

> 这是确定性的交付前机检工具，不替代审计判断，也不对财务报表整体发表意见。

## 安装

需要 Python 3.10+（推荐 3.11）和 4 个 wheel 包：

```powershell
git clone https://github.com/Lee2277-t/workpaper-verifier.git
cd workpaper-verifier
python -m pip install -r requirements.txt
```

依赖说明：

- `python-calamine`：读取单元格缓存值（Rust，速度快；不可用时自动回退 `openpyxl`）
- `lxml`：解析工作表 XML，提取公式和错误值（不可用时回退）
- `openpyxl`：回退路径、数组公式/特殊情况读取和测试夹具
- `orjson`：可选加速 JSON 输出，缺失时用标准库 `json`

`--recalc` 是可选功能，只在 Windows + 本机桌面 Excel 下可用；它调用同目录的 [`excel_batch.ps1`](excel_batch.ps1)。普通 `verify` 不需要打开 Excel。

## 快速开始

单份底稿：

```powershell
python audit_verify.py verify `
  --delivered ".\work\成品底稿_v01.xlsx" `
  --template ".\模板\空白底稿.xlsx" `
  --stale-year 2025 `
  --cutoff 2026-12-31
```

- `--delivered`：待验收的交付文件，必填。
- `--template`：原始空白模板，可选；填写后会做公式保真 / VBA 保留检查。
- `--stale-year`：要拦截的旧年份，可重复或写成 `2024,2025`，例如 `--stale-year 2025`。
- `--cutoff`：基准日 `YYYY-MM-DD`，用于空白区未来日期检查。
- `--allow-placeholders`：允许模板占位符残留（默认拦截）。
- `--cache-dir`：模板公式指纹缓存目录（可选，只读复用；缓存由配套预检工具生成）。
- `--check-hygiene`：可选（借鉴开源表格审计工具 `xlaudit` / `spreadsheet-auditor`），直接扫描 OOXML 压缩包中的外部工作簿链接、隐藏/深度隐藏工作表、易失性公式（`NOW` / `TODAY` / `RAND` / `RANDBETWEEN` / `INDIRECT` / `OFFSET`）、同表循环引用与公式列内疑似硬编码数值，结果写入 `checks.hygiene` 并记为告警。
- `--sarif <路径>`：可选，将 `failures` 与 `warnings` 导出为 SARIF 2.1.0 文件，便于 CI 代码扫描面板展示。
- `--tieout`：勾稽核平规则 JSON，见下文。
- `--recalc`：检查前先调用本机 Excel 全量重算。

退出码：`0` 全部必检项通过；`1` 有失败项或运行错误。完整结果以 JSON 写到 stdout，建议重定向保存：

```powershell
python audit_verify.py verify --delivered ".\成品.xlsx" --template ".\模板.xlsx" > result.json
```

不指定 `--template` 也能单独扫描交付文件中的错误值、`SUM` 截断、占位符、旧年份和日期。

### EQ 固定资产附件

```powershell
python -B audit_verify.py verify --delivered "交付/EQ.xlsx" --template "模板/EQ.xlsx" --eq-scans "资料/附件.rar"
```

单份 `verify` 可选 `--eq-scans`，支持目录或 RAR，后者需安装 7-Zip。仅检查 PDF、PNG、JPG、JPEG。按文件名开头的 EQ3、EQ4、EQ7-1、EQ7-2 索引和序号，核对增加表 O、减少表 M、房屋表 Q、车辆表 L。每个索引在底稿中应单独占一个目标单元格。车辆同一索引要求文件名分别带“登记证”和“行驶证”。

查看 `checks.eqScans` 及 `failures`。缺件、重复编号、工作表错配、文件特征不符或不同索引共用相同内容都会阻止通过。共用同一凭证时先核实证据关系。无编号的辅助文件计入 `unindexed`，不参与索引匹配。检查文件特征和重复内容不能替代正文核对。

文件名含“盘点照片”的 PDF 在有 Poppler `pdftoppm` 时另做 512 像素灰度缩略图比对，重复画面在 `warnings` 中给出页码，渲染不可用时标明未检查。相同缩略图只提供复核线索，不能据此确定实际盘点数。

### 批量验收

```powershell
python audit_verify.py verify-batch `
  --dir ".\交付目录" `
  --max-workers 4 `
  --stale-year 2025 `
  --cutoff 2026-12-31 `
  --cache-dir ".\cache"
```

批量验收使用 `--dir` 或 `--manifest`，二选一。目录模式扫描 `.xlsx` 和 `.xlsm`，跳过 Excel 临时文件。清单可用非空数组或 `{"jobs":[{"delivered":"out.xlsx","template":"source.xlsx","allowPlaceholders":false}]}`。请使用实际 JSON 布尔值和年份数组。空目录、空清单、缺少文件路径或字符串形式的布尔开关会在重算前报错。

默认返回摘要。快速填写调用 `--full-results` 获取逐项完整报告。串行、线程和进程模式均保持任务顺序，正常报告返回交付文件与模板的解析路径。批次退出码 1 时仍需逐条查看 `passed`、`exitCode` 与 `failures`。

Agent 先看异常时可用 `python -B audit_verify.py verify-batch --manifest "jobs.json" --summary`。单行 JSON 保留批次通过数、失败数和已请求的重算结论，`issues` 只列失败或带警告的任务。每项给出从 0 开始的序号、交付路径、通过状态、错误和警告总数，各列前 10 项的类型和位置。即使 `passed` 为真也要查看警告，特别是公式被改写的情况。`unchecked` 按任务序号分组列出未执行的检查。需要全部明细时改用 `--full-results`，两种选项不能同时指定。

同一批次的串行或线程任务会按模板内容复用已解析的公式。相同文件的不同副本可共享，文件内容变化后会重新解析。交付件、公式对比、宏和业务规则仍逐项检查。磁盘指纹优先且只读，`templateCacheHit` 仅指磁盘命中。单个模板超过 16 MiB 或公式表超过剩余内存预算时仍可正常审核。批次内公式表的估算预算为 32 MiB，批次结束即释放，多进程任务各自读取模板。

**显式要求重算时，必须取得重算成功证据。** 单件和批量的 `--recalc` 失败都会报告 `recalc_failed`。批量重算以解析路径去重，同一工作簿可按多套规则分别审核。当前 Excel 接口仅提供整批重算结论，若重算失败，无法确认重算成功的工作簿一律不放行。文件不存在等异常保留各自的 `verify_error`。未传 `--recalc` 时按现有缓存验收。

### 勾稽核平 JSON

`--tieout` 接受一个规则数组，或 `{"checks": [...]}` / `{"rules": [...]}`。例如核对资产负债表两处金额相等：

```json
{
  "checks": [
    {
      "name": "资产负债表平衡",
      "terms": [
        { "sheet": "资产负债表", "cell": "D10" },
        { "sheet": "资产负债表", "cell": "D20", "sign": -1 }
      ],
      "expected": "0.00",
      "tolerance": "0.00"
    }
  ]
}
```

`terms` 中每一项是工作表里的单元格/区域引用，`sign` 可选（默认 1）；也可以使用 `left` / `right` 或 `left` / `expected` 的写法。金额按分计算，避免浮点误差。

## 输出示例

```json
{
  "passed": false,
  "checks": {
    "formulaPreservation": { "checked": true, "passed": true, "templateFormulaCount": 1200, "failureCount": 0 },
    "vbaMacro": { "checked": false, "passed": true, "hasVbaProject": null },
    "excelErrors": { "checked": true, "passed": false, "errorCount": 1 },
    "sumRanges": { "checked": true, "passed": true, "sumFormulaCount": 84, "truncatedCount": 0 },
    "placeholders": { "checked": true, "passed": true, "hitCount": 0 },
    "staleYear": { "checked": true, "passed": true, "years": [2025], "hitCount": 0 },
    "cutoffTrailingDates": { "checked": true, "passed": true, "cutoff": "2026-12-31", "hitCount": 0 }
  },
  "failures": [
    {
      "type": "excel_error",
      "sheet": "明细表",
      "cell": "D25",
      "location": "明细表!D25",
      "errorValue": "#REF!",
      "message": "明细表!D25 存在 Excel 错误值 #REF!"
    }
  ],
  "warnings": []
}
```

`failures` 和 `warnings` 里的 `type`、`sheet`、`cell`、`location`、`message` 字段可用于后续筛选或生成问题清单。输出可能包含工作表名称、公式、单元格值，请按客户底稿同等敏感级别保管。

## 重要边界

快速填写调用 `excel_batch.ps1 -Action fill-batch` 或 Excel 常驻进程时，连续的普通日期和金额会合并写入。批注、合并格和需要核对旧值的写入仍逐格处理。重算后按工作表统计公式总数，错误公式仍单独检查并返回位置。

连续处理多批任务时，快速填写可加 `--excel-daemon` 复用同一个隐藏 Excel 会话。客户端先查询已有会话。若需要新建会话，Windows PowerShell 优先以隐藏窗口方式启动。仅在进程以 0 退出且未就绪时，才尝试一次备用启动方式。普通单次调用仍按原方式退出。

使用 `date: true` 时，Excel COM 按工作簿的日期系统换算，1900 系统支持从 1900-03-01 起的日期，1904 系统支持从 1904-01-01 起的日期。直接使用 `xlsx_fast.py` 写入日期时仍会拒绝 1904 系统的工作簿。若此前通过 Excel COM 向 1904 系统模板填写过日期，请对照原始资料核对日期和期间。

- **先保存/重算再看值**：工具读取的是 Excel 文件里的缓存值。若在别的程序里改了公式但没有触发 Excel 重算/保存，缓存值可能还是旧的。可在检查前用 `--recalc`（Windows + Excel），或先在 Excel 中打开、全量计算并保存。
- **只支持 `.xlsx` / `.xlsm`**：旧 `.xls`、`.xlsb`、`.ods` 不在验收目标内；xlsx 内部结构损坏时按运行错误或回退路径处理。
- **数组公式**：必要时会回退到 `openpyxl` 读取，速度会下降但保持原有检查语义。
- **`--recalc` 的平台限制**：依赖 Windows 本机 Excel COM，macOS/Linux 不可用；批处理前请先关闭正在编辑同一文件的 Excel 窗口。
- **不检查业务判断**：函证是否发出、抽样是否充分、会计处理是否恰当等，仍由审计人员判断。
- **多进程**：大底稿读取会自动使用本机多核；可用环境变量 `XLSX_FAST_WORKERS=1` 关闭多进程，或设为 `>1` 强制 worker 数。

## 性能参考

同一台 16 线程 Windows 机器、Python 3.11 上的单文件 `verify` 实测（包含启动时间；机器负载和缓存会影响结果）：

| 典型底稿规模 | 当前耗时 |
|---|---:|
| 311 张表 / 27.7 万公式 | 约 2.4 秒 |
| 43 张表 / 17.3 万公式（含 10.6 MB 大表） | 约 2.3 秒 |
| 287 张表 / 1.7 万公式 | 约 1.3 秒 |

相比旧式 `openpyxl` 逐格读取/扫描，大底稿读值+扫描可从约 18 秒降到约 2 秒级；但速度不是正确性的替代品，发布前后都用回归测试和真实底稿做逐字节输出对比。

## 测试

```powershell
python -m unittest discover -s tests -p "test_*.py"
```

测试覆盖：

- 大表分块与共享公式主/从公式跨块还原一致
- 多进程读取与普通读取结果一致
- 分组流水线、超大单表流水线与普通扫描结果一致
- 同一文件且无模板缓存时复用公式图，结果不变
- `.xlsx` / `.xlsm` 宏保留检查
- 注入错误值、占位符、旧年份、未来日期、`SUM` 截断的检出
- `SUM` 多参数显式引用不误报、尾部漏行能检出

也可以直接跑单测里的 CLI 夹具来查看真实输出；不要使用客户真实底稿作为测试夹具提交到仓库。

## 目录

```text
audit_verify.py      验收入口（verify / verify-batch）
xlsx_fast.py         读取与解析引擎（calamine + lxml）
excel_batch.ps1      Windows Excel COM 重算辅助（仅 --recalc 需要）
requirements.txt     运行与测试依赖
tests/               合成夹具回归测试
```

## 许可

[MIT](LICENSE) © 2026 LeeConstantine
