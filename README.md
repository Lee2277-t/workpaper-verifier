# Workpaper Verifier · 底稿验收门禁

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Release](https://img.shields.io/github/v/release/Lee2277-t/workpaper-verifier?label=release)](https://github.com/Lee2277-t/workpaper-verifier/releases/latest)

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
- `--tieout`：勾稽核平规则 JSON，见下文。
- `--recalc`：检查前先调用本机 Excel 全量重算。

退出码：`0` 全部必检项通过；`1` 有失败项或运行错误。完整结果以 JSON 写到 stdout，建议重定向保存：

```powershell
python audit_verify.py verify --delivered ".\成品.xlsx" --template ".\模板.xlsx" > result.json
```

不指定 `--template` 也能单独扫描交付文件中的错误值、`SUM` 截断、占位符、旧年份和日期。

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
excel_com_common.ps1 Excel COM 共用函数，和批量重算脚本一起保留
excel_daemon.ps1     可选的常驻 Excel COM 服务
excel_daemon_client.py  常驻服务客户端（WORKPAPER_EXCEL_DAEMON=1 时启用）
requirements.txt     运行与测试依赖
tests/               合成夹具回归测试
```

## 许可

[MIT](LICENSE) © 2026 LeeConstantine
