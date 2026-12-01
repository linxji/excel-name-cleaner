---
name: excel-name-cleaner
description: "清理 Excel / WPS 表格中无效或未被公式引用的定义名称，缩小文件体积、加快打开速度，可选断开外部链接。当用户提到名称管理器里名称堆积、文件莫名变大变慢、要批量清理定义名称、检查表格里的名称，或要求断开外部链接时使用。触发词：清理名称、删除无效名称、定义名称、名称管理器、Excel 变慢、文件变大、表格瘦身、断开外链、断开外部链接、批量清理表格。"
version: 1.0.0
license: linxji Non-Commercial Open Source License（禁止商业使用）
allowed-tools: Bash, Read, Glob, Grep
agent_created: true
---

# Excel 名称清理

删掉表格里堆积的无效定义名称（`#REF!` 名称、反复复制产生的垃圾名称），
只删没被任何公式引用的，**不动单元格数据、公式和格式**。

支持 `.xlsx` `.xlsm` `.xltx` `.xltm` `.xls` `.xlsb` `.et` `.ett`。

## 何时使用

- 表格打开很慢、文件体积异常大，名称管理器里有几十万个名称
- 用户要求「清理名称 / 删除无效名称 / 给表格瘦身」
- 用户要求「断开外部链接」（此时才加 `--break-links`）
- 交付前检查某个表格还剩多少个名称

## 何时不要用

- 文件已加密（需用户先取消密码）
- 用户想改数据、改格式、改公式 —— 本工具只动名称表
- 非表格文件（`.txt` `.pdf` 等），会被拒绝

## 安全红线

1. **先 `preview` 后 `apply`**。把预览结果报给用户，确认后再执行。
   只有用户明确说「直接清理、不用预览」时才可跳过。
2. **不加 `--break-links` 就绝不传**。断链把公式永久变成数值，不可撤销，
   必须由用户明确要求「断开/删除外部链接」才可启用。
3. **不主动加 `--no-backup`**。默认策略是「处理前备份 → 成功后删除 → 失败保留」。
   用户说文件重要时，加 `--keep-backup` 保留 `.bak`。
4. 文件被占用时**不重试**。返回 `skipped` 且提示「正被占用」时，
   让用户关闭 Excel / WPS 后重跑。只读文件让用户自己取消只读，不要改属性。
5. `.xlsb` 需要本机有 Excel 或 WPS。结果是新生成的 `.xlsx`，**原 `.xlsb` 未被修改**。
   没有 Office 时告知用户「请先用 Excel 另存为 .xlsx」，不要尝试安装依赖。
6. 禁止修改 `engine/src/core/*` 与项目源码。引擎要更新只能跑 `sync_engine.py`。
7. 不夸大收益：`.xlsb` 转换不计入「减少体积」。

## 路径约定

`SKILL_DIR` 是本 SKILL.md 所在目录的绝对路径。所有命令都用它拼，不要 `cd`、不要猜安装路径：

```bash
python "${SKILL_DIR}/scripts/clean_names.py" preview "C:/path/表.xlsx"
```

Windows 上 `python3` 可能是 Microsoft Store 的占位程序（退出码 9009、无任何输出），
遇到就改用 `python` 重跑。

## 三条命令

```bash
# 1) 环境自检
python "${SKILL_DIR}/scripts/clean_names.py" doctor --json

# 2) 只读预览（不改任何文件）
python "${SKILL_DIR}/scripts/clean_names.py" preview "C:/path/表.xlsx" --json

# 3) 执行清理
python "${SKILL_DIR}/scripts/clean_names.py" apply "C:/path/表.xlsx" --json
```

`preview` 和 `apply` 是平级子命令，**没有默认动作** —— 不会因为漏传参数就误写文件。

## 推荐工作流

1. `doctor --json`：确认 `engine.import_ok` 为真、`python.ok` 为真。
   用户要用 `.xlsb` 时看 `office.pywin32`（必要时加 `--probe-office` 实测）。
2. `preview --json`：拿到每个文件「将删除多少、保留多少、多少外链」。
3. 把摘要报给用户，明确说「预览，未改动任何文件」，等确认。
4. 用户确认后 `apply --json`。
5. 用结果里的真实数字汇报（删除数、体积变化、耗时、`.xlsb` 输出路径）。

## 参数速查

| 参数 | 默认 | 说明 |
| --- | --- | --- |
| `--json` | 关 | stdout 只输出一个 JSON；人类摘要走 stderr |
| `--break-links` | **关** | 断开外部链接（公式转当前值，不可撤销） |
| `--remove-print-names` | 关 | 连打印区域 / 打印标题 / 筛选范围名称一起删 |
| `--no-recursive` | 递归 | 文件夹只取第一层 |
| `--details N` | 0 | 附带删除/保留名称样例（上限 200） |
| `--progress` | 关 | 向 stderr 输出阶段进度 |
| `--engine DIR` | 自动 | 指定引擎目录 |
| `apply` 专有 | | `--no-backup` / `--keep-backup` / `--no-history` / `--no-log` / `--quiet` |

完整参数与 JSON 字段见 `references/cli.md`。

## 输出怎么读

| 字段 | 含义 |
| --- | --- |
| `status` | `ok` / `failed` / `skipped`（占用或只读）/ `unavailable`（.xlsb 无法预览） |
| `preview.names_total` | 现有名称总数 |
| `preview.to_remove` | 将删除（未被引用 + 已失效） |
| `preview.to_keep` | 保留（被公式引用 + 打印设置） |
| `preview.external_links` | 外部链接数量，`null` 表示该格式无法枚举 |
| `result.names_removed` | 实际删除数 |
| `result.saved` | 减少的字节数 |
| `result.output_path` | 非空表示 `.xlsb` 已另存为这个 `.xlsx` |
| `result.wall_seconds` | 墙钟耗时（`seconds` 对跳过/失败恒为 0，别用它） |
| `totals.saved` | 已排除 `.xlsb` 转换文件，可直接报给用户 |

退出码：`0` 全成功 ｜ `1` 有失败或跳过 ｜ `2` 用法错误 ｜ `3` 引擎不可用。

## 结果怎么汇报

> 已清理 `表名.xlsx`：原有 464 个名称，删除 340 个（未被引用 300 个、失效 40 个），
> 保留 124 个（被公式引用）。文件 77.5 KB → 69.6 KB，耗时 0.2 秒。
> 单元格数据、公式和格式未改动（除 `xl/workbook.xml` 外所有部件逐字节一致）。

断链时补一句：

> 已按你的要求断开 1 个外部链接，62 处公式转为当前数值，**不可撤销**。

## 故障排查

| 现象 | 处置 |
| --- | --- |
| 退出码 3 | 引擎不可用：跑 `sync_engine.py --from "<项目>\src"`，或加 `--engine` |
| 「正被占用」 | 让用户关闭 Excel / WPS 后重跑，不要循环重试 |
| 「文件是只读的」 | 让用户取消只读属性 |
| 「文件已加密」 | 让用户先取消密码 |
| `.xlsb` 失败 | 本机没有 Excel/WPS，让用户手工另存为 `.xlsx` |
| 「旧版格式暂不支持断开外部链接」 | `.xls` / 老 `.et` 的限制，外链会保留 |

详见 `references/troubleshooting.md`。

## 引擎与同步

运行时按顺序找引擎：`--engine` → 环境变量 `EXCEL_NAME_CLEANER_ENGINE`
→ 项目源码（默认 `D:\WorkBuddy\一键清理excel无效名称和外部链接\src`）
→ 技能内置副本 `engine/src`。

项目源码存在时始终用它，所以引擎跟着项目升级；内置副本只是项目不在时的兜底。
副本与项目是否一致，可随时查：

```bash
python "${SKILL_DIR}/scripts/sync_engine.py" --check
```

## 历史与日志

CLI 与 GUI 共用同一份记录，跑完可以在 GUI 的「历史记录」里看到：

- 历史：`%LOCALAPPDATA%\Excel名称清理工具\history.jsonl`
- 日志：`%LOCALAPPDATA%\Excel名称清理工具\logs\clean-YYYYMMDD.log`

批量试验时加 `--no-history` 避免污染用户历史。

## 参考

- `references/cli.md` —— 完整参数表、JSON schema、字段语义
- `references/troubleshooting.md` —— 退出码、报错原文与处置
