# 故障排查

## 退出码

| 码 | 含义 | 下一步 |
| --- | --- | --- |
| `0` | 全部成功 | 汇报结果 |
| `1` | 有文件失败或被跳过 | 看 `files[].status` 与 `message`，按下面表格处置 |
| `2` | 用法错误 | 检查路径是否存在、扩展名是否支持 |
| `3` | 引擎不可用 | 跑 `sync_engine.py --from "<项目>\src"`，或加 `--engine DIR` |
| `130` | 被 Ctrl+C 中断 | 直接重跑；已处理的文件不会回滚，但都有 `.bak`（若未加 `--no-backup`） |

## 引擎相关

**`找不到可用引擎`**

按顺序检查了 `--engine` → `EXCEL_NAME_CLEANER_ENGINE` → 项目源码 → 内置副本，全不满足。

处置，任选其一：

```bash
# 从项目同步内置副本（推荐）
python "${SKILL_DIR}/scripts/sync_engine.py" --from "D:\WorkBuddy\一键清理excel无效名称和外部链接\src"

# 或临时指定
python "${SKILL_DIR}/scripts/clean_names.py" preview "表.xlsx" --engine "D:\其他位置\src"
```

**`需要 Python 3.10 或更高版本`**

引擎用了 `dataclass(slots=True)`。升级 Python，或用项目里打包好的 exe（GUI）。

**`python3` 没有任何输出、退出码 9009**

Windows 上 `python3` 是 Microsoft Store 的占位程序。改用 `python` 重跑同一条命令。

## 文件状态类

| message | 原因 | 处置 |
| --- | --- | --- |
| `文件正被占用（可能已在 Excel / WPS 中打开）` | 文件被独占打开 | 让用户关闭 Excel / WPS 后重跑。**不要循环重试**，也不要建议删临时文件绕过 |
| `文件是只读的，请右键属性里取消「只读」` | 文件属性只读 | 让用户自己取消。**不要**执行 `attrib`、不要改 ACL |
| `文件已加密，无法处理（请先取消密码）` | 有打开密码 | 让用户先在 Excel 里取消密码 |
| `无法识别文件格式` | 不是 OOXML / BIFF，或文件损坏 | 确认文件能正常打开；`.txt` `.pdf` 之类本来就不支持 |
| `文件不存在` | 路径失效 | 检查路径 |
| `处理异常：...` | 引擎内部异常 | 加环境变量 `EXCEL_NAME_CLEANER_DEBUG=1` 重跑，stderr 会打印完整堆栈 |

## 格式限制

**`.xlsb`**

- 内部是二进制，无法直接改写。做法是用本机 Excel / WPS 另存为 `.xlsx`，再清理，
  **原 `.xlsb` 一个字节都不动**，结果在 `result.output_path`。
- 需要本机装 Excel 或 WPS。都没有时返回 `skipped`，让用户手工另存。
- 无法预览（`preview.available = false`），因为预览要临时转换，有副作用。
- 重名自动避让：`报表.xlsb → 报表.xlsx`，已存在则 `报表(1).xlsx`。

**`.xls` / 老版 `.et`（BIFF8）**

- 能删名称，**不支持断开外部链接**。加了 `--break-links` 也会保留外链，
  并在 `message` 里说明。这是刻意的：二进制重写外链的风险高于收益。
- 预览时 `external_links` 为 `null`（数量无法可靠枚举），但 `has_external_links` 可信。

**加密文件**

`detect()` 返回 `encrypted`，直接拒绝。本工具不做解密。

## 备份

| 选项 | 行为 |
| --- | --- |
| 默认 | 处理前生成 `文件名.bak`；**成功则删除**，失败或跳过则保留 |
| `--keep-backup` | 成功也保留 |
| `--no-backup` | 完全不生成 |

备份与源文件同目录，命名是「原文件名 + `.bak`」，例如 `台账.xlsx.bak`。
还原方式：删掉当前文件，把 `.bak` 改名回原扩展名。

## 超长路径

引擎没有处理 Windows 的 `\\?\` 前缀，路径超过 260 字符时会在读写阶段抛
`OSError`，表现为 `处理异常：...`。处置：把文件移到较短的路径再处理。

## 历史与日志写不进去

`history.jsonl` 与 `logs/` 位于 `%LOCALAPPDATA%\Excel名称清理工具\`。
该目录不可写时，写入会静默失败，**不影响清理本身**。
需要干净环境时加 `--no-history --no-log`。

## 结果看着不对

先确认用的是哪份引擎：

```bash
python "${SKILL_DIR}/scripts/clean_names.py" doctor
```

`引擎` 一行会显示实际目录与版本。若显示「技能内置副本」而你期望用项目源码，
说明项目目录不在默认位置 —— 用 `--engine` 或环境变量 `EXCEL_NAME_CLEANER_PROJECT` 指定。
