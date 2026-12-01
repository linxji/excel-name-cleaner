# 命令行参考

入口：`scripts/clean_names.py`　｜　仅标准库　｜　输出 UTF-8

## 命令

```
clean_names.py preview <PATH> [<PATH> ...] [选项]
clean_names.py apply   <PATH> [<PATH> ...] [选项]
clean_names.py doctor  [--json] [--engine DIR] [--probe-office]
clean_names.py --version
```

`PATH` 可以是文件或文件夹，可多个。文件夹默认递归子目录，自动去重、按路径排序。
显式传入的文件会校验扩展名，不支持的类型进 `rejected` 而不进处理队列。

## 通用选项

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `--json` | 关 | stdout 只输出一个 JSON 文档；人类摘要、告警、进度全部走 stderr |
| `--engine DIR` | 自动 | 指定引擎目录（含 `core` 的目录，或 `core` 目录本身） |
| `--break-links` | **关** | 断开外部链接，公式替换为当前缓存值 |
| `--remove-print-names` | 关 | 连 `_xlnm.Print_Area` / `Print_Titles` / `_FilterDatabase` 一起删 |
| `--no-recursive` | 递归 | 文件夹只取第一层 |
| `--details N` | `0` | JSON 里附带删除/保留名称样例，`N` 上限 200 |
| `--progress` | 关 | 向 stderr 输出 `阶段 done/total` |

## 仅 apply 的选项

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `--no-backup` | 关 | 不生成 `.bak` |
| `--keep-backup` | 关 | 成功后保留 `.bak`（默认成功后删除，失败保留） |
| `--no-history` | 关 | 不写 `history.jsonl` |
| `--no-log` | 关 | 不写 `logs/clean-YYYYMMDD.log` |
| `--quiet` | 关 | 不打印人类摘要 |

## 退出码

| 码 | 含义 |
| --- | --- |
| `0` | 全部成功（含「没有需要清理的内容」） |
| `1` | 批次跑完，但有文件 `failed` 或 `skipped`（`preview` 只有 `failed` 才返回 1） |
| `2` | 用法错误：路径不存在、扩展名不支持、去重后没有可处理文件 |
| `3` | 引擎不可用：找不到、文件缺失、导入失败、Python < 3.10 |
| `130` | 被中断 |

## JSON schema（`schema_version: 1`）

```json
{
  "schema_version": 1,
  "mode": "apply",
  "tool": {"name": "excel-name-cleaner", "version": "1.0.0", "engine_version": "1.5.0"},
  "engine": {"source": "project", "dir": "D:\\...\\src", "version": "1.5.0"},
  "options": {"break_links": false, "keep_print_names": true, "backup": true},
  "started_at": "2026-12-01 09:15",
  "seconds": 0.42,
  "inputs": ["D:\\...\\表.xlsx"],
  "totals": {
    "files": 1, "ok": 1, "failed": 0, "skipped": 0, "unavailable": 0,
    "names_total": 464, "names_removed": 340, "names_kept": 124,
    "links_removed": 0, "converted_formulas": 0,
    "size_before": 79358, "size_after": 71259, "saved": 8099
  },
  "rejected": [
    {"path": "D:\\...\\README.md", "reason": "unsupported_extension", "message": "不支持的文件类型：.md（支持：...）"}
  ],
  "files": [
    {
      "path": "D:\\...\\表.xlsx", "name": "表.xlsx", "format": "xlsx",
      "status": "ok", "message": "", "warnings": [], "preview": null,
      "result": {
        "names_total": 464, "names_removed": 340, "names_kept": 124,
        "links_removed": 0, "converted_formulas": 0,
        "size_before": 79358, "size_after": 71259, "saved": 8099,
        "seconds": 0.18, "wall_seconds": 0.19,
        "output_path": "", "backup_kept": false,
        "removed_names": [], "kept_names": []
      }
    }
  ]
}
```

`preview` 模式下 `result` 为 `null`，改为：

```json
"preview": {
  "available": true,
  "names_total": 464, "to_remove": 340, "to_keep": 124,
  "invalid_names": 40, "referenced_names": 62,
  "external_links": 1, "has_external_links": true,
  "ext_formula_refs": 62,
  "size_before": 79358,
  "would_change": true,
  "removed_names": [], "kept_names": []
}
```

`.xlsb` 预览：

```json
"preview": {"available": false, "reason": "xlsb_requires_office", "names_total": null}
```

## 字段语义

| 字段 | 说明 |
| --- | --- |
| `status` | `ok` / `failed` / `skipped`（占用或只读）/ `unavailable`（仅 .xlsb 预览） |
| `preview.to_remove` | 按当前选项「将删除」的数量（`preview` 与 `apply` 共用同一套判定规则） |
| `preview.external_links` | 外链数量；`null` = 该格式无法枚举（BIFF） |
| `result.saved` | `size_before - size_after`，`.xlsb` 转换文件不参与汇总 |
| `result.wall_seconds` | 墙钟耗时，**跳过/失败也有效**；`seconds` 对这些路径恒为 0 |
| `result.output_path` | 非空 = `.xlsb` 已另存为该 `.xlsx`，原文件未动 |
| `result.backup_kept` | `true` 表示 `.bak` 仍在磁盘上 |
| `warnings` | 需要提醒用户的事项（断链不可撤销、`.xlsb` 输出位置等） |

## 示例

```bash
# 预览一个文件
python clean_names.py preview "D:/表/台账.xlsx" --json

# 批量清理整个文件夹，保留备份
python clean_names.py apply "D:/表" --keep-backup --json

# 清理并断开外链（用户明确要求时才这样用）
python clean_names.py apply "D:/表/台账.xlsx" --break-links --json

# 只要汇总，不要明细
python clean_names.py apply "D:/表" --json --quiet
```

## 人类可读输出示例

```
Excel 名称清理 · 预览（不改动任何文件）
引擎：项目源码 v1.5.0（D:\WorkBuddy\一键清理excel无效名称和外部链接\src）

  样本_xlsx.xlsx  xlsx  名称 464 → 将删 340，保留 124 ｜ 外链 1（公式 62 处）｜ 77.5 KB
  样本_xls.xls    xls   名称 464 → 将删 340，保留 124 ｜ 外链 数量未知 ｜ 186.0 KB

合计：2 个文件 ｜ 名称 928 个，将删除 680 个，保留 248 个 ｜ 外链 1 个
预览结束，未修改任何文件。确认无误后把 preview 换成 apply。
```
