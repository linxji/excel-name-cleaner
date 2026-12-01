# -*- coding: utf-8 -*-
# Author: linxji
"""Excel 名称清理 · 命令行入口。

子命令：
    preview  只读预览，报告将删除/保留多少名称、有多少外链，不改动任何文件
    apply    执行清理（默认不断外链，必须显式 --break-links）
    doctor   环境自检：引擎来源、版本、Office 自动化是否可用、历史与日志路径

Usage:
    python clean_names.py preview "某文件.xlsx" --json
    python clean_names.py apply   "某文件夹" --json
    python clean_names.py doctor

Dependencies: 仅标准库（.xlsb 转换需要 pywin32 + 本机 Excel/WPS）
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
import traceback

sys.dont_write_bytecode = True

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import engine_loader  # noqa: E402

SKILL_VERSION = "1.0.0"
SCHEMA_VERSION = 1
DETAIL_CAP = 200


# ---------------------------------------------------------------- 输出工具

def _utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
        except Exception:  # noqa: BLE001
            pass


def _w(text: str) -> int:
    """显示宽度：CJK 算 2 列。"""
    n = 0
    for ch in str(text):
        n += 2 if ord(ch) > 0x2E80 else 1
    return n


def _pad(text: str, width: int) -> str:
    s = str(text)
    return s + " " * max(0, width - _w(s))


def _size(n) -> str:
    try:
        n = float(n)
    except (TypeError, ValueError):
        return "-"
    if n < 1024:
        return "%d B" % int(n)
    for unit in ("KB", "MB", "GB"):
        n /= 1024.0
        if n < 1024 or unit == "GB":
            return "%.1f %s" % (n, unit)
    return "-"


def _secs(v) -> str:
    try:
        v = float(v)
    except (TypeError, ValueError):
        return "-"
    return "%.1f 秒" % v if v < 60 else "%d 分 %02d 秒" % (int(v) // 60, int(v) % 60)


def _say(text: str = "", quiet: bool = False) -> None:
    if not quiet:
        print(text)


def _err(text: str = "") -> None:
    print(text, file=sys.stderr)


# ---------------------------------------------------------------- 参数

def _add_common(sp: argparse.ArgumentParser) -> None:
    sp.add_argument("paths", nargs="+", metavar="PATH", help="文件或文件夹，可多个")
    sp.add_argument("--json", action="store_true", help="stdout 只输出一个 JSON 文档")
    sp.add_argument("--engine", default=None, metavar="DIR", help="指定引擎目录")
    sp.add_argument("--break-links", action="store_true",
                    help="断开外部链接（公式转当前数值，不可撤销）")
    sp.add_argument("--remove-print-names", action="store_true",
                    help="连打印区域 / 打印标题 / 筛选范围名称一起删")
    sp.add_argument("--no-recursive", action="store_true", help="文件夹只取第一层")
    sp.add_argument("--details", type=int, default=0, metavar="N",
                    help="附带删除/保留名称样例（上限 %d）" % DETAIL_CAP)
    sp.add_argument("--progress", action="store_true", help="向 stderr 输出进度")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="clean_names.py",
        description="Excel 名称清理 · 命令行（默认不断开外部链接）")
    p.add_argument("--version", action="version",
                   version="excel-name-cleaner %s" % SKILL_VERSION)
    sub = p.add_subparsers(dest="cmd")

    pv = sub.add_parser("preview", help="只读预览，不改动文件")
    _add_common(pv)

    ap = sub.add_parser("apply", help="执行清理")
    _add_common(ap)
    ap.add_argument("--no-backup", action="store_true", help="不生成 .bak")
    ap.add_argument("--keep-backup", action="store_true",
                    help="成功后保留 .bak（默认成功后删除）")
    ap.add_argument("--no-history", action="store_true", help="不写历史记录")
    ap.add_argument("--no-log", action="store_true", help="不写每日文本日志")
    ap.add_argument("--quiet", action="store_true", help="不打印人类摘要")

    dc = sub.add_parser("doctor", help="环境自检")
    dc.add_argument("--json", action="store_true")
    dc.add_argument("--engine", default=None, metavar="DIR")
    dc.add_argument("--probe-office", action="store_true",
                    help="实际尝试启动 Excel/WPS 探测（较慢）")
    return p


def _build_options(engine, args):
    return engine.Options(
        keep_print_names=not args.remove_print_names,
        # 注意：Options.remove_links 的默认值是 True。
        # 这里必须显式绑定 --break-links，否则会变成"默认断外链"。
        remove_links=bool(args.break_links),
        backup=not getattr(args, "no_backup", False),
        recurse=not args.no_recursive,
    )


# ---------------------------------------------------------------- 输入展开

def _expand(engine, paths, recurse):
    accepted, rejected = [], []
    for raw in paths:
        p = os.path.abspath(raw)
        if os.path.isdir(p):
            accepted.append(p)
        elif not os.path.exists(p):
            rejected.append({"path": p, "reason": "missing", "message": "路径不存在"})
        elif os.path.splitext(p)[1].lower() not in engine.SUPPORTED_EXT:
            rejected.append({
                "path": p, "reason": "unsupported_extension",
                "message": "不支持的文件类型：%s（支持：%s）" % (
                    os.path.splitext(p)[1] or "(无扩展名)",
                    " ".join(sorted(engine.SUPPORTED_EXT))),
            })
        else:
            accepted.append(p)
    files = engine.collect_files(accepted, recurse=recurse) if accepted else []
    return files, rejected


# ---------------------------------------------------------------- 预览

def _preview_one(engine, mods, path, opt, details):
    ooxml, biff = mods["ooxml"], mods["biff"]
    rec = {
        "path": path, "name": os.path.basename(path),
        "format": os.path.splitext(path)[1].lower().lstrip("."),
        "status": "ok", "message": "", "warnings": [],
        "preview": None, "result": None,
    }
    try:
        size = os.path.getsize(path)
    except OSError:
        size = 0

    kind = engine.detect(path)
    if kind == "encrypted":
        rec["status"] = "failed"
        rec["message"] = "文件已加密，无法处理（请先取消密码）"
        rec["preview"] = {"available": False, "reason": "encrypted", "names_total": None}
        return rec
    if kind == "unknown":
        rec["status"] = "failed"
        rec["message"] = "无法识别文件格式"
        rec["preview"] = {"available": False, "reason": "unknown_format",
                          "names_total": None}
        return rec
    if kind == "xlsb":
        rec["status"] = "unavailable"
        rec["message"] = ".xlsb 需先经 Excel/WPS 转为 xlsx 才能分析，预览不可用"
        rec["preview"] = {"available": False, "reason": "xlsb_requires_office",
                          "names_total": None, "size_before": size}
        return rec

    if kind == "ooxml":
        ana = ooxml.analyze(path)
        ooxml.decide(ana, not opt.keep_print_names, opt.remove_links)
        total = len(ana.names)
        to_remove = sum(1 for n in ana.names if n.action == "delete")
        pv = {
            "available": True,
            "names_total": total,
            "to_remove": to_remove,
            "to_keep": total - to_remove,
            "invalid_names": ana.invalid_names,
            "referenced_names": ana.referenced_names,
            "external_links": len(ana.links),
            "has_external_links": bool(ana.links),
            "ext_formula_refs": ana.ext_formula_refs,
            "size_before": size,
            "would_change": bool(to_remove) or bool(opt.remove_links and ana.links),
        }
        names = ana.names
    elif kind == "biff":
        ana = biff.analyze(path)
        biff.decide(ana, not opt.keep_print_names)
        total = len(ana.names)
        to_remove = sum(1 for n in ana.names if n.action == "delete")
        pv = {
            "available": True,
            "names_total": total,
            "to_remove": to_remove,
            "to_keep": total - to_remove,
            "invalid_names": sum(1 for n in ana.names if n.is_invalid),
            "referenced_names": sum(1 for n in ana.names if n.is_referenced),
            "external_links": None,          # BIFF 无法可靠枚举外链数量
            "has_external_links": bool(ana.has_external),
            "ext_formula_refs": None,
            "size_before": size,
            "would_change": bool(to_remove),
        }
        names = ana.names
    else:
        rec["status"] = "failed"
        rec["message"] = "无法识别文件格式"
        rec["preview"] = {"available": False, "reason": "unknown_format",
                          "names_total": None}
        return rec

    if details > 0:
        cap = min(details, DETAIL_CAP)
        pv["removed_names"] = [n.name for n in names
                               if n.action == "delete"][:cap]
        pv["kept_names"] = [[n.name, n.reason] for n in names
                            if n.action == "keep"][:cap]
    if opt.remove_links and kind == "biff" and pv["has_external_links"]:
        rec["warnings"].append("旧版 .xls/.et 不支持断开外部链接，执行时外链会保留")
    rec["preview"] = pv
    return rec


# ---------------------------------------------------------------- 执行

def _finish(r, opt, run_ts, keep_backup, write_history, write_log,
            runlog, history):
    """补齐 GUI 负责的三件事：ts、备份清理、历史与日志。

    顺序不能变：ts 必须先赋，RunLog 才会写"操作时间"。
    """
    r.ts = run_ts
    if r.ok and r.backup_path and not keep_backup:
        try:
            os.remove(r.backup_path)
            r.backup_path = ""
        except OSError:
            pass                     # 删不掉就留着，不能因此判失败
    if write_history and history is not None:
        try:
            history.append(r, opt)   # 必须传 opt，否则记录里的选项是默认值
        except Exception:  # noqa: BLE001
            pass
    if write_log and runlog is not None:
        try:
            runlog.outcome(r, opt)
        except Exception:  # noqa: BLE001
            pass


def _apply_one(engine, path, opt, run_ts, args, runlog, history, log_cb, prog_cb):
    t0 = time.perf_counter()
    try:
        r = engine.process_file(path, opt, log=log_cb, progress=prog_cb)
    except Exception as exc:  # noqa: BLE001
        return {
            "path": path, "name": os.path.basename(path),
            "format": os.path.splitext(path)[1].lower().lstrip("."),
            "status": "failed", "message": "处理异常：%s" % exc,
            "warnings": [], "preview": None, "result": None,
        }
    wall = time.perf_counter() - t0

    _finish(r, opt, run_ts, args.keep_backup,
            not args.no_history, not args.no_log, runlog, history)

    status = "ok" if r.ok else ("skipped" if r.skipped else "failed")
    warnings = []
    if r.links_removed:
        warnings.append("已按请求断开 %d 个外部链接，相关公式已转为数值，无法撤销"
                        % r.links_removed)
    if r.output_path:
        warnings.append("原 .xlsb 未被修改，清理结果在 %s" % os.path.basename(r.output_path))

    return {
        "path": path, "name": os.path.basename(path),
        "format": r.fmt or os.path.splitext(path)[1].lower().lstrip("."),
        "status": status,
        "message": r.message or "",
        "warnings": warnings,
        "preview": None,
        "result": {
            "names_total": r.names_total,
            "names_removed": r.names_removed,
            "names_kept": r.names_kept,
            "links_removed": r.links_removed,
            "converted_formulas": r.converted_formulas,
            "size_before": r.size_before,
            "size_after": r.size_after,
            "saved": r.saved,
            "seconds": round(r.seconds, 2),
            "wall_seconds": round(wall, 2),
            "output_path": r.output_path,
            "backup_kept": bool(r.backup_path),
            "removed_names": r.removed_names[:min(args.details, DETAIL_CAP)]
                             if args.details > 0 else [],
            "kept_names": [list(x) for x in r.kept_names[:min(args.details, DETAIL_CAP)]]
                          if args.details > 0 else [],
        },
    }


# ---------------------------------------------------------------- 汇总

def _totals(records, mode):
    t = {"files": len(records), "ok": 0, "failed": 0, "skipped": 0, "unavailable": 0,
         "names_total": 0, "names_removed": 0, "names_kept": 0,
         "links_removed": 0, "converted_formulas": 0,
         "size_before": 0, "size_after": 0, "saved": 0}
    for rec in records:
        st = rec.get("status")
        if st in t:
            t[st] += 1
        if mode == "preview":
            pv = rec.get("preview") or {}
            if pv.get("available"):
                t["names_total"] += pv.get("names_total") or 0
                t["names_removed"] += pv.get("to_remove") or 0
                t["names_kept"] += pv.get("to_keep") or 0
                t["size_before"] += pv.get("size_before") or 0
                if isinstance(pv.get("external_links"), int):
                    t["links_removed"] += pv["external_links"]
        else:
            r = rec.get("result") or {}
            t["names_total"] += r.get("names_total") or 0
            t["names_removed"] += r.get("names_removed") or 0
            t["names_kept"] += r.get("names_kept") or 0
            t["links_removed"] += r.get("links_removed") or 0
            t["converted_formulas"] += r.get("converted_formulas") or 0
            t["size_before"] += r.get("size_before") or 0
            t["size_after"] += r.get("size_after") or 0
            # .xlsb 是拿 .xlsb 大小减新 .xlsx 大小，算进去就是假账
            if not r.get("output_path"):
                t["saved"] += r.get("saved") or 0
    return t


def _human(payload, quiet=False):
    mode = payload["mode"]
    eng = payload["engine"]
    recs = payload["files"]
    t = payload["totals"]

    if mode == "preview":
        _say("Excel 名称清理 · 预览（不改动任何文件）", quiet)
    else:
        _say("Excel 名称清理 · 执行", quiet)
    _say("引擎：%s v%s（%s）" % (
        {"project": "项目源码", "bundled": "技能内置副本",
         "explicit": "指定目录", "env": "环境变量"}.get(eng["source"], eng["source"]),
        eng.get("version") or "未知", eng["dir"]), quiet)
    _say("", quiet)

    if recs:
        wname = max([_w(r["name"]) for r in recs] + [16])
        for rec in recs:
            pv, res = rec.get("preview") or {}, rec.get("result") or {}
            if rec["status"] == "ok" and pv.get("available"):
                detail = "名称 %s → 将删 %s，保留 %s" % (
                    pv["names_total"], pv["to_remove"], pv["to_keep"])
                links = pv.get("external_links")
                detail += " ｜ 外链 %s" % ("数量未知" if links is None else links)
                if pv.get("ext_formula_refs"):
                    detail += "（公式 %d 处）" % pv["ext_formula_refs"]
                detail += " ｜ %s" % _size(pv.get("size_before"))
            elif rec["status"] == "ok" and res:
                detail = "删除 %s 个名称，保留 %s 个 ｜ %s → %s" % (
                    res["names_removed"], res["names_kept"],
                    _size(res["size_before"]), _size(res["size_after"]))
                if res.get("output_path"):
                    detail += " ｜ 已另存 %s" % os.path.basename(res["output_path"])
                detail += " ｜ %s" % _secs(res.get("wall_seconds"))
            elif rec["status"] == "unavailable":
                detail = "无法预览：%s" % rec["message"]
            else:
                detail = "%s：%s" % ("跳过" if rec["status"] == "skipped" else "失败",
                                     rec["message"])
            _say("  %s %-5s %s" % (_pad(rec["name"], wname),
                                   rec["format"] or "-", detail), quiet)

    if payload.get("rejected"):
        _say("", quiet)
        for item in payload["rejected"]:
            _say("  已跳过 %s：%s" % (os.path.basename(item["path"]), item["message"]),
                 quiet)

    _say("", quiet)
    if mode == "preview":
        _say("合计：%d 个文件 ｜ 名称 %s 个，将删除 %s 个，保留 %s 个 ｜ 外链 %s 个" % (
            t["files"], t["names_total"], t["names_removed"], t["names_kept"],
            t["links_removed"]), quiet)
        _say("当前总体积 %s ｜ 用时 %s" % (_size(t["size_before"]),
                                          _secs(payload["seconds"])), quiet)
        _say("", quiet)
        _say("预览结束，未修改任何文件。确认无误后把 preview 换成 apply。", quiet)
    else:
        _say("合计：%d 个文件（成功 %d，跳过 %d，失败 %d）｜ 删除 %s 个名称 ｜ "
             "减少 %s ｜ 用时 %s" % (
                 t["files"], t["ok"], t["skipped"], t["failed"],
                 t["names_removed"], _size(t["saved"]),
                 _secs(payload["seconds"])), quiet)
        if t["links_removed"]:
            _say("其中断开外链 %d 个，%d 个公式已转为数值（不可撤销）" % (
                t["links_removed"], t["converted_formulas"]), quiet)


# ---------------------------------------------------------------- doctor

def _doctor(args):
    info = {
        "skill": {"dir": engine_loader.SKILL_DIR, "version": SKILL_VERSION},
        "python": {"version": sys.version.split()[0],
                   "ok": sys.version_info >= (3, 10)},
    }
    core_dir, source, checked = engine_loader.resolve_engine(args.engine)
    info["engine"] = {
        "source": source or None,
        "dir": core_dir or None,
        "version": engine_loader.engine_version(core_dir) if core_dir else None,
        "candidates": [{"source": s, "path": p, "result": r} for s, p, r in checked],
    }
    if core_dir:
        try:
            eng = engine_loader.load_engine(core_dir)
            info["engine"]["import_ok"] = True
            info["engine"]["api"] = all(hasattr(eng, n) for n in
                                        ("Options", "process_file", "collect_files",
                                         "detect", "SUPPORTED_EXT"))
            xlsb = engine_loader.load_module(core_dir, "xlsb")
            info["office"] = {"pywin32": True,
                              "available": xlsb.available() if args.probe_office else None}
            hist = engine_loader.load_module(core_dir, "history")
            rlog = engine_loader.load_module(core_dir, "runlog")
            info["paths"] = {"history": hist.history_path(), "log_dir": rlog.log_dir()}
        except Exception as exc:  # noqa: BLE001
            info["engine"]["import_ok"] = False
            info["engine"]["error"] = str(exc)
    else:
        info["engine"]["import_ok"] = False
        info["engine"]["error"] = "找不到可用引擎"
    try:
        import importlib.util as _iu
        has_pywin32 = _iu.find_spec("win32com") is not None
    except Exception:  # noqa: BLE001
        has_pywin32 = False
    info["office"] = {"pywin32": has_pywin32,
                      "available": (info.get("office") or {}).get("available")}

    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0 if info["engine"].get("import_ok") and info["python"]["ok"] else 3

    _say("技能　　%s（v%s）" % (info["skill"]["dir"], SKILL_VERSION))
    _say("Python　%s %s" % (info["python"]["version"],
                            "OK" if info["python"]["ok"] else "需要 3.10+"))
    if core_dir:
        _say("引擎　　%s v%s（%s）" % (core_dir,
                                      info["engine"]["version"] or "未知",
                                      {"project": "项目源码", "bundled": "内置副本",
                                       "explicit": "指定", "env": "环境变量"}[source]))
    else:
        _say("引擎　　未找到。检查记录：")
        for s, p, r in checked:
            _say("  [%s] %s → %s" % (s, p, r))
    off = info.get("office") or {}
    _say("Office　pywin32 %s%s" % (
        "已安装" if off.get("pywin32") else "未安装（.xlsb 无法转换）",
        "" if off.get("available") is None else
        ("，可用" if off.get("available") else "，未检测到 Excel/WPS")))
    for k, label in (("history", "历史"), ("log_dir", "日志")):
        if info.get("paths", {}).get(k):
            _say("%-6s　%s" % (label, info["paths"][k]))
    return 0 if info["engine"].get("import_ok") and info["python"]["ok"] else 3


# ---------------------------------------------------------------- 主流程

def main(argv=None) -> int:
    _utf8()
    args = build_parser().parse_args(argv)
    if not args.cmd:
        build_parser().print_help()
        return 2

    if args.cmd == "doctor":
        return _doctor(args)

    core_dir, source, checked = engine_loader.resolve_engine(args.engine)
    if not core_dir:
        _err("找不到可用引擎。请任选其一：")
        _err('  1) python "%s" --from "<项目>\\src"' %
             os.path.join(engine_loader.SKILL_DIR, "scripts", "sync_engine.py"))
        _err('  2) 加 --engine "<含 core 的目录>"')
        _err("已检查：")
        for s, p, r in checked:
            _err("  [%s] %s → %s" % (s, p, r))
        return 3

    try:
        engine = engine_loader.load_engine(core_dir)
        mods = {"ooxml": engine_loader.load_module(core_dir, "ooxml"),
                "biff": engine_loader.load_module(core_dir, "biff")}
        runlog_mod = engine_loader.load_module(core_dir, "runlog")
        history_mod = engine_loader.load_module(core_dir, "history")
    except Exception as exc:  # noqa: BLE001
        _err("引擎加载失败：%s" % exc)
        if os.environ.get("EXCEL_NAME_CLEANER_DEBUG"):
            _err(traceback.format_exc())
        return 3

    if sys.version_info < (3, 10):
        _err("需要 Python 3.10 或更高版本（当前 %s）" % sys.version.split()[0])
        return 3

    opt = _build_options(engine, args)
    files, rejected = _expand(engine, args.paths, opt.recurse)
    if not files:
        payload = {"schema_version": SCHEMA_VERSION, "mode": args.cmd,
                   "tool": {"name": "excel-name-cleaner", "version": SKILL_VERSION,
                            "engine_version": engine_loader.engine_version(core_dir)},
                   "engine": {"source": source, "dir": core_dir,
                              "version": engine_loader.engine_version(core_dir)},
                   "options": {"break_links": opt.remove_links,
                               "keep_print_names": opt.keep_print_names,
                               "backup": opt.backup},
                   "started_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
                   "seconds": 0.0, "inputs": args.paths, "totals": _totals([], args.cmd),
                   "rejected": rejected, "files": []}
        if args.json:
            print(json.dumps(payload, ensure_ascii=False, indent=2))
        else:
            for item in rejected:
                _err("  %s：%s" % (item["path"], item["message"]))
            _err("没有可处理的表格文件")
        return 2

    t_start = time.perf_counter()
    run_ts = time.strftime("%Y-%m-%d %H:%M")
    quiet = bool(getattr(args, "quiet", False)) or args.json

    def log_cb(text):
        _err("  · %s" % text)

    def prog_cb(stage, done, total):
        if not args.progress:
            return
        if total:
            _err("  %s %d/%d" % (stage, done, total))
        else:
            _err("  %s" % stage)

    runlog = None
    if args.cmd == "apply" and not args.no_log:
        try:
            runlog = runlog_mod.RunLog()
            runlog.header("命令行清理：%d 个文件（%s）" %
                          (len(files), "断开外链" if opt.remove_links else "保留外链"))
        except Exception:  # noqa: BLE001
            runlog = None

    records = []
    for i, path in enumerate(files, 1):
        if args.progress:
            _err("[%d/%d] %s" % (i, len(files), os.path.basename(path)))
        try:
            if args.cmd == "preview":
                rec = _preview_one(engine, mods, path, opt, args.details)
            else:
                rec = _apply_one(engine, path, opt, run_ts, args, runlog,
                                 history_mod, log_cb, prog_cb)
        except Exception as exc:  # noqa: BLE001
            rec = {"path": path, "name": os.path.basename(path),
                   "format": os.path.splitext(path)[1].lower().lstrip("."),
                   "status": "failed", "message": "处理异常：%s" % exc,
                   "warnings": [], "preview": None, "result": None}
            if os.environ.get("EXCEL_NAME_CLEANER_DEBUG"):
                _err(traceback.format_exc())
        records.append(rec)

    payload = {
        "schema_version": SCHEMA_VERSION,
        "mode": args.cmd,
        "tool": {"name": "excel-name-cleaner", "version": SKILL_VERSION,
                 "engine_version": engine_loader.engine_version(core_dir)},
        "engine": {"source": source, "dir": core_dir,
                   "version": engine_loader.engine_version(core_dir)},
        "options": {"break_links": opt.remove_links,
                    "keep_print_names": opt.keep_print_names,
                    "backup": opt.backup},
        "started_at": run_ts,
        "seconds": round(time.perf_counter() - t_start, 2),
        "inputs": args.paths,
        "totals": _totals(records, args.cmd),
        "rejected": rejected,
        "files": records,
    }

    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        _human(payload, quiet=quiet)

    if args.cmd == "preview":
        return 1 if payload["totals"]["failed"] else 0
    bad = payload["totals"]["failed"] + payload["totals"]["skipped"]
    return 1 if bad else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        _err("已中断")
        sys.exit(130)
