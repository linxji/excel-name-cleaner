# -*- coding: utf-8 -*-
# Author: linxji
"""同步 / 校验技能内置的引擎副本。

技能运行时优先用项目源码，只有在项目不可用时才回退到内置副本。
内置副本需要手动同步，否则可能与项目漂移。

Usage:
    python sync_engine.py --from "D:\\...\\src"      # 同步
    python sync_engine.py --check                    # 只查漂移
    python sync_engine.py --check --json

Dependencies: 仅标准库
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
import time

sys.dont_write_bytecode = True

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import engine_loader  # noqa: E402

FILES = engine_loader.CORE_FILES
ENGINE_DIR = os.path.join(engine_loader.SKILL_DIR, "engine")
DST_CORE = os.path.join(ENGINE_DIR, "src", "core")
STAMP = os.path.join(ENGINE_DIR, "ENGINE.json")
LOCAL = os.path.join(ENGINE_DIR, ".sync-local.json")


def sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _git_commit(src: str):
    core = engine_loader.core_dir_of(src)
    repo = os.path.dirname(os.path.dirname(core))
    try:
        out = subprocess.check_output(
            ["git", "-C", repo, "rev-parse", "--short", "HEAD"],
            stderr=subprocess.DEVNULL, timeout=10)
        return out.decode("utf-8", "replace").strip() or None
    except Exception:  # noqa: BLE001
        return None


def _read_json(path: str):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def _source_from_args(args):
    if args.from_dir:
        return args.from_dir
    local = _read_json(LOCAL)
    return local.get("source_dir") or ""


def do_sync(src: str, as_json: bool) -> int:
    if not engine_loader.is_engine_dir(src):
        miss = engine_loader.missing_files(src)
        print("源目录不可用：%s" % src, file=sys.stderr)
        if miss:
            print("  缺少：%s" % "、".join(miss), file=sys.stderr)
        return 3

    core_src = engine_loader.core_dir_of(src)
    os.makedirs(DST_CORE, exist_ok=True)

    files = {}
    for name in FILES:
        s = os.path.join(core_src, name)
        d = os.path.join(DST_CORE, name)
        shutil.copy2(s, d)
        files["core/" + name] = {"sha256": sha256(d), "size": os.path.getsize(d)}

    # 复制后真 import 一次，抓出复制不全 / 语法错误
    try:
        eng = engine_loader.load_engine(DST_CORE)
    except Exception as exc:  # noqa: BLE001
        print("同步后引擎无法导入：%s" % exc, file=sys.stderr)
        return 3

    stamp = {
        "schema_version": 1,
        "engine_version": engine_loader.engine_version(DST_CORE),
        "git_commit": _git_commit(core_src),
        "synced_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "files": files,
    }
    with open(STAMP, "w", encoding="utf-8") as fh:
        json.dump(stamp, fh, ensure_ascii=False, indent=2)
    with open(LOCAL, "w", encoding="utf-8") as fh:
        json.dump({"source_dir": os.path.abspath(core_src),
                   "synced_at": stamp["synced_at"]}, fh, ensure_ascii=False, indent=2)

    if as_json:
        print(json.dumps({"ok": True, "source": core_src, "stamp": stamp},
                         ensure_ascii=False, indent=2))
    else:
        print("已同步：%s" % core_src)
        print("  → %s" % DST_CORE)
        print("  版本 %s ｜ commit %s ｜ %d 个文件" % (
            stamp["engine_version"] or "未知", stamp["git_commit"] or "-", len(files)))
        print("  导入自检：engine 模块加载成功")
    return 0


def do_check(src: str, as_json: bool) -> int:
    if not src:
        print("没有可用的源目录。请用 --from 指定项目 src 目录。", file=sys.stderr)
        return 3
    if not engine_loader.is_engine_dir(src):
        print("源目录不可用：%s" % src, file=sys.stderr)
        return 3

    core_src = engine_loader.core_dir_of(src)
    rows = []
    in_sync = True
    for name in FILES:
        s = os.path.join(core_src, name)
        d = os.path.join(DST_CORE, name)
        s_sha = sha256(s) if os.path.isfile(s) else None
        d_sha = sha256(d) if os.path.isfile(d) else None
        if s_sha is None:
            status = "missing"
        elif d_sha is None:
            status = "missing"
        elif s_sha == d_sha:
            status = "same"
        else:
            status = "modified"
        if status != "same":
            in_sync = False
        rows.append({"path": "core/" + name, "status": status,
                     "source_sha256": s_sha, "bundled_sha256": d_sha})

    try:
        extras = sorted(set(os.listdir(DST_CORE)) - set(FILES)) \
            if os.path.isdir(DST_CORE) else []
    except OSError:
        extras = []
    for name in extras:
        if name == "__pycache__":
            continue
        in_sync = False
        rows.append({"path": "core/" + name, "status": "extra",
                     "source_sha256": None, "bundled_sha256": None})

    src_ver = engine_loader.engine_version(core_src)
    dst_ver = engine_loader.engine_version(DST_CORE)

    if as_json:
        print(json.dumps({
            "in_sync": in_sync,
            "source": {"dir": core_src, "version": src_ver},
            "bundled": {"dir": DST_CORE, "version": dst_ver},
            "files": rows,
        }, ensure_ascii=False, indent=2))
    else:
        print("引擎同步检查：项目 v%s ↔ 技能内置 v%s" % (src_ver or "?", dst_ver or "?"))
        print("  %s" % core_src)
        for row in rows:
            if row["status"] == "same":
                continue
            print("  %-22s %s" % (row["path"], {
                "modified": "已变更", "missing": "缺失", "extra": "多余"}[row["status"]]))
        if in_sync:
            print("结论：一致，无需同步。")
        else:
            print("结论：有差异，请运行 sync_engine.py --from \"%s\"" % core_src)
    return 0 if in_sync else 1


def main(argv=None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
        except Exception:  # noqa: BLE001
            pass

    p = argparse.ArgumentParser(prog="sync_engine.py", description="同步 / 校验技能内置引擎副本")
    p.add_argument("--from", dest="from_dir", default=None, metavar="DIR",
                   help="项目 src 目录（含 core）")
    p.add_argument("--check", action="store_true", help="只检查，不复制")
    p.add_argument("--json", action="store_true")
    args = p.parse_args(argv)

    src = _source_from_args(args)
    if args.check:
        return do_check(src, args.json)
    if not src:
        print("请用 --from 指定项目 src 目录", file=sys.stderr)
        return 3
    return do_sync(src, args.json)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
