# -*- coding: utf-8 -*-
# Author: linxji
"""引擎定位与导入。

优先用项目源码（始终最新），找不到时回退到技能内置副本。

Usage:
    from engine_loader import resolve_engine, load_engine
    core_dir, source, checked = resolve_engine(args.engine)
    engine = load_engine(core_dir)

Dependencies: 仅标准库
"""
from __future__ import annotations

import importlib
import importlib.util
import os
import re
import sys
from typing import List, Optional, Tuple

CORE_FILES = ("__init__.py", "engine.py", "ooxml.py", "biff.py", "cfb.py",
              "util.py", "history.py", "runlog.py", "xlsb.py")

# 包名 `core` 太通用，用私有别名加载，避免和别处的同名包撞车
PKG_ALIAS = "_enc_engine_core"

ENGINE_ENV = "EXCEL_NAME_CLEANER_ENGINE"
PROJECT_ENV = "EXCEL_NAME_CLEANER_PROJECT"
PROJECT_DEFAULT = r"D:\WorkBuddy\一键清理excel无效名称和外部链接\src"

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUNDLED = os.path.join(SKILL_DIR, "engine", "src")


def core_dir_of(path: str) -> str:
    """允许传 src 目录，也允许直接传 src/core。"""
    if not path:
        return ""
    p = os.path.abspath(path)
    if os.path.basename(p) == "core" and os.path.isfile(os.path.join(p, "engine.py")):
        return p
    sub = os.path.join(p, "core")
    if os.path.isdir(sub):
        return sub
    return p


def missing_files(path: str) -> List[str]:
    core = core_dir_of(path)
    return [f for f in CORE_FILES if not os.path.isfile(os.path.join(core, f))]


def is_engine_dir(path: str) -> bool:
    if not path or not os.path.isdir(core_dir_of(path)):
        return False
    return not missing_files(path)


def _candidates(explicit: Optional[str]) -> List[Tuple[str, str]]:
    out: List[Tuple[str, str]] = []
    if explicit:
        out.append(("explicit", explicit))
    env = os.environ.get(ENGINE_ENV)
    if env:
        out.append(("env", env))
    out.append(("project", os.environ.get(PROJECT_ENV) or PROJECT_DEFAULT))
    out.append(("bundled", BUNDLED))
    return out


def resolve_engine(explicit: Optional[str] = None):
    """返回 (core_dir, source, checked)。checked 为 [(source, path, reason)]。

    全部不可用时 core_dir 为空字符串，由调用方决定如何报错。
    """
    checked: List[Tuple[str, str, str]] = []
    seen = set()
    for source, path in _candidates(explicit):
        if not path:
            continue
        core = core_dir_of(path)
        key = os.path.normcase(os.path.realpath(core))
        if key in seen:
            continue
        seen.add(key)
        if not os.path.isdir(core):
            checked.append((source, path, "目录不存在"))
            continue
        miss = missing_files(core)
        if miss:
            checked.append((source, path, "缺少 " + "、".join(miss)))
            continue
        checked.append((source, path, "可用"))
        return core, source, checked
    return "", "", checked


def _drop_alias() -> None:
    for k in [k for k in list(sys.modules)
              if k == PKG_ALIAS or k.startswith(PKG_ALIAS + ".")]:
        sys.modules.pop(k, None)


def load_engine(core_dir: str):
    """以私有别名加载 core 包，返回 engine 模块。"""
    core_dir = core_dir_of(core_dir)
    init = os.path.join(core_dir, "__init__.py")
    if not os.path.isfile(init):
        raise RuntimeError("引擎目录不完整：%s" % core_dir)

    want = os.path.normcase(os.path.realpath(core_dir))
    if PKG_ALIAS in sys.modules:
        try:
            mod = importlib.import_module(PKG_ALIAS + ".engine")
            got = os.path.normcase(os.path.realpath(os.path.dirname(mod.__file__)))
            if got == want:
                return mod
        except Exception:  # noqa: BLE001
            pass
        _drop_alias()

    spec = importlib.util.spec_from_file_location(
        PKG_ALIAS, init, submodule_search_locations=[core_dir])
    if spec is None or spec.loader is None:
        raise RuntimeError("无法加载引擎：%s" % core_dir)
    pkg = importlib.util.module_from_spec(spec)
    sys.modules[PKG_ALIAS] = pkg
    spec.loader.exec_module(pkg)

    mod = importlib.import_module(PKG_ALIAS + ".engine")
    got = os.path.normcase(os.path.realpath(os.path.dirname(mod.__file__)))
    if got != want:
        raise RuntimeError("引擎导入路径不一致：%s" % mod.__file__)
    return mod


def load_module(core_dir: str, name: str):
    load_engine(core_dir)          # 确保包已注册
    return importlib.import_module("%s.%s" % (PKG_ALIAS, name))


def engine_version(core_dir: str) -> Optional[str]:
    init = os.path.join(core_dir_of(core_dir), "__init__.py")
    try:
        with open(init, "r", encoding="utf-8") as fh:
            text = fh.read()
    except OSError:
        return None
    m = re.search(r'^__version__\s*=\s*[\'"]([^\'"]+)[\'"]', text, re.M)
    return m.group(1) if m else None
