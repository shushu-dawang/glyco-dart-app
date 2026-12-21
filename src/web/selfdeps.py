# -*- coding: utf-8 -*-
"""可选依赖的「就地补装」：缺包时自动装进**程序目录**，不碰系统 Python。

背景
----
`.raw` 直读要 numpy + opentfraw，mzML/mzXML 解析要 pyteomics + psims。打包版已经把
这些全塞进 `_internal` 了，本模块只是兜底：万一某个包没打进去、或者在一台受限机器上跑，
程序还能自己补上，而不是甩一句 `No module named 'pyteomics'` 就完事。

装在哪
------
`<程序目录>/_pkgs`（exe 同级；源码跑时是项目根目录）。写不进去就退到
`%LOCALAPPDATA%\\GlycoMS\\_pkgs`。**始终是程序自己的目录，不动 site-packages。**

怎么装
------
* 源码环境有 pip → `python -m pip install --target <_pkgs>`（能解传递依赖）；
* 打包环境没有 pip → 直接从 PyPI 下 `.whl` 解压到 `_pkgs`（自己按平台标签挑轮子）。
两者都要联网。没网就返回一句能照着做的提示，不抛异常——调用方把它拼进 503 消息里。
"""
from __future__ import annotations

import io
import os
import pathlib
import platform
import sys
import urllib.request
import zipfile

# 缺哪个包 → 装哪个版本（与 web/requirements.txt 对齐，避免装出不一样的行为）
SPECS = {
    "pyteomics": "pyteomics==5.0.1",
    "psims": "psims==1.4.0",
    "opentfraw": "opentfraw==3.1.0",
    "numpy": "numpy",
    "lxml": "lxml",
    "openpyxl": "openpyxl==3.1.5",
    "reportlab": "reportlab==5.1.2",
}

# 显式写传递依赖：走「直接下轮子」这条路时没有依赖解析，得自己带
DEPS = {
    "psims": ["lxml", "numpy"],
    "opentfraw": ["numpy"],
}

TIMEOUT = 25.0          # 单次网络请求超时（秒）
INDEX = "https://pypi.org/pypi/{name}/{ver}/json"
INDEX_ANY = "https://pypi.org/pypi/{name}/json"

_ACTIVATED = False
LAST_NOTE = ""
_PKG_DIR: pathlib.Path | None = None


def _app_dir() -> pathlib.Path:
    if getattr(sys, "frozen", False):
        return pathlib.Path(sys.executable).resolve().parent
    return pathlib.Path(__file__).resolve().parent.parent


def _candidates() -> list[pathlib.Path]:
    """优先程序目录；不可写就退到用户目录。"""
    local = pathlib.Path(os.environ.get("LOCALAPPDATA") or pathlib.Path.home()) / "GlycoMS" / "_pkgs"
    return [_app_dir() / "_pkgs", local]


def pkg_dir(create: bool = True) -> pathlib.Path:
    """_pkgs 位置。懒创建——平时不装包时程序目录里不会多出这个空文件夹。"""
    global _PKG_DIR
    if _PKG_DIR is not None:
        return _PKG_DIR
    cands = _candidates()
    if not create:
        return cands[0]
    for cand in cands:
        try:
            cand.mkdir(parents=True, exist_ok=True)
            probe = cand / ".writable"
            probe.write_text("1", encoding="utf-8")
            probe.unlink()
            _PKG_DIR = cand
            return cand
        except Exception:
            continue
    _PKG_DIR = cands[0]
    return _PKG_DIR


def activate() -> None:
    """把 _pkgs 放进 sys.path（每次调用幂等）。"""
    global _ACTIVATED
    if _ACTIVATED:
        return
    p = str(pkg_dir())
    if p not in sys.path:
        sys.path.insert(0, p)
    _ACTIVATED = True


def _missing(mods: list[str]) -> list[str]:
    """返回还不能 import 的模块名。"""
    activate()
    import importlib
    out = []
    for m in mods:
        importlib.invalidate_caches()
        try:
            importlib.import_module(m)
        except Exception:
            out.append(m)
    return out


# ------------------------------------------------------------------ 装包
def _platform_tags() -> tuple[str, str]:
    impl = f"cp{sys.version_info.major}{sys.version_info.minor}"
    if os.name == "nt":
        plat = "win_amd64" if sys.maxsize > 2 ** 32 else "win32"
    else:
        mach = platform.machine().lower()
        plat = "manylinux2014_x86_64" if mach in ("x86_64", "amd64") else mach
    return impl, plat


def _wheel_score(name: str, impl: str, plat: str) -> int:
    """给一个 .whl 文件名打分，-1 表示不能用。规则：平台越具体、abi 越对口越优先。"""
    if not name.endswith(".whl"):
        return -1
    parts = name[:-4].split("-")
    if len(parts) < 5:
        return -1
    pys, abis, plats = parts[-3], parts[-2], parts[-1]
    py_tags = pys.split(".")
    abi_tags = abis.split(".")
    plat_tags = plats.split(".")

    if not any(p in ("any",) or p == plat for p in plat_tags):
        return -1
    score = 10 if plat in plat_tags else 0

    if "abi3" in abi_tags:
        if not any(p.startswith("cp3") and p[3:].isdigit() for p in py_tags):
            return -1
        score += 6
    elif impl in abi_tags:
        score += 8
    elif "none" in abi_tags:
        score += 2
    else:
        return -1

    if impl in py_tags:
        score += 4
    elif any(p in ("py3", "py2.py3") for p in py_tags):
        score += 1
    else:
        return -1
    return score


def _pick_wheel(info: dict, impl: str, plat: str) -> tuple[str, str] | None:
    best = None
    for f in info.get("urls") or []:
        score = _wheel_score(f["filename"], impl, plat)
        if score < 0:
            continue
        if best is None or score > best[0]:
            best = (score, f["url"], f["filename"])
    if best is None:
        return None
    return best[1], best[2]


def _download_wheel(spec: str) -> tuple[bool, str]:
    """spec 形如 pyteomics 或 pyteomics==5.0.1；下 wheel 并解到 _pkgs。"""
    name, _, ver = spec.partition("==")
    url = (INDEX.format(name=name, ver=ver) if ver else INDEX_ANY.format(name=name))
    try:
        with urllib.request.urlopen(url, timeout=TIMEOUT) as r:
            info = __import__("json").loads(r.read().decode("utf-8"))
    except Exception as e:
        return False, f"{name}：查 PyPI 失败（{e}），可能没联网"

    if not ver:
        ver = (info.get("info") or {}).get("version") or ""
        if ver:
            try:
                with urllib.request.urlopen(INDEX.format(name=name, ver=ver), timeout=TIMEOUT) as r:
                    info = __import__("json").loads(r.read().decode("utf-8"))
            except Exception as e:
                return False, f"{name}：取 {ver} 的下载地址失败（{e}）"

    impl, plat = _platform_tags()
    pick = _pick_wheel(info, impl, plat)
    if not pick:
        return False, f"{name}：PyPI 上没有适配 {impl}/{plat} 的 wheel（只发了源码包）"
    link, fname = pick

    try:
        with urllib.request.urlopen(link, timeout=TIMEOUT * 4) as r:
            blob = r.read()
    except Exception as e:
        return False, f"{name}：下载 {fname} 失败（{e}）"

    try:
        with zipfile.ZipFile(io.BytesIO(blob)) as z:
            z.extractall(pkg_dir())
    except Exception as e:
        return False, f"{name}：解压 {fname} 失败（{e}）"
    return True, f"{name} → {fname}"


def _pip_install(specs: list[str]) -> tuple[bool, str]:
    try:
        import pip  # noqa: F401
    except Exception:
        return False, "没有 pip"
    import subprocess
    cmd = [sys.executable, "-m", "pip", "install", "--target", str(pkg_dir()),
           "--upgrade", "--no-warn-script-location", "--disable-pip-version-check", *specs]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
    except Exception as e:
        return False, f"pip 执行失败（{e}）"
    if r.returncode != 0:
        tail = (r.stderr or r.stdout or "").strip().splitlines()[-1:] or [""]
        return False, f"pip 失败（{tail[0][:160]}）"
    return True, ""


def ensure(mods: list[str]) -> tuple[bool, str]:
    """确保这些模块可用；缺的装进 _pkgs。返回 (是否全部就绪, 说明)。"""
    global LAST_NOTE
    todo = list(dict.fromkeys(mods))
    for m in list(todo):
        todo.extend(DEPS.get(m, []))
    todo = list(dict.fromkeys(todo))

    missing = _missing(todo)
    if not missing:
        return True, ""

    specs = [SPECS.get(m, m) for m in missing]
    notes: list[str] = []

    ok, detail = _pip_install(specs)
    if ok:
        notes.append("已用 pip 装好：" + "、".join(missing))
    else:
        if detail != "没有 pip":
            notes.append(detail)
        for spec in specs:                       # 没有 pip 就一个个下轮子
            good, d = _download_wheel(spec)
            notes.append(d)
            if not good:
                break

    still = _missing(todo)
    LAST_NOTE = "；".join(n for n in notes if n)
    if still:
        hint = (f"缺少 {', '.join(still)}，自动安装没成功（{LAST_NOTE}）。"
                f"可联网后在程序目录执行：pip install --target \"{pkg_dir()}\" "
                + " ".join(specs))
        return False, hint
    return True, "已自动安装：" + "、".join(missing) + f"（位置 {pkg_dir()}）"
