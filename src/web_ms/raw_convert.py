# -*- coding: utf-8 -*-
"""厂商原生质谱文件（Thermo .raw 等）→ mzML：调用外置转换器 + 内容缓存。

为什么不在项目内直接解析 .raw
--------------------------------
Thermo / Waters / Bruker 的 .raw 是厂商私有（部分加密）的二进制，Python 侧没有可靠的
纯 Python 解析器；官方路线就是先转成 PSI 标准的 mzML，再按常规流程解析。
所以「内置转换」= 内置**调度**：自动找到本机的转换器、调它、把结果缓存起来。

转换器查找顺序（第一个可用的就用）
----------------------------------
1. 环境变量 ``GLYCO_MSCONVERT``         → msconvert.exe 的完整路径
2. 环境变量 ``GLYCO_THERMO_PARSER``     → ThermoRawFileParser.exe 的完整路径
3. ``PATH`` 里的 msconvert / ThermoRawFileParser
4. ProteoWizard 的常见安装目录（Program Files / Program Files (x86) / LocalAppData / C: / D:）

缓存
----
转换很慢（几分钟到几十分钟），而一次比对往往要改前体/容差重试，
所以按「文件名 + 大小 + 头尾 4 MB 的 sha1」做指纹，结果落在**程序目录里**：
``<项目>/_cache/raw/<指纹>.mzML``（可用 ``GLYCO_RAW_CACHE`` 改位置）。
放程序目录而不是 ``%TEMP%``，一是转换结果常常几百 MB、C 盘紧张，二是换台机器拷走项目时
缓存跟着走。同一个 .raw 只真正转换一次。

上传暂存也走这里（``_cache/raw/_tmp``），正常请求结束即删；进程被强杀留下的残留在下次启动时清掉。
目录不可写（只读盘/网络盘）时才退回 ``%TEMP%``，此时 ``status()["fallback_note"]`` 会说明原因。

用法：
    from raw_convert import ensure_mzml, status
    mzml, info = ensure_mzml(tmp_raw_path)     # info["converted"] 告诉你这次是否真转了
"""
from __future__ import annotations

import hashlib
import os
import pathlib
import shutil
import subprocess
import tempfile
import time

RAW_SUFFIXES = (".raw",)
CACHE_KEEP = 8                    # 缓存里最多留几个转换结果
CACHE_MAX_MB = 8192               # 缓存总体积上限
DEFAULT_TIMEOUT = 1800            # 单个文件转换超时（秒）
PROBE_TTL = 30.0                  # 转换器探测结果缓存时间（秒），装完工具刷新下页面即可
WORK_KEEP_H = 6.0                 # 上传暂存超过这么久没删就算残留（正常请求秒级删掉）

PROJECT_ROOT = pathlib.Path(__file__).resolve().parent.parent   # web_ms/ 的上一级

HINT = (
    "未检测到 .raw 转换器。装下面任意一个即可（装完刷新页面，或把 exe 路径写进环境变量）：\n"
    "· ProteoWizard（msconvert，推荐）：https://proteowizard.sourceforge.io/download.html\n"
    "  装完一般在 C:\\Program Files\\ProteoWizard\\ProteoWizard <版本>\\msconvert.exe\n"
    "· ThermoRawFileParser（单文件 exe）：https://github.com/CompOmics/ThermoRawFileParser/releases\n"
    "手动指定路径：setx GLYCO_MSCONVERT \"C:\\...\\msconvert.exe\" / "
    "setx GLYCO_THERMO_PARSER \"C:\\...\\ThermoRawFileParser.exe\""
)


class RawUnavailable(RuntimeError):
    """本机没有任何可用的转换器。"""


class RawConvertFailed(RuntimeError):
    """转换器找到了，但转换失败（不是 .raw、缺 .NET、被加密、超时……）。"""


_PROBE: dict | None = None
_PROBE_AT = 0.0


# ---------------------------------------------------------------- 找工具
def _candidates():
    """按优先级依次产出 (kind, path)。kind: "msconvert" / "thermo"。"""
    for env, kind in (("GLYCO_MSCONVERT", "msconvert"), ("GLYCO_THERMO_PARSER", "thermo")):
        val = os.environ.get(env, "").strip().strip('"')
        if val:
            yield kind, pathlib.Path(val)

    for exe, kind in (("msconvert", "msconvert"),
                      ("msconvert.exe", "msconvert"),
                      ("ThermoRawFileParser", "thermo"),
                      ("ThermoRawFileParser.exe", "thermo")):
        hit = shutil.which(exe)
        if hit:
            yield kind, pathlib.Path(hit)

    patterns = (
        ("msconvert", "ProteoWizard/ProteoWizard */msconvert.exe"),
        ("msconvert", "ProteoWizard */msconvert.exe"),
        ("msconvert", "ProteoWizard/msconvert.exe"),
        ("thermo", "ThermoRawFileParser*/ThermoRawFileParser.exe"),
        ("thermo", "ThermoRawFileParser.exe"),
    )
    roots = [os.environ.get(k) for k in
             ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA", "ProgramData")]
    roots += ["C:/", "D:/"]
    seen: set[str] = set()
    for kind, pattern in patterns:
        for root in roots:
            if not root:
                continue
            try:
                hits = sorted(pathlib.Path(root).glob(pattern), reverse=True)
            except (OSError, ValueError):
                continue
            for hit in hits:
                key = str(hit).lower()
                if key in seen:
                    continue
                seen.add(key)
                yield kind, hit


def detect(force: bool = False) -> dict | None:
    """返回 {"tool": ..., "path": ...} 或 None。30 秒内复用上次结果。"""
    global _PROBE, _PROBE_AT
    if _PROBE is not None and not force and (time.monotonic() - _PROBE_AT) < PROBE_TTL:
        return _PROBE
    _PROBE = None
    for kind, path in _candidates():
        try:
            if path.is_file():
                _PROBE = dict(tool=kind, path=str(path))
                break
        except OSError:
            continue
    _PROBE_AT = time.monotonic()
    return _PROBE


# ---------------------------------------------------------------- 缓存
def default_cache_root() -> pathlib.Path:
    """默认位置：程序目录下的 `_cache/raw`（跟着项目走，不占 C 盘临时目录）。"""
    return PROJECT_ROOT / "_cache" / "raw"


_ROOT: pathlib.Path | None = None
_FALLBACK_NOTE: str | None = None


def cache_root() -> pathlib.Path:
    """转换结果 + 上传暂存的根目录。第一次调用时确定并实测可写性，之后复用。

    优先级：``GLYCO_RAW_CACHE`` > 程序目录 `_cache/raw` > （都不可写时）``%TEMP%/glyco_raw_cache``。
    """
    global _ROOT, _FALLBACK_NOTE
    if _ROOT is not None:
        return _ROOT

    env = os.environ.get("GLYCO_RAW_CACHE", "").strip()
    target = pathlib.Path(env) if env else default_cache_root()
    try:
        target.mkdir(parents=True, exist_ok=True)
        probe = target / ".write_test"
        probe.write_bytes(b"")
        probe.unlink()
        _FALLBACK_NOTE = None
        _ROOT = target
    except OSError as exc:
        fallback = pathlib.Path(tempfile.gettempdir()) / "glyco_raw_cache"
        fallback.mkdir(parents=True, exist_ok=True)
        _FALLBACK_NOTE = f"{target} 不可写（{exc}），已退回 {fallback}"
        _ROOT = fallback
    return _ROOT


def work_root() -> pathlib.Path:
    """上传暂存目录（和缓存同盘，避免大 .raw 先写 C 盘再转 D 盘）。"""
    path = cache_root() / "_tmp"
    path.mkdir(parents=True, exist_ok=True)
    return path


def sweep_work(max_age_h: float = WORK_KEEP_H) -> int:
    """清掉被强杀/崩溃留下的暂存目录。正常请求在 finally 里已经删干净了。"""
    root = cache_root() / "_tmp"
    if not root.is_dir():
        return 0
    cutoff = time.time() - max_age_h * 3600
    removed = 0
    for child in root.iterdir():
        try:
            if child.stat().st_mtime >= cutoff:
                continue
            if child.is_dir():
                shutil.rmtree(child, ignore_errors=True)
            else:
                child.unlink()
            removed += 1
        except KeyboardInterrupt:
            raise
        except BaseException:      # 删除钩子可能抛 SystemExit，别让清理拖垮服务
            continue
    return removed


def fingerprint(path: pathlib.Path) -> str:
    """文件名 + 大小 + 头尾 4 MB 的 sha1；大文件也不至于读整份。"""
    path = pathlib.Path(path)
    size = path.stat().st_size
    h = hashlib.sha1()
    h.update(path.name.encode("utf-8", "replace"))
    h.update(f"|{size}|".encode())
    with path.open("rb") as fh:
        h.update(fh.read(4 << 20))
        if size > (8 << 20):
            fh.seek(-(4 << 20), os.SEEK_END)
            h.update(fh.read(4 << 20))
    return h.hexdigest()[:32]


def prune(keep: int = CACHE_KEEP, max_mb: int = CACHE_MAX_MB) -> int:
    """按修改时间保留最近 keep 个；再按总量从旧到新删。返回删掉的个数。"""
    root = cache_root()
    files = sorted(root.glob("*.mzML"), key=lambda p: p.stat().st_mtime, reverse=True)
    removed = 0
    total = 0
    for i, f in enumerate(files):
        size = f.stat().st_size
        total += size
        if i >= keep or total > max_mb * 1024 * 1024:
            try:
                f.unlink()
                removed += 1
            except OSError:
                pass
    return removed


# ---------------------------------------------------------------- 转换
def _run(cmd: list, timeout: float) -> tuple[int, str]:
    kwargs = dict(stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout,
                  cwd=str(pathlib.Path(cmd[0]).parent))
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.run([str(c) for c in cmd], **kwargs)
    return proc.returncode, (proc.stdout or b"").decode("utf-8", "replace")


def _build_cmd(tool: str, exe: str, src: pathlib.Path, outdir: pathlib.Path) -> list:
    if tool == "thermo":
        # -f=1 mzML；峰检测默认开启、默认 zlib 压缩
        return [exe, f"-i={src}", f"-o={outdir}", "-f=1", "-l=2"]
    # msconvert：转 mzML + zlib + 对 MS1 及以上做质心化（后续分析只要质心峰）
    return [exe, str(src), "--mzML", "--zlib",
            "--filter", "peakPicking true 1-",
            "-o", str(outdir), "--outfile", src.stem]


def _tail(text: str, n: int = 600) -> str:
    text = " ".join((text or "").split())
    return text[-n:] if len(text) > n else text


def convert(src: pathlib.Path, workdir: pathlib.Path | None = None,
            timeout: float | None = None) -> tuple[pathlib.Path, dict]:
    """把 src 转成 mzML 并落到缓存，返回 (mzml 路径, info)。"""
    src = pathlib.Path(src)
    if src.suffix.lower() not in RAW_SUFFIXES:
        raise RawConvertFailed(f"只处理 .raw，收到 {src.suffix or '无扩展名'}")

    hit = detect()
    if not hit:
        raise RawUnavailable(HINT)

    t0 = time.perf_counter()
    # 转换的中间产物也放程序目录（_cache/raw/_tmp），不写 C 盘
    if workdir is None:
        workdir = pathlib.Path(tempfile.mkdtemp(prefix="conv_", dir=str(work_root())))
    outdir = pathlib.Path(workdir) / "mzml"
    outdir.mkdir(parents=True, exist_ok=True)
    cmd = _build_cmd(hit["tool"], hit["path"], src, outdir)

    try:
        rc, log = _run(cmd, float(timeout or DEFAULT_TIMEOUT))
    except subprocess.TimeoutExpired:
        raise RawConvertFailed(
            f"{hit['tool']} 转换超时（>{int(timeout or DEFAULT_TIMEOUT)} 秒）；"
            "大文件可先用 msConvert 命令行单独转换，再把 .mzML 拖进来")
    except OSError as exc:
        raise RawConvertFailed(f"无法启动转换器 {hit['path']}：{exc}")

    outs = [p for p in outdir.iterdir() if p.suffix.lower() == ".mzml" and p.stat().st_size > 0]
    if not outs:
        raise RawConvertFailed(
            f"{hit['tool']} 没有产出 mzML（退出码 {rc}）：{_tail(log)}")
    produced = max(outs, key=lambda p: p.stat().st_size)

    dest = cache_root() / f"{fingerprint(src)}.mzML"
    part = dest.with_suffix(".part")
    try:
        shutil.move(str(produced), str(part))
        part.replace(dest)
    except OSError as exc:
        raise RawConvertFailed(f"转换成功但写入缓存失败：{exc}")
    prune()

    return dest, dict(converted=True, tool=hit["tool"], tool_path=hit["path"],
                      rc=rc, log=_tail(log, 400),
                      elapsed_ms=round((time.perf_counter() - t0) * 1000, 1),
                      size_bytes=dest.stat().st_size)


def ensure_mzml(src: pathlib.Path, workdir: pathlib.Path | None = None,
                timeout: float | None = None) -> tuple[pathlib.Path, dict]:
    """缓存命中就直接返回，否则转换。返回 (mzml 路径, info)。"""
    src = pathlib.Path(src)
    t0 = time.perf_counter()
    key = fingerprint(src)
    dest = cache_root() / f"{key}.mzML"
    if dest.is_file() and dest.stat().st_size > 0:
        return dest, dict(converted=False, cached=True, key=key, tool=None,
                          elapsed_ms=round((time.perf_counter() - t0) * 1000, 1),
                          size_bytes=dest.stat().st_size)

    path, info = convert(src, workdir=workdir, timeout=timeout)
    info["key"] = key
    # 缓存按指纹命名，理论上 key 一致；转换器异常产出同名文件时以实际为准
    if path != dest:
        try:
            shutil.copyfile(str(path), str(dest))
            path = dest
        except OSError:
            pass
    return path, info


def status() -> dict:
    """给前端用的探针结果。"""
    hit = detect()
    root = cache_root()
    files = [p for p in root.glob("*.mzML")]
    return dict(
        available=bool(hit),
        tool=(hit or {}).get("tool"),
        path=(hit or {}).get("path"),
        cache_dir=str(root),
        cache_in_project=root == default_cache_root(),
        cache_bytes=sum(p.stat().st_size for p in files if p.is_file()),
        work_dir=str(root / "_tmp"),
        fallback_note=_FALLBACK_NOTE,
        n_cached=len(files),
        hint=None if hit else HINT,
    )


if __name__ == "__main__":   # 手工体检：python web_ms/raw_convert.py [file.raw]
    import json
    import sys
    print(json.dumps(status(), ensure_ascii=False, indent=2))
    if len(sys.argv) > 1:
        out, meta = ensure_mzml(pathlib.Path(sys.argv[1]))
        print(json.dumps(meta, ensure_ascii=False, indent=2))
        print("→", out)
