# -*- coding: utf-8 -*-
"""Thermo .raw 直读：用 OpenTFRaw 在进程内解析，不经过 mzML 中转。

为什么换成直读
--------------
之前的路线是「调 msconvert 转 mzML → 再解析」，代价有三块：
要用户另装 200–400 MB 的 ProteoWizard（或 .NET 版 ThermoRawFileParser）、
每转一次要多写一份几百 MB 的 mzML、以及转换是同步阻塞的。
OpenTFRaw 是纯 Rust 内核 + Python 绑定（abi3 轮子约 0.5 MB，只依赖 numpy），
直接给出每个扫描的元数据和 (m/z, intensity) 数组，于是整条「转换 + 缓存」都可以省掉。

输出结构与 :func:`web_ms.ms_import.parse_run` 完全一致（scans / chosen / peaks /
precursor / warnings），所以 server 侧两条格式走同一段下游代码。

覆盖范围（官方说明）
--------------------
格式版本 8–66（LCQ Classic ～ Orbitrap Astral、现代 TSQ）。
不支持：GC-Orbitrap、LCQ 家族部分型号、Orbitrap ID-X、Exactive、TSQ Quantis/Endura/Fortis、
单四极杆，以及非 MS 控制器（UV/PDA）的数据。这些会抛 :class:`RawParseFailed`，
server 侧会再尝试本机的 msconvert（如果装了）。

已知偏差：官方语料 291 个文件里有 34 个的扫描元数据（MS level / 极性 / 分析器 / 前体）读错，
主要集中在 Orbitrap Fusion Lumos；峰的 m/z 与强度不受影响。这种情况用页面的扫描下拉切换即可。
"""
from __future__ import annotations

import pathlib
import time

import ms_import

RAW_SUFFIX = ".raw"
MAX_FILE_MB = ms_import.MAX_FILE_MB
MAX_SCANS = ms_import.MAX_SCANS
PROBE_SCANS = 200      # 给扫描列表补「峰数」的条数上限（每补一个要解码一条扫描）

HINT = (
    "没有可用的 .raw 解析器。内置的 OpenTFRaw 未安装：\n"
    "    pip install opentfraw\n"
    "（已写进 web/requirements.txt，重跑 目标机首次安装.bat 即可。）\n"
    "若该文件是 OpenTFRaw 不支持的厂商格式（Waters/Bruker/SCIEX），"
    "再装 ProteoWizard 的 msconvert 作为后备。"
)


class RawUnavailable(RuntimeError):
    """opentfraw 没装（或导入失败）。"""


class RawParseFailed(RuntimeError):
    """装了但读不了这个文件（格式版本不支持、文件损坏、非 Thermo 格式……）。"""


class RawDecodeFailed(RawParseFailed):
    """二进制层面就打不开：不是 Thermo .raw、被截断/加密、或该型号不在 OpenTFRaw 覆盖范围内。

    单独分一类是为了让 server 侧只在「猜不透文件」时附加「型号可能不支持」的提示，
    而「找不到扫描 99」这种用法错误不掺这句话。
    """


def available() -> tuple[bool, str]:
    """(是否可用, 版本或错误信息)。"""
    try:
        import opentfraw
    except ImportError as exc:
        return False, str(exc)
    return True, str(getattr(opentfraw, "__version__", "?"))


def _mod():
    try:
        import opentfraw
    except ImportError as exc:  # pragma: no cover
        raise RawUnavailable(f"{HINT}（{exc}）")
    return opentfraw


def _prop(obj, name, default=None):
    """兼容 PyO3 的「属性」与「无参方法」两种暴露方式。"""
    value = getattr(obj, name, None)
    if value is None:
        return default
    return value() if callable(value) else value


def _num(value, default=None):
    try:
        if value is None:
            return default
        return float(value)
    except (TypeError, ValueError):
        return default


def _int(value, default=None):
    try:
        if value is None:
            return default
        return int(value)
    except (TypeError, ValueError):
        return default


def _columns(table: dict, key: str) -> list:
    values = table.get(key)
    return list(values) if values is not None else []


def _scan_rows(table: dict, limit: int) -> list[dict]:
    """scan_table() 的列式结果 → 逐扫描字典（结构与 ms_import._scan_meta 对齐）。"""
    nums = _columns(table, "scan_number")
    levels = _columns(table, "ms_level")
    precs = _columns(table, "precursor_mz")
    rts = _columns(table, "retention_time")
    ces = _columns(table, "collision_energy")
    tics = _columns(table, "total_ion_current")
    bpis = _columns(table, "base_peak_intensity")
    modes = _columns(table, "scan_mode")

    rows: list[dict] = []
    for i in range(min(len(nums), limit)):
        number = _int(nums[i])
        rows.append(dict(
            index=i,
            scan_id=f"scan={number}",
            scan_number=number,
            ms_level=_int(levels[i]) if i < len(levels) else None,
            precursor=_num(precs[i]) if i < len(precs) else None,
            rt_min=_num(rts[i]) if i < len(rts) else None,
            ce=_num(ces[i]) if i < len(ces) else None,
            n_peaks=None,                      # 需要解码才知道，见 _probe_counts
            tic=round(_num(tics[i], 0.0) or 0.0, 1) if i < len(tics) else 0.0,
            bpi=round(_num(bpis[i], 0.0) or 0.0, 1) if i < len(bpis) else 0.0,
            profile=(i < len(modes) and modes[i] == "profile"),
        ))
    return rows


def _probe_counts(raw, rows: list[dict], budget: int) -> None:
    """给扫描列表补「峰数」：只补前 budget 条，避免为几万条扫描各解码一次。

    纯 profile 文件里质心峰列表是空的，这时候留 None（不知道，不是 0）——
    真解析时会退回 profile() 再质心化，那时候峰数才算得出来。
    """
    for row in rows[:max(0, budget)]:
        try:
            mz, _ = raw.peaks(row["scan_number"])
            count = int(len(mz))
            row["n_peaks"] = None if (count == 0 and row["profile"]) else count
        except Exception:
            row["n_peaks"] = None


def _signal(row: dict) -> tuple[float, float]:
    """挑扫描用的「信号强度」排序键：基峰强度优先，其次 TIC。

    为什么不是直接比 TIC：DART 这类连续采集里，大部分扫描是纯噪声，
    几百个噪声点加起来能把 TIC 顶得很高（实测某条噪声扫描 TIC 6.2 万、基峰才 631），
    按 TIC 挑反而会选到一条基本没有信号的扫描。基峰强度对「有没有东西」更敏感。
    """
    return (row.get("bpi") or 0.0, row.get("tic") or 0.0)


def _pick_scan(rows: list[dict], *, scan=None, precursor_mz=None, prec_tol: float = 0.05,
               level=None) -> dict:
    """与 ms_import._pick_scan 同序，但不依赖 n_peaks（直读时可能还没探测）。"""
    # n_peaks==0 且不是 profile 扫描 = 确实没峰；profile 扫描的 0 只是「质心峰列表空」
    candidates = [r for r in rows if r["n_peaks"] != 0 or r["profile"]]
    if not candidates:
        raise RawParseFailed("文件里没有带峰的扫描")

    if scan is not None:
        wanted = str(scan).strip()
        for row in candidates:
            if row["scan_id"] == wanted or str(row["scan_number"]) == wanted:
                return row
        raise RawParseFailed(f"找不到扫描 {scan}")

    if level:
        ms = 2 if "2" in str(level) else 1
        narrowed = [r for r in candidates if r["ms_level"] == ms]
        if not narrowed:
            raise RawParseFailed(f"文件里没有 MS{ms} 扫描")
        candidates = narrowed

    if precursor_mz is not None:
        hits = [r for r in candidates
                if r["ms_level"] == 2 and r["precursor"] is not None
                and abs(r["precursor"] - precursor_mz) <= prec_tol]
        if hits:
            return max(hits, key=_signal)

    ms2 = [r for r in candidates if r["ms_level"] == 2]
    if ms2:
        return max(ms2, key=_signal)
    return max(candidates, key=_signal)


def _read_scan(raw, row: dict, *, top_n: int, min_intensity: float,
               centroid: bool) -> tuple[list[dict], dict, list[str]]:
    """读一条扫描的峰：优先用文件里存好的质心峰，只有真空扫描才退回轮廓数组。"""
    warnings: list[str] = []
    record = raw.scan(row["scan_number"])
    mz = record.get("mz")
    intensity = record.get("intensity")
    from_profile = False

    if (mz is None or len(mz) == 0) and record.get("scan_mode") == "profile":
        mz, intensity = raw.profile(row["scan_number"])
        from_profile = True
        warnings.append("这条扫描只有 profile（轮廓）数据，已用 OpenTFRaw 读出并做简单质心化；"
                        "建议在仪器方法里直接出 centroid 谱")
    if mz is None or len(mz) == 0:
        raise RawParseFailed("所选扫描没有峰数据（可能只有 UV/PDA 或空扫描）")

    # 注意：scan() 给出的数组即使标着 scan_mode=profile，也已经是离散点；
    # 只有真的从 profile() 取到的轮廓数据才需要再质心化，否则会把相邻的真实碎片合并掉。
    peaks, info = ms_import.peaks_from_arrays(
        mz, intensity, top_n=top_n, min_intensity=min_intensity,
        centroid=centroid, profile=from_profile)
    return peaks, info, warnings


def parse_run(source, *, precursor_mz=None, prec_tol: float = 0.05, scan=None,
              level=None, top_n: int = 200, min_intensity: float = 0.0,
              centroid: bool = True, max_scans: int = MAX_SCANS,
              probe: int = PROBE_SCANS) -> dict:
    """解析一个 .raw 文件，返回与 ms_import.parse_run 同构的字典。"""
    t0 = time.perf_counter()
    path = pathlib.Path(source)
    if path.suffix.lower() != RAW_SUFFIX:
        raise RawParseFailed(f"只处理 .raw，收到 {path.suffix or '无扩展名'}")
    if not path.is_file():
        raise RawParseFailed(f"文件不存在：{path}")
    size_mb = path.stat().st_size / 1024 / 1024
    if size_mb > MAX_FILE_MB:
        raise RawParseFailed(f"文件 {size_mb:.0f} MB 超过上限 {MAX_FILE_MB} MB")

    mod = _mod()
    try:
        raw = mod.RawFile(str(path))
    except Exception as exc:
        raise RawDecodeFailed(f"OpenTFRaw 打不开 {path.name}：{exc}")

    warnings: list[str] = []
    if size_mb > 200:
        warnings.append(f"文件较大（{size_mb:.0f} MB），扫描列表只解析前 {max_scans} 条")

    total = _int(_prop(raw, "num_scans"), 0) or 0
    try:
        table = raw.scan_table()
    except Exception as exc:
        raise RawDecodeFailed(f"读取扫描表失败：{exc}")

    rows = _scan_rows(table, max_scans)
    if not rows:
        raise RawDecodeFailed("文件里没有解析到任何扫描")
    if total and total > len(rows):
        warnings.append(f"扫描数超过 {max_scans}，只解析了前 {max_scans} 个")

    _probe_counts(raw, rows, probe)

    chosen = _pick_scan(rows, scan=scan, precursor_mz=precursor_mz,
                        prec_tol=prec_tol, level=level)
    peaks, peak_info, more = _read_scan(raw, chosen, top_n=top_n,
                                        min_intensity=min_intensity, centroid=centroid)
    warnings.extend(more)
    # 峰数取「能用的条数」（质心化后、top_n 截断前），不是被 top_n 砍过的条数
    chosen["n_peaks"] = peak_info.get("n_usable") or len(peaks)

    if chosen["ms_level"] == 2 and chosen["precursor"] is not None:
        precursor = chosen["precursor"]
        precursor_source = f"扫描 {chosen['scan_id']} 的 selected ion m/z"
    else:
        precursor = None
        precursor_source = "无（MS1 扫描没有前体）"
        warnings.append("目标扫描是 MS1：只能做共有峰粗筛，无法做 MS2 余弦匹配")

    return dict(
        file=path.name,
        format="Thermo .raw",
        size_bytes=path.stat().st_size,
        n_scans=total or len(rows),
        scans=rows,
        chosen=chosen,
        level="MS2" if chosen["ms_level"] == 2 else "MS",
        precursor=precursor,
        precursor_source=precursor_source,
        peaks=peaks,
        peak_info=peak_info,
        warnings=warnings,
        engine="opentfraw",
        elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
    )


if __name__ == "__main__":   # 手工体检：python web_ms/raw_direct.py [file.raw]
    import json
    import sys

    ok, ver = available()
    print(json.dumps({"opentfraw": {"installed": ok, "version": ver}, "engine": "opentfraw" if ok else None},
                     ensure_ascii=False, indent=2))
    if len(sys.argv) > 1:
        got = parse_run(sys.argv[1])
        keep = {k: got[k] for k in ("file", "format", "engine", "n_scans", "level",
                                    "precursor", "precursor_source", "peak_info", "elapsed_ms")}
        keep["chosen"] = {k: got["chosen"][k] for k in ("scan_id", "ms_level", "precursor", "n_peaks")}
        keep["n_peaks"] = len(got["peaks"])
        keep["warnings"] = got["warnings"]
        print(json.dumps(keep, ensure_ascii=False, indent=2))
