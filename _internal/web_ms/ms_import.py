# -*- coding: utf-8 -*-
"""mzML / mzXML 解析原型。

目标：把仪器导出的质谱文件读成「一张谱的峰列表 + 前体 m/z」，
输出结构与 web/excel_import.py 的 parse_workbook() 对齐，便于直接复用
web/server.py 里现成的 MS1 / MS2 比对逻辑。

依赖：pyteomics（mzML/mzXML 官方推荐 Python 库）；numpress 压缩需 pynumpress。

用法：
    from ms_import import parse_run
    run = parse_run("sample.mzML", precursor_mz=718.4222)
    run["peaks"]         # [{"mz":..., "intensity":..., "norm":...}, ...]
    run["level"]         # "MS2" / "MS"
    run["precursor"]     # 前体 m/z
"""
from __future__ import annotations

import pathlib
import time

from pyteomics import mzml, mzxml

MAX_SCANS = 20000
MAX_PEAKS = 20000
MAX_FILE_MB = 1536   # .raw 转出来的 mzML 常比原始文件大，放宽到 1.5 GB

RAW_HINT = (
    "本模块只读 mzML / mzXML。.raw 需要先转换——Web 端已内置这一步"
    "（web_ms/raw_convert.py 调 msConvert 或 ThermoRawFileParser），"
    "直接调 parse_run 时请先自行转换：\n"
    "msconvert --mzML --zlib --filter \"peakPicking true 1-\" sample.raw"
)

SUPPORTED = {".mzml": "mzML", ".mzxml": "mzXML"}

_CV = None


def _psi_cv():
    """PSI-MS 受控词表（用于 cvParam 类型判断）。

    注意：pyteomics.read(..., cv=...) 不会把 cv 透传给解析器，必须直接构造
    mzml.MzML(path, cv=...)。默认情况下每次打开文件都会去 purl.obolibrary.org
    下载 obo（本机实测 12 秒/次，而且离线不可用），所以这里改用 psims 自带的
    psi-ms.obo.gz 只加载一次（约 0.1 秒）。
    """
    global _CV
    if _CV is None:
        from psims.controlled_vocabulary.controlled_vocabulary import (
            ControlledVocabulary, _use_vendored_psims_obo)
        with _use_vendored_psims_obo() as stream:
            _CV = ControlledVocabulary.from_obo(stream)
    return _CV


def _unit_float(value):
    """pyteomics 的 unitfloat / str / int → float；拿不到就 None。"""
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _is_profile(spec) -> bool:
    """判断扫描是否为 profile（轮廓）数据。

    pyteomics 把无值 cvParam 解析成空字符串（''），所以不能用真假值判断，
    只能看键是否存在。
    """
    if "profile spectrum" in spec:
        return True
    if "centroid spectrum" in spec:
        return False
    return False


def _scan_meta(spec, idx: int) -> dict:
    # mzML 用 "ms level"（带空格），mzXML 用 "msLevel"
    ms_level = spec.get("ms level", spec.get("msLevel"))
    precursor = None
    ce = None
    precursor_list = spec.get("precursorList") or {}
    for precursor_entry in precursor_list.get("precursor", []) or []:
        for ion in (precursor_entry.get("selectedIonList") or {}).get("selectedIon", []) or []:
            if "selected ion m/z" in ion:
                precursor = _unit_float(ion["selected ion m/z"])
                break
        activation = precursor_entry.get("activation") or {}
        if "collision energy" in activation:
            ce = _unit_float(activation["collision energy"])
        if precursor is not None:
            break
    if precursor is None:
        # mzXML：<precursorMz precursorCharge="1">718.4222</precursorMz>
        for entry in spec.get("precursorMz", []) or []:
            if isinstance(entry, dict) and "precursorMz" in entry:
                precursor = _unit_float(entry["precursorMz"])
                if precursor is not None:
                    break

    rt = None
    for scan in (spec.get("scanList") or {}).get("scan", []) or []:
        rt = _unit_float(scan.get("scan start time"))
        if rt is not None:
            break
    if rt is None:
        rt = _unit_float(spec.get("retentionTime"))

    mz_array = spec.get("m/z array")
    int_array = spec.get("intensity array")
    n_peaks = len(mz_array) if mz_array is not None else 0
    tic = float(int_array.sum()) if int_array is not None and n_peaks else 0.0

    return dict(
        index=idx,
        scan_id=str(spec.get("id", spec.get("num", idx))),
        ms_level=int(ms_level) if ms_level is not None else None,
        precursor=precursor,
        rt_min=rt,
        ce=ce,
        n_peaks=n_peaks,
        tic=round(tic, 1),
        profile=_is_profile(spec),
    )


def _centroid(pairs: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """最简单的轮廓→质心：取局部极大点，并用相邻 3 点做强度加权定 m/z。"""
    if len(pairs) < 3:
        return pairs
    out = []
    for i in range(1, len(pairs) - 1):
        _, cur = pairs[i]
        left, right = pairs[i - 1][1], pairs[i + 1][1]
        if cur >= left and cur > right:
            group = pairs[i - 1:i + 2]
            weight = sum(g[1] for g in group) or 1.0
            mz = sum(g[0] * g[1] for g in group) / weight
            out.append((mz, cur))
    return out or pairs


def _read_spectra(path: pathlib.Path):
    """按扩展名打开 pyteomics 读取器（调用方负责 close）。"""
    if path.suffix.lower() == ".mzxml":
        return mzxml.read(str(path))
    # 直接构造 MzML：read() 不透传 cv，导致每次都联网下载 PSI-MS 词表
    return mzml.MzML(str(path), cv=_psi_cv())


def _pick_scan(scans: list[dict], *, scan=None, precursor_mz=None, prec_tol=0.05,
               level=None) -> dict:
    candidates = [s for s in scans if s["n_peaks"] > 0]
    if not candidates:
        raise ValueError("文件里没有带峰的扫描")

    # 显式指定扫描时它就是唯一答案：不按 level 再过滤一遍，
    # 否则用户把一条 MS2 扫描放进「MS1 粗筛」入口会被判成「文件里没有 MS1 扫描」。
    if scan is not None:
        for s in candidates:
            if s["scan_id"] == str(scan) or s["scan_id"].endswith(f"scan={scan}") or s["index"] == scan:
                return s
        raise ValueError(f"找不到扫描 {scan}")

    if level:
        wanted = 2 if "2" in str(level) else 1
        candidates = [s for s in candidates if s["ms_level"] == wanted]
        if not candidates:
            raise ValueError(f"文件里没有 MS{wanted} 扫描")

    if precursor_mz is not None:
        hits = [s for s in candidates
                if s["ms_level"] == 2 and s["precursor"] is not None
                and abs(s["precursor"] - precursor_mz) <= prec_tol]
        if hits:
            return max(hits, key=lambda s: s["tic"])

    ms2 = [s for s in candidates if s["ms_level"] == 2]
    if ms2:
        return max(ms2, key=lambda s: s["tic"])
    return max(candidates, key=lambda s: s["tic"])


def _extract_peaks(spec, *, top_n: int = 200, min_intensity: float = 0.0,
                   centroid: bool = True) -> tuple[list[dict], dict]:
    return peaks_from_arrays(spec.get("m/z array"), spec.get("intensity array"),
                             top_n=top_n, min_intensity=min_intensity,
                             centroid=centroid, profile=_is_profile(spec))


def peaks_from_arrays(mz_array, int_array, *, top_n: int = 200, min_intensity: float = 0.0,
                      centroid: bool = True, profile: bool = False) -> tuple[list[dict], dict]:
    """m/z / 强度数组 → 峰列表（归一化到基峰 100）。

    抽出来是为了让 .raw 直读（web_ms/raw_direct.py）复用同一套规则：
    强度阈值 → 轮廓质心化 → 取 top_n → 按 m/z 排序。
    """
    if mz_array is None or int_array is None or len(mz_array) == 0:
        raise ValueError("所选扫描没有峰数据")

    pairs = [(float(m), float(i)) for m, i in zip(mz_array, int_array)
             if float(i) > min_intensity]
    if not pairs:
        raise ValueError(f"所选扫描的峰都低于强度阈值 {min_intensity}")

    n_raw = len(pairs)
    if centroid and profile:
        pairs = _centroid(pairs)
    n_usable = len(pairs)          # 质心化之后、top_n 截断之前的条数

    mx = max(i for _, i in pairs) or 1.0
    if top_n and len(pairs) > top_n:
        pairs = sorted(pairs, key=lambda p: -p[1])[:top_n]
    pairs.sort(key=lambda p: p[0])

    peaks = [dict(mz=round(m, 6), intensity=round(i, 3),
                  norm=round(i / mx * 100.0, 3)) for m, i in pairs]
    info = dict(profile=profile, n_raw=n_raw, n_usable=n_usable,
                centroid_applied=bool(centroid and profile))
    return peaks, info


def warm() -> None:
    """预热 PSI-MS 词表：首次解析要加载 obo（约 1 s），之后每次解析是毫秒级。"""
    _psi_cv()


def parse_run(source, *, precursor_mz=None, prec_tol: float = 0.05, scan=None,
              level=None, top_n: int = 200, min_intensity: float = 0.0,
              centroid: bool = True, max_scans: int = MAX_SCANS) -> dict:
    """解析一个 mzML/mzXML 文件，选出目标扫描并返回峰列表 + 前体。

    precursor_mz 给了就按前体窗口找 MS2；否则自动挑 TIC 最大的 MS2（没有 MS2 就挑 MS1）。
    """
    t0 = time.perf_counter()
    path = pathlib.Path(source)
    suffix = path.suffix.lower()

    if suffix in (".raw", ".raw.gz"):
        raise ValueError(RAW_HINT)
    if suffix not in SUPPORTED:
        raise ValueError(f"不支持的格式 {path.suffix}；当前支持 mzML / mzXML")
    if not path.is_file():
        raise FileNotFoundError(path)
    size_mb = path.stat().st_size / 1024 / 1024
    if size_mb > MAX_FILE_MB:
        raise ValueError(f"文件 {size_mb:.0f} MB 超过原型上限 {MAX_FILE_MB} MB")

    warnings: list = []
    if size_mb > 200:
        warnings.append(f"文件较大（{size_mb:.0f} MB），原型会解析两遍，线上版需改流式/索引读取")

    # ---- 第一遍：只收集扫描元数据，选出目标扫描 ----
    scans: list[dict] = []
    truncated = False
    reader = _read_spectra(path)
    try:
        for idx, spec in enumerate(reader):
            if idx >= max_scans:
                truncated = True
                break
            scans.append(_scan_meta(spec, idx))
    finally:
        reader.close()

    if not scans:
        raise ValueError("文件里没有解析到任何扫描")
    if truncated:
        warnings.append(f"扫描数超过 {max_scans}，只解析了前 {max_scans} 个")

    chosen = _pick_scan(scans, scan=scan, precursor_mz=precursor_mz,
                        prec_tol=prec_tol, level=level)

    # ---- 第二遍：只取目标扫描的峰 ----
    reader = _read_spectra(path)
    try:
        for idx, spec in enumerate(reader):
            if idx != chosen["index"]:
                continue
            peaks, peak_info = _extract_peaks(
                spec, top_n=top_n, min_intensity=min_intensity, centroid=centroid)
            break
        else:
            raise ValueError("重新读取时没找到目标扫描（文件可能在解析期间被修改）")
    finally:
        reader.close()

    if peak_info["profile"]:
        warnings.append("检测到 profile（轮廓）数据，已做简单质心化；"
                        "建议用 msConvert 的 peakPicking 先转成质心谱")
    if chosen["ms_level"] == 2 and chosen["precursor"] is not None:
        precursor = chosen["precursor"]
        precursor_source = f"扫描 {chosen['scan_id']} 的 selected ion m/z"
    else:
        precursor = None
        precursor_source = "无（MS1 扫描没有前体）"
        warnings.append("目标扫描是 MS1：只能做共有峰粗筛，无法做 MS2 余弦匹配")

    return dict(
        file=path.name,
        format=SUPPORTED[suffix],
        size_bytes=path.stat().st_size,
        n_scans=len(scans),
        scans=scans,
        chosen=chosen,
        level="MS2" if chosen["ms_level"] == 2 else "MS",
        precursor=precursor,
        precursor_source=precursor_source,
        peaks=peaks,
        peak_info=peak_info,
        warnings=warnings,
        elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
    )
