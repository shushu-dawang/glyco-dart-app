# -*- coding: utf-8 -*-
"""多次重复 MS2 谱的聚合与一致性判定。

用途：同一样品测了 N 次（N 个文件），单次谱往往有噪声峰、偶尔漏峰，直接比对时
分数和排名会跳。把 N 条谱按碎片容差归并成「共识谱」，再比对，结果更稳。

规则：
  * 每条谱先按自身基峰归一化到 100；
  * 峰按 m/z 单链聚类（相邻差 ≤ frag_tol），簇内每条谱只取最强的一个点；
  * 簇强度 = 各谱强度的均值（**缺失记 0**，所以偶尔出现的噪声峰会被拉低）；
  * 只保留「出现在 ≥ ceil(N × min_support) 条谱里」的簇，再按强度截断到 top_n；
  * 返回每条峰的 support（出现在几条谱里），便于前端展示证据强度。
"""
from __future__ import annotations

import math
import statistics

DEFAULT_FRAG_TOL = 0.02
DEFAULT_MIN_SUPPORT = 0.5
DEFAULT_TOP_N = 200


def normalize(peaks):
    """[(mz, intensity)] → 归一化到基峰 100。"""
    if not peaks:
        return []
    mx = max(i for _, i in peaks) or 1.0
    return [(mz, i / mx * 100.0) for mz, i in peaks]


def consensus_spectrum(spectra, frag_tol: float = DEFAULT_FRAG_TOL,
                       min_support: float = DEFAULT_MIN_SUPPORT,
                       top_n: int = DEFAULT_TOP_N) -> dict:
    """spectra: [[(mz, intensity), ...], ...]（强度可为原始计数，内部会归一化）。"""
    specs = [normalize(s) for s in spectra if s]
    n = len(specs)
    if n == 0:
        return dict(peaks=[], n_used=0, n_kept=0, frag_tol=frag_tol,
                    min_support=min_support, n_common=0, n_unique=0)

    tagged = [(mz, inten, si) for si, sp in enumerate(specs) for mz, inten in sp]
    tagged.sort(key=lambda x: x[0])

    clusters = []
    cur = []
    last_mz = None
    for mz, inten, si in tagged:
        if cur and mz - last_mz > frag_tol:
            clusters.append(cur)
            cur = []
        cur.append((mz, inten, si))
        last_mz = mz
    if cur:
        clusters.append(cur)

    need = max(1, math.ceil(n * min_support))
    out = []
    for cl in clusters:
        best = {}
        for mz, inten, si in cl:
            if si not in best or inten > best[si][1]:
                best[si] = (mz, inten)
        support = len(best)
        if support < need:
            continue
        weight = sum(v[1] for v in best.values()) or 1.0
        mz = sum(v[0] * v[1] for v in best.values()) / weight
        mean_int = sum(v[1] for v in best.values()) / n      # 缺失记 0
        out.append(dict(mz=round(mz, 5), intensity=round(mean_int, 3), support=support))
    if not out:
        return dict(peaks=[], n_used=n, n_kept=0, frag_tol=frag_tol,
                    min_support=min_support, n_common=0, n_unique=0)

    out.sort(key=lambda p: -p["intensity"])
    out = out[:top_n]
    out.sort(key=lambda p: p["mz"])
    mx = max(p["intensity"] for p in out) or 1.0
    for p in out:
        p["norm"] = round(p["intensity"] / mx * 100.0, 2)

    return dict(peaks=out, n_used=n, n_kept=len(out), frag_tol=frag_tol,
                min_support=min_support,
                n_common=sum(1 for p in out if p["support"] == n),
                n_unique=sum(1 for p in out if p["support"] == 1))


def target_precursor(spectra_precursors, tol: float = 0.05):
    """从多条谱的前体里挑一个主前体（按出现次数，其次按谱峰数加权）。"""
    vals = [p for p in spectra_precursors if p]
    if not vals:
        return None
    vals.sort()
    clusters, cur = [], [vals[0]]
    for v in vals[1:]:
        if v - cur[-1] <= tol:
            cur.append(v)
        else:
            clusters.append(cur)
            cur = [v]
    clusters.append(cur)
    best = max(clusters, key=lambda c: (len(c), statistics.median(c)))
    return round(statistics.median(best), 4)


def verdict(top_hits, agreement: dict, min_score: float = 0.6, min_margin: float = 0.05):
    """把「共识谱的排名 + 各次重复的一致性」折成一句结论。

    top_hits: 共识谱的检索结果（已排序，title 字段为 name）
    agreement: {'n': 总次数, 'votes': {name: 票数}, 'top': 票数最多的名字}
    """
    if not top_hits:
        return dict(level="none", headline="前体窗口内没有可比对的库谱",
                    name=None, score=0.0, margin=0.0, votes=0, n=agreement.get("n", 0))
    first = top_hits[0]
    second = top_hits[1] if len(top_hits) > 1 else None
    margin = round(first["score"] - second["score"], 3) if second else round(first["score"], 3)
    n = agreement.get("n", 0)
    votes = agreement.get("votes", {}).get(first["name"], 0)
    agree_txt = f"{votes}/{n} 次重复一致" if n >= 2 else "单条谱，无重复可比"

    if margin < min_margin:
        level = "ambiguous"
        rival = second["name"] if second else ""
        d1, dtot = first.get("diag_matched", 0), first.get("n_diag", 0)
        d2 = second.get("diag_matched", 0) if second else 0
        if dtot and d1 > d2:
            head = (f"判为 {first['name']}（{agree_txt}，余弦 {first['score']:.3f}），"
                    f"与 {rival} 仅差 {margin:.3f}；但诊断峰命中 {d1}/{dtot}，高于对方的 {d2}"
                    f"——可作倾向性依据，仍需人工确认")
        else:
            head = (f"不可区分：{first['name']} 与 {rival} 相差 {margin:.3f}"
                    f"（余弦 {first['score']:.3f}，{agree_txt}），需诊断离子或 MS3 才能定论")
    elif first["score"] < min_score:
        level = "weak"
        head = f"证据偏弱：{first['name']} 余弦仅 {first['score']:.3f}，建议核对峰表或降低碎片容差"
    elif n >= 2 and votes * 2 <= n:
        level = "conflict"
        head = (f"重复不一致：共识谱 Top-1 是 {first['name']}，但只有 {votes}/{n} 次重复选它，"
                f"建议检查样品或分次比对")
    else:
        level = "confident"
        head = (f"判定：{first['name']}（{agree_txt}，余弦 {first['score']:.3f}，"
                f"领先第二名 {margin:.3f}）")
    return dict(level=level, headline=head, name=first["name"], score=first["score"],
                margin=margin, votes=votes, n=n, rival=(second["name"] if second else None))
