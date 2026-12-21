# -*- coding: utf-8 -*-
"""Excel / CSV 峰列表解析：把表格解析成 [{mz, intensity}]，核心是「找到两列数字」。

支持 .xlsx / .xlsm（openpyxl）、.csv / .txt / .tsv（逗号 / 制表符 / 分号，UTF-8 / GBK）。

解析策略（从强到弱，任一成功即返回）：
  1) 谱库块解析：表格里有 `MS/MS (m/z)` / `Full mass signal` 这类谱块标题时，按块拆成多条谱
     （纵向重复表头、横向并列区段、按化合物名分段都支持）；
  2) 两列扫描：没有标题也行——遍历所有列组合，找「m/z 在 5–20000、强度 ≥0」命中最多的一对列，
     允许空行/表头/说明行穿插，不再要求固定表头或最小行数；
  3) 都失败时抛出带诊断信息的 ValueError（看到几行、哪列数字最多）。

数值判定是宽松的：`718.4222`、`718.4222 Da`、`718.42 m/z`、`1.23E+02`、`1,126.62`、`100 %` 都认；
但 `C32H62NO15` 这类离子式整格不认（否则会把 32 当成质量数）。
"""
from __future__ import annotations

import csv
import io
import re

MZ_HEAD = re.compile(r"(m\s*/\s*z|^mass$|mass\s*to\s*charge|质荷比|质量数)", re.I)
INT_HEAD = re.compile(r"(intensit|abund|rel\.?\s*int|peak\s*height|强度|相对)", re.I)
PREC_TEXT = re.compile(r"(precursor|前体|parent\s*ion|MS\s*/?\s*MS|MS\s*\^?\s*2|MSMS|MS²)", re.I)
MS2_TEXT = re.compile(r"(MS\s*/?\s*MS|MS\s*\^?\s*2|MSMS|MS²|tandem)", re.I)
NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?")

# 谱块标题：`Full mass signal` / `MS/MS (468.2802)` / `MS2 (704.40)` / `MSMS(...)`
SECTION_RE = re.compile(
    r"^(?:full\s+mass\s+signal|ms\s*/?\s*ms\s*\([^)]*\)|ms\s*\^?\s*2\s*\([^)]*\)|msms\s*\([^)]*\))\s*$",
    re.I)
NAME_HEAD = re.compile(r"(name|名称|化合物|compound)", re.I)

MAX_PEAKS = 20000
# 两列扫描时，一段数据里能容忍的连续非数据行数（空行、重复表头、说明行）
GAP_TOLERANCE = 5
MZ_MIN, MZ_MAX = 5.0, 20000.0


def _text(v) -> str:
    return "" if v is None else str(v).strip()


def _num(v) -> float | None:
    """宽松取数：允许单位/百分号/千分位/科学计数；整格是离子式则返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = _text(v).replace(",", "").replace("，", "").replace("\u3000", " ")
    if not s:
        return None
    m = NUM_RE.fullmatch(s)
    if m:
        return float(m.group(0))
    # 去掉常见单位后再试一次；仍有字母（如 C32H62NO15、[M+H]+）就放弃
    s2 = re.sub(r"(?i)\s*(?:m\s*/\s*z|da|amu|th|u|%)\s*$", "", s)
    s2 = re.sub(r"(?i)^m\s*/\s*z\s*[:=]?\s*", "", s2).strip()
    if re.fullmatch(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?", s2 or ""):
        return float(s2)
    return None


def _looks_like_header(cell: str) -> bool:
    return bool(cell) and len(cell) <= 48


# ---------------------------------------------------------------- 1) 谱库块解析
def _section_titles(row):
    """该行里的谱块标题及其所在列：[(列号, 标题)]。"""
    out = []
    for ci, cell in enumerate(row):
        t = _text(cell)
        if t and len(t) <= 60 and SECTION_RE.match(t):
            out.append((ci, t))
    return out


def _title_precursor(title: str):
    """从 `MS/MS (468.2802)` 取 468.2802；`Full mass signal` 返回 None。"""
    if not title:
        return None
    for m in re.finditer(r"\(([^()]*)\)", title):
        for x in NUM_RE.findall(m.group(1)):
            v = abs(float(x))
            if 50.0 <= v <= 6000.0:
                return v
    return None


def _title_level(title: str):
    if not title:
        return None
    return "MS2" if MS2_TEXT.search(title) else ("MS" if "mass signal" in title.lower() else None)


def _int_cols(row):
    return [ci for ci, cell in enumerate(row) if _text(cell) and INT_HEAD.search(_text(cell))]


def _sections_from_row(row, int_cols=None):
    """把一行表头解析成区段列表：[{col, int_col, title, precursor, level}]。"""
    titles = _section_titles(row)
    if not titles:
        return []
    icols = int_cols if int_cols is not None else _int_cols(row)
    cols = [c for c, _ in titles]
    out = []
    for k, (c, title) in enumerate(titles):
        nxt = cols[k + 1] if k + 1 < len(cols) else len(row) + 8
        ic = next((j for j in icols if c < j < nxt), None)
        out.append(dict(col=c, int_col=(ic if ic is not None else c + 1), title=title,
                        precursor=_title_precursor(title), level=_title_level(title)))
    return out


def _single_section(row):
    """无谱块标题的普通峰表（m/z + 强度两列）。"""
    icols = _int_cols(row)
    mz_col = None
    for ci, cell in enumerate(row):
        t = _text(cell)
        if not _looks_like_header(t) or PREC_TEXT.search(t):
            continue
        if MZ_HEAD.search(t):
            mz_col = ci
            break
    if mz_col is None:
        return None
    ic = next((j for j in icols if j > mz_col), None)
    if ic is None:
        ic = next((j for j in range(mz_col + 1, len(row)) if _text(row[j])), mz_col + 1)
    return dict(col=mz_col, int_col=ic, title="", precursor=None, level=None)


def _detect_layout(rows):
    """在前 80 行里找表头，返回 {header_row, name_col, sections} 或 None。"""
    limit = min(80, len(rows))
    for ri in range(limit):
        row = rows[ri]
        if not any(_text(c) for c in row):
            continue
        name_col = None
        for ci, cell in enumerate(row):
            t = _text(cell)
            if not t or len(t) > 60:
                continue
            if NAME_HEAD.search(t) and not MZ_HEAD.search(t):
                name_col = ci
                break
        sections = _sections_from_row(row)
        if not sections:
            one = _single_section(row)
            if one is not None:
                sections = [one]
        if sections:
            return dict(header_row=ri, name_col=name_col, sections=sections)
    return None


def _peak_at(row, sec):
    """按区段列取一行的峰；不是数据行返回 None。"""
    c, ic = sec["col"], sec["int_col"]
    if c >= len(row):
        return None
    mz = _num(row[c])
    if mz is None or not (MZ_MIN <= mz <= MZ_MAX):
        return None
    inten = _num(row[ic]) if ic < len(row) else None
    notes = []
    for j in range(ic + 1, min(ic + 3, len(row))):
        t = _text(row[j])
        if t and _num(t) is None and t.lower() not in ("yes", "no", "y", "n"):
            notes.append(t)
    return dict(mz=round(mz, 6),
                intensity=round(inten, 4) if inten is not None and inten >= 0 else 100.0,
                note=" | ".join(notes)[:80])


def _split_spectra(rows):
    """把一张 sheet 拆成多条谱。返回 [{title, name, precursor, level, header_row, peaks, inferred}]。"""
    lay = _detect_layout(rows)
    if lay is None:
        return []
    name_col = lay["name_col"]
    groups = []
    bands = {s["col"]: s for s in lay["sections"]}
    cur = None

    # 没有谱块标题的普通峰表：用表头里检出的单区段起个头，后续照常按行收峰
    if not _section_titles(rows[lay["header_row"]]):
        cur = dict(name="", sections=[dict(s) for s in lay["sections"]],
                   peaks=[[] for _ in lay["sections"]], header_row=lay["header_row"] + 1)
        groups.append(cur)

    def cell_name(row):
        if name_col is None or name_col >= len(row):
            return ""
        return _text(row[name_col])

    for ri in range(lay["header_row"], len(rows)):
        row = rows[ri]
        titles = _section_titles(row)

        if titles:
            secs = _sections_from_row(row)
            cur = dict(name="", sections=secs, peaks=[[] for _ in secs], header_row=ri + 1)
            groups.append(cur)
            for s in secs:
                bands[s["col"]] = s
            continue

        if cur is None:
            continue

        name = cell_name(row)
        if name and any(cur["peaks"]):
            # 同一区段集合内按化合物名切分（整表只有一个 `Full mass signal` 时靠这个）
            cur = dict(name=name, sections=[dict(s) for s in cur["sections"]],
                       peaks=[[] for _ in cur["sections"]], header_row=ri + 1)
            groups.append(cur)
        elif name and not cur["name"]:
            cur["name"] = name

        # 有数据但本块表头没声明该区段（源表偶发）→ 按同一列的标题推断前体
        known = {s["col"] for s in cur["sections"]}
        for col, tpl in bands.items():
            if col in known or col >= len(row):
                continue
            mz = _num(row[col])
            if mz is not None and MZ_MIN <= mz <= MZ_MAX:
                cur["sections"].append(dict(tpl, inferred=True))
                cur["peaks"].append([])

        for si, sec in enumerate(cur["sections"]):
            p = _peak_at(row, sec)
            if p is not None:
                cur["peaks"][si].append(p)

    out = []
    for g in groups:
        for si, sec in enumerate(g["sections"]):
            peaks = g["peaks"][si][:MAX_PEAKS]
            if not peaks:
                continue
            out.append(dict(
                title=sec.get("title", ""),
                name=g["name"],
                precursor=sec.get("precursor"),
                precursor_source=(f"谱块标题「{sec['title']}」" if sec.get("title") and sec.get("precursor")
                                  else ("由上一块同列标题推断" if sec.get("inferred") else "")),
                level=sec.get("level") or ("MS2" if sec.get("precursor") else "MS"),
                header_row=g["header_row"],
                inferred=bool(sec.get("inferred")),
                peaks=peaks))
    return out


# ---------------------------------------------------------------- 2) 两列扫描（无表头兜底）
def _score_pair(rows, mz_col, int_col):
    """给一对候选列打分：返回 (最长连续数据段, 命中数, m/z 均值)。"""
    run = best = hits = 0
    mz_sum = 0.0
    for row in rows:
        mz = _num(row[mz_col]) if mz_col < len(row) else None
        it = _num(row[int_col]) if int_col < len(row) else None
        if mz is not None and MZ_MIN <= mz <= MZ_MAX and it is not None and it >= 0:
            run += 1
            hits += 1
            mz_sum += mz
            best = max(best, run)
        else:
            run = 0
    return best, hits, (mz_sum / hits if hits else 0.0)


def _generic_two_column(rows):
    """在所有列组合里找最像「m/z + 强度」的一对，抽成一条谱。找不到返回 None。"""
    if not rows:
        return None
    width = max((len(r) for r in rows), default=0)
    if width == 0:
        return None
    if width == 1:
        # 只有一列数字：按 m/z 收峰、强度记 100（要求至少有 >100 的质量数，避免把强度列当质量数）
        peaks = []
        for row in rows:
            mz = _num(row[0]) if row else None
            if mz is None or not (MZ_MIN <= mz <= MZ_MAX):
                continue
            peaks.append(dict(mz=round(mz, 6), intensity=100.0, note=""))
        if len(peaks) >= 2 and max(p["mz"] for p in peaks) > 100:
            return dict(title="", name="", precursor=None, precursor_source="", level=None,
                        header_row=None, inferred=False, peaks=peaks[:MAX_PEAKS], columns=(1, None))
        return None

    best = None
    for mz_col in range(width):
        for int_col in range(width):
            if mz_col == int_col:
                continue
            run, hits, mean_mz = _score_pair(rows, mz_col, int_col)
            if hits == 0:
                continue
            # 优先：连续段长 → 命中多 → m/z 均值更大（排除「强度在前、m/z 在后」的误判）
            key = (run, hits, round(mean_mz, 1), -abs(int_col - mz_col), -mz_col)
            if best is None or key > best[0]:
                best = (key, mz_col, int_col)

    if best is None:
        return None
    _, mz_col, int_col = best

    peaks = []
    holes = 0
    started = False
    for row in rows:
        mz = _num(row[mz_col]) if mz_col < len(row) else None
        it = _num(row[int_col]) if int_col < len(row) else None
        if mz is None or not (MZ_MIN <= mz <= MZ_MAX) or (it is not None and it < 0):
            # 还没开始就把表头/说明行当噪声跳过；已开始则容忍少量空行
            if started:
                holes += 1
                if holes > GAP_TOLERANCE:
                    break
            continue
        holes = 0
        started = True
        notes = []
        for j in range(int_col + 1, min(int_col + 3, len(row))):
            t = _text(row[j])
            if t and _num(t) is None and t.lower() not in ("yes", "no", "y", "n"):
                notes.append(t)
        peaks.append(dict(mz=round(mz, 6),
                          intensity=round(it, 4) if it is not None else 100.0,
                          note=" | ".join(notes)[:80]))
        if len(peaks) >= MAX_PEAKS:
            break

    if not peaks:
        return None
    return dict(title="", name="", precursor=None, precursor_source="", level=None,
                header_row=None, inferred=False, peaks=peaks,
                columns=(mz_col + 1, int_col + 1))


# ---------------------------------------------------------------- 轮廓数据 → 质心
def _looks_profile(peaks) -> bool:
    """判断是不是轮廓（profile）采样：点很多且 m/z 间隔远小于碎片容差。"""
    if len(peaks) < 60:
        return False
    xs = sorted(p["mz"] for p in peaks)
    gaps = sorted(b - a for a, b in zip(xs, xs[1:]) if b > a)
    if not gaps:
        return False
    return gaps[len(gaps) // 2] < 0.01


def _centroid_peaks(peaks, rel_threshold: float = 0.01, max_peaks: int = 300):
    """轮廓采样 → 质心峰：同簇取局部最高点，m/z 用相邻 3 点强度加权，再按相对强度过滤。"""
    pts = sorted((p for p in peaks if p["intensity"] > 0), key=lambda p: p["mz"])
    if not pts:
        return []
    out = []
    i, n = 0, len(pts)
    while i < n:
        j = i
        while j + 1 < n and pts[j + 1]["mz"] - pts[j]["mz"] <= 0.01:
            j += 1
        group = pts[i:j + 1]
        k = max(range(len(group)), key=lambda x: group[x]["intensity"])
        lo, hi = max(0, k - 1), min(len(group) - 1, k + 1)
        win = group[lo:hi + 1]
        weight = sum(p["intensity"] for p in win) or 1.0
        mz = sum(p["mz"] * p["intensity"] for p in win) / weight
        out.append(dict(mz=round(mz, 6), intensity=group[k]["intensity"],
                        note=group[k].get("note", "")))
        i = j + 1
    base = max(p["intensity"] for p in out) or 1.0
    out = [p for p in out if p["intensity"] >= base * rel_threshold]
    if len(out) > max_peaks:
        out = sorted(out, key=lambda p: -p["intensity"])[:max_peaks]
        out.sort(key=lambda p: p["mz"])
    return out


# ---------------------------------------------------------------- 前体推断
def _precursor_candidates(rows, sheet_name):
    """返回 [(value, 来源描述, 置信度0-3)]，置信度越高越可信。"""
    cands: list[tuple[float, str, int]] = []
    limit = min(120, len(rows))
    for ri in range(limit):
        row = rows[ri]
        for ci, cell in enumerate(row):
            t = _text(cell)
            if not t or len(t) > 120 or not PREC_TEXT.search(t):
                continue
            nums = [abs(float(x)) for x in NUM_RE.findall(t) if 50.0 <= abs(float(x)) <= 6000.0]
            if nums:
                cands.append((nums[-1], f"第{ri + 1}行「{t[:60]}」", 3))
                continue
            for cj in range(ci + 1, len(row)):
                v = _num(row[cj])
                if v is not None and 50.0 <= v <= 6000.0:
                    cands.append((v, f"第{ri + 1}行「{t[:40]}」同行右侧", 2))
                    break
            else:
                if ri + 1 < len(rows):
                    for cj in range(len(rows[ri + 1])):
                        v = _num(rows[ri + 1][cj])
                        if v is not None and 50.0 <= v <= 6000.0:
                            cands.append((v, f"第{ri + 1}行「{t[:40]}」下一行", 1))
                            break
    if PREC_TEXT.search(sheet_name) or MS2_TEXT.search(sheet_name):
        for x in NUM_RE.findall(sheet_name):
            v = abs(float(x))
            if 50.0 <= v <= 6000.0:
                cands.append((v, f"sheet 名「{sheet_name}」", 1))
    cands.sort(key=lambda c: (-c[2], 0 if 200.0 <= c[0] <= 2500.0 else 1, c[0]))
    return cands


# ---------------------------------------------------------------- 读文件
def _read_xlsx(data: bytes):
    try:
        import openpyxl
    except ImportError as exc:  # pragma: no cover
        raise ValueError("服务器缺少 openpyxl，无法读取 Excel") from exc
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    sheets = []
    for ws in wb.worksheets:
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        sheets.append((ws.title, rows))
    wb.close()
    return sheets


def _read_csv(data: bytes):
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("CSV 编码无法识别（尝试过 UTF-8 / GB18030）")
    sample = text[:4096]
    delim = "\t" if sample.count("\t") > sample.count(",") else (";" if sample.count(";") > sample.count(",") else ",")
    rows = [tuple(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
    return [("CSV", rows)]


def _diagnose(rows):
    """解析失败时给一句能定位问题的提示。"""
    if not rows:
        return "这个 sheet 是空的"
    width = max((len(r) for r in rows), default=0)
    best = (0, None)
    for ci in range(width):
        n = 0
        for r in rows:
            v = _num(r[ci]) if ci < len(r) else None
            if v is not None and MZ_MIN <= v <= MZ_MAX:
                n += 1
        if n > best[0]:
            best = (n, ci + 1)
    if best[0]:
        return (f"共 {len(rows)} 行、{width} 列；第 {best[1]} 列有 {best[0]} 个 5–20000 的数字，"
                f"但旁边没有可当强度的列——请确认表格里是「m/z + 强度」两列")
    return (f"共 {len(rows)} 行、{width} 列，但没有找到 5–20000 之间的数字；"
            f"如果数据在图表对象或图片里，请先导出成单元格")


# ---------------------------------------------------------------- 主入口
def parse_workbook(data: bytes, filename: str) -> dict:
    if not data:
        raise ValueError("文件为空")
    suffix = ("." + filename.rsplit(".", 1)[-1].lower()) if "." in filename else ""
    if suffix in (".xls", ".xlt"):
        raise ValueError("不支持旧版 .xls，请用 Excel 另存为 .xlsx 后再导入")
    if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        sheets = _read_xlsx(data)
    elif suffix in (".csv", ".txt", ".tsv"):
        sheets = _read_csv(data)
    else:
        raise ValueError(f"不支持的文件类型 {suffix or '（无扩展名）'}，请上传 .xlsx / .xlsm / .csv")

    warnings: list[str] = []
    spectra: list[dict] = []
    sheet_meta: list[dict] = []
    profiled: list[tuple] = []
    diag = ""

    for name, rows in sheets:
        found = _split_spectra(rows)
        if sum(len(s["peaks"]) for s in found) < 2:
            # 没有谱块标题、或块解析没收到峰 → 退回「两列扫描」
            generic = _generic_two_column(rows)
            if generic is not None:
                found = [generic]
            elif not found:
                diag = diag or f"sheet「{name}」：{_diagnose(rows)}"

        if len(found) == 1 and found[0]["precursor"] is None:
            cands = _precursor_candidates(rows, name)
            if cands:
                found[0]["precursor"] = cands[0][0]
                found[0]["precursor_source"] = f"{cands[0][1]}（推断）"
                found[0]["level"] = "MS2"

        for s in found:
            s["sheet"] = name
            s["index"] = len(spectra)
            if _looks_profile(s["peaks"]):
                raw = len(s["peaks"])
                nz = sum(1 for p in s["peaks"] if p["intensity"] > 0)
                s["peaks"] = _centroid_peaks(s["peaks"])
                s["profile"] = True
                s["n_raw_points"] = raw
                profiled.append((name, raw, len(s["peaks"]), nz))
            mx = max(p["intensity"] for p in s["peaks"]) or 1.0
            for p in s["peaks"]:
                p["norm"] = round(p["intensity"] / mx * 100.0, 2)
            s["max_intensity"] = mx
            spectra.append(s)
        sheet_meta.append(dict(name=name,
                               n_peaks=sum(len(s["peaks"]) for s in found),
                               n_spectra=len(found),
                               precursor=(found[0]["precursor"] if found else None),
                               columns=(found[0].get("columns") if found else None),
                               profile=any(s.get("profile") for s in found)))

    if not spectra:
        raise ValueError("没有找到峰数据：" + (diag or "请确认表格里至少有 m/z 与强度两列（或两列数值）"))

    blocks = [dict(index=s["index"], sheet=s["sheet"], name=s["name"], title=s["title"],
                   precursor=s["precursor"], level=s["level"], n_peaks=len(s["peaks"]),
                   header_row=s["header_row"], precursor_source=s.get("precursor_source", ""))
              for s in spectra]

    if profiled:
        for name, raw, kept, nz in profiled:
            warnings.append(
                f"sheet「{name}」是轮廓（profile）采样：{raw} 个点（非零 {nz}）已质心化为 {kept} 个峰"
                "（阈值 1%，最多保留 300 个）；定量精度有限，建议用仪器软件 peakPicking 后再导入")
    if len(spectra) > 1:
        multi = [m["name"] for m in sheet_meta if m["n_spectra"] > 1]
        warnings.append(
            f"文件含 {len(spectra)} 条谱（{len(sheets)} 个 sheet）"
            + (f"，其中 {len(multi)} 个 sheet 含多个谱块" if multi else "")
            + "：已按谱块拆分，可在「谱块」列表里切换要比对的那条")

    chosen = next((s for s in spectra if s["precursor"] is not None), spectra[0])
    if chosen["max_intensity"] != 100.0 and len(spectra) == 1:
        warnings.append(f"强度最大值 {chosen['max_intensity']:g}，已按该最大值归一化到 100"
                        "（页面用归一值做余弦）")
    if not chosen["precursor"]:
        warnings.append("没有识别到前体 m/z：先做 MS1 共有峰粗筛，MS2 检索需手动填入前体")
    sparse = sum(1 for s in spectra if len(s["peaks"]) < 5)
    if sparse:
        warnings.append(f"{sparse} 条谱的峰数少于 5，比对结果参考价值有限")
    if chosen.get("columns"):
        c = chosen["columns"]
        warnings.append(f"未找到表头，按第 {c[0]} 列（m/z）解析" +
                        (f"、第 {c[1]} 列（强度）" if c[1] else "；只有这一列数字，强度按 100 处理"))

    return dict(
        file=filename,
        size_bytes=len(data),
        sheets=sheet_meta,
        sheet=chosen["sheet"],
        header_row=chosen["header_row"],
        n_peaks=len(chosen["peaks"]),
        peaks=chosen["peaks"],
        precursor=chosen["precursor"],
        precursor_source=chosen.get("precursor_source", ""),
        level_hint=chosen["level"] or ("MS2" if chosen["precursor"] else "MS"),
        n_blocks=len(spectra),
        block_used=chosen["index"],
        blocks=blocks,
        spectra=spectra,
        warnings=warnings,
    )
