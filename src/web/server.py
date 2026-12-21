# -*- coding: utf-8 -*-
"""glyco_ms.sqlite 的本地 Web 前端（原型）。

架构：SQLite（数据层）<- FastAPI（JSON API）<- 单页 HTML/JS（前端）。
只依赖 fastapi + uvicorn + openpyxl + 标准库 sqlite3，无 ORM、无前端构建工具。

启动：
    python server.py            # http://127.0.0.1:8765
"""
import base64
import io
import itertools
import json
import math
import os
import pathlib
import secrets
import shutil
import sqlite3
import sys
import tempfile
import time
from contextlib import asynccontextmanager

from fastapi import FastAPI, Body, File, Form, HTTPException, UploadFile, Request
from fastapi.responses import FileResponse, Response
from pydantic import BaseModel

from excel_import import parse_workbook
from consensus import consensus_spectrum, target_precursor, verdict
from report import ReportError, build_report
import selfdeps

# 路径：源码运行时资源在 web/（HERE），项目根在上一层；
# PyInstaller 打包后（sys.frozen）页面在 _internal/web，库文件放在 exe 旁边的 db/，
# 这样换库/备份不用进 _internal，双击目录里就能看到。
if getattr(sys, "frozen", False):
    _RES = pathlib.Path(getattr(sys, "_MEIPASS", pathlib.Path(sys.executable).parent))
    _APP = pathlib.Path(sys.executable).resolve().parent
    HERE = _RES / "web"
else:
    HERE = pathlib.Path(__file__).resolve().parent
    _APP = HERE.parent
DB_PATH = pathlib.Path(os.environ.get("GLYCO_DB", _APP / "db" / "glyco_ms.sqlite"))
HOST = os.environ.get("GLYCO_HOST", "127.0.0.1")
PORT = int(os.environ.get("GLYCO_PORT", "8765"))
# 可选 HTTP Basic 认证，形如 GLYCO_BASIC_AUTH="user:password"；不设就保持开放（本地/内网原型）
BASIC_AUTH = os.environ.get("GLYCO_BASIC_AUTH", "").strip()

FRAG_TOL = 0.02   # 碎片峰匹配容差 Da
PREC_TOL = 0.05   # 前体匹配容差 Da
MS1_TOL = 0.01    # MS1 峰匹配容差 Da
MAX_UPLOAD = 10 * 1024 * 1024
MAX_RUN_UPLOAD = 512 * 1024 * 1024   # mzML/mzXML 上限，与 web_ms/ms_import.py 一致
MAX_RAW_UPLOAD = 1536 * 1024 * 1024  # .raw 上限（Thermo 原始文件常见 0.5–1.5 GB）
MAX_SCAN_LIST = 500                  # 返回给前端的扫描条数上限
MAX_MS2_FILES = 12                    # 一次最多合并的 MS2 文件数
MAX_BATCH_TOTAL = 512 * 1024 * 1024   # 批量比对的总字节上限（.raw 单独算）

# 库谱「没有强度数据」时的打分折扣。二糖库源表整列 relative intensity 为空，
# 这类谱归一化后每个峰都是 100（等强度平谱），余弦只反映"峰数"、不反映强度，
# 实测会把真正有强度的谱挤下去（514.32 的一条 dextran 查询曾把二糖 Turanose 顶到第一）。
FLAT_PENALTY = float(os.environ.get("GLYCO_FLAT_PENALTY", "0.85"))
# MS1 用对称指标 2m/(nq+nl)；设 GLYCO_MS1_LEGACY=1 可退回旧的 命中/查询峰数
MS1_SYMMETRIC = os.environ.get("GLYCO_MS1_LEGACY", "").strip() not in ("1", "true", "yes")

STATE: dict = {}

# web_ms/ 里的解析器按需导入。缺依赖时先让 selfdeps 把包装进程序目录的 _pkgs 再重试，
# 这样打包版即使漏打了 pyteomics/numpy 也能自己补上，而不是直接甩一行 ModuleNotFoundError。
_MS_IMPORT = None
_RAW_CONVERT = None
_RAW_DIRECT = None


def _load_ms_module(modname: str, need: list[str], label: str):
    import importlib
    sys.path.insert(0, str(HERE.parent / "web_ms"))
    try:
        return importlib.import_module(modname)
    except ImportError as exc:                    # pragma: no cover - 只在缺包时走到
        ok, note = selfdeps.ensure(need)
        if not ok:
            raise HTTPException(503, f"{label}：{exc}" + (f"。{note}" if note else ""))
        importlib.invalidate_caches()
        try:
            return importlib.import_module(modname)
        except ImportError as exc2:
            raise HTTPException(503, f"{label}：{exc2}")


def ms_import():
    global _MS_IMPORT
    if _MS_IMPORT is None:
        _MS_IMPORT = _load_ms_module("ms_import", ["pyteomics", "psims"],
                                     "缺少 mzML 解析依赖（pyteomics/psims）")
    return _MS_IMPORT


def raw_convert():
    """厂商 .raw → mzML 的调度器（只依赖标准库 + 本机已装的转换器；现在只当后备）。"""
    global _RAW_CONVERT
    if _RAW_CONVERT is None:
        _RAW_CONVERT = _load_ms_module("raw_convert", [], "缺少 .raw 转换模块")
    return _RAW_CONVERT


def raw_direct():
    """Thermo .raw 直读（opentfraw + numpy，还要 ms_import 里的 pyteomics）。"""
    global _RAW_DIRECT
    if _RAW_DIRECT is None:
        _RAW_DIRECT = _load_ms_module("raw_direct", ["opentfraw", "numpy", "pyteomics", "psims"],
                                      "缺少 .raw 直读模块（opentfraw/numpy/pyteomics）")
    return _RAW_DIRECT


# ---------------------------------------------------------------- 数据层
def load_spectra(db_path: pathlib.Path):
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row
    spectra: dict[int, dict] = {}
    # quality 是 schema v2 才有的派生列；老库没有就现算，保证换库不炸
    s_cols = {r[1] for r in con.execute("pragma table_info(spectrum)")}
    has_quality = "quality" in s_cols
    for row in con.execute(
            "SELECT s.spectrum_id, s.compound_id, c.name, c.name_zh, c.compound_class,"
            " s.level, s.precursor_mz, s.source_file, s.source_sheet"
            + (", s.quality" if has_quality else "")
            + " FROM spectrum s JOIN compound c USING(compound_id)"):
        spectra[row["spectrum_id"]] = dict(
            sid=row["spectrum_id"], cid=row["compound_id"], name=row["name"],
            zh=row["name_zh"] or "", cls=row["compound_class"] or "",
            level=row["level"], prec=row["precursor_mz"],
            quality=(row["quality"] if has_quality else None),
            file=row["source_file"], sheet=row["source_sheet"], peaks=[])
    for row in con.execute(
            "SELECT spectrum_id, mz, rel_intensity, assignment, ion_form,"
            " is_diagnostic, diag_ratio FROM peak WHERE mz IS NOT NULL"
            " ORDER BY spectrum_id, mz"):
        s = spectra.get(row["spectrum_id"])
        if s is None:
            continue
        missing = row["rel_intensity"] is None
        s["peaks"].append(dict(
            mz=float(row["mz"]),
            # 没有强度时仍给 1.0 让归一化跑得下去，但打上 missing 标记；
            # 以前直接把 1.0 当成真值，整条谱会退化成等强度平谱且没人知道。
            inten=float(row["rel_intensity"]) if not missing else 1.0,
            int_missing=missing,
            assignment=row["assignment"] or "",
            ion_form=row["ion_form"] or "",
            diag=bool(row["is_diagnostic"]),
            ratio=row["diag_ratio"] or ""))
    for s in spectra.values():
        mx = max((p["inten"] for p in s["peaks"]), default=0.0) or 1.0
        for p in s["peaks"]:
            p["norm"] = p["inten"] / mx * 100.0
        if not s["quality"]:                       # 老库兜底：自己判一遍
            n = len(s["peaks"])
            if not n:
                s["quality"] = "empty"
            elif all(p["int_missing"] for p in s["peaks"]):
                s["quality"] = "no_intensity"
            elif n <= 2:
                s["quality"] = "sparse"
            else:
                s["quality"] = "ok"
    return con, spectra


def precursor_clusters(spectra, tol=PREC_TOL):
    """同前体窗口的谱聚成一簇（相邻前体差 <= tol）。"""
    lst = sorted((s for s in spectra.values() if s["level"] == "MS2" and s["prec"]),
                 key=lambda s: s["prec"])
    clusters, cur = [], []
    for s in lst:
        if cur and s["prec"] - cur[-1]["prec"] > tol:
            clusters.append(cur)
            cur = []
        cur.append(s)
    if cur:
        clusters.append(cur)
    return clusters


def cosine_match(pa, pb, tol):
    """贪心配对的双峰表余弦；pa/pb: [(mz, 归一强度)] 升序。返回 (得分, 配对数)。"""
    if not pa or not pb:
        return 0.0, 0
    i = j = 0
    dot, pairs = 0.0, 0
    while i < len(pa) and j < len(pb):
        d = pa[i][0] - pb[j][0]
        if abs(d) <= tol:
            dot += pa[i][1] * pb[j][1]
            pairs += 1
            i += 1
            j += 1
        elif d < 0:
            i += 1
        else:
            j += 1
    na = math.sqrt(sum(v * v for _, v in pa))
    nb = math.sqrt(sum(v * v for _, v in pb))
    return (dot / (na * nb) if na and nb else 0.0), pairs


def to_pairs(peaks):
    return sorted((p["mz"], p.get("norm", p["inten"])) for p in peaks)


def compute_clusters(spectra):
    out = []
    for cl in precursor_clusters(spectra):
        cids = {s["cid"] for s in cl}
        if len(cids) < 2:
            continue
        best = (0.0, "", "")
        for a in cl:
            pa = to_pairs(a["peaks"])
            for b in cl:
                if a["cid"] == b["cid"] or a["sid"] >= b["sid"]:
                    continue
                sc, _ = cosine_match(pa, to_pairs(b["peaks"]), FRAG_TOL)
                if sc > best[0]:
                    best = (sc, a["name"], b["name"])
        out.append(dict(precursor=cl[0]["prec"], n_compounds=len(cids),
                        max_cosine=round(best[0], 4),
                        pair=[best[1], best[2]]))
    out.sort(key=lambda c: -c["max_cosine"])
    return out


# ---------------------------------------------------------------- 检索实现
def run_ms2_search(peaks, precursor_mz, frag_tol=FRAG_TOL, prec_tol=PREC_TOL,
                   top_n=10, exclude_spectrum_id=None, exclude_compound_id=None):
    """peaks: [(mz, intensity)]；返回 {'query':..., 'results':[...]}。"""
    if not peaks:
        raise HTTPException(400, "peaks 不能为空")
    if precursor_mz is None:
        raise HTTPException(400, "MS2 检索需要 precursor_mz")
    mx = max(i for _, i in peaks) or 1.0
    query = sorted((m, i / mx * 100.0) for m, i in peaks)
    hits = []
    for s in STATE["spectra"].values():
        if s["level"] != "MS2" or s["prec"] is None:
            continue
        if exclude_spectrum_id is not None and s["sid"] == exclude_spectrum_id:
            continue
        if exclude_compound_id is not None and s["cid"] == exclude_compound_id:
            continue
        if abs(s["prec"] - precursor_mz) > prec_tol:
            continue
        score, pairs = cosine_match(query, to_pairs(s["peaks"]), frag_tol)
        if s.get("quality") == "no_intensity":
            score *= FLAT_PENALTY       # 库谱没有强度，证据弱一档（见 FLAT_PENALTY 注释）
        diag_matched = 0
        n_diag = 0
        for p in s["peaks"]:
            if not p["diag"]:
                continue
            n_diag += 1
            if any(abs(p["mz"] - qm) <= frag_tol for qm, _ in query):
                diag_matched += 1
        hits.append(dict(
            spectrum_id=s["sid"], compound_id=s["cid"], name=s["name"],
            name_zh=s["zh"], compound_class=s["cls"], precursor=s["prec"],
            precursor_error=round(precursor_mz - s["prec"], 4),
            score=round(score, 4), n_matched=pairs,
            n_query=len(query), n_lib=len(s["peaks"]), quality=s.get("quality"),
            n_diag=n_diag, diag_matched=diag_matched,
            source_file=s["file"], source_sheet=s["sheet"]))
    hits.sort(key=lambda h: (-h["score"], h["spectrum_id"]))
    return dict(query=dict(precursor_mz=precursor_mz, n_peaks=len(query),
                           frag_tol=frag_tol, prec_tol=prec_tol,
                           n_candidates=len(hits)),
                results=hits[:top_n])


def run_ms1_search(peaks, peak_tol=MS1_TOL, top_n=10):
    if not peaks:
        raise HTTPException(400, "peaks 不能为空")
    query = sorted(peaks, key=lambda p: p[0])
    best = {}
    for s in STATE["spectra"].values():
        if s["level"] != "MS" or not s["peaks"]:
            continue
        matched = 0
        for qm, _ in query:
            if any(abs(qm - p["mz"]) <= peak_tol for p in s["peaks"]):
                matched += 1
        if MS1_SYMMETRIC:
            # 对称指标：库端峰多也要付代价。旧公式 命中/查询峰数 只惩罚查询端，
            # 一条只有 2 个峰的库谱只要能覆盖查询就满分——实测 10 个真实 MS1 文件
            # Top-1 只有 3/10，换成 2m/(nq+nl) 后 4/10、Top-3 5/10→6/10。
            denom = len(query) + len(s["peaks"])
            frac = (2.0 * matched / denom) if denom else 0.0
        else:
            frac = matched / len(query)
        if s.get("quality") == "no_intensity":
            frac *= FLAT_PENALTY
        if frac > best.get(s["cid"], {}).get("score", -1):
            best[s["cid"]] = dict(
                spectrum_id=s["sid"], compound_id=s["cid"], name=s["name"],
                name_zh=s["zh"], compound_class=s["cls"],
                score=round(frac, 4), n_matched=matched,
                n_query=len(query), n_lib=len(s["peaks"]), quality=s.get("quality"),
                source_file=s["file"], source_sheet=s["sheet"])
    hits = sorted(best.values(), key=lambda h: (-h["score"], h["name"]))
    return dict(query=dict(n_peaks=len(query), peak_tol=peak_tol),
                results=hits[:top_n])


# ---------------------------------------------------------------- API 模型
class PeakIn(BaseModel):
    mz: float
    intensity: float = 100.0


class MS2SearchIn(BaseModel):
    precursor_mz: float | None = None
    peaks: list[PeakIn] = []
    frag_tol: float = FRAG_TOL
    prec_tol: float = PREC_TOL
    top_n: int = 10
    exclude_spectrum_id: int | None = None
    exclude_compound_id: str | None = None


class MS1SearchIn(BaseModel):
    peaks: list[PeakIn] = []
    peak_tol: float = MS1_TOL
    top_n: int = 10


# ---------------------------------------------------------------- 应用
@asynccontextmanager
async def lifespan(app: FastAPI):
    con, spectra = load_spectra(DB_PATH)
    con.close()
    STATE["db"] = DB_PATH
    STATE["spectra"] = spectra
    STATE["clusters"] = compute_clusters(spectra)
    # 预热 mzML 解析器（PSI-MS 词表首次加载约 1 s）；没装 pyteomics 就跳过
    try:
        ms_import().warm()
    except Exception:
        pass
    # 清掉上次崩溃/强杀残留的上传暂存（正常请求结束就删了，这里只是兜底）
    try:
        raw_convert().sweep_work()
    except Exception:
        pass
    yield


app = FastAPI(title="Glyco MS 谱库检索平台", version="1.0", lifespan=lifespan)


@app.middleware("http")
async def optional_basic_auth(request: Request, call_next):
    """设了 GLYCO_BASIC_AUTH 才启用；/healthz 永远放行，方便监控探活。"""
    if not BASIC_AUTH or request.url.path == "/healthz":
        return await call_next(request)
    header = request.headers.get("authorization", "")
    if header.startswith("Basic "):
        try:
            user, _, pwd = base64.b64decode(header[6:]).decode("utf-8").partition(":")
        except Exception:
            user, pwd = "", ""
        exp_user, _, exp_pwd = BASIC_AUTH.partition(":")
        if secrets.compare_digest(user, exp_user) and secrets.compare_digest(pwd, exp_pwd):
            return await call_next(request)
    return Response("需要登录", status_code=401,
                    headers={"WWW-Authenticate": 'Basic realm="glyco-ms", charset="UTF-8"'})


@app.get("/healthz")
def healthz():
    return dict(ok=True, version=app.version,
                compounds=len({s["cid"] for s in STATE.get("spectra", {}).values()}),
                spectra=len(STATE.get("spectra", {})),
                db=pathlib.Path(STATE.get("db", "")).name, time=time.time())


@app.get("/")
def index():
    # 开发期不留缓存，避免改了页面还看到旧版
    return FileResponse(HERE / "index.html", media_type="text/html; charset=utf-8",
                        headers={"Cache-Control": "no-store"})


@app.get("/api/summary")
def summary():
    spectra = STATE["spectra"]
    con = sqlite3.connect(STATE["db"])
    try:
        n_comp, n_diag = con.execute(
            "SELECT (SELECT COUNT(*) FROM compound),"
            " (SELECT COUNT(*) FROM peak WHERE is_diagnostic=1)").fetchone()
    finally:
        con.close()
    return dict(
        compounds=n_comp,
        spectra=len(spectra),
        ms=sum(1 for s in spectra.values() if s["level"] == "MS"),
        ms2=sum(1 for s in spectra.values() if s["level"] == "MS2"),
        peaks=sum(len(s["peaks"]) for s in spectra.values()),
        diagnostic_peaks=n_diag,
        files=sorted({s["file"] for s in spectra.values()}),
    )


@app.get("/api/compounds")
def compounds():
    out = {}
    for s in STATE["spectra"].values():
        c = out.setdefault(s["cid"], dict(
            compound_id=s["cid"], name=s["name"], name_zh=s["zh"],
            compound_class=s["cls"], file=s["file"],
            n_ms=0, n_ms2=0, n_peaks=0, n_diag=0, spectra=[]))
        c["n_ms" if s["level"] == "MS" else "n_ms2"] += 1
        c["n_peaks"] += len(s["peaks"])
        c["n_diag"] += sum(1 for p in s["peaks"] if p["diag"])
        c["spectra"].append(dict(sid=s["sid"], level=s["level"],
                                 precursor=s["prec"], sheet=s["sheet"],
                                 n_peaks=len(s["peaks"])))
    return sorted(out.values(), key=lambda c: c["name"])


@app.get("/api/spectrum/{sid}")
def spectrum(sid: int):
    s = STATE["spectra"].get(sid)
    if s is None:
        raise HTTPException(404, "spectrum not found")
    return s


@app.get("/api/example/{kind}")
def example(kind: str):
    """kind: ms2_kestose | ms1_amylose —— 用于前端一键填充示例。"""
    pick = {"ms2_kestose": ("1-Kestose", "MS2"), "ms1_amylose": ("Amylose", "MS")}
    if kind not in pick:
        raise HTTPException(404, "unknown example")
    name, level = pick[kind]
    for s in STATE["spectra"].values():
        if s["name"] == name and s["level"] == level:
            return dict(name=s["name"], level=s["level"], precursor=s["prec"],
                        peaks=[dict(mz=p["mz"], intensity=round(p["norm"], 1))
                               for p in s["peaks"]])
    raise HTTPException(404, "example source spectrum not found")


@app.get("/api/clusters")
def clusters():
    return STATE["clusters"]


@app.post("/api/search_ms2")
def search_ms2(q: MS2SearchIn):
    return run_ms2_search([(p.mz, p.intensity) for p in q.peaks], q.precursor_mz,
                          q.frag_tol, q.prec_tol, q.top_n,
                          q.exclude_spectrum_id, q.exclude_compound_id)


@app.post("/api/search_ms1")
def search_ms1(q: MS1SearchIn):
    return run_ms1_search([(p.mz, p.intensity) for p in q.peaks], q.peak_tol, q.top_n)


def _finish_compare(parsed: dict, prec, frag_tol: float, prec_tol: float) -> dict:
    """把「已解析的峰表」补齐前体/级别/容差，并跑 MS1 + 可选 MS2 检索。"""
    parsed["precursor_used"] = prec
    parsed["level_used"] = "MS2" if prec is not None else "MS"
    parsed["frag_tol"] = frag_tol
    parsed["prec_tol"] = prec_tol
    pairs = [(p["mz"], p["norm"]) for p in parsed["peaks"]]
    parsed["ms1"] = run_ms1_search([(p["mz"], p["intensity"]) for p in parsed["peaks"]],
                                   top_n=8)
    parsed["ms2"] = (run_ms2_search(pairs, prec, frag_tol=frag_tol, prec_tol=prec_tol,
                                    top_n=10) if prec is not None else None)
    return parsed


CONDITION_KEYS = ("ion_source", "analyzer", "method", "methylation_agent",
                  "work_mode", "work_gas", "temperature")


def parse_conditions(raw: str) -> dict:
    """前端把实验条件打包成 JSON 字符串提交；只收已知字段，解析失败就当没填。"""
    if not raw:
        return {}
    try:
        obj = json.loads(raw)
    except (ValueError, TypeError):
        return {}
    if not isinstance(obj, dict):
        return {}
    out = {}
    for k in CONDITION_KEYS:
        v = obj.get(k)
        if v is None:
            continue
        v = str(v).strip()[:80]
        if v:
            out[k] = v
    return out


def condition_warnings(cond: dict) -> list[str]:
    """库谱全部是「正离子 + TMAH 甲基化」，条件不符时给提示（不改分数，只提醒）。"""
    if not cond:
        return []
    out = []
    mode = cond.get("work_mode", "").strip().lower()
    if mode and mode != "positive":
        out.append("实验条件选的是负离子模式，而本谱库全部为正离子谱，比对结果仅供参考。")
    method = cond.get("method", "").strip().lower()
    if method and method != "methylation":
        out.append("实验条件未使用甲基化衍生，而库谱均经 TMAH 甲基化，碎片 m/z 可能整体偏移。")
    return out


def _pick_block(spectra: list[dict], block: int | None, precursor_mz: float | None,
                prec_tol: float) -> int:
    """在「一个文件多条谱」里选要比对的那条。

    * 指定 block（前端点谱块）→ 用该条；
    * 否则给了前体 → 选前体最接近的一条；
    * 否则取第一条。
    """
    if not spectra:
        raise HTTPException(400, "没有解析到任何谱")
    if block is not None:
        if not (0 <= block < len(spectra)):
            raise HTTPException(400, f"谱块序号 {block} 超出范围（文件共 {len(spectra)} 条谱）")
        return block
    if precursor_mz is not None:
        tol = max(prec_tol, PREC_TOL)
        hits = [s for s in spectra if s["precursor"] is not None
                and abs(s["precursor"] - precursor_mz) <= tol]
        if hits:
            return hits[0]["index"]
    # 默认：首条带前体的谱（谱库里 MS 块没有前体，直接落到第一条 MS2）
    return next((s["index"] for s in spectra if s["precursor"] is not None), 0)


@app.post("/api/import_excel")
async def import_excel(file: UploadFile = File(...), precursor_mz: float | None = Form(None),
                       frag_tol: float = Form(0.02), prec_tol: float = Form(0.05),
                       block: int | None = Form(None), conditions: str = Form("")):
    """上传 Excel/CSV 峰表 → 解析（可能一文件多条谱）→ 选一条 → 立即做 MS1（及 MS2）比对。"""
    t0 = time.perf_counter()
    name = file.filename or "upload.xlsx"
    # 谱图文件也能放在这个槽里（页面两个槽都允许混选）：转给同一条 MS 解析链路，
    # 以前这里直接把 .mzML/.raw 当表格读，返回 400「不支持的文件类型」。
    if pathlib.Path(name).suffix.lower() in (".raw", ".mzml", ".mzxml"):
        return await import_batch(
            ms2_files=[file], ms1_file=None, files=None,
            precursor_mz=precursor_mz, frag_tol=frag_tol, prec_tol=prec_tol,
            min_support=0.5, top_n=10, ms1_scan=None, ms2_scans=None,
            ms2_precursors=None, conditions=conditions)
    data = await file.read()
    if not data:
        raise HTTPException(400, "文件为空")
    if len(data) > MAX_UPLOAD:
        raise HTTPException(413, "文件超过 10 MB 上限")
    try:
        parsed = parse_workbook(data, name)
    except ValueError as exc:
        raise HTTPException(400, str(exc))

    spectra = parsed.pop("spectra", [])
    idx = _pick_block(spectra, block, precursor_mz, prec_tol)
    spec = spectra[idx]
    parsed.update(
        sheet=spec["sheet"], header_row=spec["header_row"],
        n_peaks=len(spec["peaks"]), peaks=spec["peaks"],
        precursor=spec["precursor"],
        precursor_source=spec.get("precursor_source") or "",
        level_hint=spec["level"],
        block_used=idx, n_blocks=len(spectra),
    )
    # 指定谱块时以该块自己的前体为准（与 mzML 指定 scan 的行为一致），避免表单旧值覆盖
    prec = spec["precursor"] if block is not None else (
        precursor_mz if precursor_mz is not None else spec["precursor"])
    _finish_compare(parsed, prec, frag_tol, prec_tol)
    if prec is not None:
        # 前体由表单给出时，去掉解析阶段「没有识别到前体」的提示，避免自相矛盾
        parsed["warnings"] = [w for w in parsed.get("warnings", []) if "没有识别到前体" not in w]
    parsed["kind"] = "excel"
    cond = parse_conditions(conditions)
    parsed["conditions"] = cond
    parsed["warnings"] = parsed.get("warnings", []) + condition_warnings(cond)
    parsed["elapsed_ms"] = round((time.perf_counter() - t0) * 1000, 1)
    return parsed


@app.post("/api/import_run")
async def import_run(file: UploadFile = File(...), precursor_mz: float | None = Form(None),
                     scan: str | None = Form(None), level: str | None = Form(None),
                     frag_tol: float = Form(0.02), prec_tol: float = Form(0.05),
                     top_n: int = Form(200), min_intensity: float = Form(0.0),
                     conditions: str = Form("")):
    """上传 mzML/mzXML/.raw → 选扫描 → 读 m/z 与强度 → 立即做 MS1/MS2 比对。"""
    t0 = time.perf_counter()
    scan_id = None
    if scan not in (None, ""):
        scan_id = str(scan).strip()   # 原样交给解析器（mzML 的 id 形如 "scan=2"，不能只按整数解析）
    lv = (level or "").strip().upper() or None
    if lv not in (None, "MS", "MS2"):
        raise HTTPException(400, "level 只能是 MS 或 MS2")

    tmpdir = _workdir("run_")
    try:
        staged = await _stage(file, tmpdir, limit=MAX_RUN_UPLOAD)
        name = staged["name"]
        try:
            parsed = _parse_ms(staged["path"], precursor_mz=precursor_mz, prec_tol=prec_tol,
                               scan=scan_id, level=lv, top_n=int(top_n),
                               min_intensity=float(min_intensity))
        except HTTPException:
            raise
        except ValueError as exc:
            raise HTTPException(400, str(exc))
        except Exception as exc:  # 解析器的异常统一转成 400，避免前端看到 500
            raise HTTPException(400, f"解析失败：{exc}")
    finally:
        _drop_tmp(tmpdir)

    scans = parsed.pop("scans")
    total = len(scans)
    chosen = parsed["chosen"]
    shown = scans[:MAX_SCAN_LIST]
    if chosen not in shown and total > MAX_SCAN_LIST:
        shown = shown + [chosen]
    parsed["scans"] = shown
    parsed["scans_truncated"] = total > len(shown)
    parsed["n_scans"] = total
    parsed["scan_used"] = chosen["scan_id"]
    parsed["sheets"] = []
    parsed["sheet"] = None
    parsed["header_row"] = None
    parsed["kind"] = "run"
    parsed["n_peaks"] = len(parsed["peaks"])
    parsed["engine"] = parsed.get("engine") or "pyteomics"
    parsed["file"] = name
    parsed["size_bytes"] = staged["bytes"]
    parsed["parse_ms"] = parsed.pop("elapsed_ms", None)
    if not parsed.get("convert"):
        parsed.pop("convert", None)   # 直读时没有转换信息，不留空字段

    # 显式指定扫描时，以该扫描自己的前体为准；否则用表单里的前体或自动识别结果
    prec = (parsed["precursor"] if scan_id is not None
            else (precursor_mz if precursor_mz is not None else parsed["precursor"]))
    _finish_compare(parsed, prec, frag_tol, prec_tol)
    cond = parse_conditions(conditions)
    parsed["conditions"] = cond
    parsed["warnings"] = parsed.get("warnings", []) + condition_warnings(cond)
    parsed["elapsed_ms"] = round((time.perf_counter() - t0) * 1000, 1)
    return parsed


# ---------------------------------------------------------------- 上传落盘（含 .raw 转换）
_STAGE_SEQ = itertools.count(1)


def _drop_tmp(path) -> None:
    """删上传暂存目录，**保证不抛任何异常**。

    为什么不用 `shutil.rmtree(..., ignore_errors=True)`：`ignore_errors` 只吞 `OSError`。
    某些环境在 `shutil.rmtree` 上挂了钩子（安全删除/回收站/审计），清理失败时抛的是
    `SystemExit` 或别的 `BaseException`——它们在请求的 `finally` 里逃出来，会直接把
    uvicorn 打挂（实测：一次批量校验跑到第 50 个上传，整个服务进程退出）。
    临时目录删不掉只是留点垃圾（启动时有 sweep_work 兜底），不值得赔上整个服务。
    """
    try:
        shutil.rmtree(path, ignore_errors=True)
    except KeyboardInterrupt:
        raise
    except BaseException:          # noqa: BLE001 —— 清理失败一律吞掉，见上
        pass


def _workdir(prefix: str) -> pathlib.Path:
    """上传暂存目录：放程序目录下的 `_cache/raw/_tmp`，不写 C 盘临时目录。

    大 .raw 动辄 1 GB，先落 C 盘再转 D 盘既慢又占空间；同一个盘内移动是秒级的。
    目录不可写（只读盘等极端情况）才退回系统临时目录。
    """
    try:
        return pathlib.Path(tempfile.mkdtemp(prefix=prefix, dir=str(raw_convert().work_root())))
    except Exception:
        return pathlib.Path(tempfile.mkdtemp(prefix=prefix))


def _spill(uf: UploadFile, dest: pathlib.Path, limit: int) -> int:
    """把上传流按 1 MB 块写到磁盘，避免大文件整份读进内存。返回字节数。"""
    try:
        uf.file.seek(0)
    except (AttributeError, OSError):
        pass
    total = 0
    with dest.open("wb") as fh:
        while True:
            chunk = uf.file.read(1 << 20)
            if not chunk:
                break
            total += len(chunk)
            if total > limit:
                raise HTTPException(413, f"文件超过 {limit // (1024 * 1024)} MB 上限")
            fh.write(chunk)
    return total


async def _stage(uf: UploadFile, tmpdir: pathlib.Path, *, limit: int) -> dict:
    """一次上传 → 落盘成可解析文件（不做格式转换，`.raw` 由 raw_direct 直读）。

    `limit` 是普通文件（mzML/Excel）的上限；`.raw` 走自己的 MAX_RAW_UPLOAD，
    因为 Thermo 原始文件动辄 1 GB，压到 512 MB 会直接挡住最常见的情况。

    返回 {"name", "path", "bytes", "raw"}：
      name   原始文件名（给界面显示、给 Excel 解析认表名）
      path   真正拿去解析的文件
      bytes  原始上传字节数
    """
    name = uf.filename or "upload.bin"
    safe = pathlib.Path(name).name or "upload.bin"
    # 每个上传单独一个子目录：既避免同名文件互相覆盖，又保留原始文件名
    home = tmpdir / f"u{next(_STAGE_SEQ):03d}"
    home.mkdir(parents=True, exist_ok=True)
    dest = home / safe
    suffix = pathlib.Path(safe).suffix.lower()

    if suffix == ".raw":
        size = _spill(uf, dest, MAX_RAW_UPLOAD)
        if not size:
            raise HTTPException(400, f"{name} 是空文件")
        return dict(name=name, path=dest, bytes=size, raw=True)

    data = await uf.read()
    if not data:
        raise HTTPException(400, f"{name} 是空文件")
    if len(data) > limit:
        raise HTTPException(413, f"{name} 超过 {limit // (1024 * 1024)} MB 上限")
    dest.write_bytes(data)
    return dict(name=name, path=dest, bytes=len(data), convert=None, raw=False)


def _parse_ms(path: pathlib.Path, *, precursor_mz=None, prec_tol: float = PREC_TOL,
              scan=None, level=None, top_n: int = 200,
              min_intensity: float = 0.0) -> dict:
    """谱图解析的统一入口：.mzML/.mzXML 走 pyteomics，.raw 走 OpenTFRaw 直读。

    OpenTFRaw 读不了（不支持该仪器/版本）且本机装了 msconvert 时，才退回「转换 → 解析」，
    返回的字典会多一个 `convert` 字段说明这次是转出来的。返回结构与 ms_import.parse_run 一致。
    """
    if path.suffix.lower() == ".raw":
        mod = raw_direct()
        try:
            return mod.parse_run(path, precursor_mz=precursor_mz, prec_tol=prec_tol,
                                 scan=scan, level=level, top_n=top_n,
                                 min_intensity=min_intensity)
        except mod.RawUnavailable as exc:
            raise HTTPException(503, str(exc))
        except mod.RawParseFailed as exc:
            conv = raw_convert()
            if not conv.detect():
                # 二进制都打不开时多半是型号不在 OpenTFRaw 覆盖范围，补一句该往哪走
                tail = ("；若文件本身没坏，可能是 OpenTFRaw 尚不支持该仪器型号"
                        "（GC-Orbitrap / Orbitrap ID-X / Exactive / TSQ Quantis 等），"
                        "装 ProteoWizard 的 msconvert 即可作为后备转换器") \
                    if isinstance(exc, mod.RawDecodeFailed) else ""
                raise HTTPException(400, f"{exc}{tail}")
            work = pathlib.Path(tempfile.mkdtemp(prefix="fallback_", dir=str(conv.work_root())))
            try:
                mzml, info = conv.ensure_mzml(path, work)
            except conv.RawConvertFailed as exc2:
                raise HTTPException(400, f"{exc}；退回 msconvert 也失败：{exc2}")
            finally:
                _drop_tmp(work)
            parsed = ms_import().parse_run(mzml, precursor_mz=precursor_mz, prec_tol=prec_tol,
                                           scan=scan, level=level, top_n=top_n,
                                           min_intensity=min_intensity)
            parsed["convert"] = info
            parsed["engine"] = "msconvert"
            parsed["warnings"] = list(parsed.get("warnings") or []) + [
                f"OpenTFRaw 读不了这个文件，已退回 msconvert 转换后再解析"
                f"（{str(exc)[:120]}）"]
            return parsed

    return ms_import().parse_run(path, precursor_mz=precursor_mz, prec_tol=prec_tol,
                                 scan=scan, level=level, top_n=top_n,
                                 min_intensity=min_intensity)


def _scan_array(raw: str | None, n: int) -> list:
    """把前端传来的扫描选择（JSON 数组或逗号分隔）对齐到 n 个文件；空值 = 自动挑。"""
    if not raw:
        return [None] * n
    try:
        arr = json.loads(raw)
        if not isinstance(arr, list):
            arr = [arr]
    except json.JSONDecodeError:
        arr = [s.strip() for s in str(raw).split(",")]
    out = [None if x in (None, "", "null", "0") else str(x) for x in arr]
    return (out + [None] * n)[:n]


def _prec_array(raw: str | None, n: int) -> list:
    """把前端传来的逐文件前体（JSON 数组或逗号分隔）对齐到 n 个文件；None = 该文件按自动识别。"""
    if not raw:
        return [None] * n
    try:
        arr = json.loads(raw)
        if not isinstance(arr, list):
            arr = [arr]
    except json.JSONDecodeError:
        arr = str(raw).split(",")
    out: list = []
    for x in arr[:n]:
        try:
            v = float(str(x).strip())
        except (TypeError, ValueError):
            out.append(None)
        else:
            out.append(v if v > 0 else None)
    return (out + [None] * n)[:n]


def _prec_groups(spectra: list[dict], tol: float) -> list[dict]:
    """按前体把多条谱分组（前体差在 ±tol 内算同一组）。

    一批 MS2 文件有两种常见情形，必须分开处理：
    * 同一样品的重复测量 → 所有前体一致 → 1 组 → 归并成共识谱；
    * 同一样品不同前体的系列扫描（如直链淀粉 468/514/556…）→ 多组 → 各组分别比对，
      不能硬凑成一条共识谱，否则只会用到其中一条。
    前体未知的谱各自单独成组（只能做 MS1 粗筛）。
    """
    out: list[dict] = []
    known = sorted((s for s in spectra if s["precursor"] is not None),
                   key=lambda s: s["precursor"])
    for s in known:
        if out and abs(s["precursor"] - out[-1]["precursor"]) <= tol:
            g = out[-1]
            g["members"].append(s)
            g["precursor"] = sum(m["precursor"] for m in g["members"]) / len(g["members"])
        else:
            out.append(dict(precursor=s["precursor"], members=[s]))
    out.extend(dict(precursor=None, members=[s]) for s in spectra if s["precursor"] is None)
    return out


def _multi_precursor_compare(spectra: list[dict], groups: list[dict], rows: list[dict], *,
                             frag_tol: float, prec_tol: float, min_support: float,
                             top_n: int) -> dict:
    """多前体：每组各自归并成谱并检索，**每份谱也用自己的前体单独跑一次 Top-1**。"""
    top_n = int(top_n)
    groups_out: list[dict] = []
    for gi, g in enumerate(groups, 1):
        gp = g["precursor"]
        cons_g = consensus_spectrum([m["peaks"] for m in g["members"]],
                                    frag_tol=frag_tol, min_support=min_support)
        pairs_g = [(p["mz"], p["norm"]) for p in cons_g["peaks"]]
        ms2_g = None
        if gp is not None and pairs_g:
            try:
                ms2_g = run_ms2_search(pairs_g, gp, frag_tol=frag_tol, prec_tol=prec_tol,
                                       top_n=top_n)
            except HTTPException:
                ms2_g = None
        res = (ms2_g or {}).get("results") or []
        for m in g["members"]:
            m["group_no"] = gi
            r = None
            if m["precursor"] is not None:
                try:
                    r = run_ms2_search(m["peaks"], m["precursor"], frag_tol=frag_tol,
                                       prec_tol=prec_tol, top_n=1)
                except HTTPException:
                    r = None
            m["top1"] = r["results"][0]["name"] if r and r["results"] else None
            m["top1_score"] = r["results"][0]["score"] if r and r["results"] else None
        groups_out.append(dict(
            group_no=gi, precursor=gp, n_files=len(g["members"]),
            files=[m["file"] for m in g["members"]],
            n_peaks=len(pairs_g), peaks=[
                dict(mz=p["mz"], intensity=p["intensity"], norm=p["norm"], support=p["support"],
                     note=f"支持 {p['support']}/{cons_g['n_used']}") for p in cons_g["peaks"]],
            n_used=cons_g["n_used"], n_kept=cons_g["n_kept"],
            n_common=cons_g["n_common"], n_unique=cons_g["n_unique"],
            ms2=ms2_g,
            top1=(res[0]["name"] if res else None),
            top1_score=(res[0]["score"] if res else None),
            margin=(round(res[0]["score"] - res[1]["score"], 3) if len(res) > 1 else None),
        ))

    # 每份谱都有自己的 Top-1 了，整批都算「参与」；再标上属于第几组
    by_file: dict[str, dict] = {}
    for m in spectra:
        by_file.setdefault(m["file"], m)
    for r in rows:
        if r.get("ok"):
            m = by_file.get(r["file"])
            r["top1"] = m.get("top1") if m else None
            r["top1_score"] = m.get("top1_score") if m else None
            r["group_no"] = m.get("group_no") if m else None
            r["used"] = True

    main_g = max(groups_out, key=lambda x: (x["n_peaks"], x["n_files"]))
    cons = dict(n_used=main_g["n_used"], n_kept=main_g["n_kept"],
                n_common=main_g["n_common"], n_unique=main_g["n_unique"],
                min_support=min_support, frag_tol=frag_tol)
    pairs = [(p["mz"], p["norm"]) for p in main_g["peaks"]]
    ms2 = main_g["ms2"]

    tops = [g["top1"] for g in groups_out if g["top1"]]
    uniq = list(dict.fromkeys(tops))
    votes: dict[str, int] = {}
    for t in tops:
        votes[t] = votes.get(t, 0) + 1
    n_files = sum(g["n_files"] for g in groups_out)
    if tops and len(uniq) == 1:
        v = dict(level="multi", agree=True, name=uniq[0],
                 score=max(g["top1_score"] or 0.0 for g in groups_out), margin=None,
                 votes=len(tops), n=len(groups_out), rival=None,
                 headline=(f"{n_files} 个 MS2 文件分属 {len(groups_out)} 个前体，已逐个独立比对；"
                           f"{len(tops)} 个前体一致指向「{uniq[0]}」"))
    else:
        v = dict(level="multi", agree=False, name=None, score=0.0, margin=None,
                 votes=len(tops), n=len(groups_out), rival=None,
                 headline=(f"{n_files} 个 MS2 文件分属 {len(groups_out)} 个前体，已逐个独立比对；"
                           + (f"各前体 Top-1 不一致（{len(uniq)} 个候选），需逐个核对"
                              if uniq else "但都没有落在库的前体窗口内")))
    return dict(groups=groups_out, main=main_g, cons=cons, pairs=pairs, ms2=ms2,
                precursor=main_g["precursor"], verdict=v, votes=votes)


@app.get("/api/raw_status")
def raw_status(force: bool = False):
    """`.raw` 能不能读：主用 OpenTFRaw 直读，后备 msconvert。force=1 重新探测外部工具。"""
    mod = raw_convert()
    if force:
        mod.detect(force=True)
    state = mod.status()
    ok, detail = raw_direct().available()
    state["opentfraw"] = dict(installed=ok, version=detail if ok else None,
                              error=None if ok else detail)
    state["engine"] = "opentfraw" if ok else (state.get("tool") or None)
    state["available"] = bool(state["engine"])
    state["hint"] = None if state["available"] else raw_direct().HINT
    return state


@app.post("/api/scan_list")
async def scan_list(files: list[UploadFile] = File(...), prec_tol: float = Form(0.05)):
    """只解析扫描元数据（给前端做下拉）：每个文件返回扫描列表 + 自动选中的扫描。

    只读元数据（mzML 走第一遍扫描；.raw 走 OpenTFRaw 的 scan_table），所以很快。
    """
    t0 = time.perf_counter()
    tmpdir = _workdir("scan_")
    out: list[dict] = []
    try:
        for uf in files:
            name = uf.filename or "upload.mzML"
            item = dict(file=name, ok=False, error=None, format=None, n_scans=0, scans=[],
                        truncated=False, chosen=None, level=None, precursor=None,
                        convert=None)
            try:
                staged = await _stage(uf, tmpdir, limit=MAX_RUN_UPLOAD)
            except HTTPException as exc:
                item["error"] = str(exc.detail)
                out.append(item)
                continue
            item["size_bytes"] = staged["bytes"]
            try:
                parsed = _parse_ms(staged["path"], prec_tol=max(prec_tol, PREC_TOL), top_n=1)
            except HTTPException as exc:
                item["error"] = str(exc.detail)[:200]
                out.append(item)
                continue
            except Exception as exc:
                item["error"] = str(exc)[:200]
                out.append(item)
                continue
            scans = parsed["scans"]
            chosen = parsed["chosen"]
            shown = scans[:MAX_SCAN_LIST]
            if chosen not in shown and len(scans) > MAX_SCAN_LIST:
                shown = shown + [chosen]
            item.update(ok=True, format=parsed["format"], n_scans=parsed["n_scans"],
                        scans=shown, truncated=len(scans) > len(shown),
                        chosen=chosen["scan_id"], level=parsed["level"],
                        precursor=parsed["precursor"], warnings=parsed["warnings"],
                        engine=parsed.get("engine") or "pyteomics",
                        convert=parsed.get("convert"))
            out.append(item)
    finally:
        _drop_tmp(tmpdir)
    return dict(files=out, elapsed_ms=round((time.perf_counter() - t0) * 1000, 1))


# ---------------------------------------------------------------- 批量：多次重复 → 共识谱
def _parse_one(staged: dict, precursor_hint, prec_tol: float, *,
               prefer_level: str | None = None, scan=None, top_n: int = 200) -> dict:
    """把一个已落盘的上传解析成「一条谱」：Excel/CSV 取最合适的一条，谱图取指定/自动扫描。

    prefer_level="MS" 时优先取没有前体的 MS1 谱（用于 MS1 入口）；
    但**显式给了 scan 就以该扫描为准**，不再按 level 过滤。
    """
    name, path = staged["name"], staged["path"]
    suffix = path.suffix.lower()
    if suffix in (".mzml", ".mzxml", ".raw"):
        parsed = _parse_ms(
            path, precursor_mz=precursor_hint, prec_tol=max(prec_tol, PREC_TOL),
            top_n=top_n, scan=None if scan in (None, "") else str(scan),
            level=(prefer_level if (prefer_level and scan in (None, "")) else None))
        got = dict(peaks=[(p["mz"], p["norm"]) for p in parsed["peaks"]],
                   precursor=parsed["precursor"], kind=parsed["format"],
                   n_blocks=parsed["n_scans"],
                   chosen=str(parsed["chosen"].get("scan_id", "")),
                   level=parsed["level"], format=parsed["format"],
                   n_scans=parsed["n_scans"],
                   engine=parsed.get("engine") or "pyteomics")
        if parsed.get("convert"):
            got["convert"] = parsed["convert"]
        return got

    parsed = parse_workbook(path.read_bytes(), name)
    spectra = parsed.pop("spectra", [])
    if not spectra:
        raise ValueError("没有解析到峰")
    spec = None
    if prefer_level == "MS":
        spec = next((s for s in spectra if s["precursor"] is None), None)
    if spec is None and precursor_hint is not None:
        hits = [s for s in spectra if s["precursor"] is not None
                and abs(s["precursor"] - precursor_hint) <= max(prec_tol, PREC_TOL)]
        spec = hits[0] if hits else None
    if spec is None:
        spec = next((s for s in spectra if s["precursor"] is not None), spectra[0])
    return dict(peaks=[(p["mz"], p["norm"]) for p in spec["peaks"]],
                precursor=spec["precursor"], kind="excel", n_blocks=len(spectra),
                chosen=spec["title"] or spec["sheet"], level=spec["level"])


@app.post("/api/import_batch")
async def import_batch(ms2_files: list[UploadFile] | None = File(None),
                       ms1_file: UploadFile | None = File(None),
                       files: list[UploadFile] | None = File(None),
                       precursor_mz: float | None = Form(None),
                       frag_tol: float = Form(0.02), prec_tol: float = Form(0.05),
                       min_support: float = Form(0.5), top_n: int = Form(10),
                       ms1_scan: str | None = Form(None), ms2_scans: str | None = Form(None),
                       ms2_precursors: str | None = Form(None),
                       conditions: str = Form("")):
    """MS2 多文件（≤12，重复测量）→ 共识谱比对；MS1 单文件 → 共有峰粗筛。两个入口分开提交。

    `files` 是旧参数名，等同于 `ms2_files`，保留以兼容已有调用。
    `ms2_scans` / `ms1_scan` 是逐文件的扫描选择（JSON 数组，按 ms2_files 顺序对齐），
    不传就按级别/TIC 自动挑——mzML 页面的下拉框用它。文件也可以是 .raw（直读或先转 mzML）。
    `ms2_precursors` 是逐文件的前体（同样按顺序对齐，`null`/空 = 用该文件自己识别的值），
    页面 MS2 列表里每个文件下面那一格就是它；人工填了就以它为准，也参与共识谱的前体分组。
    """
    t0 = time.perf_counter()
    ms2_list = [f for f in (ms2_files or []) if f is not None] \
        or [f for f in (files or []) if f is not None]
    if not ms2_list and ms1_file is None:
        raise HTTPException(400, "请至少提供 MS2 文件（可多个）或 MS1 文件")
    if len(ms2_list) > MAX_MS2_FILES:
        raise HTTPException(400, f"MS2 文件一次最多 {MAX_MS2_FILES} 个（收到 {len(ms2_list)} 个）")

    scans_ms2 = _scan_array(ms2_scans, len(ms2_list))
    precs_ms2 = _prec_array(ms2_precursors, len(ms2_list))
    scan_ms1 = None if ms1_scan in (None, "", "0") else str(ms1_scan).strip() or None

    tmpdir = _workdir("batch_")
    rows: list[dict] = []
    spectra: list[dict] = []
    ms1_got: dict | None = None
    total = 0          # 所有上传的实际字节数（用于展示「共多大」）
    quota = 0          # 计入 512 MB 批量额度的部分（.raw 不计，它有自己的 1.5 GB 上限）
    try:
        for i, uf in enumerate(ms2_list):
            name = uf.filename or "upload.xlsx"
            try:
                staged = await _stage(uf, tmpdir, limit=MAX_RUN_UPLOAD)
            except HTTPException as exc:
                if exc.status_code == 413:
                    raise
                rows.append(dict(file=name, ok=False, error=str(exc.detail)[:160]))
                continue
            total += staged["bytes"]
            # .raw 不占 512 MB 批量额度（它自己的上限是 MAX_RAW_UPLOAD）
            if not staged["raw"]:
                quota += staged["bytes"]
                if quota > MAX_BATCH_TOTAL:
                    raise HTTPException(413, "批量文件总大小超过 512 MB")
            try:
                # 该文件上一格填了前体就用它（同时当扫描挑选的提示），否则退回表单里的通用前体
                own = precs_ms2[i]
                got = _parse_one(staged, own if own is not None else precursor_mz, prec_tol,
                                 scan=scans_ms2[i])
            except HTTPException:
                raise
            except Exception as exc:
                rows.append(dict(file=name, ok=False, error=str(exc)[:160]))
                continue
            if not got["peaks"]:
                rows.append(dict(file=name, ok=False, error="没有峰"))
                continue
            if own is not None:
                # 人工指定的前体是该文件的最终口径：共识谱分组和单文件 Top-1 都用它
                got["precursor"] = own
                got["precursor_source"] = "人工填写"
            got.update(file=name, size_bytes=staged["bytes"], convert=got.get("convert"))
            spectra.append(got)
            rows.append(dict(file=name, ok=True, kind=got["kind"], n_peaks=len(got["peaks"]),
                             precursor=got["precursor"], n_blocks=got["n_blocks"],
                             chosen=got["chosen"], size_bytes=staged["bytes"],
                             converted=bool(got.get("convert")), engine=got.get("engine")))

        if ms1_file is not None:
            name = ms1_file.filename or "ms1.xlsx"
            try:
                staged = await _stage(ms1_file, tmpdir, limit=MAX_RUN_UPLOAD)
            except HTTPException as exc:
                if exc.status_code == 413:
                    raise
                rows.append(dict(file=f"[MS1] {name}", ok=False, error=str(exc.detail)[:160]))
                staged = None
            if staged is not None:
                total += staged["bytes"]
                if not staged["raw"]:
                    quota += staged["bytes"]
                    if quota > MAX_BATCH_TOTAL:
                        raise HTTPException(413, "上传文件总大小超过 512 MB")
                try:
                    ms1_got = _parse_one(staged, None, prec_tol, prefer_level="MS",
                                         scan=scan_ms1)
                    ms1_got.update(file=name, size_bytes=staged["bytes"],
                                   convert=ms1_got.get("convert"))
                except HTTPException:
                    raise
                except Exception as exc:
                    rows.append(dict(file=f"[MS1] {name}", ok=False, error=str(exc)[:160]))
                    ms1_got = None
    finally:
        _drop_tmp(tmpdir)

    if not spectra and ms1_got is None:
        detail = "；".join(f"{r['file']}: {r.get('error', '')}" for r in rows)[:300]
        raise HTTPException(400, f"没有解析出峰（{detail}）")

    tol = max(prec_tol, PREC_TOL)
    warnings: list[str] = []
    cons = None
    ms2 = None
    votes: dict[str, int] = {}
    used: list[dict] = []
    prec = None
    pairs: list[tuple] = []
    mode = "single"
    groups_out: list[dict] = []
    main_peaks: list[dict] = []
    v = None

    if spectra:
        # 先按前体分组：同一批文件可能是「重复测量」（1 组）或「不同前体的系列扫描」（多组）
        grp = _prec_groups(spectra, tol)
        if len(grp) > 1:
            mode = "multi"
            got = _multi_precursor_compare(spectra, grp, rows, frag_tol=frag_tol,
                                           prec_tol=tol, min_support=min_support, top_n=top_n)
            groups_out = got["groups"]
            main_peaks = got["main"]["peaks"]
            prec, cons, pairs = got["precursor"], got["cons"], got["pairs"]
            ms2, votes, v = got["ms2"], got["votes"], got["verdict"]
            used = spectra
            warnings.append(
                f"这批文件的 MS2 前体不在同一窗口（{len(groups_out)} 个前体），"
                f"已按前体分组逐个比对，没有强行合并成一条共识谱")
            skipped = [r for r in rows if not r.get("ok") and not r["file"].startswith("[MS1]")]
            if skipped:
                warnings.append("跳过 " + "、".join(r["file"] for r in skipped) + "（没解析出峰）")
        else:
            prec = precursor_mz if precursor_mz is not None else target_precursor(
                [s["precursor"] for s in spectra], tol)
            used = [s for s in spectra if s["precursor"] is not None and prec is not None
                    and abs(s["precursor"] - prec) <= tol] or spectra
            cons = consensus_spectrum([s["peaks"] for s in used], frag_tol=frag_tol,
                                      min_support=min_support)
            if not cons["peaks"]:
                raise HTTPException(400,
                                    f"这 {len(used)} 条谱在 ±{frag_tol} Da 内没有共同峰"
                                    f"（支持阈值 {min_support:.0%}）；可调低阈值或确认是否为同一样品")
            pairs = [(p["mz"], p["norm"]) for p in cons["peaks"]]
            if prec is not None:
                ms2 = run_ms2_search(pairs, prec, frag_tol=frag_tol, prec_tol=tol, top_n=int(top_n))
            for s in used:
                try:
                    # 每份谱都用它自己的前体单独跑一次 Top-1，结果表里「单次 Top-1」不留空
                    r = (run_ms2_search(s["peaks"], s["precursor"] or prec,
                                        frag_tol=frag_tol, prec_tol=tol, top_n=1)
                         if prec is not None else None)
                except HTTPException:
                    r = None
                top = r["results"][0]["name"] if r and r["results"] else None
                s["top1"] = top
                s["top1_score"] = r["results"][0]["score"] if r and r["results"] else None
                if top:
                    votes[top] = votes.get(top, 0) + 1

            for r in rows:
                if r.get("ok"):
                    s = next((x for x in used if x["file"] == r["file"]), None)
                    r["top1"] = s.get("top1") if s else None
                    r["top1_score"] = s.get("top1_score") if s else None
                    r["used"] = s is not None

            skipped = [r for r in rows if not r.get("ok") and not r["file"].startswith("[MS1]")]
            if skipped:
                warnings.append("跳过 " + "、".join(r["file"] for r in skipped) + "（没解析出峰）")
            off = [r for r in rows if r.get("ok") and not r.get("used")]
            if off:
                warnings.append(f"{len(off)} 个文件的前体与 {prec} 相差较大，未参与共识谱："
                                + "、".join(r["file"] for r in off))
            if len(used) < 2:
                warnings.append("只用到 1 条 MS2 谱，这次没有形成「重复平均」的优势")
            elif cons["n_unique"]:
                warnings.append(f"{cons['n_unique']} 个峰只在 1 条谱里出现，已被共识过滤掉")

    agreement = dict(n=len(used), votes=votes,
                     top=(max(votes, key=votes.get) if votes else None))

    # MS1：优先用 MS1 入口给的谱；没给就用共识谱
    if ms1_got is not None:
        ms1_pairs = ms1_got["peaks"]
        ms1 = run_ms1_search(ms1_pairs, top_n=8)
        ms1_source = f"MS1 文件「{ms1_got['file']}」（{len(ms1_pairs)} 峰）"
        ms1_info = dict(file=ms1_got["file"], n_peaks=len(ms1_pairs),
                        chosen=ms1_got["chosen"], kind=ms1_got["kind"],
                        converted=bool(ms1_got.get("convert")))
    else:
        ms1_pairs = pairs
        ms1 = run_ms1_search(ms1_pairs, top_n=8) if ms1_pairs else None
        ms1_source = ("峰最多的一组（未提供 MS1 文件）" if mode == "multi"
                      else "共识谱（未提供 MS1 文件）")
        ms1_info = None

    ms1_top = (ms1["results"][0]["name"] if ms1 and ms1["results"] else None)
    ms2_top = (ms2["results"][0]["name"] if ms2 and ms2["results"] else None)
    ms1_consistent = bool(ms1_top and ms2_top and ms1_top == ms2_top)

    if v is None:                       # 多前体模式已经算好了结论，别覆盖
        if ms2 and ms2["results"]:
            v = verdict(ms2["results"], agreement)
        elif ms1_top:
            v = dict(level="none", name=ms1_top, score=round(ms1["results"][0]["score"], 3),
                     margin=0.0, votes=0, n=0,
                     headline="仅 MS1：只能按共有峰缩小范围，不能定结构；请补 MS2 谱")
        else:
            v = dict(level="none", name=None, score=0.0, margin=0.0, votes=0, n=0,
                     headline="没有可比对的谱或前体")

    if mode == "multi":
        peaks_out = list(main_peaks)          # 峰最多那一组的谱（多前体时默认展示它）
    elif cons:
        peaks_out = [dict(mz=p["mz"], intensity=p["intensity"], norm=p["norm"],
                          support=p["support"], note=f"支持 {p['support']}/{cons['n_used']}")
                     for p in cons["peaks"]]
    else:
        peaks_out = [dict(mz=mz, intensity=i, norm=i, note="MS1") for mz, i in (ms1_pairs or [])]

    label = (f"{len(groups_out)} 个前体的独立比对（{len(used)} 个 MS2 文件）" if mode == "multi"
             else (f"{len(used)} 个 MS2 文件的共识谱" if spectra else "仅 MS1 谱"))
    if ms1_info and spectra:      # 没有 MS2 时 label 本身就是「仅 MS1 谱」，别再加一遍
        label += " + MS1"

    cond = parse_conditions(conditions)
    warnings.extend(condition_warnings(cond))

    if mode == "multi":
        prec_source = f"多个前体（{len(groups_out)} 组，按前体分组逐个比对）"
    elif precursor_mz is not None:
        prec_source = "手动填写"
    else:
        prec_source = f"由 {len(used)} 条重复谱的前体投票得出" if spectra else ""

    return dict(
        file=label,
        size_bytes=total, kind="batch",
        mode=mode, groups=groups_out,
        sheet=None, header_row=None, sheets=[], blocks=[], n_blocks=0,
        n_peaks=len(peaks_out), peaks=peaks_out,
        precursor=prec, precursor_used=(None if mode == "multi" else prec),
        precursor_source=prec_source,
        level_used="MS2" if prec is not None else "MS1",
        frag_tol=frag_tol, prec_tol=tol,
        conditions=cond,
        warnings=warnings, ms1=ms1, ms2=ms2,
        ms1_info=ms1_info, ms1_source=ms1_source,
        ms1_top=ms1_top, ms2_top=ms2_top, ms1_consistent=ms1_consistent,
        consensus=(dict(n_used=cons["n_used"], n_kept=cons["n_kept"],
                        n_common=cons["n_common"], n_unique=cons["n_unique"],
                        min_support=min_support, frag_tol=frag_tol) if cons else None),
        verdict=v, agreement=agreement, files=rows,
        elapsed_ms=round((time.perf_counter() - t0) * 1000, 1),
    )



@app.get("/api/template.xlsx")
def template():
    """下载峰表模板（两个 sheet：Peaks + 说明）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "Peaks"
    headers = ["m/z", "Relative intensity (%)", "Ion assignment"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0D4B8C")
    demo = [
        (718.4222, 100.0, "[M+N(CH3)3H]+"),
        (276.1807, 47.0, "C10H22NO8+"),
        (482.2861, 38.0, "C17H36NO14+"),
        (614.3380, 21.0, ""),
        (662.3610, 12.0, ""),
    ]
    for row in demo:
        ws.append(list(row))
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 22

    note = wb.create_sheet("说明")
    lines = [
        ("填写说明", True),
        ("1. 只需两列：m/z 与相对强度（%）。表头可以有多种写法，导入器会自动识别。", False),
        ("2. 表头之前可以有样品信息、前体 m/z 等说明行，导入器会扫描并尝试提取前体。", False),
        ("3. 前体写法示例：Precursor m/z: 718.4222  或  MS/MS (718.4222)。", False),
        ("4. 一张 sheet 可以含多条谱（重复表头 / 并排多区段 / 按化合物名分段），会自动拆成「谱块」供切换。", False),
        ("5. 强度可以是 0–100 或仪器原始计数，页面会按该谱最大值归一化。", False),
        ("6. 离子式列可留空；填了会在「解析预览」里显示。", False),
        ("7. 直接粘轮廓（profile）原始数据也可以：点很多、m/z 间隔很小时会自动质心化并只保留 ≥1% 基峰的峰。", False),
    ]
    for text, bold in lines:
        note.append([text])
        if bold:
            note["A1"].font = Font(bold=True, size=13)
    note.column_dimensions["A"].width = 92

    buf = io.BytesIO()
    wb.save(buf)
    return Response(
        content=buf.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="glyco_peaks_template.xlsx"'},
    )


@app.post("/api/report")
async def api_report(payload: dict = Body(...)):
    """导出当前比对结果：format = xlsx | pdf，lang = zh | en（跟着界面语言走）。

    前端把「当前看到的那一组」精简后发过来，服务端只负责排版，不再查库。
    """
    fmt = str(payload.get("format") or "").lower()
    lang = "zh" if str(payload.get("lang") or "").lower().startswith("zh") else "en"
    try:
        data, media, ext = build_report(payload, fmt, lang)
    except ReportError as e:
        raise HTTPException(400, str(e))
    name = time.strftime("glyco_report_%Y%m%d_%H%M") + ext
    return Response(content=data, media_type=media,
                    headers={"Content-Disposition": f'attachment; filename="{name}"'})


if __name__ == "__main__":
    import uvicorn
    print(f"启动：http://{HOST}:{PORT}  DB={DB_PATH}")
    if BASIC_AUTH:
        print(f"已启用 HTTP Basic 认证（用户 {BASIC_AUTH.partition(':')[0]}）")
    else:
        print("未启用认证（仅适合内网/本机；公网部署请设 GLYCO_BASIC_AUTH）")
    # 生产建议：uvicorn server:app --host 0.0.0.0 --port 8765 --workers 2（由 systemd 托管）
    uvicorn.run(app, host=HOST, port=PORT, log_level="warning")
