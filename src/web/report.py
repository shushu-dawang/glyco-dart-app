"""导出报告：Excel（openpyxl）与 PDF（reportlab）。

两种格式吃同一份 payload —— 前端把「当前屏幕上看到的」结果精简后 POST 过来，
文案全部按 lang（zh / en）从 LABELS 取，所以导出的语言与界面一致。

PDF 直接排版，不依赖浏览器打印：中文字体用系统的微软雅黑（找不到就退到
黑体 / 宋体，再退到 reportlab 自带的 STSong-Light CID 字体），
换机器也不用装字体文件。
"""

from __future__ import annotations

import io
import os
import tempfile
import time

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# reportlab 只给 PDF 用：没装也不能拖累服务启动，Excel 导出照旧可用。
try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (HRFlowable, Paragraph, SimpleDocTemplate, Spacer,
                                    Table, TableStyle)
    _RL_ERR = None
except Exception as _e:            # pragma: no cover - 只在缺包时走到
    _RL_ERR = _e


class ReportError(Exception):
    """导出失败（格式不认识、字体全找不到等）。"""


# ---------------------------------------------------------------- 文案

LABELS = {
    "zh": dict(
        title="糖质谱库检索报告",
        subtitle="GlycanMethylation · DART-MS 原位甲基化糖库比对",
        sheet="报告",
        secSample="样品", secCond="实验条件", secVerdict="整体判定",
        secMs2="MS2 余弦匹配", secMs1="MS1 共有峰粗筛",
        fFile="文件", fPeaks="峰数", fPrec="前体 m/z", fLevel="谱级别",
        fFragTol="碎片容差 ±Da", fPrecTol="前体窗口 ±Da", fScan="扫描",
        cIonSource="离子源", cAnalyzer="质量分析器", cMethod="实验方法",
        cAgent="甲基化试剂", cMode="工作模式", cGas="工作气体", cTemp="温度",
        thRank="#", thCosine="余弦", thCompound="化合物", thMatched="匹配峰",
        thDiag="诊断峰", thSource="来源", thShared="共有峰比", thMatch="匹配",
        noMs2="本次没有可比对的 MS2 谱（只做了 MS1 粗筛）。",
        noMs1="没有 MS1 结果。",
        generated="生成时间",
        note="分数是库内余弦相似度，仅供鉴定参考：同一前体下的异构体可能彼此不可区分，"
             "缺强度的库谱已按 0.85 折扣。",
    ),
    "en": dict(
        title="Glycan MS library search report",
        subtitle="GlycanMethylation · DART-MS in-situ methylation glycan library",
        sheet="Report",
        secSample="Sample", secCond="Experiment conditions", secVerdict="Overall verdict",
        secMs2="MS2 cosine match", secMs1="MS1 shared-peak prefilter",
        fFile="File", fPeaks="Peaks", fPrec="Precursor m/z", fLevel="Level",
        fFragTol="Fragment tolerance ±Da", fPrecTol="Precursor window ±Da", fScan="Scan",
        cIonSource="Ion source", cAnalyzer="MS analysis", cMethod="Experimental method",
        cAgent="Methylation agent", cMode="Work mode", cGas="Work gas", cTemp="Temperature",
        thRank="#", thCosine="Cosine", thCompound="Compound", thMatched="Matched",
        thDiag="Diagnostic", thSource="Source", thShared="Shared-peak ratio", thMatch="Match",
        noMs2="No MS2 spectrum was available for matching (MS1 prefilter only).",
        noMs1="No MS1 result.",
        generated="Generated",
        note="Scores are in-library cosine similarities and are indicative only: isomers "
             "sharing a precursor may be indistinguishable, and intensity-less library "
             "spectra are already discounted by 0.85.",
    ),
}

COND_ROWS = [("ion_source", "cIonSource"), ("analyzer", "cAnalyzer"),
             ("method", "cMethod"), ("methylation_agent", "cAgent"),
             ("work_mode", "cMode"), ("work_gas", "cGas"), ("temperature", "cTemp")]

BLUE = "#0D4B8C"
MUTED = "#67707C"


# ---------------------------------------------------------------- 取值小工具

def _txt(v) -> str:
    return "" if v is None else str(v)


def _num(v, nd=3) -> str:
    try:
        return f"{float(v):.{nd}f}"
    except (TypeError, ValueError):
        return "—"


def _meta(p: dict) -> dict:
    m = p.get("meta") or {}
    rows = [("fFile", _txt(m.get("file"))), ("fPeaks", _txt(m.get("n_peaks")))]
    rows.append(("fPrec",
                 _num(m.get("precursor"), 4) if m.get("precursor") is not None else "—"))
    if m.get("level"):
        rows.append(("fLevel", _txt(m.get("level"))))
    if m.get("scan"):
        rows.append(("fScan", _txt(m.get("scan"))))
    if m.get("frag_tol") is not None:
        rows.append(("fFragTol", _num(m.get("frag_tol"), 3)))
    if m.get("prec_tol") is not None:
        rows.append(("fPrecTol", _num(m.get("prec_tol"), 3)))
    return {"rows": rows, "when": _txt(m.get("when")) or time.strftime("%Y-%m-%d %H:%M")}


def _conds(p: dict) -> list[tuple[str, str]]:
    c = p.get("conditions") or {}
    out = []
    for key, label in COND_ROWS:
        v = _txt(c.get(key)).strip()
        if not v:
            continue
        out.append((label, v + " °C" if key == "temperature" else v))
    return out


def _verdict(p: dict) -> dict | None:
    v = p.get("verdict")
    if not isinstance(v, dict) or not v.get("name"):
        return None
    return v


def _rows(p: dict, level: str) -> list[dict] | None:
    """ms2 / ms1 的候选行；None = 这次压根没有（与空列表区分）。"""
    v = p.get(level)
    if v is None:
        return None
    return [r for r in v if isinstance(r, dict)]


def _compound(hit: dict, lang: str) -> str:
    name = _txt(hit.get("name"))
    if lang == "zh" and hit.get("name_zh"):
        name += "　" + _txt(hit["name_zh"])
    return name


# ---------------------------------------------------------------- Excel

HEAD_FILL = PatternFill("solid", fgColor="0D4B8C")
ZEBRA_FILL = PatternFill("solid", fgColor="F4F8FD")
THIN = Side(style="thin", color="DBE3EC")
TITLE_FONT = Font(name="微软雅黑", size=15, bold=True, color="0D4B8C")
HEAD_FONT = Font(name="微软雅黑", size=9.5, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10)
MUTED_FONT = Font(name="微软雅黑", size=9, color="67707C")
SECT_FONT = Font(name="微软雅黑", size=11, bold=True, color="0D4B8C")


def build_xlsx(p: dict, lang: str) -> bytes:
    L = LABELS[lang]
    wb = Workbook()
    ws = wb.active
    ws.title = L["sheet"]
    ws.sheet_view.showGridLines = False

    widths = [6, 11, 32, 13, 13, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ncol = len(widths)
    last = get_column_letter(ncol)
    meta = _meta(p)

    r = 1
    ws.merge_cells(f"A{r}:{last}{r}")
    ws.cell(row=r, column=1, value=L["title"]).font = TITLE_FONT
    ws.row_dimensions[r].height = 26
    r += 1
    ws.merge_cells(f"A{r}:{last}{r}")
    ws.cell(row=r, column=1,
            value=f"{L['subtitle']}    {L['generated']}: {meta['when']}").font = MUTED_FONT
    r += 2

    def section(title: str) -> None:
        nonlocal r
        ws.cell(row=r, column=1, value=title).font = SECT_FONT
        for col in range(1, ncol + 1):
            ws.cell(row=r, column=col).border = \
                Border(bottom=Side(style="medium", color="0D4B8C"))
        r += 1

    def kv(label: str, value: str) -> None:
        nonlocal r
        ws.cell(row=r, column=1, value=label).font = MUTED_FONT
        ws.merge_cells(f"B{r}:{last}{r}")
        ws.cell(row=r, column=2, value=value).font = BODY_FONT
        r += 1

    section(L["secSample"])
    for key, val in meta["rows"]:
        kv(L[key], val)
    r += 1

    conds = _conds(p)
    if conds:
        section(L["secCond"])
        for key, val in conds:
            kv(L[key], val)
        r += 1

    v = _verdict(p)
    if v:
        section(L["secVerdict"])
        head = _txt(v.get("name"))
        if lang == "zh" and v.get("zh"):
            head += "　" + _txt(v["zh"])
        ws.merge_cells(f"A{r}:{last}{r}")
        cell = ws.cell(row=r, column=1, value=f"{head}    {_txt(v.get('pct'))}%")
        cell.font = Font(name="微软雅黑", size=12, bold=True, color="0D4B8C")
        r += 1
        if v.get("detail"):
            ws.merge_cells(f"A{r}:{last}{r}")
            dc = ws.cell(row=r, column=1, value=_txt(v.get("detail")))
            dc.font = MUTED_FONT
            dc.alignment = Alignment(wrap_text=True, vertical="top")
            ws.row_dimensions[r].height = 28
            r += 1
        r += 1

    def table(title: str, rows: list[dict] | None, kind: str, empty: str) -> None:
        nonlocal r
        section(title)
        if rows is None or not rows:
            ws.merge_cells(f"A{r}:{last}{r}")
            ws.cell(row=r, column=1, value=empty).font = MUTED_FONT
            r += 2
            return
        heads = ([L["thRank"], L["thCosine"], L["thCompound"],
                  L["thMatched"], L["thDiag"], L["thSource"]] if kind == "ms2"
                 else [L["thRank"], L["thShared"], L["thCompound"],
                       L["thMatch"], L["thSource"]])
        for i, h in enumerate(heads, 1):
            cell = ws.cell(row=r, column=i, value=h)
            cell.font = HEAD_FONT
            cell.fill = HEAD_FILL
            cell.alignment = Alignment(horizontal="right" if i in (1, 2, 4, 5) else "left",
                                       vertical="center")
        r += 1
        for i, hit in enumerate(rows, 1):
            matched = f"{hit.get('n_matched', 0)}/{hit.get('n_query', 0)}"
            if kind == "ms2":
                diag = (f"{hit.get('diag_matched', 0)}/{hit.get('n_diag', 0)}"
                        if hit.get("n_diag") else "—")
                vals = [i, _num(hit.get("score")), _compound(hit, lang), matched, diag,
                        _txt(hit.get("source_sheet"))]
            else:
                vals = [i, _num(hit.get("score")), _compound(hit, lang), matched,
                        _txt(hit.get("source_sheet"))]
            for j, val in enumerate(vals, 1):
                cell = ws.cell(row=r, column=j, value=val)
                cell.font = BODY_FONT
                cell.border = Border(bottom=THIN)
                cell.alignment = Alignment(horizontal="right" if j in (1, 2, 4, 5) else "left",
                                           vertical="center")
                if i % 2 == 0:
                    cell.fill = ZEBRA_FILL
            r += 1
        r += 1

    table(L["secMs2"], _rows(p, "ms2"), "ms2", L["noMs2"])
    table(L["secMs1"], _rows(p, "ms1"), "ms1", L["noMs1"])

    ws.merge_cells(f"A{r}:{last}{r}")
    nc = ws.cell(row=r, column=1, value=L["note"])
    nc.font = MUTED_FONT
    nc.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 32

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- PDF

_CJK = ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyh.ttf",
        "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc",
        "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc")
_CJK_BOLD = ("C:/Windows/Fonts/msyhbd.ttc", "C:/Windows/Fonts/msyhbd.ttf",
             "C:/Windows/Fonts/simhei.ttf")
_FONTS: dict[str, str] = {}


def _register(paths, name: str) -> str | None:
    """注册第一个能用的字体；.ttc 取第 0 个子字体。"""
    for path in paths:
        if not os.path.exists(path):
            continue
        try:
            kw = {"subfontIndex": 0} if path.lower().endswith(".ttc") else {}
            pdfmetrics.registerFont(TTFont(name, path, **kw))
            return name
        except Exception:
            continue
    return None


def _fonts() -> tuple[str, str]:
    if _FONTS:
        return _FONTS["reg"], _FONTS["bold"]
    reg = _register(_CJK, "GlycoCJK")
    if not reg:
        try:
            pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
            reg = bold = "STSong-Light"
        except Exception:
            raise ReportError("找不到可用的中文字体，无法生成 PDF。")
    else:
        bold = _register(_CJK_BOLD, "GlycoCJK-B") or reg
    _FONTS.update(reg=reg, bold=bold)
    return reg, bold


def _st(name: str, size: float, color: str = "#16202B", bold: bool = False,
        align=None, leading: float | None = None) -> ParagraphStyle:
    # align 默认 None 而不是 TA_LEFT：reportlab 缺失时模块仍要能 import 成功
    reg, b = _fonts()
    return ParagraphStyle(name, fontName=b if bold else reg, fontSize=size,
                          leading=leading or size * 1.55, textColor=colors.HexColor(color),
                          alignment=TA_LEFT if align is None else align, wordWrap="CJK")


def _cell(text: str, st: ParagraphStyle) -> Paragraph:
    return Paragraph(_txt(text), st)


def build_pdf(p: dict, lang: str) -> bytes:
    if _RL_ERR is not None:
        raise ReportError("生成 PDF 需要 reportlab：在项目目录运行 "
                          f"pip install -r web/requirements.txt（{_RL_ERR}）")
    L = LABELS[lang]
    reg, boldf = _fonts()
    meta = _meta(p)

    body = _st("body", 9)
    body_r = _st("bodyR", 9, align=TA_RIGHT)
    zh_st = _st("zh", 8.2, MUTED)
    th_st = _st("th", 8.2, "#FFFFFF", bold=True)
    th_r = _st("thR", 8.2, "#FFFFFF", bold=True, align=TA_RIGHT)
    key_st = _st("key", 9, MUTED)
    note_st = _st("note", 8, MUTED)

    def heading(text: str) -> list:
        return [Spacer(1, 5),
                Paragraph(_txt(text), _st("h2", 11, "#0D4B8C", bold=True, leading=15)),
                HRFlowable(width="100%", thickness=1.2, color=colors.HexColor(BLUE),
                           spaceBefore=1, spaceAfter=4)]

    story = [Paragraph(_txt(L["title"]), _st("h1", 17, "#0D4B8C", bold=True, leading=22)),
             Paragraph(_txt(L["subtitle"]), _st("sub", 8.6, MUTED)),
             Paragraph(f'{_txt(L["generated"])}{"：" if lang == "zh" else ": "}{meta["when"]}',
                       _st("sub2", 8.6, MUTED))]

    def kv_table(pairs: list[tuple[str, str]]) -> Table:
        data = [[_cell(L[k], key_st), _cell(val, body)] for k, val in pairs]
        t = Table(data, colWidths=[44 * mm, 138 * mm], hAlign="LEFT")
        t.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 2),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ("LINEBELOW", (0, 0), (-1, -1), 0.4, colors.HexColor("#EAF2FB")),
        ]))
        return t

    story += heading(L["secSample"])
    story.append(kv_table(meta["rows"]))

    conds = _conds(p)
    if conds:
        story += heading(L["secCond"])
        story.append(kv_table(conds))

    v = _verdict(p)
    if v:
        story += heading(L["secVerdict"])
        head = _txt(v.get("name"))
        if lang == "zh" and v.get("zh"):
            head += f'　<span size="9" color="{MUTED}">{_txt(v["zh"])}</span>'
        head += f'　<font size="14">{_txt(v.get("pct"))}%</font>'
        box = Table([[_cell(head, _st("vd", 12, "#0D4B8C", bold=True, leading=18))]],
                    colWidths=[182 * mm])
        box.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 1.2, colors.HexColor(BLUE)),
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F3F8FE")),
            ("LEFTPADDING", (0, 0), (-1, -1), 9),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ]))
        story.append(box)
        if v.get("detail"):
            story.append(Spacer(1, 3))
            story.append(Paragraph(_txt(v["detail"]), note_st))

    def table(rows: list[dict] | None, kind: str, empty: str) -> None:
        story.extend(heading(L["secMs2"] if kind == "ms2" else L["secMs1"]))
        if rows is None or not rows:
            story.append(Paragraph(_txt(empty), note_st))
            return
        if kind == "ms2":
            head = [_cell(L["thRank"], th_r), _cell(L["thCosine"], th_r),
                    _cell(L["thCompound"], th_st), _cell(L["thMatched"], th_r),
                    _cell(L["thDiag"], th_r), _cell(L["thSource"], th_st)]
            widths = [11, 19, 66, 24, 24, 38]
        else:
            head = [_cell(L["thRank"], th_r), _cell(L["thShared"], th_r),
                    _cell(L["thCompound"], th_st), _cell(L["thMatch"], th_r),
                    _cell(L["thSource"], th_st)]
            widths = [11, 28, 70, 30, 43]
        data = [head]
        for i, hit in enumerate(rows, 1):
            name = f'<b>{_txt(hit.get("name"))}</b>'
            if lang == "zh" and hit.get("name_zh"):
                name += f'　<font size="8" color="{MUTED}">{_txt(hit["name_zh"])}</font>'
            matched = f"{hit.get('n_matched', 0)}/{hit.get('n_query', 0)}"
            row = [_cell(i, body_r), _cell(_num(hit.get("score")), body_r),
                   Paragraph(name, body), _cell(matched, body_r)]
            if kind == "ms2":
                row.append(_cell(f"{hit.get('diag_matched', 0)}/{hit.get('n_diag', 0)}"
                                 if hit.get("n_diag") else "—", body_r))
            row.append(Paragraph(_txt(hit.get("source_sheet")), zh_st))
            data.append(row)
        t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1, hAlign="LEFT")
        style = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(BLUE)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LINEBELOW", (0, 1), (-1, -1), 0.4, colors.HexColor("#DBE3EC")),
        ]
        for i in range(2, len(data), 2):          # 隔行浅底
            style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F4F8FD")))
        t.setStyle(TableStyle(style))
        story.append(t)

    table(_rows(p, "ms2"), "ms2", L["noMs2"])
    table(_rows(p, "ms1"), "ms1", L["noMs1"])

    story += [Spacer(1, 8),
              HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#DBE3EC")),
              Spacer(1, 4),
              Paragraph(_txt(L["note"]), note_st)]

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=13 * mm, bottomMargin=13 * mm,
                            title=L["title"], author="GlycanMethylation")
    doc.build(story)
    return buf.getvalue()


# ---------------------------------------------------------------- 入口

def build_report(payload: dict, fmt: str, lang: str) -> tuple[bytes, str, str]:
    """返回 (内容, media_type, 扩展名)。"""
    lang = lang if lang in LABELS else "en"
    if fmt == "xlsx":
        return build_xlsx(payload, lang), \
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"
    if fmt == "pdf":
        return build_pdf(payload, lang), "application/pdf", ".pdf"
    raise ReportError(f"不支持的导出格式：{fmt}")
