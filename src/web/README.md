# 糖质谱库检索平台

DART-MS + 原位 TMAH 甲基化正离子谱库的本地检索网页（**v1.0**）。单机单进程：FastAPI + 单页 HTML + SQLite，
**无 npm、无构建、无 ORM**。

库规模：**43 化合物 / 167 条谱（MS 43 + MS/MS₂ 124）/ 1549 个峰（含诊断峰 360）**，库文件 0.24 MB。
四个来源：二糖 13 个化合物 · 寡糖 15 · 多糖 13 · 脂多糖 2。

---

## 一、架构

```
四份源 Excel ──db/build_glyco_db.py──▶ db/glyco_ms.sqlite
                                          │ sqlite3（标准库，参数化查询）
                                          ▼
                              web/server.py   FastAPI：JSON 接口 + 单页
                                     ▲   │
                       fetch/FormData │   │ 启动时全量读入内存（load_spectra）
                                     │   ▼
                              web/index.html  单页 HTML/CSS/JS，canvas 画谱

输入解析层（只读比对：不写库、不留文件）
  web/excel_import.py   .xlsx/.xlsm/.csv → 谱块拆分 → 峰列表 + 前体
  web_ms/ms_import.py   .mzML/.mzXML     → 选扫描   → 峰列表 + 前体
  web_ms/raw_direct.py  .raw（Thermo）   → OpenTFRaw 直读（内置，无需外部程序）
  web_ms/raw_convert.py .raw（后备）     → msconvert → mzML（外部转换器，仅直读失败时用）
  web/consensus.py      N 条重复谱       → 共识谱 + 前体投票 + 一致性判定
```

数据库三层：`compound（化合物）→ spectrum（MS/MS2）→ peak（峰）`，另有 `import_issue`、`meta` 表与若干视图。
`spectrum` 上带两个派生列（`quality` 谱质量、`precursor_nominal` 前体名义值），`peak` 上把「诊断离子比值」的自由文本
解析成了 `diag_num_mz / diag_den_mz / diag_value`（见第四节「数据库结构（v2）」）。
检索在内存里算，所以接口都是毫秒级；库扩大 1000 倍仍可用。

`db/diagnose_db.py` 是只读体检脚本，能自己把「哪些数据会让检索算错」列出来；
`tools/validate_corpus.py` 拿真实 `.raw` 目录回放整条链路量准确率。两者都不参与线上服务。

### 文件清单

| 路径 | 作用 | 运行必需 |
|---|---|---|
| `web/server.py` | 应用、检索算法、可选 Basic 认证 | ✅ |
| `web/index.html` | 整个前端（内联 CSS/JS，约 65 KB，单页面） | ✅ |
| `web/excel_import.py` | Excel / CSV 解析与谱块拆分 | ✅ |
| `web/consensus.py` | 重复测量归并、一致性判定 | ✅ |
| `web_ms/ms_import.py` | mzML / mzXML 解析（`server.py` 用 `sys.path` 引入） | ✅ |
| `web_ms/raw_direct.py` | `.raw` 直读：内置 OpenTFRaw（纯 Rust 内核 + PyO3 绑定），解出扫描元数据与质心峰 | ✅（依赖已含） |
| `web_ms/raw_convert.py` | `.raw` 后备路径：调本机 msconvert / ThermoRawFileParser 转 mzML，带指纹缓存 | 后备 |
| `web/report.py` | 导出报告排版：openpyxl 出 xlsx、reportlab 出 pdf（reportlab 可选，缺了只影响 pdf） | ✅ |
| `web/app.py` | **exe 版入口**：起服务 + WebView2 独立窗口（pywebview），关窗即退出 | 可选 |
| `web/launch.py` | 浏览器版入口：自动挑端口 + 起服务 + 开浏览器（源码直跑 / 窗口初始化失败时降级用） | 可选 |
| `web/app.ico` | exe 图标（蓝底六边形，和页头 logo 一致） | 打包用 |
| `db/glyco_ms.sqlite` | 谱库数据（schema v2） | ✅ |
| `web/requirements.txt` | 依赖及版本 | ✅ |
| `启动.bat` | Windows 一键启动：查 Python → 没有就用包内安装器装上 → 查依赖 → 缺就自动装 → 起服务 + 开浏览器 | ✅ |
| `目标机首次安装.bat` | 只是入口好找，内容就是 `call 启动.bat`（安装已并进启动流程） | ✅ |
| `_py.bat` | 两个 `.bat` 共用的解释器探测（`GLYCO_PY` → `py -3` → `python` → 常见目录），逐个验版本 ≥3.10，太老继续往下找 | ✅ |
| `tools/python-3.15.2-amd64.exe` | 官方 Windows 安装器（37 MB），本机没 Python 时由 `启动.bat` 静默装一个。**只有网页版带**，程序版（exe）不需要 | 网页版 ✅ |
| `db/build_glyco_db.py`、`db/import_issues.csv` | 从四份源 Excel 重建库；建库问题清单 | 数据溯源 |
| `db/diagnose_db.py` | 只读体检：完整性、字段完整率、前体可用性、检索行为、与重建结果对比（`--rebuild`） | 诊断 |
| `tools/validate_corpus.py` | 用 `多糖数据库原始数据/` 下的真实 `.raw` 回放检索，统计 Top-1/Top-3，产出 `db/validation_report*.md/json` | 验证 |
| `tools/ui_regression_v3.js` | 界面回归（playwright-core + msedge）：多前体 9 文件 / 单文件 / 只给 MS1 三条路径，断言结果区只有三块、切组、叠加、零 JS 报错 | 验证 |
| 根目录四份 `.xlsx` | 原始数据（二糖 / 寡糖 / 多糖 / 脂多糖） | 数据溯源 |
| `多糖数据库原始数据/` | 验证语料：8 个样品目录共 59 个 MS2 `.raw` + 10 个 MS1 `.raw`（约 408 MB，**不进归档包**） | 否 |
| `_archive/` | 版本归档：`v0.4-web-20261119-before-simplify.zip`、`v1.0-20261119-py315.zip`、`v1.1-20261121-opentfraw-multiprec.zip`、`v1.2-20261121-db-v2.zip`、`v1.3-20261123-ui-3panels.zip` | 否 |
| `_cache/raw/` | `.raw` 上传暂存 + 后备转换缓存（**建在程序目录里**，不占 C 盘；删掉只影响下次转换要重跑） | 否 |

---

## 二、启动

**Windows（推荐）**：双击项目根目录 `启动.bat` → 浏览器打开 <http://127.0.0.1:8765>。关掉黑窗口即停止服务。

**命令行**（不建虚拟环境，直接用本机 Python）：

```bash
python web/server.py                       # http://127.0.0.1:8765
```

Windows 上如果 PATH 里的 `python` 被别的软件抢先（比如装过多个 Python、或某些工具自带解释器），
用 `py -3 web/server.py` 或把 `GLYCO_PY` 设成目标 `python.exe` 的全路径。

页面加载时会自检 `/healthz`；若显示「连不上后端服务」就是服务没起（或换了端口），
直接双击 `web/index.html`（`file://` 协议）也会给同样提示。

**首次在一台干净的新电脑上跑**：什么都不用先装，直接双击 `启动.bat`。它会按顺序做四件事：

1. `_py.bat` 找 Python（`GLYCO_PY` → `py -3` → PATH → `%LOCALAPPDATA%\Programs\Python\Python3*` 等常见目录），逐个验 ≥3.10；
2. 找不到就调 `tools\python-3.15.2-amd64.exe` 静默装一个到当前用户目录（`/quiet InstallAllUsers=0 PrependPath=1 Include_test=0 Include_doc=0 Include_launcher=1 InstallLauncherAllUsers=0 Include_pip=1 Shortcuts=0 AssociateFiles=0`，不需要管理员，不改系统设置，约 1 分钟）；
3. 依赖没装齐就 `pip install -r web\requirements.txt`（清华源，装到系统目录失败自动改用 `--user` 重试）；
4. 起服务并自动打开浏览器。

装完 `_py.bat` 会重新探测一遍——`PrependPath=1` 只改注册表，当前窗口的 `PATH` 不会刷新，所以兜底的「扫 `%LOCALAPPDATA%\Programs\Python\Python3*`」那一步才是实际生效的。

**为什么钉 3.15.2**：Python 3.14 起官方就把「full installer」（`python-3.x-amd64.exe`）标为 deprecated 并改用 `py install manager`，
3.16 已不再提供这种安装器。3.15.2 是**最后一个还能直接静默双击装**的完整安装包，也和开发环境一致
（`pynumpress` 在 3.15 上没轮子，`requirements.txt` 里已经用 `python_version < "3.15"` 跳过它）。

**换安装器**：把新版 `python-3.x-amd64.exe` 丢进 `tools/` 即可，`启动.bat` 用的是通配 `tools\python-*-amd64.exe`，文件名带版本号不用改脚本。
官方下载页 <https://www.python.org/downloads/windows/>（`tools/` 里的 exe 已加进 `.gitignore`，换机器重新下一次，不要靠 git 传）。
如果这个 exe 缺失，`启动.bat` 会给出「包里没找到 tools\python-*-amd64.exe」和手动安装的链接，不会默默失败。

**完全不想装 Python**：用「鉴别软件程序版」里的 `鉴别软件.exe`——解释器已经打进 `_internal/`，双击出窗口，不碰本机 Python。

**免装 Python 的 exe 版（双击出窗口，不开浏览器）**：入口是 `web/app.py`——起本地服务 + 用系统
WebView2 内核开一个独立窗口（pywebview），关窗即退出。`web/launch.py` 是同一套逻辑的「浏览器版」入口
（留作源码直跑/降级用）。打包命令（`--add-data` 的源路径必须绝对，否则按 spec 目录找而报「Unable to find」）：

```bash
py -3 -m PyInstaller --noconfirm --onedir --windowed --name 鉴别软件 --icon web/app.ico \
  --add-data "<绝对路径>/web/index.html;web" --add-data "<绝对路径>/web_ms;web_ms" \
  --collect-data reportlab --collect-data psims --collect-submodules psims \
  --collect-submodules pyteomics \
  --collect-all webview --collect-all clr_loader \
  --hidden-import clr --hidden-import numpy --hidden-import lxml --hidden-import lxml.etree \
  --hidden-import opentfraw \
  --hidden-import webview.platforms.winforms --hidden-import webview.platforms.edgechromium \
  --hidden-import uvicorn.logging --hidden-import uvicorn.loops.auto \
  --hidden-import uvicorn.loops.asyncio --hidden-import uvicorn.protocols.http.auto \
  --hidden-import uvicorn.protocols.http.h11_impl --hidden-import uvicorn.protocols.websockets.auto \
  --hidden-import uvicorn.lifespan.on --hidden-import uvicorn.lifespan.off \
  --exclude-module matplotlib --exclude-module pandas \
  --exclude-module scipy --exclude-module IPython \
  web/app.py
```

几个必须记住的点：

* **`web_ms/` 是当数据文件带的，它的依赖必须手动点名**：`import pyteomics/opentfraw` 写在数据文件里，
  PyInstaller 分析不到——漏了就是「缺少 .raw 直读模块：No module named 'pyteomics'」
  （0.9 版踩过，见下）。所以 `--collect-submodules pyteomics`、`--collect-data psims` +
  `--collect-submodules psims`（`psims/controlled_vocabulary/vendor/*.obo.gz` 是数据）、
  `--hidden-import numpy / lxml / lxml.etree / opentfraw` 一个都不能少；
* **不能排除 numpy**：`opentfraw` 是 PyO3 扩展，返回 numpy 数组，排了直接 ImportError；
* **别排除 PIL**：reportlab 顶层就 `import PIL`，排掉它整条 PDF 导出会挂在 import 上；
* **别排除 tkinter**：`--windowed` 下 pywebview 探测后端时会碰到它，排掉容易留下难查的启动失败；
* `--collect-all webview` 才会把 `Microsoft.Web.WebView2.*.dll`（在 `webview/lib/`）和 `runtimes/` 带上，
  少了 WebView2 就初始化不了；`clr_loader` + `clr` 是 pythonnet 加载 .NET 的必需项；
* `--windowed` 下 `sys.stdout/stderr` 是 `None`，`app.py` 里已经塞了 `os.devnull` 顶住，否则 logging 一写就炸；
* 路径：`server.py` 的 `HERE`/`DB_PATH` 按 `sys.frozen` 分流，打包后库文件放 exe 旁边的 `db/`（方便换库），
  页面在 `_internal/web/`；exe 从任何工作目录启动都能找对位置。
* 导出报告走 WebView2 的下载事件，pywebview 会弹系统「另存为」对话框（`ALLOW_DOWNLOADS` 要在
  `webview.start` 前设成 True，`app.py` 里已设）。

**兜底：缺包自动补装（`web/selfdeps.py`）**。`server.py` 的三处懒加载都走 `_load_ms_module()`：
import 失败时先 `selfdeps.ensure([...])` 把包装进**程序目录的 `_pkgs/`**（不碰系统 Python），再重试一次。
有 pip 用 `pip install --target`；打包环境没有 pip 就直接下 PyPI 的 `.whl` 解压进去（自己按
`cp315/abi3/win_amd64` 挑轮子）。没网就返回一句「pip install --target ...」的提示，拼在 503 消息里给用户看。
`_pkgs/` 是懒创建的：不装包时程序目录里不会多出这个文件夹。

**不使用虚拟环境**：依赖直接装进本机 Python 的 `site-packages`（系统目录不可写时自动改用 `--user`）。
好处是没有 150 MB 的 `.venv`、拷项目不用重建环境；代价是依赖与其他 Python 项目共用一份，
若某个项目钉死了不同的 `fastapi` / `numpy` 版本就会互相顶掉——真遇到冲突可临时改用
`GLYCO_PY` 指向一个自建 venv 里的 `python.exe`，程序本身不关心解释器在哪。

解释器是哪个由 `_py.bat` 统一探测（两个 `.bat` 都调它），顺序：
`GLYCO_PY` 环境变量 → `py -3` 启动器 → PATH 上的 `python` → 常见安装目录
（`%LOCALAPPDATA%\Programs\Python\Python3*`、`%ProgramFiles%\Python3*`、`C:\Python3*`、`D:\Python3*`）。
每个候选都跑一遍 `sys.version_info >= (3, 10)`，**太老不会直接判失败，会继续往下找**（以前 3.9 会卡住整条链）。
`server.py` 用了 PEP 604 的 `float | None` 注解，3.9 上 import 就错，所以 3.10 是硬门槛。
优先用 `py -3` 而不是裸 `python`，是因为 PATH 上的 `python` 经常被别的软件抢先。

依赖：`fastapi` `uvicorn` `python-multipart` `openpyxl`（导出 Excel 报告）`reportlab`（导出 PDF 报告）；
mzML 另需 `pyteomics` `psims` `pynumpress`（不装则只有 `/api/import_run` 返回 503，其余功能不受影响）。
`reportlab` 是可选的：不装照样启动、Excel 报告照样能导，只有点「PDF」时会提示缺包。版本见 `web/requirements.txt`。

**`.raw` 不用另外装东西**：`opentfraw==3.1.0` 已写进 `web/requirements.txt`，`目标机首次安装.bat`
随 `pip install -r` 一起装上（`cp38-abi3-win_amd64` 轮子 538 KB，只依赖 `numpy>=1.20`，
不需要 .NET、不需要 ProteoWizard）。abi3 意味着 3.8 以上的任何 CPython 都能装，
**不会像 `pynumpress` 那样缺 3.15 轮子**——本机系统 Python 是 3.15.2，实测装得上；
PyPI 上另有多 linux / macOS 轮子，所以 `pip install -r` 在别的系统上也不会因此失败。
拖 `.raw` 进来就能直接解析，页面不弹任何额外安装提示。

只有直读失败时才会退回外部转换器（可选，装了才需要配）：

* [ProteoWizard](https://proteowizard.sourceforge.io/download.html) 的 `msconvert.exe`，
  装完一般在 `C:\Program Files\ProteoWizard\ProteoWizard <版本>\msconvert.exe`，会自动找到；
* 或 [ThermoRawFileParser](https://github.com/CompOmics/ThermoRawFileParser/releases)（单文件 exe）。

装到非默认位置就设环境变量 `GLYCO_MSCONVERT` / `GLYCO_THERMO_PARSER` 指到 exe。
`python web_ms/raw_direct.py` 打印直读引擎状态，`python web_ms/raw_convert.py` 打印转换器探测结果。
两个都没有也不影响 `.mzML / .mzXML`，页面顶部只会多一条提示。

### 2.1 Python 版本

**支持 3.10 – 3.15**，已在 **3.13.14** 和 **3.15.2** 上实测通过。下限 3.10，
因为 `web/server.py` 用了 `float | None` 这类 PEP 604 注解，且该文件没有 `from __future__ import annotations`，
3.9 及以下会在 import 阶段直接 `TypeError`（3.9 已于 2025-10 EOL，不建议再用）。
`_py.bat` 的版本检查就是 `>= 3.10`，与上面一致。

高版本上唯一的坑是 **`pynumpress`**：最新版 0.1.5 只发布到 `cp314` 的 wheel
（cp311/312/313/314/314t），**没有 cp315**，装它会退化为源码编译并因缺 MSVC Build Tools 而失败，
连带整条 `pip install -r` 报错。`requirements.txt` 里已加版本标记绕过：

```
pynumpress==0.1.5; python_version < "3.15"
```

所以在 3.15+ 上 `pynumpress` 会被静默跳过。它只是**可选加速器**：仅「MS-Numpress 压缩」的 mzML
需要它，常规 no-compression / zlib 压缩的 mzML 由 pyteomics 自己解析，不受影响。

3.15.0 上的实测结果（全部通过）：

| 项目 | 结果 |
|---|---|
| `pip install -r web/requirements.txt` | exit 0，pynumpress 按标记跳过，其余全装 |
| 启动 + `/healthz` | `version 1.0 / compounds 43 / spectra 167` |
| MS2 检索（1-Kestose 示例） | Top-1 1-Kestose，score 1.000，10/10 命中 |
| MS1 检索 / `/api/template.xlsx` | 正常，模板 6400 B |
| Excel 导入（二糖源表） | 26 谱块、峰与条件回显正常 |
| mzML 导入 `/api/import_run` | 2 扫描、选中 scan=2、5 峰、归一化正确 |
| `db/build_glyco_db.py` 重建库 | 43 化合物 / 167 谱 / 1549 峰 / 9 问题，与现库一致 |

> 高版本上没有发现需要改代码的地方：3.15 未移除本项目用到的任何 API，
> FastAPI 0.150 / Starlette 1.10 / Pydantic 2.14 都有 cp315 wheel，numpy 2.5.5 也有。

若在 3.15 上需要 `yaml`，注意 PyYAML 6.0.3 没有 cp315 wheel，需用其纯 Python 实现
（`lib/yaml` 直接铺进 site-packages）。

### 环境变量

| 变量 | 默认 | 说明 |
|---|---|---|
| `GLYCO_HOST` / `GLYCO_PORT` | `127.0.0.1` / `8765` | 要让局域网访问设 `0.0.0.0`（同时放行防火墙） |
| `GLYCO_PY` | 空（自动探测） | 指定用哪个 Python 解释器：设成 `python.exe` 全路径。多版本共存或想临时切回 venv 时用 |
| `GLYCO_DB` | `../db/glyco_ms.sqlite`（相对 `web/`） | 库放别处时指定 |
| `GLYCO_BASIC_AUTH` | 空（不认证） | 形如 `user:pass`；**公网必须设**，`/healthz` 始终放行 |
| `GLYCO_MSCONVERT` | 空（自动找） | `msconvert.exe` 的完整路径（**只在直读失败的后备路径用**） |
| `GLYCO_THERMO_PARSER` | 空（自动找） | `ThermoRawFileParser.exe` 的完整路径（msconvert 找不到时用它） |
| `GLYCO_RAW_CACHE` | `<项目目录>\_cache\raw` | `.raw` 上传暂存 + 后备转换缓存（**放在程序里，不写 C 盘**）；直读路径只用暂存，不产生缓存 |

---

## 三、操作

### 1. 样品比对（主功能）

三种输入来源共用一个「开始比对」按钮和前体/容差参数：

| 来源 | 支持 | 说明 |
|---|---|---|
| **① MS1 谱** | 1 个文件，可选 | 只用于共有峰粗筛；不给就用 MS2 共识谱做粗筛。Excel / CSV / mzML / mzXML / RAW |
| **② MS2 谱** | **最多 12 个**，可混选 | 选 1 个走单文件流程（带「谱块」选择器）；选多个先按前体分组：同前体的一组归并成共识谱，前体各异的**逐组独立比对**（见下）。合计 ≤512 MB |
| **③ 粘贴峰列表** | 文本 | 每行 `m/z 强度`，适合从论文/仪器软件里抠出来的数据；前体在粘贴框下面单独填 |

两个页签都是「① MS1 + ② MS2」的双槽结构，区别只在认的文件类型：

* **Excel / CSV 文件**：两个槽都能放 `.xlsx/.xlsm/.csv/.txt/.tsv`，也能放 mzML（混选，例如 Excel 的 MS2 配 mzML 的 MS1）。
* **mzML / mzXML / RAW**：同样的双槽，只收谱图文件。选完文件**自动解析扫描并直接比对**，不用点按钮；
  下方「扫描选择」表按文件列出下拉框（`scan=N · MSx · 前体`），换一条扫描即重新比对；
  MS1 槽默认取 MS1 扫描里 TIC 最大的那条。`.raw` 由内置的 OpenTFRaw 就地解析（见第四节）。

**前体只按文件给，没有「全局前体」（v1.0 后续改）**：MS2 文件列表里按 `①②③…` 逐文件展开，
文件名下面就是该文件的前体 m/z 输入框，**编号与提交顺序、扫描表里的行一一对应**。两个页签完全一致。
比对完会把该文件实际用到的前体回填进去（只填空值，不覆盖手填；回填值只显示、不作为人工指定提交）。
参数区只留「前体窗口 ±Da」「碎片容差 ±Da」两项——原先那个「前体 m/z（通用）」已经去掉，
因为它会被上一轮自动回填的值占住，再换文件时反而盖掉各文件自己识别出来的前体（表现为「识别不出来」）。

> 粘贴峰列表没有文件可挂，所以它自己在文本框下面带一格前体（留空就只做 MS1 共有峰粗筛）。

比对流程：MS1 共有峰粗筛 → MS2 碎片贪心配对余弦排名 → 点结果行叠加库谱图。
前体留空时自动从谱块标题、前体行、sheet 名、mzML precursor 推断；
比对后会把识别到的前体回填到**该文件那一格**（只填空值，不覆盖手填），且**回填值不会在下一轮被当成人工指定**——
换扫描时仍然以该扫描自己的前体为准。

**多文件归并规则**（`web/consensus.py`）：先按前体分组（见下），**同一组内**每文件取一条谱 →
按碎片容差单链聚类 → 簇内取最强点 → 强度取均值（缺失记 0）→ 只留出现于 ≥50% 重复的峰 → 截断 top 200。
再对每个文件单独跑一次 Top-1，输出一致性判定：

`confident`（一致且领先）/ `ambiguous`（与第二名差 <0.05，附诊断峰命中数作倾向性依据）/
`conflict`（重复之间不一致）/ `weak`（余弦太低）/ `none`（只给了 MS1）/ `multi`（一批文件前体各异，见下）。

> 实测：3 次重复（各带 12% 随机漏峰 + 4 个噪声峰）单份余弦 0.878–0.957，
> 3 份合并后升到 **0.996**——重复提高的是**稳定性**，不会凭空造出化学上不存在的区分度。

#### 一批 MS2 前体各不相同 → 按前体分组，逐组独立比对

「多文件 = 同一样品重复测量」只在**前体一致**时成立。真实测样里更常见的是**同一样品的一串 MS2**：
做糖的 DART 原位甲基化，会按 468 / 514 / 556 / 614 / 718 / 788 / 874 / 890 / 992 这样一个个前体分别打 MS2。
这种批次的每个文件都是**独立的化合物**，把 9 条硬凑成一条共识谱等于把 9 个前体平均掉，结果只能对上一个。

所以提交多个 MS2 时先做前体分组（`_prec_groups`，按「前体窗口 ±Da」判同组，前体未知的各成一组）：

* **只有 1 组** → 走原来的重复测量流程，出共识谱 + 投票一致性（`mode: "single"`）。
* **≥2 组** → `mode: "multi"`：每组**各自**归并共识谱、各自跑 Top-1，**每个文件都进流程、没有文件被剔除**；
  另外仍对每份谱用**它自己的前体**单独比一次，放进 `files[].top1`。
* 结果区上方给一排**前体小按钮**（`#grpChips`，形如 `468.28` `514.32 ×2`）：**点一下就切到该组**，
  下方的 MS2 命中列表与叠加谱图全部换成那一组；多份谱归并成一组时按钮后面带 `×N`。
  按钮的 `title` 里有组号 / 文件数 / 峰数 / 该组 Top-1。只有 1 组时这排按钮不出现。
* 总判定用 `level: "multi"`，headline 形如「9 个 MS2 文件分属 9 个前体，已逐个独立比对；各前体 Top-1 不一致（5 个候选），需逐个核对」。
  `agree` 只在**所有组 Top-1 都相同**时才为 `true`。

> **结果区只保留三块**：`余弦匹配`、`MS1 共有峰粗筛`、`叠加谱图`。
> 原先「解析结果」卡里的五张表（按前体分组、参与比对的 MS2 文件、来源与解析信息、Excel 页签、峰表）
> 以及顶部的判定横幅、实验条件胶囊标签**已全部从前端撤掉**；没有提示时整条状态带连占位都不占。
> 这些数据仍完整保留在接口返回里（`groups` / `files` / `verdict` / `conditions` / `peaks`），
> 脚本或命令行仍可取用，只是不再占版面。
>
> **整体判定（批级）**：结果面板顶部、前体按钮之前有一颗胶囊，形如
> `整体判定 Arabinan 阿拉伯聚糖 100%`——把所有 MS2 前体组的 Top-1 汇总，
> 得票的物质就是「这个样品是什么」，百分比是它占的**加权份额**：
> 每组的票按该组 Top-1 的整体分加权（整体分 = 余弦 × (0.8 + 0.2 × 诊断峰命中率)）。
> 所以 6 个前体全指向 Arabinan 就是 100%；9 组里只有 3 组指向 Amylose 就是 47%。
> 单文件没有「批」可比，百分比直接取那条谱的整体分。鼠标停在胶囊上有 `n/N 个前体指向它` 的说明。
>
> 版式是左右两栏：> 版式是左右两栏：**左栏 MS2 命中名单**（通常最长），**右栏上 MS1 粗筛、下叠加谱图**，
> 把屏幕右侧原本空着的地方用掉；谱图画布按显示宽度 × DPR 重设，挪到窄栏后坐标轴文字不会再被压小。
> 输入区同样是左右两张卡：左边放文件与逐文件前体，右边放检索参数、实验条件与操作按钮。
> 页面容器宽度 1600 px，宽屏时逐文件前体列表自动排两列。

> 用 `多糖数据库原始数据/amylose MS2/` 那 9 个真实 `.raw` 验过：9 文件全部 `used: true`，9 组各有一组 Top-1
> （468.28→Amylose 0.990、514.32→Glycogen 0.784、874.47→Amylose 0.989 …），不再出现「只用了其中一个」。

### 1.1 实验条件（记录用，不参与打分）

参数输入框下方是七个下拉：离子源 / 质谱分析器 / 实验方法 / 甲基化试剂 / 工作模式 / 工作气 / 温度，
默认 **DART · Orbitrap · Methylation · TMAH · Positive · He · 400 °C**（即建库条件）。
值随请求提交（`conditions`，JSON 字符串），跟着结果一起落进返回 JSON，便于日后溯源；
前端不再把它回显成标签（结果区只留三块），要看就在返回体或日志里取。
**不进入打分**，改它不会改变余弦分数。

选了「负离子」或「非甲基化」时，结果区会多出一条提示（库谱全部为正离子 + TMAH 甲基化，
碎片 m/z 可能整体偏移），提醒结论仅供参考。「恢复默认」按钮一键回到建库条件。

> **v1.0 起只保留「样品谱图比对」一个页面**：原先的「谱库浏览」「数据概览」两个页签连同导航、页脚栏目一起移除，
> 界面上的说明性小字也一并删掉，正文与表格字号上调。后端对应的 `/api/compounds`、`/api/spectrum/{sid}`、
> `/api/clusters`、`/api/summary` 接口仍然可用（命令行/脚本可直接调），只是前端不再展示。

---

## 四、导入规则（要点）

### 数据库结构（v2）

`build_glyco_db.py v2` 在原有三层之外补了四个派生项，重建即可复现（`meta.schema_version = 2`）：

| 派生项 | 含义 / 为什么加 |
|---|---|
| `spectrum.quality` | `ok` / `no_intensity` / `sparse` / `empty`。**二糖库源表整列 `relative intensity` 是空的**（115 个峰），读库时若把 NULL 当 1.0，整条谱归一化后每个峰都等于 100——等强度平谱，余弦只反映峰数不反映强度。现在把它变成可查询的事实，服务端据此降权。 |
| `spectrum.precursor_nominal` | `round(precursor_mz, 2)`。同名义前体（514.3210 / 514.3212 / 514.3227…）聚合、前体分组、建索引用。 |
| `peak.diag_num_mz / diag_den_mz / diag_value` | 源表「诊断离子比值」是自由文本（`482.2861:276.1807≈5:1`、`672.3798>686.3909`、`468.28/441.23 > 2`），原来只能当字符串展示；现在解析成两条碎片 m/z + 比值，共 10 行有 m/z 对、4 行带比值。 |
| `v_precursor_coverage` | 每个前体在库里有几条谱、属于哪些化合物。回答「这个前体库里有谱吗」。 |

索引加了 `idx_spec_prec(level, precursor_mz)` 与 `idx_spec_quality`——检索固定走「先按 level 过滤、再筛前体窗口」。

> 体检：`python db/diagnose_db.py --rebuild --md`（`--rebuild` 会把 Excel 重灌一份到临时库逐表比对，确认没有漂移）。
> 现在的结果是 43 化合物 / 167 谱 / 1549 峰，与重建完全一致，11 条结论里 4 条高优先级，见 `db/diagnose_report.md`。

**Excel / CSV**

* **两列就够，表头不必须**。找不到标题时遍历所有列组合打分，选「m/z 在 5–20000、强度 ≥0」命中最多的一对列
  （优先连续段长、相邻列、m/z 均值更大，所以「强度在前」也能纠正）；允许空行、说明行穿插，单峰也能读。
  只有一列数字时按 m/z 解析、强度记 100。
* **一个文件可含多条谱**，按谱块拆分，覆盖三类版式：纵向重复表头（每块前有 `MS/MS (468.2802)`）、
  横向并列区段（一行里并排多个标题）、按化合物名分段。拆出的谱块在「谱块」列表里逐条切换。
* 数值宽松：`718.4222`、`718.4222 Da`、`1.23E+02`、`1,126.62`、`100 %` 都认；
  `C32H62NO15` 这种离子式整格不认（避免把 32 当成质量数）。
* **轮廓（profile）原始数据可直接传**：m/z 间隔中位数 < 0.01 时判为轮廓，自动质心化
  （同簇取局部最高点、相邻 3 点强度加权），保留 ≥1% 基峰、最多 300 个。
* 强度按该谱基峰归一到 100；离子式保留为备注；`.xls` 不支持（另存为 `.xlsx`）；
  单文件 ≤10 MB、峰 ≤20000。

**mzML / mzXML**

* 支持 zlib 压缩、32/64-bit、network 字节序，≤512 MB（`.raw` 直读放宽到 1.5 GB）。
* 两遍读取：第一遍只收扫描元数据选扫描，第二遍只取选中扫描的峰。
* 自动选扫描优先级：显式 `scan` > 前体窗口内 TIC 最大的 MS2 > TIC 最大的 MS2 > TIC 最大的 MS1。
  **显式给了 `scan` 就不再按 level 过滤**——把一条 MS2 扫描放进 MS1 槽也照样读。
* profile 自动简单质心化并在 warning 里建议先做 peakPicking；峰取 top 200。

**Thermo .raw**

* **默认直读，不走转换**：`opentfraw` 在进程内解二进制，直接拿到每条扫描的元数据与 `(m/z, 强度)` 数组，
  输出结构与 mzML 那条路径完全同构（同样有 `scans / chosen / peaks / warnings`），所以下游比对代码一行没改。
  装依赖时就有了，不需要 ProteoWizard、不需要 .NET、不额外写一份几百 MB 的 mzML。
* 扫描列表来自 `scan_table()`（只读元数据，很快）；前 200 条额外补「峰数」列，够页面下拉用。
  换扫描时只解那一条，不会重读整个文件。
* **覆盖范围**（OpenTFRaw 官方口径）：格式版本 8–66，即 LCQ Classic ～ Orbitrap Astral、现代 TSQ。
  **不支持** GC-Orbitrap、Orbitrap ID-X、Exactive、TSQ Quantis / Endura / Fortis、单四极杆，
  以及非 MS 控制器（UV / PDA）的数据。
* 已知偏差：官方语料 291 个文件里 34 个的扫描元数据（MS level / 极性 / 分析器 / 前体）会读错，
  集中在 Orbitrap Fusion Lumos；**峰的 m/z 与强度不受影响**。遇到这种情况用扫描下拉手动切一条即可。
* 纯 profile（未做 peakPicking）的文件也能读：质心峰为空时自动退回轮廓数组再就地质心化，
  warning 里会提示先做 peakPicking。
* **直读失败才退回转换**：`RawParseFailed` 且本机探测到 msconvert / ThermoRawFileParser 时，
  后端自动转成 mzML（`peakPicking true 1-` + zlib）再解析，响应里带 `engine: "msconvert"` 和 `convert` 信息；
  两者都没有就返回 503 并给出安装指引，`.mzML / .mzXML` 不受影响。
* 只处理**单文件 `.raw`（Thermo）**。`.d`（Bruker）、Waters 的 `.raw` 目录、`.wiff`（SCIEX）
  需要先用 msConvert 命令行转好再上传——浏览器拿不到整个目录树的稳定路径。
* 上传暂存放在 `_cache/raw/_tmp`（请求结束即删，崩溃残留在下次启动时清），
  所以大文件不会先在 C 盘落一份；后备转换的产物按内容指纹存在 `_cache/raw/<指纹>.mzML`，同一文件只转一次。

**所有导入都是只读比对**：不写数据库，刷新即忘。页面上「下载 Excel 模板」给出两列模板（`GET /api/template.xlsx`）。
比对出结果后，参数卡右下角的 **Export report / 导出报告** 可把当前这一组结果导出为 Excel 或 PDF
（语言跟随界面；PDF 由 `web/report.py` 用 reportlab 排版，Excel 用 openpyxl）。

---

## 五、API

| 方法 | 路径 | 关键参数 |
|---|---|---|
| GET | `/` | 单页前端 |
| GET | `/healthz` | 探活（不受认证限制） |
| GET | `/api/summary`、`/api/compounds`、`/api/clusters` | — |
| GET | `/api/spectrum/{sid}` | 单条谱 + 全部峰 |
| GET | `/api/example/ms2_kestose`、`/api/example/ms1_amylose` | 一键填示例 |
| GET | `/api/template.xlsx` | 峰表模板 |
| GET | `/api/raw_status` | `.raw` 探针：`available, engine, hint, opentfraw{installed, version, error}, tool, path, cache_dir, cache_in_project, cache_bytes, work_dir, fallback_note, n_cached`；`?force=1` 重新探测 |
| POST | `/api/search_ms2` | `precursor_mz, peaks[], prec_tol, frag_tol, top_n` |
| POST | `/api/search_ms1` | `peaks[], peak_tol, top_n` |
| POST | `/api/import_excel` | `file` + 可选 `block, precursor_mz, frag_tol, prec_tol, conditions` → 解析结果 + `blocks` |
| POST | `/api/import_batch` | `ms2_files`（≤12）+ `ms1_file` + 可选 `ms1_scan, ms2_scans, ms2_precursors, precursor_mz, frag_tol, prec_tol, min_support, top_n, conditions` → `mode` `groups` `consensus` `verdict` `agreement` `files` `ms1_*` |
| POST | `/api/import_run` | `file`（mzML/mzXML/.raw）+ 可选 `scan, level, precursor_mz, top_n, min_intensity, conditions` → `scans` `scan_used` `chosen` `peaks` `engine` |
| POST | `/api/scan_list` | `files[]`（mzML/mzXML/.raw）→ 每个文件的 `scans`（≤500 条）、`chosen`、`level`、`precursor`、`engine`、`convert` |
| POST | `/api/report` | JSON：`format`（`xlsx`/`pdf`）`lang`（`zh`/`en`）`meta` `conditions` `verdict` `ms2[]` `ms1[]` → 文件流（`Content-Disposition` 带 `glyco_report_日期_时间.扩展名`） |

`ms2_scans` 是 JSON 数组，按 `ms2_files` 的顺序对齐，元素为空表示自动挑（页面上的扫描下拉框用它）；
`ms1_scan` 是单个扫描 id。`.raw` 在两个接口里都走同一条解析入口：
默认 `engine: "opentfraw"` 直读；退回转换器时 `engine: "msconvert"` 并多一个 `convert` 字段。

`ms2_precursors` 同样是逐文件对齐的 JSON 数组（元素为 `null` 或空 = 该文件按自动识别），
对应页面 MS2 列表里每个文件下面那一格：填了就以它为该文件的最终前体——
既用于挑扫描（mzML）或挑谱块（Excel），也用于共识谱的前体分组，人工值不会再被自动结果盖掉。
只传一两个元素也行，缺的按 `null` 补齐；垃圾值自动降级为「没填」。
`precursor_mz` 保留为**兜底**（逐文件没填时才用），页面已经不再发送它，脚本调用仍可用。

`import_batch` 返回的 `mode` 表示这条结果怎么来的：

* `"single"` — 只有一组前体：`consensus` 是归并后的共识谱，`precursor_used` 是那条共识前体，`groups` 为**空数组**（这一条分支不需要分组切换）。
* `"multi"` — 一批文件前体各异：`groups` 有 N 项，每项含 `group_no, precursor, n_files, n_used, n_peaks, peaks, top1, top1_score, margin, ms2, files`；
  `verdict.level = "multi"`、`agree` 表示所有组 Top-1 是否相同；**`precursor_used` 为 `null`**（没有单一前体可报），
  顶层 `peaks` 取第一组（前端点前体小按钮切组时用的是 `groups[i].peaks`）。
* `files[]` 每一项都有 `file, size_bytes, n_peaks, precursor, chosen, engine, used, group_no, top1, top1_score`。
  多前体时 `group_no` 指它属于第几组，`used` 恒为 `true`（不再有文件被投票剔除）。

`size_bytes` 是这批文件的实际字节数（`.raw` 也计入；512 MB 额度只约束 mzML/Excel，`.raw` 不占额度）。

检索结果里每条 hit 带 `quality`（`ok` / `no_intensity` / `sparse`），`no_intensity` 的分数已经乘过 0.85；
`ms2.query.n_candidates` 是「该前体在库内参与排名的谱条数」——页面「比对模式」那行显示的「该前体在库内共 N 条谱参与排名」就是它。
`n_candidates` 很小或最高余弦很低时，说明该前体在库里本来就没多少可比对象，别把 Top-1 当结论。

`conditions` 是实验条件的 JSON 字符串（如 `{"ion_source":"DART","work_mode":"Positive"}`），
服务端只收已知字段并原样回显到 `conditions`，不传即视为空。

实测耗时：页面 60–110 ms，检索 3–27 ms，Excel 导入 7–30 ms，mzML 导入 12–34 ms（首次解析要预热 PSI-MS 词表约 1 s，已在启动时做）；
`.raw` 直读与 mzML 同量级（元数据那一遍比 pyteomics 快，峰数要多解一遍扫描）；
只有退回 msconvert 时才另加一次转换（取决于文件大小和转换器，通常几十秒到十几分钟）。

---

## 六、已知问题

**影响结论可信度**

1. ~~**MS1 打分公式基本失效**~~ → **已改**。原来 `score = 命中数 / 查询峰数` 只惩罚查询端：用自身 MS 谱回查时
   最多 **11 个化合物并列满分**，并列按名称字母序，等于随机。现在默认对称指标 `2m/(nq+nl)`，
   最坏并列降到 **4 个**；真实语料 10 个 MS1 文件的 Top-1 从 3/10 提到 **4/10**、Top-3 从 5/10 提到 **6/10**。
   设 `GLYCO_MS1_LEGACY=1` 可退回旧公式对照。剩下的并列不是公式问题——库里 MS 谱中位只有 8 个峰，证据本来就薄。
2. **同前体异构体靠余弦分不开，诊断离子没参与打分**。前体 514.32 挤了 **14 个化合物**、718.42 挤了 13 个、468.28 有 9 个（簇内最大余弦 0.979）。
   库里 360 个诊断峰目前只在结果表里
   显示命中数，**不参与排序**。建议加规则打分（余弦 + 诊断离子命中 − 应有诊断离子缺失），
   同簇差 <0.05 时输出「不可区分组」而不是硬给 Top-1（`verdict` 的 `ambiguous` 已覆盖一半）。
3. **强度未开方**。直接线性强度做点积，一个基峰就能主导余弦；标准做法是 `sqrt(rel_intensity)` 后内积。
   离线在 59 个真实 MS2 文件上试过，开方对 Top-1/Top-3 都没有影响，所以暂未改。
4. ~~**稀疏谱与长谱同权**~~ → **部分已处理**。新增 `spectrum.quality`：`no_intensity`（二糖库那 26 条）打分乘 0.85，
   实测把 514.32 那条 dextran 查询从「Turanose 0.061 第一」纠正回「Dextran 20K 0.061 第一」，
   全语料 Top-1 44/59 → **45/59**。`sparse`（≤2 峰）只标记不降权——离线试过剔除，反而掉分。
5. **结构化字段大面积为空**：`diag_ratio` 只有 10/1549 有值、`compound_class` 32/43 为空、`ion_form` 269 个峰为空。
   已核对源表，**不是导入丢的**：类别只有寡糖那两本的「三糖」区段记了 Reducing/Non-reducing，其余三本没有这一列；
   诊断比值源表总共十来条，写法还乱（`A:B≈5:1` / `A>B` / `A/B > 2`），已解析成数值列备用。
6. **无法离线评估准确率** → 已补**真实语料回放**（`tools/validate_corpus.py`）：8 个样品 59 个 MS2 文件
   Top-1 **45/59（76%）**、Top-3 **56/59（95%）**。未命中的 14 个里，11 个是「同分异构体排第 2/3」，
   3 个是库里确实没有该化合物该前体的谱（Amylose@556.33 / Amylose@614.34 / Xylan@526.32），
   明细见 `db/validation_report_v2.md`。

**影响可用性**

7. 导入结果不落库、无历史——导出的报告只覆盖「当前这一组」，翻页/换组/清空即丢，没法回看上一次比对。
8. mzML 切换扫描要重新上传并解析整个文件（`.raw` 直读也得上传，只是重新解的是单条扫描）；大文件全量读进内存（512 MB × 2 worker 能打满 2G 机器）；无进度条。
9. `GET /api/template.xlsx` 每次都用 openpyxl 重新生成（约 390 ms），启动时缓存即可降到 2 ms；`/api/summary` 每次新建连接。
10. 无登录/权限/审计；无分页与虚拟滚动；无批量队列。
11. **`.raw` 直读有型号盲区**：OpenTFRaw 覆盖格式版本 8–66，但 GC-Orbitrap、Orbitrap ID-X、Exactive、
    TSQ Quantis / Endura / Fortis、单四极杆读不了，只能退回 msconvert；另有一批文件（官方语料 34/291）
    的扫描元数据会读错（MS level / 前体），需人工在扫描下拉里切一条；
    解析是同步的（一次请求内读完），大文件会让页面一直转圈、没有进度条；
    后备转换缓存（`_cache/raw`）只按「最近 8 个 / 共 8 GB」淘汰、不看时间。
    Bruker `.d`、Waters `.raw` 目录、SCIEX `.wiff` 仍要命令行先转。

**数据侧**：9 条导入问题（6 条「有标注但缺 m/z」的离子式被跳过、1 条源表缺名已按前体归并、
1 条区段无表头按上块推断、1 条前体靠推断）；3 个化合物没有 MS2 谱。明细见 `db/import_issues.csv`。

**二糖库缺相对强度（2026-11-19 入库时发现）**：`20261109二糖数据库.xlsx` 的 `relative intensity`
一列整列为空，115 个峰全部没有强度值。入库时按 `1.0` 等权处理（`server.py` 的 null → 1.0 兜底），
余弦退化成「峰集合重叠度」：
* MS2 仍能区分同分异构体——用 Kojibiose 的 6 个峰查询，Kojibiose 1.000（6/6）vs Sophorose 0.833（5/6）；
* 但 MS1 粗筛会并列：Kojibiose 与 Sophorose 的 MS 峰完全相同，两条都是 1.000；
* 分数不再反映碎片丰度，不能用于相对定量或阈值判定。

修法：在源表补齐 `relative intensity` 后重跑 `python db/build_glyco_db.py`，无需改代码；
在补数据之前，二糖结果只作候选排序，不要写进结论。

---

## 七、常见坑

| 现象 | 原因 / 处理 |
|---|---|
| 页面能开，点比对报 `Failed to fetch` | 服务没启动或端口不对；先访问 `/healthz` |
| 上传 mzML 报 503 | 没装 `pyteomics` / `psims`，重跑 `目标机首次安装.bat` |
| 上传 `.raw` 报 503「没有可用的 .raw 解析器」 | 本机没装上 `opentfraw`：`pip install opentfraw`（已写进 `requirements.txt`），或重跑 `目标机首次安装.bat`；装完点页面上的「重新检测」 |
| 上传 `.raw` 报 400 / 解析失败 | 多半是 OpenTFRaw 不支持的型号（GC-Orbitrap、Orbitrap ID-X、Exactive、TSQ Quantis/Endura/Fortis、单四极杆）或文件损坏/被加密。装 ProteoWizard 后重试会走 msconvert 后备；命令行跑 `msconvert sample.raw --mzML` 可定位 |
| `.raw` 读出来的 MS level / 前体不对 | OpenTFRaw 已知偏差（34/291 个样本），峰本身没问题：在扫描下拉里手动选正确的扫描即可 |
| 同一个 `.raw` 再次上传还要等 | 直读不落缓存，每次上传都重新解；只有走 msconvert 后备时才有指纹缓存（文件名 + 大小 + 头尾 4 MB） |
| 缓存把项目盘塞满 | 只有后备转换会产生缓存：`_cache/raw` 只留最近 8 个 / 8 GB，超了自动删旧的；也可以直接删掉整个 `_cache` 目录（下次重转） |
| 项目盘只读、`_cache` 建不出来 | 会自动退回 `%TEMP%\glyco_raw_cache`，`GET /api/raw_status` 的 `fallback_note` 会写明原因 |
| `.raw` 超过 1.5 GB | 先用 msconvert 命令行转成 mzML 再上传（页面单文件上限 1.5 GB） |
| 拖进来的是 `.d` / Waters `.raw` 目录 | 浏览器传不了目录树，先用 msconvert 转成 `.mzML` 再上传 |
| 上传 `.xls` 读不到 | 只支持 `.xlsx/.xlsm/.csv`，先另存为 `.xlsx` |
| 以前那个「前体 m/z」输入框找不到了 | 已移除（v1.0 后续改）。前体改成按文件给：MS2 每个文件下方一格；「粘贴峰列表」的在文本框下面。旧版留着上一轮的自动回填值，换文件时会把识别结果盖掉 |
| 单个文件填了前体，峰看着不对 | Excel 文件里没有前体相近的谱块时会退用「第一块有前体的谱」，而显示的前体仍是你填的值；到「谱块」列表点正确的那块即可。mzML 没有对应扫描时同样退回 TIC 最大的那条 |
| 填了前体但两个文件仍没合并成共识谱 | 各文件前体相差超过「前体窗口 ±Da」时**不再剔除文件**，而是拆成两组分别比对（库匹配面板上方会出现一排前体小按钮，点一下切组）。真要合并成一条共识谱，把窗口调大或确认它们确实是同一样品 |
| 一批 MS2 只出一个结果 | 现在不会了：前体各异时按前体分组、每组各出一份结果，点那排前体小按钮切换。若还看到「每条谱前体相同」的提示，说明这批文件的前体确实落在同一窗口内，走的是共识谱流程 |
| 看不到解析过程 / 峰表 / 实验条件回显了 | 是有意去掉的：结果区只留「余弦匹配」「MS1 共有峰粗筛」「叠加谱图」三块。这些数据仍在接口返回里（`files`/`groups`/`peaks`/`conditions`），需要时用接口取 |
| MS1 只给一个 43 MB 的 `.raw`，结果分数都很低（0.1x） | 「仅 MS1」只有共有峰粗筛，库里 MS1 谱中位才 8 个峰，对称指标下分数天然低。要给 MS2 谱才能定结构 |
| 在「Excel / CSV 文件」页签只放**一个** `.raw` / mzML，报「不支持的文件类型」 | 已修（v1.2）：这个页签原来一律走 `import_excel`，谱图文件会被当表格读。现在后端识别到 `.raw/.mzML/.mzXML` 会转交同一条 MS 解析链路 |
| 批量跑很多文件时服务突然没了 | 已修（v1.2）：请求收尾的临时目录清理用 `shutil.rmtree(ignore_errors=True)`，而某些环境的删除钩子抛的是 `SystemExit`（`ignore_errors` 拦不住），一次清理失败就能带走整个 uvicorn。现在统一走 `_drop_tmp()`，清理失败只留垃圾不报错 |
| 只读到几个峰 | 文件是多谱块版式，在「谱块」列表里切换；或表头之前有说明行导致选错列，看页面 warning |
| `Address already in use` | 8765 被占：`netstat -ano \| findstr 8765` → `taskkill /PID xxx /F` |
| 装了 Python，`启动.bat` 却报「没找到」 | 版本不够（低于 3.10）或 PATH 里没有它。先用 `py -3 -V` 看版本；够新还报错就设 `GLYCO_PY` 指到 `python.exe` 全路径。3.9 及更早不支持（`float \| None` 注解） |
| 包内安装器跑了但没成 | 安装器返回码会打在屏幕上：`3010` 需要重启再试，`1638` 说明这台机器已装过同版本（正常，可忽略），其他码多半是组策略/安全软件拦下。手动装 <https://www.python.org/downloads/windows/> 的 3.15 版本，第一页勾 「Add python.exe to PATH」 |
| 双击 `启动.bat` 一闪就没了 | 窗口里 `pause` 只在有错误时留窗口；如果还是闪退，右键「以管理员身份运行」或在 cmd 里执行 `启动.bat` 看具体报错 |
| 依赖装好了，另一个项目跑不起来了 | 本项目不建 venv，依赖装在系统 Python 里，会和别的项目共用一份。用 `GLYCO_PY` 指到自建 venv 隔离，或把冲突的包装回它要的版本 |
| `pip install` 报权限错误 / `WinError 5` | 装到 `C:\Program Files` 下的 Python 需要管理员权限。`启动.bat` 会自动改用 `--user` 重试；也可右键以管理员身份运行 |
| 装依赖时卡在 `pynumpress` 编译、报 `Microsoft Visual C++ 14.0 or greater is required` | Python 3.15+ 没有对应 wheel。用当前 `requirements.txt`（已带版本标记）会自动跳过；老版本 requirements 就手工 `pip install` 其余包、不要装 pynumpress |
| 别人打不开我的地址 | 只监听 `127.0.0.1`；设 `GLYCO_HOST=0.0.0.0` + 防火墙放行 + 同网段 |
| 页面改了不生效 | 无缓存指纹，Ctrl+F5 强刷 |

---

## 八、这套东西证明了什么

* SQL 做底层完全可行：三层 schema 建好后前端要什么直接查，换 PostgreSQL 只改连接串。
* Excel 当输入层可行：表头识别 + 数值区兜底 + 前体扫描能覆盖常见版式；真正的坑在源数据本身的错列/缺名。
* 前端门槛低：单文件 HTML + canvas，无 npm/构建，视觉可对齐现有课题组官网。
* **厂商私有二进制不用再靠外部工具链**：`opentfraw` 这类 Rust + PyO3 绑定可以直接嵌进 Python 服务，
  安装体积从 ProteoWizard 的 200–400 MB 降到 **0.5 MB**，还省掉「先转 mzML 再解析」那份几百 MB 中间文件和一段同步等待。
  代价是覆盖面受库本身限制（型号/版本白名单），所以保留了 msconvert 作为后备。
* 生产化的缺口在**算法层**（上面的 1–5）而不是技术栈——现在的分数适合做「候选排序」，不适合直接下结论。
