# 源码目录（可在 VS Code 里打开、编辑）

这里是多糖鉴别平台的**完整可读源码**。程序版根目录的 `鉴别软件.exe` 是**编译打包好的成品**——
Python 源码被 PyInstaller 编译成字节码塞进了 exe，所以在 `_internal/` 里你只能看到一堆
`.pyd / .dll`，找不到能编辑的 `.py`。

> 那不是加密，是编译打包，没有"关掉加密"的开关。想读源码、改源码，用这个 `src/` 目录。

## 目录

```
src/
├── web/                  主程序
│   ├── app.py            exe 入口：起本地服务 + WebView2 独立窗口
│   ├── server.py         FastAPI 服务、检索算法、全部接口
│   ├── launch.py         浏览器版入口（自动挑端口 + 自动开浏览器）
│   ├── report.py         导出 Excel / PDF 报告
│   ├── consensus.py      多谱归并、一致性判定
│   ├── excel_import.py   Excel / CSV 峰表解析
│   ├── selfdeps.py       缺包时自动补装
│   ├── index.html        整个前端（单页，内联 CSS/JS）
│   ├── requirements.txt  依赖清单
│   ├── app.ico           exe 图标
│   └── README.md         完整技术文档（含打包命令、FAQ）
└── web_ms/               谱图解析
    ├── ms_import.py      mzML / mzXML 解析
    ├── raw_direct.py     Thermo .raw 直读（opentfraw）
    └── raw_convert.py    .raw 后备转换（msconvert）
```

## 改了之后怎么生效

**改 `src/` 里的文件，不会自动改变 `鉴别软件.exe` 的行为**——exe 用的是它自己编译进去的那份。
两条路：

### 方式一：改完直接跑源码验证（不用重新打包）

```bat
python -m pip install -r src\web\requirements.txt
src\运行源码.bat
```

`运行源码.bat` 会用你本机的 Python 跑 `src/` 里的代码，谱库指向程序版根目录的 `db/glyco_ms.sqlite`，
并自动打开浏览器。**你刚改的代码立刻生效**。这是开发调试的方式。

### 方式二：把改动打进 exe（发布用）

确认改对了之后，用 PyInstaller 重新打包，新的 exe 才会带上你的改动。
完整打包命令见 `src/web/README.md` 的「打包」一节（`--add-data`、`--collect-submodules` 等参数一个都不能少）。

## 一句话总结

- **想用软件**：双击根目录的 `鉴别软件.exe`，不用管源码。
- **想读/改源码**：在 VS Code 里编辑 `src/` 下的 `.py`。
- **改完想试**：跑 `src\运行源码.bat`。
- **改完想发布**：重新打包 exe。
