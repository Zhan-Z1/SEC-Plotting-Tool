#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
build_exe.py — 把 SEC 出图工具打包成单文件 exe
================================================

用法（推荐：干净环境打包，体积小一半以上）：

    # 1) 建一个干净 venv（只需做一次）
    python -m venv .venv-pack
    .venv-pack\\Scripts\\python.exe -m pip install ^
        -r requirements.txt pyinstaller

    # 2) 用那个 venv 的 python 跑本脚本
    .venv-pack\\Scripts\\python.exe build_exe.py

产出：`dist/SEC_Plotting_Tool.exe`，单文件，拷到任何 Windows 10/11 x64 上
双击就能用，不需要装 Python、不需要联网。

**为什么非要用干净 venv**：在装了大量第三方包的主环境里打包，
PyInstaller 会顺着依赖链把 cv2 / botocore / panel / bokeh / llvmlite 等全拖进来，
exe 从 ~50 MB 涨到 300+ MB。本脚本只需 requirements.txt 里那几个包。

**不再需要 scipy**：双高斯分解用自实现的 LM（`lmfit_self.py`），
省略 scipy 省下 ~24 MB。

出问题时的排查顺序：
1. 双击 exe 闪退 → 临时把 --windowed 去掉，用控制台版看报错
2. 拖拽没反应 → 确认 tkdnd 是否被打进去（运行目录里应有 tkinterdnd2/tkdnd/）
3. 中文变方框 → 目标机器缺「微软雅黑」，Win10+ 一般都有
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
NAME = "SEC_Plotting_Tool"
AUTHOR = "ZHAN"

# 版本号只从 sec_plot.py 取，避免两处不一致
try:
    sys.path.insert(0, HERE)
    from sec_plot import APP_VER as VERSION
except Exception:
    VERSION = "1.1.0"

# 只允许这些顶层包进包，其余一律显式排除——不这么干体积会失控
# 注意：scipy 已不在列表里。双高斯拟合改成自实现的 LM（lmfit_self.py），
# 数值等价性由 bench_fit.py 验证过（判据是残差平方和，不是参数差），
# 去掉 scipy 让 exe 从 70 MB 降到约 46 MB。
NEEDED = {"numpy", "matplotlib", "openpyxl", "PIL", "tkinterdnd2",
          "mpl_toolkits", "dateutil", "cycler", "kiwisolver", "pyparsing",
          "fontTools", "contourpy", "packaging", "six", "et_xmlfile"}

EXCLUDE = [
    # 科学计算/绘图生态里用不到的大块
    "cv2", "sklearn", "skimage", "pandas", "pyarrow", "statsmodels",
    "bokeh", "panel", "plotly", "altair", "holoviews", "hvplot",
    "llvmlite", "numba", "astropy", "h5py", "tables", "numexpr",
    "shapely", "geopandas", "fiona", "rasterio", "pyproj",
    "botocore", "boto3", "s3transfer", "paramiko", "cryptography",
    "distributed", "dask", "xarray", "netCDF4", "zarr",
    "sympy", "networkx", "pytest", "sphinx", "IPython", "jupyter",
    "notebook", "nbconvert", "nbformat", "ipykernel", "ipywidgets",
    # scipy：已用 lmfit_self 替代（占 ~24 MB，是单项最大的一块）
    "scipy",
    # GUI 框架（我们只用 tkinter）
    "PyQt5", "PyQt6", "PySide2", "PySide6", "wx",
    # 文档/预览相关（预览已改走 matplotlib 出 PNG，不再需要 PyMuPDF）
    "fitz", "pymupdf", "pymupdf4llm", "onnxruntime", "torch",
    "tensorflow", "keras",
    "pandas_datareader", "yfinance", "seaborn",
    "setuptools", "pip", "wheel", "pkg_resources",
]


def _version_file():
    """生成 PyInstaller 用的版本资源文件，让 exe 属性里能看到作者与版本。"""
    path = os.path.join(HERE, "build", "_version.txt")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    v = VERSION.split(".")
    while len(v) < 4:
        v.append("0")
    body = f"""VSVersionInfo(
  ffi=FixedFileInfo(
    filevers=({v[0]}, {v[1]}, {v[2]}, {v[3]}),
    prodvers=({v[0]}, {v[1]}, {v[2]}, {v[3]}),
    mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0,
    date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('080404b0', [
        StringStruct('CompanyName', 'ZHAN'),
        StringStruct('FileDescription', 'SEC Plotting Tool - AKTA/UNICORN 分子筛曲线出图'),
        StringStruct('FileVersion', '{VERSION}'),
        StringStruct('InternalName', '{NAME}'),
        StringStruct('LegalCopyright', 'Made by ZHAN'),
        StringStruct('OriginalFilename', '{NAME}.exe'),
        StringStruct('ProductName', 'SEC Plotting Tool'),
        StringStruct('ProductVersion', '{VERSION}'),
    ])]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(body)
    return path


def main():
    console = "--console" in sys.argv
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        sys.exit("缺 PyInstaller。先运行：python -m pip install pyinstaller")

    # 干净环境检查：装了 cv2 之类的说明八成在某个装满了包的主环境里跑
    try:
        import importlib.util as iu
        dirty = [m for m in ("cv2", "bokeh", "botocore", "sklearn", "pandas")
                 if iu.find_spec(m)]
    except Exception:
        dirty = []
    if dirty:
        print("!" * 66)
        print("警告：当前环境里有 " + ", ".join(dirty))
        print("这些包会被 PyInstaller 拖进 exe，体积可能膨胀到 300 MB 以上。")
        print("建议改用干净的 venv（见本文件顶部说明）。")
        print("!" * 66 + "\n")

    import tkinterdnd2
    dnd_dir = os.path.dirname(os.path.abspath(tkinterdnd2.__file__))
    sep = ";" if os.name == "nt" else ":"

    args = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile",
        ("--console" if console else "--windowed"),
        "--name", NAME + ("_debug" if console else ""),
        # 图标：橙色圆角 + 白色色谱峰
        "--icon", os.path.join(HERE, "icon.ico"),
        # Windows 文件属性里显示的版本与作者信息
        "--version-file", _version_file(),
        # tkinterdnd2 的 tkdnd（tcl 脚本 + dll）必须整块带上，否则别人机器上拖拽失效
        "--add-data", f"{os.path.join(dnd_dir, 'tkdnd')}{sep}tkinterdnd2/tkdnd",
        "--collect-data", "matplotlib",
        "--collect-submodules", "matplotlib.backends",
        "--hidden-import", "PIL._tkinter_finder",
        "--hidden-import", "openpyxl",
        sys.executable.replace("python.exe", "python.exe"),  # 占位，见下
    ]
    args.pop()   # 去掉占位，保持参数干净

    for m in EXCLUDE:
        args += ["--exclude-module", m]

    args.append(os.path.join(HERE, "sec_gui.py"))

    print("开始打包，干净环境下约 2–4 分钟…\n")
    r = subprocess.run(args, cwd=HERE)
    if r.returncode != 0:
        sys.exit(f"\n打包失败，返回码 {r.returncode}")

    exe = os.path.join(HERE, "dist", NAME + ".exe")
    if not os.path.exists(exe):
        sys.exit("\n打包结束但没找到 exe，检查 dist/ 目录")

    size = os.path.getsize(exe) / 1024 / 1024
    print(f"\n完成：{exe}")
    print(f"体积：{size:.1f} MB")
    if size > 120:
        print("提示：仍偏大。多半是打包环境不干净，建议用干净 venv 重来。")

    # 附一份面向使用者的说明，方便连同 exe 一起发出去。
    # 只复制用户说明。README 是英文、面向 GitHub 访客，不往 dist 里放。
    p = os.path.join(HERE, "使用说明.md")
    if os.path.exists(p):
        shutil.copy2(p, os.path.join(HERE, "dist", "使用说明.md"))
        print("已附上 使用说明.md")


if __name__ == "__main__":
    main()
