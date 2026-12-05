# -*- coding: utf-8 -*-
"""
PyInstaller 打包配置。

构建（在 pdf2word_app 目录下）：
    python -m PyInstaller pdf2word.spec --noconfirm

设计取舍：
  1. **one-dir 而不是 one-file**。三个原因：
     - PySide6 是 LGPL，one-dir 保留独立 DLL，用户可以替换/重链接，符合 LGPL 要求；
       one-file 把所有东西塞进单个 exe，替换 LGPL 库会很麻烦。
     - one-file 每次启动都要解压到临时目录，几百 MB 的包启动要多等好几秒，
       而且解压位置在临时目录，和"安装后不联网、不写系统目录"的定位不搭。
     - one-dir 天然适合做成免安装绿色包，不需要管理员权限。
  2. 显式收集 RapidOCR 模型与 pdfium 二进制。它们的加载方式（读包内文件、
     按包目录找 dll）决定了不能只靠静态分析自动发现。
  3. 排除 PySide6 里用不到的模块（WebEngine 132MB、3D、图表等），体积能省一大截。
"""

from PyInstaller.utils.hooks import (
    collect_data_files,
    collect_dynamic_libs,
    collect_submodules,
)

# ---------------------------------------------------------------- 数据与二进制

datas = []
binaries = []

# RapidOCR：模型 onnx + 各 config.yaml 必须随包，否则 OCR 直接不可用。
#
# include_py_files=True 是必须的（踩坑记录）：
# rapid_ocr_api.py 在运行时 sys.path.append(自己的包目录)，再用
# importlib.import_module("ch_ppocr_v3_det") 这种顶层裸名字导入子包；
# 子包内部还混用三种导入方式：
#     from .utils import ...                    相对导入
#     from rapidocr_onnxruntime.utils import ... 绝对包导入
#     from utils import draw_text_det_res        顶层裸导入
# 只把模块打进 PYZ 解决不了第三种，必须让真实 .py 文件落在磁盘上，
# 让它像开发环境那样按路径导入。
datas += collect_data_files("rapidocr_onnxruntime", include_py_files=True)

# pdfium 二进制在独立包 pypdfium2_raw 里，raw.py 按包目录加载
datas += collect_data_files("pypdfium2_raw")
binaries += collect_dynamic_libs("pypdfium2_raw")

# onnxruntime 的 dll
binaries += collect_dynamic_libs("onnxruntime")

# ---------------------------------------------------------------- 隐藏导入

hiddenimports = [
    # get_ocr() 里是延迟导入，静态分析扫不到
    "rapidocr_onnxruntime",
    "onnxruntime",
    "pypdfium2",
    "pypdfium2.raw",
    "pypdfium2_raw",
    "pdfplumber",
    "pdfminer",
    "docx",
    "PIL",
    "numpy",
    # 拆分用的 pypdf。_crypt_providers 是按需导入 cryptography 的，
    # 静态分析看不到；漏了不会影响普通 PDF，但 AES 加密件会直接打不开。
    "pypdf",
    "pypdf._crypt_providers",
    "cryptography",
    # RapidOCR 的子包是从数据文件（.py）里导入的，静态分析同样扫不到。
    # 这三个是子包里直接 import 的第三方库，漏了会在 OCR 初始化时才炸。
    "pyclipper",
    "shapely",
    "six",
    "cv2",
    "yaml",
    # 转 Excel 用的 openpyxl。它是纯 Python 包，静态分析一般能带上，
    # 但 et_xmlfile 是它运行时导入的依赖，漏了会在保存 xlsx 时才报错。
    "openpyxl",
    "et_xmlfile",
]
hiddenimports += collect_submodules("pypdf")
hiddenimports += collect_submodules("shapely")
hiddenimports += collect_submodules("pyclipper")
binaries += collect_dynamic_libs("shapely")
binaries += collect_dynamic_libs("pyclipper")
# pdfminer / pdfplumber 有不少延迟加载的子模块
hiddenimports += collect_submodules("pdfminer")
hiddenimports += collect_submodules("pdfplumber")

# ---------------------------------------------------------------- 排除项

excludes = [
    # 用不到的 PySide6 模块。WebEngine 单个就 132MB。
    "PySide6.QtWebEngine",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebEngineQuick",
    "PySide6.QtQml",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQuick3D",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.Qt3DInput",
    "PySide6.Qt3DLogic",
    "PySide6.Qt3DAnimation",
    "PySide6.Qt3DExtras",
    "PySide6.QtCharts",
    "PySide6.QtDataVisualization",
    "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets",
    "PySide6.QtVirtualKeyboard",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "PySide6.QtSql",
    "PySide6.QtTest",
    "PySide6.QtHelp",
    "PySide6.QtDesigner",
    "PySide6.QtUiTools",
    "PySide6.QtOpenGL",
    "PySide6.QtOpenGLWidgets",
    "PySide6.QtPositioning",
    "PySide6.QtLocation",
    "PySide6.QtBluetooth",
    "PySide6.QtNfc",
    "PySide6.QtSensors",
    "PySide6.QtSerialPort",
    "PySide6.QtTextToSpeech",
    "PySide6.QtSpatialAudio",
    "PySide6.QtRemoteObjects",
    "PySide6.QtScxml",
    "PySide6.QtStateMachine",
    "PySide6.QtSvgWidgets",
    # 与本产品无关的大件
    "tkinter",
    "matplotlib",
    "scipy",
    "pandas",
    "pytest",
    "IPython",
    "notebook",
]

# ---------------------------------------------------------------- 构建

a = Analysis(
    ["gui_main.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

# ---------------------------------------------------------------- 精简二进制

# 这些文件由 PySide6 / cv2 的 hook 自动带进来，但本产品用不到。
# 过滤掉能省约 45MB，且不影响功能（自检模式会实测 OCR 是否仍可用）。
DROP_BINARY_PATTERNS = [
    # OpenCV 的视频编解码后端，OCR 只做图像处理，完全用不到（39MB）
    "opencv_videoio_ffmpeg",
    # 已排除 QtQuick 模块，对应的 dll 不该再进来（6.4MB）
    "qt6quick.dll",
]


def _keep(entry) -> bool:
    name = entry[0].replace("\\", "/").lower()
    return not any(p in name for p in DROP_BINARY_PATTERNS)


before = len(a.binaries)
a.binaries = TOC([b for b in a.binaries if _keep(b)])
print(f"[spec] 二进制精简：{before} -> {len(a.binaries)} 项")

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PDF2Word",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # 不用 UPX：压缩解压拖慢启动，且杀毒软件对 UPX 壳普遍敏感
    console=False,  # 图形界面，不弹黑框
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="PDF2Word",
)
