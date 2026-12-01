# -*- coding: utf-8 -*-
"""check_env.py —— 环境体检：一条命令看清这台机器能不能跑、缺什么、怎么装

用法：
    python scripts/check_env.py           只检查
    python scripts/check_env.py --install 缺什么就地装（pip，走清华镜像）
"""
import importlib
import subprocess
import sys

# (import 名, pip 包名, 用途, 是否必需)
DEPS = [
    ("openpyxl", "openpyxl", "读写 xlsx（出表必需）", True),
    ("pymupdf", "pymupdf", "读 PDF 报价", False),
    ("docx", "python-docx", "读 Word 报价", False),
    ("xlrd", "xlrd", "读老版 .xls", False),
    ("win32com", "pywin32", "调 Excel 导 PDF / 转 .doc", False),
]


def probe():
    ok, miss, opt = [], [], []
    for mod, pkg, use, need in DEPS:
        try:
            importlib.import_module(mod)
            ok.append((pkg, use))
        except Exception:
            (miss if need else opt).append((pkg, use))
    return ok, miss, opt


def main():
    print(f"Python {sys.version.split()[0]}  ({sys.executable})")
    ok, miss, opt = probe()

    print("\n已就绪：")
    for pkg, use in ok:
        print(f"  ✓ {pkg:12s} {use}")
    if opt:
        print("\n未装（相应格式用不了，其它照跑）：")
        for pkg, use in opt:
            print(f"  ○ {pkg:12s} {use}")
    if miss:
        print("\n缺失（必须先装，否则出不了表）：")
        for pkg, use in miss:
            print(f"  ✗ {pkg:12s} {use}")

    todo = [p for p, _ in miss] + [p for p, _ in opt]
    if todo:
        one = " ".join(todo)
        print("\n安装命令（复制一行即可）：")
        print(f"  python -m pip install {one} -i https://pypi.tuna.tsinghua.edu.cn/simple")
        if "--install" in sys.argv:
            print("\n开始安装……")
            subprocess.check_call([sys.executable, "-m", "pip", "install", *todo,
                                   "-i", "https://pypi.tuna.tsinghua.edu.cn/simple"])
            ok, miss, opt = probe()
            print("装完复查：" + ("全部就绪" if not miss else f"仍缺 {[p for p, _ in miss]}"))
    else:
        print("\n环境完整，可以直接跑：python scripts/run_all.py <报价文件> --name 工程名 --out 输出目录")

    # Excel 是否可用（只影响导 PDF，不影响出 xlsx）
    try:
        import win32com.client as win32
        app = win32.Dispatch("Excel.Application")
        app.Visible = False
        app.Quit()
        print("Excel 可用：成品可以导 PDF。")
    except Exception:
        print("Excel 不可用：只影响导 PDF，xlsx 照出。")


if __name__ == "__main__":
    main()
