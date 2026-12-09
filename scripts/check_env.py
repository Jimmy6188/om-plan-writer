#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""om-plan-writer 依赖自检。

用法：
    python scripts/check_env.py

退出码 0 = 全部就绪；1 = 有缺失。
"""
import importlib
import shutil
import sys

PKGS = [
    ("pymupdf", "import pymupdf", "pip install pymupdf"),
    ("openpyxl", "import openpyxl", "pip install openpyxl"),
]

OPTIONAL = [
    ("Pillow", "import PIL", "pip install Pillow  # 仅图片尺寸核对时需要"),
]


def check_import(stmt):
    try:
        importlib.import_module(stmt.split()[1])
        return True, None
    except Exception as e:  # noqa: BLE001
        return False, str(e)


def main():
    ok = True
    print("== om-plan-writer 环境自检 ==\n")

    print("[必需依赖]")
    for name, stmt, fix in PKGS:
        good, err = check_import(stmt)
        if good:
            print(f"  OK   {name}")
        else:
            ok = False
            print(f"  缺失 {name}  ->  {fix}")
            print(f"       实测错误: {err}")

    print("\n[可选依赖]")
    for name, stmt, fix in OPTIONAL:
        good, _ = check_import(stmt)
        print(f"  {'OK  ' if good else '缺失'} {name}" + ("" if good else f"  ->  {fix}"))

    print("\n[本机工具]")
    for tool in ("officecli", "soffice"):
        path = shutil.which(tool)
        print(f"  {'OK  ' if path else '未装'} {tool}" + (f"  {path}" if path else "  # 非必需"))

    print("\n[提示] 沙箱内 pip 直连 PyPI 会挂起、清华镜像对本机返回 403。")
    print("       安装用：NO_PROXY=\"*\" no_proxy=\"*\" HTTP_PROXY= HTTPS_PROXY= "
          "http_proxy= https_proxy= \\")
    print("              pip install -i https://mirrors.aliyun.com/pypi/simple <包名>")

    print("\n结果:", "全部就绪" if ok else "有缺失，见上")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
