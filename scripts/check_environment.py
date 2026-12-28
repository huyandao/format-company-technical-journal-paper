#!/usr/bin/env python3
"""Check Python, packages, and optional DOCX render tools before running the skill."""

import argparse
import importlib.util
import json
import re
import shutil
import sys
from pathlib import Path


MINIMUM_PYTHON = (3, 10)
CORE_PACKAGES = [
    {"distribution": "python-docx", "module": "docx", "minimum": (1, 1), "maximum": (2, 0), "requirement": "python-docx>=1.1,<2"},
]
RENDER_PACKAGES = [
    {"distribution": "pdf2image", "module": "pdf2image", "minimum": (1, 17), "maximum": (2, 0), "requirement": "pdf2image>=1.17,<2"},
]
RENDER_EXECUTABLES = ("soffice", "pdftoppm")


def version_tuple(value):
    numbers = [int(item) for item in re.findall(r"\d+", value)[:3]]
    return tuple(numbers + [0] * (3 - len(numbers)))


def python_supported(version_info=None):
    version_info = version_info or sys.version_info
    return tuple(version_info[:2]) >= MINIMUM_PYTHON


def inspect_package(spec, metadata_module):
    # 安装包名与导入名可能不同。用 docx 检查模块可见性，用 python-docx 查询发行版本。
    if importlib.util.find_spec(spec["module"]) is None:
        return {"name": spec["distribution"], "requirement": spec["requirement"], "status": "missing", "version": None}
    try:
        installed = metadata_module.version(spec["distribution"])
    except metadata_module.PackageNotFoundError:
        return {"name": spec["distribution"], "requirement": spec["requirement"], "status": "unknown-version", "version": None}
    parsed = version_tuple(installed)
    status = "ok" if spec["minimum"] <= parsed < spec["maximum"] else "incompatible"
    return {"name": spec["distribution"], "requirement": spec["requirement"], "status": status, "version": installed}


def build_report(require_render=False):
    report = {
        "skill": "format-company-technical-journal-paper",
        "python": {
            "executable": sys.executable,
            "version": ".".join(str(item) for item in sys.version_info[:3]),
            "minimum": "3.10",
            "status": "ok" if python_supported() else "incompatible",
        },
        "packages": [],
        "executables": [],
        "requirements_file": str((Path(__file__).resolve().parents[1] / ("requirements-render.txt" if require_render else "requirements.txt"))),
    }
    if not python_supported():
        report["status"] = "error"
        return report
    # 先报告解释器不兼容，避免旧版 Python 在导入元数据模块时提前中断。
    from importlib import metadata
    packages = list(CORE_PACKAGES) + (list(RENDER_PACKAGES) if require_render else [])
    report["packages"] = [inspect_package(item, metadata) for item in packages]
    if require_render:
        # 渲染还依赖外部命令。这里仅确认 PATH 可定位它们，实际可用性需渲染验证。
        report["executables"] = [
            {"name": name, "status": "ok" if shutil.which(name) else "missing", "path": shutil.which(name)}
            for name in RENDER_EXECUTABLES
        ]
    package_error = any(item["status"] != "ok" for item in report["packages"])
    executable_error = any(item["status"] != "ok" for item in report["executables"])
    report["status"] = "error" if package_error or executable_error else "ok"
    return report


def print_human(report):
    py = report["python"]
    if py["status"] != "ok":
        print("ERROR: Python 3.10 or newer is required; current version is %s." % py["version"])
        print("Use a compatible interpreter, then run this check again.")
        return
    print("Python: %s (%s)" % (py["version"], py["executable"]))
    for item in report["packages"]:
        if item["status"] == "ok":
            print("OK: %s %s" % (item["name"], item["version"]))
        elif item["status"] == "missing":
            print("ERROR: Missing package: %s (%s)." % (item["name"], item["requirement"]))
        else:
            print("ERROR: Incompatible package: %s %s; required %s." % (item["name"], item["version"], item["requirement"]))
    for item in report["executables"]:
        if item["status"] == "ok":
            print("OK: %s (%s)" % (item["name"], item["path"]))
        else:
            print("ERROR: Missing external executable: %s." % item["name"])
    package_failures = [item for item in report["packages"] if item["status"] != "ok"]
    executable_failures = [item for item in report["executables"] if item["status"] != "ok"]
    if report["status"] == "ok":
        print("Environment check passed.")
    if package_failures:
        print("Suggested command after user approval:")
        print("%s -m pip install -r %s" % (sys.executable, report["requirements_file"]))
    if executable_failures:
        print("External render tools cannot be installed by pip. Use the bundled document runtime when available, or request user approval before installing system packages.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--require-render", action="store_true", help="also require pdf2image, soffice, and pdftoppm")
    parser.add_argument("--json", action="store_true", help="print the report as JSON")
    args = parser.parse_args()
    report = build_report(args.require_render)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print_human(report)
    # 区分解释器版本问题（2）和包或渲染工具问题（3），方便调用方选择处理方式。
    if report["python"]["status"] != "ok":
        return 2
    return 0 if report["status"] == "ok" else 3


if __name__ == "__main__":
    raise SystemExit(main())
