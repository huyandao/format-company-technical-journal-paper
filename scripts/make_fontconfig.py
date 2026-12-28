#!/usr/bin/env python3
"""Create a task-local fontconfig with CJK aliases for DOCX render QA."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path
from xml.sax.saxutils import escape


def candidate_directories(extra: list[Path]) -> list[Path]:
    # 依次收集系统字体、随运行环境提供的字体和用户通过 --font-dir 指定的目录。
    locations = [
        Path("/System/Library/Fonts"),
        Path("/System/Library/Fonts/Supplemental"),
        Path("/Library/Fonts"),
        Path.home() / "Library/Fonts",
        Path("/System/Library/AssetsV2/com_apple_MobileAsset_Font7"),
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
        Path.home() / ".fonts",
        Path.home() / ".local/share/fonts",
    ]
    for ancestor in Path(sys.executable).resolve().parents:
        runtime_root = ancestor / "native" / "libreoffice-headless"
        if runtime_root.is_dir():
            locations.extend(runtime_root.glob("**/Resources/fonts/truetype"))
            locations.extend(runtime_root.glob("**/share/fonts/truetype"))
    locations.extend(extra)
    result: list[Path] = []
    seen: set[str] = set()
    for path in locations:
        try:
            resolved = path.expanduser().resolve()
        except OSError:
            continue
        key = os.fspath(resolved)
        if resolved.is_dir() and key not in seen:
            result.append(resolved)
            seen.add(key)
    return result


def alias_block(requested: str, fallbacks: list[str]) -> list[str]:
    # prepend 会让渲染器优先尝试列出的候选字体，字形和换行可能与 Word 有差别。
    values = "".join(f"<string>{escape(name)}</string>" for name in fallbacks)
    return [
        '  <match target="pattern">',
        f'    <test name="family"><string>{escape(requested)}</string></test>',
        f'    <edit name="family" mode="prepend">{values}</edit>',
        "  </match>",
    ]


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--cache-dir", type=Path)
    parser.add_argument("--font-dir", action="append", default=[], type=Path)
    args = parser.parse_args()

    output = args.output.expanduser().resolve()
    cache_dir = (args.cache_dir or output.parent / "fontconfig-cache").expanduser().resolve()
    directories = candidate_directories(args.font_dir)
    if not directories:
        parser.error("no usable font directories were found")

    # 此配置只供设置了 FONTCONFIG_FILE 的渲染进程使用，不更改 DOCX 中声明的字体。
    aliases = {
        "宋体": ["Songti SC", "STSong", "Noto Serif CJK SC"],
        "SimSun": ["Songti SC", "STSong", "Noto Serif CJK SC"],
        "黑体": ["Heiti SC", "STHeiti", "Noto Sans CJK SC"],
        "SimHei": ["Heiti SC", "STHeiti", "Noto Sans CJK SC"],
        "楷体": ["Kaiti SC", "STKaiti", "Noto Serif CJK SC"],
        "KaiTi": ["Kaiti SC", "STKaiti", "Noto Serif CJK SC"],
    }
    lines = ['<?xml version="1.0"?>', '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">', "<fontconfig>"]
    lines.extend(f"  <dir>{escape(os.fspath(path))}</dir>" for path in directories)
    lines.append(f"  <cachedir>{escape(os.fspath(cache_dir))}</cachedir>")
    for requested, fallbacks in aliases.items():
        lines.extend(alias_block(requested, fallbacks))
    lines.extend(["</fontconfig>", ""])

    output.parent.mkdir(parents=True, exist_ok=True)
    cache_dir.mkdir(parents=True, exist_ok=True)
    output.write_text("\n".join(lines), encoding="utf-8")
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
