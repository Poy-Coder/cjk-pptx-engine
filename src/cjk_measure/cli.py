#!/usr/bin/env python3
"""cjk-measure CLI — unified entry point for measurement and diagnostics."""

import argparse
import sys


def main():
    parser = argparse.ArgumentParser(
        description="CJK-PPTX-Engine — CJK-aware text measurement for python-pptx",
    )
    parser.add_argument(
        "--version", "-V", action="store_true",
        help="Print version and exit",
    )

    sub = parser.add_subparsers(dest="command")

    # --- registry ---
    reg = sub.add_parser("registry", help="Print font registry report")
    reg.add_argument("--json", action="store_true", help="JSON output")

    # --- measure ---
    meas = sub.add_parser("measure", help="Measure text height for given params")
    meas.add_argument("text", help="Text to measure")
    meas.add_argument("--font", default="Microsoft YaHei", help="Font name")
    meas.add_argument("--size", type=float, default=14, help="Font size in pt")
    meas.add_argument("--width", type=float, default=8.0, help="Box width in inches")
    meas.add_argument("--line-spacing", type=float, default=1.0, help="Line spacing")

    args = parser.parse_args()

    if args.version:
        from . import __version__
        print(f"cjk-pptx-engine v{__version__}")
        return 0

    if args.command == "registry":
        from .measure_engine import registry_report
        import json
        report = registry_report()
        if args.json:
            print(json.dumps(report, ensure_ascii=False, indent=2))
        else:
            print("=== Font Registry ===")
            for cls, files in report["metric_classes"].items():
                print(f"  {cls}: {' | '.join(files)}")
            print("\n=== Named Fonts ===")
            for name, status in report["named_fonts"].items():
                print(f"  {name}: {status}")
        return 0

    if args.command == "measure":
        from .measure_engine import measure_h, wrap_lines
        lines = wrap_lines(
            args.text, args.size, args.width,
            font_name=args.font, line_spacing=args.line_spacing,
        )
        h = measure_h(
            args.text, args.size, args.width,
            font_name=args.font, line_spacing=args.line_spacing,
        )
        print(f"Lines: {len(lines)}")
        print(f"Height: {h:.4f} in ({h * 72:.2f} pt)")
        for i, line in enumerate(lines, 1):
            print(f"  [{i}] ({len(line):>2} chars) {line}")
        return 0

    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
