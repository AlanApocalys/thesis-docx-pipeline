#!/usr/bin/env python3
from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path


SCRIPT_DIR = Path(__file__).resolve().parent


def run(cmd: list[str]) -> None:
    subprocess.run(cmd, check=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run the thesis DOCX pipeline: extract format comments, extract thesis resources, rebuild final docx."
    )
    parser.add_argument("--source", "-s", required=True, help="Path to the source thesis .docx")
    parser.add_argument("--template", "-t", required=True, help="Path to the format template .docx")
    parser.add_argument("--workdir", "-w", required=True, help="Pipeline working directory")
    parser.add_argument("--output", "-o", help="Final .docx output path")
    parser.add_argument("--keep-existing", action="store_true", help="Keep existing workdir contents when possible")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    source_path = Path(args.source).resolve()
    template_path = Path(args.template).resolve()
    workdir = Path(args.workdir).resolve()
    extracted_dir = workdir / "文稿_extracted"
    format_md = workdir / "格式要求说明.md"

    if args.output:
        output_path = Path(args.output).resolve()
    else:
        output_path = workdir / f"{source_path.stem}_按格式重组.docx"

    workdir.mkdir(parents=True, exist_ok=True)

    run(
        [
            sys.executable,
            str(SCRIPT_DIR / "extract_format_comments.py"),
            "--template",
            str(template_path),
            "--output",
            str(format_md),
        ]
    )

    resource_cmd = [
        sys.executable,
        str(SCRIPT_DIR / "extract_thesis_resources.py"),
        "--input",
        str(source_path),
        "--output",
        str(extracted_dir),
    ]
    if not args.keep_existing:
        resource_cmd.append("--force")
    run(resource_cmd)

    run(
        [
            sys.executable,
            str(SCRIPT_DIR / "rebuild_thesis_docx.py"),
            str(workdir),
            "--format",
            str(format_md),
            "--output",
            str(output_path),
        ]
    )

    print(output_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
