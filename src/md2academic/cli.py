"""CLI entry point for md2academic-docx.

Runs format_body.py and fix_sections_headers.py as subprocesses
to avoid the top-level code execution issue on import.
"""
import sys
import subprocess
from pathlib import Path

SCRIPTS = Path(__file__).parent


def cli_format(args):
    """Phase 2: python-docx formatting."""
    script = SCRIPTS / "format_body.py"
    cmd = [sys.executable, str(script)] + args
    subprocess.run(cmd, check=True)


def cli_sections(args):
    """Phase 3: lxml section/header fixes."""
    script = SCRIPTS / "fix_sections_headers.py"
    cmd = [sys.executable, str(script)] + args
    subprocess.run(cmd, check=True)


def cli_pipeline(args):
    """Full pipeline: pandoc → format → sections."""
    if len(args) < 2:
        print("Usage: md2academic pipeline <input.md> <output.docx>")
        sys.exit(1)
    input_md = args[0]
    output_docx = args[1]
    temp_docx = Path(output_docx).with_suffix(".temp.docx")
    formatted_docx = Path(output_docx).with_suffix(".formatted.docx")

    print("Phase 1: pandoc conversion...")
    subprocess.run([
        "pandoc", input_md,
        "--from=markdown+footnotes",
        "--to=docx", "-o", str(temp_docx)
    ], check=True)

    print("Phase 2: python-docx formatting...")
    cli_format([str(temp_docx), str(formatted_docx)])

    print("Phase 3: lxml section/header fixes...")
    cli_sections([str(formatted_docx), output_docx])

    # Cleanup
    temp_docx.unlink(missing_ok=True)
    formatted_docx.unlink(missing_ok=True)
    print(f"Done! Output: {output_docx}")


def main():
    if len(sys.argv) < 2:
        print("Usage: md2academic <command> [args...]")
        print("Commands:")
        print("  format <input.docx> [output.docx]   Phase 2: python-docx formatting")
        print("  sections <input.docx> [output.docx] Phase 3: lxml section/header fixes")
        print("  pipeline <input.md> <output.docx>   Full pipeline (phases 1-3)")
        sys.exit(1)

    cmd = sys.argv[1]
    args = sys.argv[2:]

    if cmd == "format":
        cli_format(args)
    elif cmd == "sections":
        cli_sections(args)
    elif cmd == "pipeline":
        cli_pipeline(args)
    else:
        print(f"Unknown command: {cmd}")
        sys.exit(1)


if __name__ == "__main__":
    main()
