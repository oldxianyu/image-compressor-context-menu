from __future__ import annotations

import json
import shutil
import subprocess
import tempfile
from pathlib import Path

import pymupdf


root = Path(tempfile.mkdtemp(prefix="pdf-compressor-test-"))
input_path = root / "sample.pdf"
wrapper = Path(__file__).resolve().parents[1] / "compress-to-pdf.ps1"


def run_ps_json(script: Path, target: Path, extra_args: list[str] | None = None) -> dict:
    result_file = root / f"res-{target.stem}-{len(extra_args or [])}.json"
    cmd = [
        "powershell.exe",
        "-NoLogo",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
        "-InputPath",
        str(target),
        "-ResultFile",
        str(result_file),
        "-Quiet",
    ]
    if extra_args:
        cmd.extend(extra_args)
    subprocess.run(cmd, capture_output=True, text=True, check=True)
    return json.loads(result_file.read_text(encoding="utf-8"))


try:
    document = pymupdf.open()
    for page_number in range(8):
        page = document.new_page()
        for line in range(500):
            page.insert_text(
                (48, 48 + (line % 40) * 12),
                f"PDF compression smoke test page={page_number} line={line % 10} repeated text",
                fontsize=8,
            )
    document.save(str(input_path), garbage=0, deflate=False)
    document.close()

    input_bytes = input_path.stat().st_size
    result = run_ps_json(wrapper, input_path)
    if not result["Ok"]:
        raise AssertionError(result["Message"])
    output_path = Path(result["OutputPath"])
    if not output_path.is_file():
        raise AssertionError(f"output missing: {output_path}")
    output_bytes = output_path.stat().st_size
    if output_bytes >= input_bytes:
        raise AssertionError(f"output is not smaller: {input_bytes} -> {output_bytes}")
    check = pymupdf.open(str(output_path))
    try:
        if len(check) != 8:
            raise AssertionError(f"page count changed: {len(check)}")
    finally:
        check.close()
    print(f"PASS (PDF -> Compressed PDF): {input_bytes} -> {output_bytes}, pages=8")

    unsupported = root / "sample.txt"
    unsupported.write_text("not a compressible document", encoding="utf-8")
    unsupported_result = run_ps_json(wrapper, unsupported)
    if unsupported_result["Ok"] or "暂不支持" not in unsupported_result["Message"]:
        raise AssertionError(f"unsupported format was not reported: {unsupported_result}")
    print("PASS (Unsupported format rejected)")
finally:
    shutil.rmtree(root, ignore_errors=True)
