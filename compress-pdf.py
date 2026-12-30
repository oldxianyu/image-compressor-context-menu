from __future__ import annotations

import argparse
import json
import math
import os
import sys
import tempfile
from pathlib import Path


def output_path(source: Path) -> Path:
    candidate = source.with_name(f"{source.stem}-压缩.pdf")
    index = 2
    while candidate.exists():
        candidate = source.with_name(f"{source.stem}-压缩 ({index}).pdf")
        index += 1
    return candidate


def safe_rewrite_images(document, dpi_threshold: int, dpi_target: int, quality: int, progress=None) -> None:
    """Re-encode unique image objects without the shared-xref crash path."""
    xref_info: dict[int, dict[str, float | int]] = {}
    for page in document:
        for image in page.get_images(full=True):
            xref, smask = image[0], image[1]
            if xref > 0:
                xref_info.setdefault(xref, {"smask": smask, "min_dpi": float("inf")})

    for page in document:
        for info in page.get_image_info(hashes=False, xrefs=True):
            xref = info.get("xref", 0)
            if xref not in xref_info:
                continue
            bbox = info.get("bbox")
            width, height = info.get("width", 0), info.get("height", 0)
            if not bbox or width <= 0 or height <= 0:
                continue
            display_width = abs(bbox[2] - bbox[0])
            display_height = abs(bbox[3] - bbox[1])
            if display_width <= 0 or display_height <= 0:
                continue
            dpi = min(width / display_width * 72, height / display_height * 72)
            xref_info[xref]["min_dpi"] = min(xref_info[xref]["min_dpi"], dpi)

    import pymupdf

    effective_threshold = max(dpi_threshold, dpi_target + 10)
    total = len(xref_info)
    for current, (xref, metadata) in enumerate(xref_info.items(), start=1):
        min_dpi = metadata["min_dpi"]
        needs_downscale = min_dpi != float("inf") and min_dpi > effective_threshold
        try:
            pixmap = pymupdf.Pixmap(document, xref)
            if pixmap.alpha:
                pixmap = pymupdf.Pixmap(pixmap.colorspace or pymupdf.csRGB, pixmap)
            if needs_downscale:
                shrink_n = max(0, min(7, int(math.log2(min_dpi / dpi_target))))
                if shrink_n > 0:
                    pixmap.shrink(shrink_n)
            jpeg_bytes = pixmap.tobytes("jpeg", jpg_quality=quality)
            smask = int(metadata["smask"])
            smask_entry = f"/SMask {smask} 0 R " if smask else ""
            color_space = "/DeviceGray" if pixmap.colorspace and pixmap.colorspace.n == 1 else "/DeviceRGB"
            image_object = (
                "<</Type /XObject /Subtype /Image /BitsPerComponent 8"
                f" /ColorSpace {color_space} /Filter /DCTDecode /Height {pixmap.height} /Width {pixmap.width} {smask_entry}>>"
            )
            document.update_stream(xref, jpeg_bytes, compress=0)
            # update_stream may replace the image filter; restore the JPEG object dictionary afterward.
            document.update_object(xref, image_object)
        except Exception as error:
            print(f"[pymupdf] safe image rewrite skipped xref {xref}: {error}", file=sys.stderr)
        if progress:
            progress(current, total, f"正在重编码图片 {current}/{total}")


def compress_with_pymupdf(source: Path, temporary: Path, deep: bool = False, progress=None) -> tuple[int, str]:
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz  # type: ignore

    document = fitz.open(str(source))
    try:
        if getattr(document, "needs_pass", False):
            raise ValueError("PDF 需要密码，未处理")
        pages = len(document)
        engine = "PyMuPDF"
        if progress:
            progress(0, 1, "正在分析 PDF 图片")
        if deep:
            # The sample is a scanned PDF. A 120 DPI / quality 62 profile gives a
            # useful size reduction while keeping text readable after rendering.
            safe_rewrite_images(document, dpi_threshold=200, dpi_target=120, quality=62, progress=progress)
            engine = "PyMuPDF 深度压缩（安全重编码）"
        elif progress:
            progress(1, 1, "正在整理 PDF 结构")
        if progress:
            progress(99, 100, "正在写入压缩后的 PDF")
        document.save(
            str(temporary),
            garbage=4,
            clean=True,
            deflate=True,
            # Deep mode has already produced valid JPEG image streams. Asking
            # MuPDF to deflate them again can undo the intended image rewrite.
            deflate_images=not deep,
            deflate_fonts=True,
            use_objstms=True,
        )
    finally:
        document.close()

    check = fitz.open(str(temporary))
    try:
        if len(check) != pages:
            raise ValueError("压缩后页数校验失败")
    finally:
        check.close()
    if progress:
        progress(100, 100, "PDF 压缩完成")
    return pages, engine


def compress_with_pypdf(source: Path, temporary: Path) -> int:
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(str(source), strict=False)
    if reader.is_encrypted and not reader.decrypt(""):
        raise ValueError("PDF 需要密码，未处理")
    writer = PdfWriter()
    for page in reader.pages:
        page.compress_content_streams()
        writer.add_page(page)
    with temporary.open("wb") as output:
        writer.write(output)
    return len(reader.pages)


def compress(source_value: str, deep: bool = False, progress_file: str | None = None) -> dict[str, object]:
    temporary: Path | None = None
    try:
        source = Path(source_value).expanduser().resolve()
        if source.suffix.lower() != ".pdf":
            raise ValueError("只支持 PDF 文件")
        if not source.is_file():
            raise FileNotFoundError("文件不存在")

        input_bytes = source.stat().st_size
        destination = output_path(source)
        with tempfile.NamedTemporaryFile(
            prefix=".pdf-compress-", suffix=".pdf", dir=source.parent, delete=False
        ) as temporary_file:
            temporary = Path(temporary_file.name)

        try:
            try:
                def report(current: int, total: int, message: str) -> None:
                    if not progress_file:
                        return
                    if message == "PDF 压缩完成":
                        percent = 100
                    elif message == "正在写入压缩后的 PDF":
                        percent = 99
                    else:
                        percent = 0 if total <= 0 else min(95, round(current / total * 95))
                    with open(progress_file, "a", encoding="utf-8") as stream:
                        stream.write(json.dumps({"percent": percent, "message": message}, ensure_ascii=False) + "\n")
                        stream.flush()

                pages, engine = compress_with_pymupdf(
                    source, temporary, deep=deep, progress=report if progress_file else None
                )
            except ImportError:
                if deep:
                    raise RuntimeError("深度压缩需要 PyMuPDF 引擎")
                pages = compress_with_pypdf(source, temporary)
                engine = "pypdf"

            output_bytes = temporary.stat().st_size
            if output_bytes >= input_bytes:
                return {
                    "ok": False,
                    "error": "not_smaller",
                    "input_bytes": input_bytes,
                    "output_bytes": output_bytes,
                    "pages": pages,
                    "engine": engine,
                }
            os.replace(temporary, destination)
            temporary = None
            return {
                "ok": True,
                "input": str(source),
                "output": str(destination),
                "input_bytes": input_bytes,
                "output_bytes": output_bytes,
                "pages": pages,
                "engine": engine,
            }
        finally:
            if temporary and temporary.exists():
                temporary.unlink()
    except Exception as error:
        return {"ok": False, "error": str(error)}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--deep", action="store_true")
    parser.add_argument("--progress-file")
    args = parser.parse_args()
    result = compress(args.input, deep=args.deep, progress_file=args.progress_file)
    print(json.dumps(result, ensure_ascii=True))
    return 0


if __name__ == "__main__":
    sys.exit(main())
