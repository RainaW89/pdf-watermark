import argparse
import io
import os
import sys
import tempfile

from PIL import Image, ImageOps
from reportlab.lib.colors import Color
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas
from pypdf import PdfReader, PdfWriter


FONT_NAME = "STSong-Light"
FONT_SIZE = 24
LINE_COUNT = 6
COLUMN_COUNT = 3
ROTATION = 45
OPACITY = 0.45
TEXT_COLOR = (0.4, 0.4, 0.4)


def ensure_font():
    try:
        pdfmetrics.getFont(FONT_NAME)
    except Exception:
        pdfmetrics.registerFont(UnicodeCIDFont(FONT_NAME))


def draw_watermark(c, page_width, page_height, text):
    c.saveState()
    c.setFillColor(Color(*TEXT_COLOR))
    try:
        c.setFillAlpha(OPACITY)
    except AttributeError:
        c.setFillAlpha(OPACITY)
    c.setFont(FONT_NAME, FONT_SIZE)

    for row in range(LINE_COUNT):
        for col in range(COLUMN_COUNT):
            center_x = (col + 0.5) / COLUMN_COUNT * page_width
            center_y = (row + 0.5) / LINE_COUNT * page_height
            c.saveState()
            c.translate(center_x, center_y)
            c.rotate(ROTATION)
            c.drawCentredString(0, 0, text)
            c.restoreState()

    c.restoreState()


def normalized_image(path):
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            im = im.convert("RGBA")
            background = Image.new("RGB", im.size, (255, 255, 255))
            background.paste(im, mask=im.split()[-1])
            im = background
        else:
            im = im.convert("RGB")
        return im.copy()


def image_to_pdf(path, text, out_path):
    im = normalized_image(path)
    width, height = im.size
    page_width, page_height = A4
    if width > height:
        page_width, page_height = A4[1], A4[0]

    scale = min(page_width / width, page_height / height)
    draw_width = width * scale
    draw_height = height * scale
    left = (page_width - draw_width) / 2.0
    bottom = (page_height - draw_height) / 2.0

    fd, temp_name = tempfile.mkstemp(suffix=".jpg")
    os.close(fd)
    try:
        im.save(temp_name, "JPEG", quality=92)
        c = canvas.Canvas(out_path, pagesize=(page_width, page_height))
        c.drawImage(temp_name, left, bottom, draw_width, draw_height)
        draw_watermark(c, page_width, page_height, text)
        c.showPage()
        c.save()
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)


def pdf_to_pdf(path, text, out_path):
    with open(path, "rb") as fh:
        data = fh.read()
    reader = PdfReader(io.BytesIO(data))
    if reader.is_encrypted:
        try:
            reader.decrypt("")
        except Exception:
            raise RuntimeError("PDF 已加密，无法处理")

    writer = PdfWriter()
    for page in reader.pages:
        page_width = float(page.mediabox.width)
        page_height = float(page.mediabox.height)

        overlay_buf = io.BytesIO()
        overlay = canvas.Canvas(overlay_buf, pagesize=(page_width, page_height))
        draw_watermark(overlay, page_width, page_height, text)
        overlay.showPage()
        overlay.save()
        overlay_buf.seek(0)

        overlay_page = PdfReader(overlay_buf).pages[0]
        page.merge_page(overlay_page)
        writer.add_page(page)

    out_dir = os.path.dirname(out_path) or "."
    fd, temp_name = tempfile.mkstemp(prefix=".wm_", suffix=".pdf", dir=out_dir)
    os.close(fd)
    try:
        with open(temp_name, "wb") as f:
            writer.write(f)
        os.replace(temp_name, out_path)
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--watermark", required=True)
    parser.add_argument("--overwrite", action="store_true")
    parser.add_argument("files", nargs="+")
    args = parser.parse_args()

    ensure_font()

    ok = 0
    failed = 0
    for path in args.files:
        path = os.path.abspath(path)
        ext = os.path.splitext(path)[1].lower()
        if ext == ".pdf":
            if args.overwrite:
                out_path = path
            else:
                out_path = os.path.splitext(path)[0] + "_水印版.pdf"
        else:
            out_path = os.path.splitext(path)[0] + "_水印版.pdf"

        try:
            if ext == ".pdf":
                pdf_to_pdf(path, args.watermark, out_path)
            else:
                image_to_pdf(path, args.watermark, out_path)
            print("完成 -> " + out_path)
            ok += 1
        except Exception as exc:
            print("失败：" + os.path.basename(path) + "：" + str(exc), file=sys.stderr)
            failed += 1

    print("成功 " + str(ok) + " 个，失败 " + str(failed) + " 个。")
    print("RESULT_OK=" + str(ok))
    print("RESULT_FAIL=" + str(failed))
    return 1 if failed > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
