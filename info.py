import mimetypes
import os
import re
from datetime import datetime

import av
from bs4 import BeautifulSoup
from docx import Document
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pypdf import PdfReader


CATEGORIES = {
    "jpg": "image", "jpeg": "image", "png": "image", "gif": "image", "webp": "image",
    "mp4": "video", "mkv": "video", "mov": "video", "avi": "video", "webm": "video",
    "xlsx": "office", "docx": "office", "pptx": "office",
    "txt": "text", "rtf": "text",
    "pdf": "pdf",
    "html": "html", "htm": "html",
}


def _dt(value):
    # Приводит дату к строке, None оставляет как есть
    if not value:
        return None
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return str(value)


def _clean(value):
    # Библиотеки иногда отдают объекты-обёртки строк, приводим к обычной строке
    if isinstance(value, str):
        return str(value).strip() or None
    return value


def _detect_encoding(raw):
    # Простое определение кодировки без внешних библиотек
    for enc in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            raw.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"


def get_default(path):
    stat = os.stat(path)
    ext = os.path.splitext(path)[1].lstrip(".").lower()

    return {
        "path": path,
        "name": os.path.basename(path),
        "ext": ext,
        "category": CATEGORIES.get(ext, "unknown"),
        "size": stat.st_size,
        "mtime": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        "ctime": datetime.fromtimestamp(stat.st_ctime).strftime("%Y-%m-%d %H:%M:%S"),
        "mime": mimetypes.guess_type(path)[0],
    }


get_default.attr = ["path", "name", "ext", "category", "size", "mtime", "ctime", "mime"]


IMAGE_ATTRS = ["width", "height", "format", "mode", "frames", "has_alpha",
               "dpi_x", "dpi_y", "exif_make", "exif_model", "exif_datetime"]


def _image_meta(path):
    # jpg, png, gif и webp читаются одинаково через Pillow
    with Image.open(path) as im:
        res = {
            "width": im.width,
            "height": im.height,
            "format": im.format,
            "mode": im.mode,
            "frames": getattr(im, "n_frames", 1),
            "has_alpha": int("A" in im.getbands() or "transparency" in im.info),
        }

        dpi = im.info.get("dpi")
        if dpi:
            res["dpi_x"] = round(float(dpi[0]), 2)
            res["dpi_y"] = round(float(dpi[1]), 2)

        exif = im.getexif()
        if exif:
            res["exif_make"] = _clean(exif.get(271))
            res["exif_model"] = _clean(exif.get(272))
            res["exif_datetime"] = _clean(exif.get(306))

    return res


def get_jpg(path):
    return _image_meta(path)


def get_jpeg(path):
    return _image_meta(path)


def get_png(path):
    return _image_meta(path)


def get_gif(path):
    return _image_meta(path)


def get_webp(path):
    return _image_meta(path)


for _fn in (get_jpg, get_jpeg, get_png, get_gif, get_webp):
    _fn.attr = IMAGE_ATTRS


VIDEO_ATTRS = ["duration", "width", "height", "video_codec", "audio_codec",
               "fps", "bitrate", "container", "has_audio", "audio_channels",
               "sample_rate", "frames"]


def _video_meta(path):
    # PyAV читает все контейнеры через ffmpeg, встроенный в пакет
    with av.open(path) as c:
        res = {"container": c.format.name if c.format else None}

        if c.duration:
            res["duration"] = round(c.duration / av.time_base, 3)

        video = c.streams.video[0] if c.streams.video else None
        audio = c.streams.audio[0] if c.streams.audio else None

        if video:
            res["width"] = video.width
            res["height"] = video.height
            res["video_codec"] = video.codec_context.name
            res["fps"] = round(float(video.average_rate), 3) if video.average_rate else None
            res["frames"] = video.frames or None

        res["has_audio"] = int(audio is not None)
        if audio:
            res["audio_codec"] = audio.codec_context.name
            res["audio_channels"] = audio.channels
            res["sample_rate"] = audio.rate

        if c.bit_rate:
            res["bitrate"] = c.bit_rate

    return res


def get_mp4(path):
    return _video_meta(path)


def get_mkv(path):
    return _video_meta(path)


def get_mov(path):
    return _video_meta(path)


def get_avi(path):
    return _video_meta(path)


def get_webm(path):
    return _video_meta(path)


for _fn in (get_mp4, get_mkv, get_mov, get_avi, get_webm):
    _fn.attr = VIDEO_ATTRS


OFFICE_ATTRS = ["title", "author", "last_modified_by", "created", "modified",
                "revision", "application", "pages", "slides", "sheets",
                "words", "paragraphs"]


def get_xlsx(path):
    wb = load_workbook(path, read_only=True)
    p = wb.properties

    res = {
        "title": _clean(p.title),
        "author": _clean(p.creator),
        "last_modified_by": _clean(p.lastModifiedBy),
        "created": _dt(p.created),
        "modified": _dt(p.modified),
        "revision": _clean(p.revision),
        "application": "Excel",
        "sheets": len(wb.sheetnames),
    }

    wb.close()
    return res


get_xlsx.attr = OFFICE_ATTRS


def get_docx(path):
    doc = Document(path)
    p = doc.core_properties
    text = "\n".join(par.text for par in doc.paragraphs)

    return {
        "title": _clean(p.title),
        "author": _clean(p.author),
        "last_modified_by": _clean(p.last_modified_by),
        "created": _dt(p.created),
        "modified": _dt(p.modified),
        "revision": _clean(p.revision),
        "application": "Word",
        "paragraphs": len(doc.paragraphs),
        "words": len(text.split()) if text.strip() else 0,
    }


get_docx.attr = OFFICE_ATTRS


def get_pptx(path):
    prs = Presentation(path)
    p = prs.core_properties

    return {
        "title": _clean(p.title),
        "author": _clean(p.author),
        "last_modified_by": _clean(p.last_modified_by),
        "created": _dt(p.created),
        "modified": _dt(p.modified),
        "revision": _clean(p.revision),
        "application": "PowerPoint",
        "slides": len(prs.slides),
        "page_width": prs.slide_width,
        "page_height": prs.slide_height,
    }


get_pptx.attr = OFFICE_ATTRS + ["page_width", "page_height"]


TEXT_ATTRS = ["encoding", "lines", "words", "chars"]


def get_txt(path):
    raw = open(path, "rb").read()
    encoding = _detect_encoding(raw)
    text = raw.decode(encoding, errors="replace")

    return {
        "encoding": encoding,
        "lines": len(text.splitlines()),
        "words": len(text.split()),
        "chars": len(text),
    }


get_txt.attr = TEXT_ATTRS


def _rtf_info(text, field):
    # Поля RTF лежат в блоке вида {\info{\author Иван}{\title Отчёт}}
    m = re.search(r"\{\\" + field + r"\s+([^{}]*)\}", text)
    return _clean(m.group(1)) if m else None


def get_rtf(path):
    raw = open(path, "rb").read()

    # Кодировку содержимого задаёт заголовок \ansicpg, иначе используем cp1251
    enc = re.search(rb"\\ansicpg(\d+)", raw)
    encoding = f"cp{enc.group(1).decode()}" if enc else "cp1251"

    try:
        text = raw.decode(encoding, errors="replace")
    except LookupError:
        text = raw.decode("cp1251", errors="replace")

    # Убираем управляющие слова и скобки, чтобы посчитать слова
    plain = re.sub(r"\\[a-z]+\d* ?|[{}]", " ", text)

    return {
        "title": _rtf_info(text, "title"),
        "author": _rtf_info(text, "author"),
        "encoding": encoding,
        "lines": len(plain.splitlines()),
        "words": len(plain.split()),
        "chars": len(plain),
    }


get_rtf.attr = TEXT_ATTRS + ["title", "author"]


PDF_ATTRS = ["pages", "pdf_version", "encrypted", "page_width", "page_height",
             "title", "author", "subject", "creator", "producer",
             "created", "modified", "keywords"]


def get_pdf(path):
    reader = PdfReader(path)
    res = {
        "pdf_version": reader.pdf_header,
        "encrypted": int(reader.is_encrypted),
    }

    if reader.is_encrypted:
        try:
            reader.decrypt("")
        except Exception:
            pass

    try:
        res["pages"] = len(reader.pages)
        box = reader.pages[0].mediabox
        res["page_width"] = round(float(box.width), 2)
        res["page_height"] = round(float(box.height), 2)
    except Exception:
        res["pages"] = None

    meta = reader.metadata
    if meta:
        res["title"] = _clean(meta.title)
        res["author"] = _clean(meta.author)
        res["subject"] = _clean(meta.subject)
        res["creator"] = _clean(meta.creator)
        res["producer"] = _clean(meta.producer)
        res["created"] = _dt(meta.creation_date)
        res["modified"] = _dt(meta.modification_date)
        res["keywords"] = _clean(meta.get("/Keywords"))

    return res


get_pdf.attr = PDF_ATTRS


HTML_ATTRS = ["title", "description", "keywords", "author", "generator",
              "language", "charset", "links", "images", "headings"]


def get_html(path):
    raw = open(path, "rb").read()
    soup = BeautifulSoup(raw, "lxml")

    def meta(name):
        tag = soup.find("meta", attrs={"name": name})
        return _clean(tag.get("content")) if tag else None

    charset_tag = soup.find("meta", attrs={"charset": True})

    return {
        "title": soup.title.get_text(strip=True) if soup.title else None,
        "description": meta("description"),
        "keywords": meta("keywords"),
        "author": meta("author"),
        "generator": meta("generator"),
        "language": _clean(soup.html.get("lang")) if soup.html else None,
        "charset": _clean(charset_tag.get("charset")) if charset_tag else _detect_encoding(raw),
        "links": len(soup.find_all("a")),
        "images": len(soup.find_all("img")),
        "headings": len(soup.find_all(re.compile(r"^h[1-6]$"))),
    }


get_html.attr = HTML_ATTRS


def get_inf(path):
    return {}


get_inf.attr = []


def get_unknown(path):
    # Для неизвестного расширения остаются только общие поля из get_default
    return {}


get_unknown.attr = []