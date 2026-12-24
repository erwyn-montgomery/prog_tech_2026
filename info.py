import json
import re
from contextlib import closing
from datetime import datetime
from pathlib import Path

import av
import chardet
from bs4 import BeautifulSoup
from docx import Document
from openpyxl import load_workbook
from PIL import Image
from PIL.ExifTags import IFD, Base
from pptx import Presentation
from pypdf import PdfReader
from striprtf.striprtf import rtf_to_text


def get_default(path):
    path = Path(path)
    stat = path.stat()
    return {
        "path": str(path),
        "ext": path.suffix[1:].lower() or None,
        "size": stat.st_size,
        "mtime": datetime.fromtimestamp(stat.st_mtime).isoformat(" ", "seconds"),
        "ctime": datetime.fromtimestamp(stat.st_ctime).isoformat(" ", "seconds"),
    }


def get_image(path):
    with Image.open(path) as image:
        exif = image.getexif()
        camera = exif.get_ifd(IFD.Exif)
        dpi_x, dpi_y = image.info.get("dpi", (None, None))
        data = {
            "format": image.format,
            "width": image.width,
            "height": image.height,
            "color_mode": image.mode,
            "frames": getattr(image, "n_frames", 1),
            "dpi_x": dpi_x,
            "dpi_y": dpi_y,
            "camera_make": exif.get(Base.Make),
            "camera_model": exif.get(Base.Model),
            "orientation": exif.get(Base.Orientation),
            "taken_at": camera.get(Base.DateTimeOriginal) or exif.get(Base.DateTimeOriginal),
            "author": image.info.get("Author") or exif.get(Base.Artist),
            "title": image.info.get("Title"),
            "description": image.info.get("Description") or exif.get(Base.ImageDescription),
        }
        if data["frames"] > 1:
            duration = 0
            for index in range(image.n_frames):
                image.seek(index)
                image.load()  # WebP публикует длительность после декодирования кадра.
                if "duration" not in image.info:
                    break
                duration += image.info["duration"]
            else:
                data["duration_seconds"] = duration / 1000
        return data


def get_video(path):
    with av.open(str(path)) as container:
        video = container.streams.best("video")
        if video is None:
            raise ValueError("нет видеодорожки")
        codec = video.codec_context
        audio = container.streams.best("audio")
        audio_codec = audio.codec_context if audio else None
        duration = None
        if container.duration is not None:
            duration = container.duration / av.time_base
        elif video.duration is not None:
            duration = float(video.duration * video.time_base)
        return {
            "format": container.format.name,
            "title": container.metadata.get("title"),
            "author": container.metadata.get("artist"),
            "created": container.metadata.get("creation_time"),
            "width": codec.width or None,
            "height": codec.height or None,
            "video_codec": codec.name,
            "color_mode": codec.pix_fmt,
            "duration_seconds": duration,
            "fps": float(video.average_rate) if video.average_rate else None,
            "frames": video.frames or None,
            "bit_rate": container.bit_rate or None,
            "audio_codec": audio_codec.name if audio_codec else None,
            "audio_channels": audio_codec.channels if audio_codec else None,
            "sample_rate": audio_codec.sample_rate if audio_codec else None,
        }


def _office_properties(props):
    return {
        "title": props.title,
        "author": props.author,
        "subject": props.subject,
        "keywords": props.keywords,
        "description": props.comments,
        "language": props.language,
        "last_modified_by": props.last_modified_by,
        "created": props.created.isoformat() if props.created else None,
        "modified": props.modified.isoformat() if props.modified else None,
    }


def get_docx(path):
    doc = Document(path)
    text = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            text.extend(cell.text for cell in row.cells)
    return {
        **_office_properties(doc.core_properties),
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "words": sum(len(part.split()) for part in text),
    }


def get_pptx(path):
    presentation = Presentation(path)
    return {
        **_office_properties(presentation.core_properties),
        "slides": len(presentation.slides),
    }


def get_xlsx(path):
    with closing(load_workbook(path, read_only=True)) as book:
        props = book.properties
        return {
            "title": props.title,
            "author": props.creator,
            "subject": props.subject,
            "keywords": props.keywords,
            "description": props.description,
            "language": props.language,
            "last_modified_by": props.lastModifiedBy,
            "created": props.created.isoformat() if props.created else None,
            "modified": props.modified.isoformat() if props.modified else None,
            "sheets": len(book.sheetnames),
            "sheet_names": json.dumps(book.sheetnames, ensure_ascii=False),
        }


def get_pdf(path):
    with open(path, "rb") as stream:
        pdf = PdfReader(stream)
        data = {
            "pdf_version": pdf.pdf_header.removeprefix("%PDF-"),
            "encrypted": pdf.is_encrypted,
        }
        if pdf.is_encrypted and not pdf.decrypt(""):
            return data
        data["pages"] = len(pdf.pages)
        meta = pdf.metadata
        if meta:
            data.update(
                title=meta.title,
                author=meta.author,
                subject=meta.subject,
                keywords=meta.keywords,
                producer=meta.producer,
                created=meta.creation_date_raw,
                modified=meta.modification_date_raw,
            )
        return data


def _text_stats(text):
    return {
        "characters": len(text),
        "words": len(text.split()),
        "lines": len(text.splitlines()),
    }


def get_txt(path):
    raw = Path(path).read_bytes()
    if not raw:
        return _text_stats("")
    try:
        text = raw.decode("utf-8-sig")
        encoding = "utf-8"
    except UnicodeDecodeError:
        encoding = chardet.detect(raw)["encoding"]
        if not encoding:
            return {}
        text = raw.decode(encoding)
    return {"encoding": encoding, **_text_stats(text)}


def get_rtf(path):
    raw = Path(path).read_bytes()
    if not raw.startswith(rb"{\rtf"):
        raise ValueError("нет заголовка RTF")
    codepage = re.search(rb"\\ansicpg(\d+)", raw)
    encoding = "cp" + codepage[1].decode() if codepage else "cp1252"
    source = raw.decode(encoding)
    data = {"encoding": encoding, **_text_stats(rtf_to_text(source, encoding=encoding))}
    for key in ("title", "author", "subject", "keywords"):
        match = re.search(r"{\\" + key + r"\b([^{}]*)}", source)
        if match:
            data[key] = rtf_to_text(match[1], encoding=encoding).strip()
    return data


def get_html(path):
    soup = BeautifulSoup(Path(path).read_bytes(), "html.parser")
    data = {
        "title": soup.title.get_text(strip=True) if soup.title else None,
        "language": soup.html.get("lang") if soup.html else None,
        "encoding": soup.original_encoding,
        "links": len(soup.find_all("a", href=True)),
        "images": len(soup.find_all("img")),
    }
    for key in ("author", "description", "keywords"):
        tag = soup.find("meta", attrs={"name": re.compile(f"^{key}$", re.I)})
        if tag:
            data[key] = tag.get("content")
    return data


READERS = {
    **dict.fromkeys(("jpg", "jpeg", "png", "gif", "webp"), get_image),
    **dict.fromkeys(("mp4", "mkv", "mov", "avi", "webm"), get_video),
    "docx": get_docx,
    "xlsx": get_xlsx,
    "pptx": get_pptx,
    "pdf": get_pdf,
    "txt": get_txt,
    "rtf": get_rtf,
    "html": get_html,
    "htm": get_html,
}
