"""Format routing, Windows output paths, and local conversion engines."""

from contextlib import contextmanager
import ctypes
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import tarfile
from tempfile import TemporaryDirectory
import uuid
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image, ImageOps, ImageSequence
from pillow_heif import register_heif_opener

import documents

DOCUMENTS = ("docx", "odt", "rtf", "txt", "md", "html")
IMAGES = ("png", "jpg", "webp", "avif", "heic", "gif", "bmp", "tiff", "ico")
IMAGE_INPUTS = (*IMAGES, "jfif", "tga", "psd")
AUDIO = ("mp3", "wav", "m4a", "aac", "flac", "ogg", "opus", "wma", "aiff")
AUDIO_INPUTS = (*AUDIO, "m4b", "amr", "ac3", "ape", "alac")
VIDEO = ("mp4", "mkv", "webm", "mov", "avi", "wmv", "mpeg")
VIDEO_INPUTS = (*VIDEO, "m4v", "3gp", "flv", "ts", "mts", "m2ts", "vob", "ogv")
SHEETS = ("xlsx", "xls", "xlsm", "xlsb", "ods", "csv", "tsv", "json")
SHEET_OUTPUTS = ("xlsx", "ods", "csv", "tsv", "json", "pdf")
ARCHIVES = ("zip", "tar", "tar.gz", "tar.bz2", "tar.xz")
ALIASES = {"jpeg": "jpg", "tif": "tiff", "htm": "html", "markdown": "md", "heif": "heic",
           "aif": "aiff", "mpg": "mpeg", "tgz": "tar.gz", "tbz": "tar.bz2",
           "tbz2": "tar.bz2", "txz": "tar.xz"}
LABELS = {
    "pdf": "PDF document", "docx": "Word document", "odt": "OpenDocument text",
    "rtf": "Rich text", "txt": "Plain text", "md": "Markdown", "html": "HTML document",
    "png": "PNG image", "jpg": "JPEG image", "webp": "WebP image", "avif": "AVIF image",
    "heic": "HEIC image", "gif": "GIF image", "bmp": "Bitmap image", "tiff": "TIFF image",
    "ico": "Windows icon", "xlsx": "Excel workbook", "ods": "OpenDocument spreadsheet",
    "csv": "CSV spreadsheet", "tsv": "Tab-separated values", "json": "JSON data",
    "mp3": "MP3 audio", "wav": "WAV audio", "m4a": "M4A audio", "aac": "AAC audio",
    "flac": "FLAC audio", "ogg": "Ogg Vorbis audio", "opus": "Opus audio",
    "wma": "Windows Media audio", "aiff": "AIFF audio", "mp4": "MP4 video",
    "mkv": "Matroska video", "webm": "WebM video", "mov": "QuickTime video",
    "avi": "AVI video", "wmv": "Windows Media video", "mpeg": "MPEG video",
    "zip": "ZIP archive", "tar": "TAR archive", "tar.gz": "Gzip-compressed TAR",
    "tar.bz2": "Bzip2-compressed TAR", "tar.xz": "XZ-compressed TAR",
    "pptx": "PowerPoint presentation",
}

register_heif_opener()


def source_format(path):
    name = Path(path).name.casefold()
    for extension in ARCHIVES[2:]:
        if name.endswith("." + extension):
            return extension
    extension = Path(name).suffix.lstrip(".")
    return ALIASES.get(extension, extension)


def targets(kind):
    if kind == "pdf":
        return ("docx", "txt", "png", "jpg")
    if kind in DOCUMENTS:
        choices = ("pdf", *DOCUMENTS)
    elif kind in IMAGE_INPUTS:
        choices = (*IMAGES, "pdf")
    elif kind in AUDIO_INPUTS:
        choices = AUDIO
    elif kind in VIDEO_INPUTS:
        choices = (*VIDEO, "gif", *AUDIO)
    elif kind in SHEETS:
        choices = SHEET_OUTPUTS
    elif kind in ARCHIVES:
        choices = ARCHIVES
    elif kind == "pptx":
        return ("pdf", "txt")
    else:
        return ()
    return tuple(item for item in choices if item != kind)


def downloads_directory():
    """Resolve the Windows Downloads known folder, including redirected locations."""
    if os.name == "nt":
        folder_id = (ctypes.c_ubyte * 16).from_buffer_copy(
            uuid.UUID("374DE290-123F-4565-9164-39C4925E467B").bytes_le
        )
        pointer = ctypes.c_void_p()
        from ctypes import wintypes
        get_folder = ctypes.windll.shell32.SHGetKnownFolderPath
        get_folder.argtypes = [ctypes.c_void_p, wintypes.DWORD, wintypes.HANDLE,
                               ctypes.POINTER(ctypes.c_void_p)]
        get_folder.restype = ctypes.c_long
        try:
            if get_folder(ctypes.byref(folder_id), 0, None, ctypes.byref(pointer)) == 0 and pointer.value:
                return Path(ctypes.wstring_at(pointer))
        finally:
            if pointer.value:
                ctypes.windll.ole32.CoTaskMemFree(pointer)
    return Path.home() / "Downloads"


def selected_path(value):
    value = value.strip().strip('"')
    if not value:
        raise ValueError("Choose a file or enter its path.")
    if "://" in value:
        raise ValueError("Enter a local Windows file path.")
    return _local_path(Path(os.path.expandvars(value)).expanduser())


def _local_path(path):
    if not path.is_absolute():
        raise ValueError("Enter the full path, such as C:\\Users\\You\\Downloads\\file.pdf.")
    original = path
    for location in (original, path.resolve()):
        if location.drive.startswith("\\\\") or (
            os.name == "nt" and location.anchor and ctypes.windll.kernel32.GetDriveTypeW(str(location.anchor)) == 4
        ):
            raise ValueError("Choose a file or folder on a local drive.")
    return path


def _output_stem(source, kind):
    extension = "." + kind
    if source.name.casefold().endswith(extension):
        return source.name[:-len(extension)][:180]
    return source.stem[:180]


def _publish(staged, directory, stem, extension):
    # Windows rename fails atomically if another conversion already claimed the name.
    counter = 0
    while True:
        suffix = f" ({counter})" if counter else ""
        candidate = directory / f"{stem}{suffix}.{extension}"
        try:
            if os.name == "nt":
                staged.rename(candidate)
            else:
                os.link(staged, candidate)
            return candidate
        except FileExistsError:
            counter += 1


def convert_file(source, target, output_dir=None, visual_pdf=False, *, author=None):
    source = _local_path(Path(source))
    if not source.is_file():
        raise ValueError("The source file could not be found.")
    kind = source_format(source)
    if target not in targets(kind):
        raise ValueError("This conversion is unavailable for the selected file type.")
    if author is not None and (kind, target) != ("docx", "pdf"):
        raise ValueError("The author option applies to DOCX to PDF.")
    output_dir = _local_path(Path(output_dir) if output_dir else downloads_directory())
    output_dir.mkdir(parents=True, exist_ok=True)
    extension = target
    if kind == "pdf" and target in {"jpg", "png"} and documents.pdf_page_count(source) > 1:
        extension = "zip"
    with TemporaryDirectory(prefix=".offline-convert-", dir=output_dir) as staging:
        staged = Path(staging) / f"converted.{extension}"
        note = _run_conversion(source, staged, kind, target, visual_pdf, author) or ""
        if not staged.is_file() or (extension not in {"csv", "tsv", "txt"} and not staged.stat().st_size):
            raise ValueError("The converter did not produce a file.")
        stem = _output_stem(source, kind)
        if extension == "zip" and kind == "pdf":
            stem += f" ({target.upper()} pages)"
        output = _publish(staged, output_dir, stem, extension)
    return output, note


def _run_conversion(source, destination, kind, target, visual, author):
    if kind == "docx" and target == "pdf":
        documents.docx_to_pdf(source, destination, author=author)
        return "Generated with ReportLab. Complex Word layouts may shift."
    if kind == "pdf":
        if target == "docx":
            return documents.pdf_to_docx(source, destination, visual)
        if target == "txt":
            return documents.pdf_to_text(source, destination)
        return documents.pdf_to_images(source, destination, target)
    if kind in DOCUMENTS:
        return documents.save_lines(documents.document_lines(source, kind), destination, target, source.stem)
    if kind in IMAGE_INPUTS:
        return convert_image(source, destination, target)
    if kind in AUDIO_INPUTS or kind in VIDEO_INPUTS:
        return convert_media(source, destination, kind, target)
    if kind in SHEETS:
        from office import convert_sheet
        return convert_sheet(source, destination, kind, target)
    if kind == "pptx":
        from office import convert_slide_deck
        return convert_slide_deck(source, destination, target)
    if kind in ARCHIVES:
        return convert_archive(source, destination, kind, target)
    raise ValueError("This file type is unavailable.")


def _rgb(picture):
    rgba = picture.convert("RGBA")
    background = Image.new("RGB", rgba.size, "white")
    background.paste(rgba, mask=rgba.getchannel("A"))
    return background


def convert_image(source, destination, target):
    with Image.open(source) as input_image:
        count = getattr(input_image, "n_frames", 1)
        multi = target in {"pdf", "tiff", "gif", "webp", "heic", "avif", "png"}
        frames = []
        durations = []
        for frame in ImageSequence.Iterator(input_image):
            picture = ImageOps.exif_transpose(frame)
            if target in {"pdf", "jpg", "bmp"}:
                picture = _rgb(picture)
            else:
                picture = picture.convert("RGBA")
            frames.append(picture)
            durations.append(max(10, int(frame.info.get("duration", 100) or 100)))
            if not multi:
                break
        settings = {}
        if len(frames) > 1:
            settings.update(save_all=True, append_images=frames[1:])
            if target in {"gif", "webp", "avif", "png"}:
                settings.update(loop=input_image.info.get("loop", 0), duration=durations)
        if target == "jpg":
            settings.update(quality=93, optimize=True)
        if target == "webp":
            settings.update(quality=90, method=4)
        if target == "ico":
            # ICO has a 256 px size limit. Pad small or narrow sources to a square.
            icon = ImageOps.contain(frames[0], (256, 256), Image.Resampling.LANCZOS)
            square = Image.new("RGBA", (256, 256))
            square.alpha_composite(icon, ((256 - icon.width) // 2, (256 - icon.height) // 2))
            frames[0] = square
            settings["sizes"] = [(size, size) for size in (16, 24, 32, 48, 64, 128, 256)]
        if target == "pdf":
            settings["resolution"] = 144
            settings["title"] = source.stem
        formats = {"jpg": "JPEG", "heic": "HEIF"}
        frames[0].save(destination, formats.get(target, target.upper()), **settings)
    if count > 1 and not multi:
        return "The first frame was saved."
    return ""


MEDIA_DEMUXERS = ",".join((
    "mov", "matroska", "webm", "avi", "asf", "mpeg", "mpegts", "flv", "ogg", "wav",
    "mp3", "flac", "aac", "aiff", "amr", "ac3", "ape", "m4v", "h264", "hevc",
))
AUDIO_OPTIONS = {
    "mp3": ("-c:a", "libmp3lame", "-q:a", "2"),
    "wav": ("-c:a", "pcm_s16le"),
    "m4a": ("-c:a", "aac", "-b:a", "192k"),
    "aac": ("-c:a", "aac", "-b:a", "192k"),
    "flac": ("-c:a", "flac"),
    "ogg": ("-c:a", "libvorbis", "-q:a", "5"),
    "opus": ("-c:a", "libopus", "-b:a", "128k"),
    "wma": ("-c:a", "wmav2", "-b:a", "192k", "-ac", "2"),
    "aiff": ("-c:a", "pcm_s16be"),
}
VIDEO_OPTIONS = {
    "mp4": ("-c:v", "libx264", "-preset", "fast", "-crf", "21", "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"),
    "mov": ("-c:v", "libx264", "-preset", "fast", "-crf", "21", "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"),
    "mkv": ("-c:v", "libx264", "-preset", "fast", "-crf", "21", "-c:a", "aac", "-b:a", "192k"),
    "webm": ("-c:v", "libvpx-vp9", "-crf", "30", "-b:v", "0", "-c:a", "libopus", "-b:a", "128k"),
    "avi": ("-c:v", "mpeg4", "-q:v", "4", "-c:a", "libmp3lame", "-q:a", "3"),
    "wmv": ("-c:v", "wmv2", "-q:v", "4", "-c:a", "wmav2", "-b:a", "160k", "-ac", "2"),
    "mpeg": ("-c:v", "mpeg2video", "-q:v", "4", "-r", "30", "-c:a", "mp2", "-b:a", "192k", "-ar", "44100", "-ac", "2"),
}


def _ffmpeg():
    root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    bundled = root / "media" / "ffmpeg.exe"
    if bundled.is_file():
        return str(bundled)
    found = shutil.which("ffmpeg")
    if found:
        return found
    raise ValueError("The local FFmpeg engine is missing. Open the packaged Windows executable.")


def convert_media(source, destination, kind, target):
    options = [
        "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
        "-protocol_whitelist", "file", "-format_whitelist", MEDIA_DEMUXERS,
        "-i", str(source), "-map_metadata", "-1", "-map_chapters", "-1",
    ]
    if target in AUDIO:
        options += ["-map", "0:a:0", "-vn", *AUDIO_OPTIONS[target]]
    elif target == "gif":
        filters = "fps=12,scale=w='min(640,iw)':h=-1:flags=lanczos,split[a][b];[a]palettegen[p];[b][p]paletteuse"
        options += ["-map", "0:v:0", "-an", "-filter:v", filters, "-loop", "0"]
    else:
        pad = "pad=ceil(iw/2)*2:ceil(ih/2)*2,format=yuv420p"
        options += ["-map", "0:v:0", "-map", "0:a:0?", "-vf", pad, *VIDEO_OPTIONS[target]]
    startup = {"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt" else {}
    result = subprocess.run(
        [_ffmpeg(), *options, str(destination)], stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
        stdin=subprocess.DEVNULL, encoding="utf-8", errors="replace", check=False, **startup,
    )
    if result.returncode:
        error = result.stderr.strip()
        if "matches no streams" in error:
            raise ValueError("The source file does not contain the required audio or video track.")
        details = next((line for line in reversed(error.splitlines()) if line.strip()), "")
        raise ValueError("FFmpeg could not read or convert this file." + (f" {details}" if details else ""))
    if kind in VIDEO_INPUTS and target in AUDIO:
        return "The first audio track was extracted."
    return ""


def _archive_name(name):
    clean = name.replace("\\", "/").rstrip("/")
    while clean.startswith("./"):
        clean = clean[2:]
    if clean in {"", "."}:
        return ""
    if clean.startswith("/") or any(part in {"", ".", ".."} or ":" in part for part in clean.split("/")):
        raise ValueError("The archive contains an invalid member path.")
    return clean


@contextmanager
def _archive_reader(source, kind):
    if kind == "zip":
        with ZipFile(source) as archive:
            def entries():
                for item in archive.infolist():
                    if stat.S_ISLNK(item.external_attr >> 16):
                        raise ValueError("This archive contains a link. Convert an archive with regular files and folders.")
                    if item.flag_bits & 1:
                        raise ValueError("This archive is password protected. Save an unlocked copy first.")
                    yield item.filename, item.is_dir(), item.file_size, lambda: archive.open(item)
            yield entries()
    else:
        with tarfile.open(source, "r:*") as archive:
            def entries():
                for item in archive:
                    if not (item.isfile() or item.isdir()):
                        raise ValueError("This archive contains links or special files.")
                    yield item.name, item.isdir(), item.size, lambda: archive.extractfile(item)
            yield entries()


def convert_archive(source, destination, kind, target):
    seen = set()
    modes = {"tar": "w", "tar.gz": "w:gz", "tar.bz2": "w:bz2", "tar.xz": "w:xz"}
    output = (ZipFile(destination, "w", compression=ZIP_DEFLATED) if target == "zip"
              else tarfile.open(destination, modes[target]))
    with output, _archive_reader(source, kind) as entries:
        for name, directory, size, open_entry in entries:
            name = _archive_name(name)
            if not name and directory:
                continue
            if not name or name.casefold() in seen:
                raise ValueError("The archive has duplicate or invalid entry names.")
            seen.add(name.casefold())
            if target == "zip":
                if directory:
                    output.mkdir(name + "/")
                else:
                    with open_entry() as incoming, output.open(name, "w", force_zip64=True) as outgoing:
                        shutil.copyfileobj(incoming, outgoing, length=1024 * 1024)
            else:
                member = tarfile.TarInfo(name)
                member.size = 0 if directory else size
                member.type = tarfile.DIRTYPE if directory else tarfile.REGTYPE
                member.mode = 0o755 if directory else 0o644
                if directory:
                    output.addfile(member)
                else:
                    with open_entry() as incoming:
                        output.addfile(member, incoming)
    return ""
