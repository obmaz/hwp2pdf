import os
import stat
from dataclasses import dataclass
from enum import Enum, auto
from itertools import count
from pathlib import Path
from tempfile import TemporaryDirectory

import pythoncom
import win32com.client as win32


HWP_EXTENSIONS = (".hwp", ".hwpx")


@dataclass(frozen=True)
class InputFile:
    source: Path
    relative_dir: Path = Path()


class Status(Enum):
    RUNNING = auto()
    SUCCESS = auto()
    FAILED = auto()
    STOPPED = auto()
    SKIPPED = auto()


@dataclass(frozen=True)
class FileUpdate:
    index: int
    status: Status
    detail: str = ""


@dataclass(frozen=True)
class BatchFinished:
    error: str = ""


class DocumentCleanupError(RuntimeError):
    pass


def find_input_files(path, on_error):
    path = Path(os.path.abspath(path))
    try:
        mode = path.stat().st_mode
    except OSError as exc:
        on_error(exc)
        return

    if stat.S_ISREG(mode) and path.suffix.lower() in HWP_EXTENSIONS:
        yield InputFile(path)
    if not stat.S_ISDIR(mode):
        return

    for directory, subdirectories, filenames in os.walk(path, onerror=on_error):
        directory = Path(directory)
        subdirectories.sort(key=str.casefold)
        # Windows junctions can lead back into the scanned tree.
        for name in subdirectories[:]:
            try:
                tag = (directory / name).lstat().st_reparse_tag
            except OSError as exc:
                on_error(exc)
                subdirectories.remove(name)
            else:
                if tag == stat.IO_REPARSE_TAG_MOUNT_POINT:
                    subdirectories.remove(name)
        relative_dir = directory.relative_to(path.parent)
        for name in sorted(filenames, key=str.casefold):
            source = directory / name
            if source.suffix.lower() in HWP_EXTENSIONS:
                yield InputFile(source, relative_dir)


def _publish_pdf(temporary_pdf, destination, stem):
    with temporary_pdf.open("rb") as pdf:
        has_header = pdf.read(5) == b"%PDF-"
        size = pdf.seek(0, os.SEEK_END)
        pdf.seek(max(0, size - 1024))
        has_trailer = pdf.read().rstrip().endswith(b"%%EOF")
    if not has_header or not has_trailer:
        raise ValueError("한글에서 완전한 PDF 파일을 생성하지 못했습니다.")

    encoded_stem = stem.encode("utf-16-le", errors="surrogatepass")
    for number in count(1):
        suffix = ".pdf" if number == 1 else f" ({number}).pdf"
        # A Windows filename component can contain up to 255 UTF-16 code units.
        stem_limit = 2 * (255 - len(suffix))
        candidate = encoded_stem[:stem_limit].decode("utf-16-le", errors="ignore")
        final_path = destination / f"{candidate}{suffix}"
        try:
            # Windows rename preserves an existing destination, even in a concurrent batch.
            temporary_pdf.rename(final_path)
        except FileExistsError:
            continue
        return


def _convert_file(hwp, input_file, output_dir, stop):
    source = input_file.source
    if not source.is_file():
        raise FileNotFoundError("원본 파일을 찾을 수 없습니다.")

    destination = output_dir / input_file.relative_dir
    destination.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".hwp2pdf-", dir=destination) as temporary:
        temporary_pdf = Path(temporary, "converted.pdf")
        try:
            if not hwp.Open(str(source), "", "lock:false"):
                raise RuntimeError("한글에서 원본 파일을 열지 못했습니다.")
            if stop.is_set():
                return False
            if not hwp.SaveAs(str(temporary_pdf), "PDF", ""):
                raise RuntimeError("한글에서 PDF 저장에 실패했습니다.")
        finally:
            try:
                hwp.Clear(1)  # hwpDiscard
            except Exception as exc:
                raise DocumentCleanupError(f"한글 문서를 닫지 못했습니다. {exc}") from exc

        if not temporary_pdf.is_file():
            raise FileNotFoundError("한글에서 PDF 파일을 생성하지 못했습니다.")
        _publish_pdf(temporary_pdf, destination, source.stem)
        return True


def convert_batch(files, output_dir, stop, report):
    hwp = None
    com_initialized = False
    finished = 0
    error = ""
    try:
        if not stop.is_set():
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            com_initialized = True
            hwp = win32.DispatchEx("HWPFrame.HwpObject", clsctx=pythoncom.CLSCTX_LOCAL_SERVER)
            hwp.XHwpWindows.Item(0).Visible = True
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")

            for index, input_file in enumerate(files):
                if stop.is_set():
                    break
                report(FileUpdate(index, Status.RUNNING))
                try:
                    converted = _convert_file(hwp, input_file, output_dir, stop)
                    update = FileUpdate(index, Status.SUCCESS if converted else Status.STOPPED)
                except (OSError, ValueError, RuntimeError, pythoncom.com_error) as exc:
                    update = FileUpdate(index, Status.FAILED, str(exc))
                    if isinstance(exc, DocumentCleanupError):
                        error = str(exc)
                report(update)
                finished += 1
                if error:
                    break
    except Exception as exc:
        error = f"한글 자동화 작업을 계속할 수 없습니다.\n{exc}"
    finally:
        try:
            if hwp is not None:
                hwp.Quit()
        except Exception as exc:
            error = "\n".join(filter(None, (error, f"한글을 종료하지 못했습니다.\n{exc}")))
        finally:
            hwp = None
            if com_initialized:
                pythoncom.CoUninitialize()

    remaining_status = Status.STOPPED if stop.is_set() else Status.SKIPPED
    for index in range(finished, len(files)):
        report(FileUpdate(index, remaining_status))
    report(BatchFinished(error))
