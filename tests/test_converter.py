import os
import subprocess
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest.mock import Mock, patch

import pythoncom

from src.converter import (
    BatchFinished,
    FileUpdate,
    InputFile,
    Status,
    _publish_pdf,
    convert_batch,
    find_input_files,
)


PDF_BYTES = b"%PDF-1.4\n%%EOF\n"


class ConversionTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.output = self.folder / "output"
        self.output.mkdir()
        self.stop = Event()
        self.hwp = Mock()
        self.hwp.Open.return_value = True
        self.hwp.SaveAs.side_effect = self.write_pdf
        self.events = []

    def write_pdf(self, path, *_):
        Path(path).write_bytes(PDF_BYTES)
        return True

    def input_file(self, name, relative_dir=Path()):
        path = self.folder / name
        path.write_bytes(b"source")
        return InputFile(path, relative_dir)

    def run_batch(self, *files):
        with (
            patch("src.converter.win32.DispatchEx", return_value=self.hwp) as dispatch,
            patch("src.converter.pythoncom.CoInitializeEx") as initialize,
            patch("src.converter.pythoncom.CoUninitialize") as uninitialize,
        ):
            convert_batch(files, self.output, self.stop, self.events.append)
            if dispatch.called:
                dispatch.assert_called_once_with("HWPFrame.HwpObject", clsctx=pythoncom.CLSCTX_LOCAL_SERVER)
                self.hwp.Quit.assert_called_once()
                initialize.assert_called_once_with(pythoncom.COINIT_APARTMENTTHREADED)
                uninitialize.assert_called_once()
        return [event.status for event in self.events if isinstance(event, FileUpdate)]

    def test_both_formats_and_existing_pdfs_get_distinct_names(self):
        relative_dir = Path("nested", "documents")
        first = self.input_file("same.hwp", relative_dir)
        second = self.input_file("same.hwpx", relative_dir)
        target = self.output / relative_dir
        target.mkdir(parents=True)
        original = target / "same.pdf"
        original.write_bytes(b"existing")

        self.assertEqual(self.run_batch(first, second), [Status.RUNNING, Status.SUCCESS] * 2)
        self.assertEqual([call.args[1] for call in self.hwp.Open.call_args_list], ["", ""])
        self.assertEqual(original.read_bytes(), b"existing")
        self.assertEqual((target / "same (2).pdf").read_bytes(), PDF_BYTES)
        self.assertEqual((target / "same (3).pdf").read_bytes(), PDF_BYTES)
        self.assertEqual(len(list(target.iterdir())), 3)
        self.assertEqual(self.events[-1], BatchFinished())

    def test_open_failure_preserves_existing_pdf_and_continues_to_next_file(self):
        bad = self.input_file("bad.hwp")
        good = self.input_file("good.hwpx")
        original = self.output / "bad.pdf"
        original.write_bytes(b"existing")
        self.hwp.Open.side_effect = [False, True]

        self.assertEqual(self.run_batch(bad, good), [
            Status.RUNNING, Status.FAILED, Status.RUNNING, Status.SUCCESS,
        ])
        self.hwp.SaveAs.assert_called_once()
        self.assertEqual(self.hwp.Clear.call_count, 2)
        self.assertEqual(original.read_bytes(), b"existing")
        self.assertEqual((self.output / "good.pdf").read_bytes(), PDF_BYTES)

    def test_collision_with_maximum_length_stem(self):
        stem = "r" * 246 + "🐍🐍r"
        temporary_pdf = self.output / "temporary.pdf"
        temporary_pdf.write_bytes(PDF_BYTES)

        with patch.object(Path, "rename", autospec=True) as rename:
            rename.side_effect = [FileExistsError, None]
            _publish_pdf(temporary_pdf, self.output, stem)
        self.assertEqual(rename.call_args_list[0].args[1].name, f"{stem}.pdf")
        self.assertEqual(rename.call_args_list[1].args[1].name, f"{stem[:-3]} (2).pdf")

    def test_failed_or_incomplete_export_never_leaves_a_pdf(self):
        failed = self.input_file("failed.hwp")
        incomplete = self.input_file("incomplete.hwp")
        missing = self.input_file("missing.hwp")

        def save(path, *_):
            name = self.hwp.Open.call_args.args[0]
            if name == str(failed.source):
                self.write_pdf(path)
                return False
            if name == str(incomplete.source):
                Path(path).write_bytes(b"%PDF-1.4\n")
            return True

        self.hwp.SaveAs.side_effect = save
        self.assertEqual(self.run_batch(failed, incomplete, missing), [Status.RUNNING, Status.FAILED] * 3)
        self.assertEqual(list(self.output.iterdir()), [])
        self.assertEqual(self.hwp.Clear.call_count, 3)

    def test_stop_during_open_closes_the_document_and_skips_export(self):
        first = self.input_file("first.hwp")
        second = self.input_file("second.hwp")

        def open_and_stop(*_):
            self.stop.set()
            return True

        self.hwp.Open.side_effect = open_and_stop
        self.assertEqual(self.run_batch(first, second), [Status.RUNNING, Status.STOPPED, Status.STOPPED])
        self.hwp.SaveAs.assert_not_called()
        self.hwp.Clear.assert_called_once_with(1)
        self.assertEqual(list(self.output.iterdir()), [])

    def test_stop_during_save_preserves_completed_result(self):
        first = self.input_file("first.hwp")
        second = self.input_file("second.hwp")

        def save_and_stop(path, *_):
            self.stop.set()
            return self.write_pdf(path)

        self.hwp.SaveAs.side_effect = save_and_stop
        self.assertEqual(self.run_batch(first, second), [Status.RUNNING, Status.SUCCESS, Status.STOPPED])
        self.assertEqual((self.output / "first.pdf").read_bytes(), PDF_BYTES)
        self.assertFalse((self.output / "second.pdf").exists())

    def test_document_cleanup_failure_marks_remaining_files_as_skipped(self):
        first = self.input_file("first.hwp")
        second = self.input_file("second.hwp")
        self.hwp.Clear.side_effect = pythoncom.com_error("close failed")

        self.assertEqual(self.run_batch(first, second), [Status.RUNNING, Status.FAILED, Status.SKIPPED])
        self.assertIn("close failed", self.events[-1].error)
        self.assertEqual(list(self.output.iterdir()), [])

    def test_quit_failure_keeps_conversion_results_and_releases_com(self):
        first = self.input_file("first.hwp")
        self.hwp.Quit.side_effect = pythoncom.com_error("quit failed")

        self.assertEqual(self.run_batch(first), [Status.RUNNING, Status.SUCCESS])
        self.assertIn("quit failed", self.events[-1].error)
        self.assertEqual((self.output / "first.pdf").read_bytes(), PDF_BYTES)

    def test_partial_initialization_still_quits_hwp_and_releases_com(self):
        first = self.input_file("first.hwp")
        self.hwp.XHwpWindows.Item.side_effect = pythoncom.com_error("window failed")

        self.assertEqual(self.run_batch(first), [Status.SKIPPED])
        self.assertIn("window failed", self.events[-1].error)
        self.hwp.Open.assert_not_called()

    def test_stop_before_start_does_not_initialize_com(self):
        self.stop.set()
        first = self.input_file("first.hwp")

        with patch("src.converter.pythoncom.CoInitializeEx") as initialize:
            convert_batch([first], self.output, self.stop, self.events.append)
        initialize.assert_not_called()
        self.assertEqual(self.events, [FileUpdate(0, Status.STOPPED), BatchFinished()])


class InputDiscoveryTests(unittest.TestCase):
    def test_folder_drop_keeps_relative_structure_and_skips_junction_cycle(self):
        with TemporaryDirectory() as temporary:
            root = Path(temporary, "batch")
            nested = root / "nested"
            nested.mkdir(parents=True)
            (nested / "report.HWPX").touch()
            (nested / "ignore.txt").touch()
            junction = nested / "cycle"
            subprocess.run(
                ["cmd.exe", "/d", "/c", "mklink", "/J", os.fspath(junction), os.fspath(root)],
                check=True, capture_output=True,
            )
            try:
                errors = []
                self.assertEqual(list(find_input_files(root, errors.append)), [
                    InputFile(nested / "report.HWPX", Path("batch", "nested")),
                ])
                self.assertEqual(errors, [])
            finally:
                junction.rmdir()


if __name__ == "__main__":
    unittest.main()
