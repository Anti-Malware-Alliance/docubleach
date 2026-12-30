"""These tests are designed to test the tool's helpers for finding embedded
VBA projects in legacy PowerPoint files.

All tests are written for and conducted using pytest.
"""
from os import remove
from tempfile import NamedTemporaryFile

from olefile import OleFileIO

from docubleach.ole_macros import (
    bleach_vba_blob,
    detect_ppt_macros,
    embedded_vba_projects,
    is_vba_project,
    ole_has_macros,
    zero_macro_streams,
)

test_dir = "tests/test_files/bff_files/"


def test_vba_project_is_stored_in_powerpoint_stream():
    """Legacy PowerPoint embeds its VBA project as a compressed storage
    record inside the PowerPoint Document stream."""
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    with OleFileIO(test_file, write_mode=False) as ole:
        projects = list(embedded_vba_projects(ole))

    assert len(projects) == 1

    storage, blob = projects[0]
    assert storage.is_compressed is True

    with OleFileIO(blob, write_mode=False) as project:
        streams = ["/".join(stream) for stream in project.listdir(streams=True)]
        assert "VBA/Module1" in streams
        assert ole_has_macros(project) is True


def test_ole_has_macros_is_false_without_vba_storages():
    # the macro fixture's own top level has no VBA storages, its project
    # lives in the embedded compound file instead
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    with OleFileIO(test_file, write_mode=False) as ole:
        assert ole_has_macros(ole) is False


def test_is_vba_project_rejects_non_ole_data():
    assert is_vba_project(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(100)) is False
    assert is_vba_project(b"") is False


def test_zero_macro_streams():
    test_file = f"{test_dir}legacy_word_document.doc"
    copy = NamedTemporaryFile(suffix=".doc", delete=False)
    copy.write(open(test_file, "rb").read())
    copy.close()

    try:
        with OleFileIO(copy.name, write_mode=True) as ole:
            assert zero_macro_streams(ole) is True

        with OleFileIO(copy.name, write_mode=False) as ole:
            assert ole_has_macros(ole) is False

        with OleFileIO(copy.name, write_mode=True) as ole:
            assert zero_macro_streams(ole) is False
    finally:
        remove(copy.name)


def test_bleach_vba_blob_zeros_macros():
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    with OleFileIO(test_file, write_mode=False) as ole:
        _, blob = next(embedded_vba_projects(ole))

    bleached, macros_found = bleach_vba_blob(blob)

    assert macros_found is True
    assert len(bleached) == len(blob)
    assert is_vba_project(bleached) is True

    with OleFileIO(bleached, write_mode=False) as project:
        assert ole_has_macros(project) is False


def test_bleach_vba_blob_is_idempotent():
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    with OleFileIO(test_file, write_mode=False) as ole:
        _, blob = next(embedded_vba_projects(ole))

    once, first_found = bleach_vba_blob(blob)
    twice, second_found = bleach_vba_blob(once)

    assert first_found is True
    assert second_found is False
    assert twice == once


def test_detect_ppt_macros():
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"
    assert detect_ppt_macros(test_file) is True


def test_detect_macros_detects_ppt_files():
    from docubleach.bleach import detect_macros

    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"
    assert detect_macros(test_file) is True
