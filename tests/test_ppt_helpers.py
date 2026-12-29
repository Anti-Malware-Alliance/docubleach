"""These tests are designed to test the tool's helpers for finding embedded
VBA projects in legacy PowerPoint files.

All tests are written for and conducted using pytest.
"""
from olefile import OleFileIO

from docubleach.ole_macros import (
    PPT_STREAM_NAME,
    find_magic_positions,
    ole_has_macros,
    open_embedded_cfb,
)

test_dir = "tests/test_files/bff_files/"


def test_vba_project_is_embedded_in_ppt_stream():
    """Legacy PowerPoint stores its VBA project inside the PowerPoint
    Document stream rather than in top-level storages like .doc and .xls."""
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    with OleFileIO(test_file, write_mode=False) as ole:
        top_level = {s[0] for s in ole.listdir(streams=True)}
        assert "VBA" not in top_level
        assert "_VBA_PROJECT_CUR" not in top_level

        data = ole.openstream(PPT_STREAM_NAME).read(ole.get_size(PPT_STREAM_NAME))
        positions = find_magic_positions(data)
        assert positions

        blob = open_embedded_cfb(data, positions[0])
        assert blob is not None
        try:
            assert any(s[0] == "VBA" for s in blob.listdir(streams=True))
            assert ole_has_macros(blob) is True
        finally:
            blob.close()
