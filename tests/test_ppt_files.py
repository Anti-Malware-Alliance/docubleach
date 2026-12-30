"""These tests are designed to test the tool's compatibility with legacy
PowerPoint files.

Each test runs the 'bleach' on their respective file.

The 'bleached' files are then scanned for macros using the 'detect_macros'
function and their embedded VBA projects are checked to be emptied rather
than deleted.

Valid files containing macros are restored to their original form after
testing to ensure test repeatability.

All tests are written for and conducted using pytest.
"""
from os import listdir, remove, rename
from os.path import getsize
from shutil import copyfile

from olefile import OleFileIO

from docubleach.bleach import detect_macros, remove_macros
from docubleach.ole_macros import embedded_vba_projects, ole_has_macros


test_dir = "tests/test_files/bff_files/"


def setup_module():
    for file in listdir(test_dir):
        copyfile(test_dir + file, test_dir + file + ".bak")


def teardown_module():
    for file in listdir(test_dir):
        if file.split(".")[-1] != "bak":
            remove(test_dir + file)

    for file in listdir(test_dir):
        if file.split(".")[-1] == "bak":
            rename(test_dir + file, test_dir + file[:-4])


def test_legacy_powerpoint_presentation():
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"
    file_size = getsize(test_file)

    remove_macros(test_file)

    assert getsize(test_file) == file_size
    assert detect_macros(test_file) is False

    # the embedded vba project is emptied, not deleted
    with OleFileIO(test_file, write_mode=False) as ole:
        projects = list(embedded_vba_projects(ole))

    assert len(projects) == 1

    with OleFileIO(projects[0][1], write_mode=False) as project:
        assert ole_has_macros(project) is False


def test_bleach_is_idempotent():
    test_file = f"{test_dir}legacy_powerpoint_presentation.ppt"

    remove_macros(test_file)
    bleached = open(test_file, "rb").read()

    remove_macros(test_file)

    assert open(test_file, "rb").read() == bleached
