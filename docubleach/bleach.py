"""This module is designed to purge any and all macros and dynamic content from commonly used office formats.

VBA and OLE content in MS Office files can, and have sometimes been made to,
act as vehicles for malware delivery.

Microsoft has previously attempted to protect users from macros by disabling
them by default.

However, anybody is able to enable macros in an MS Office file before sending
them on to a potential victim.

This module enables users to simply and safely remove any and all
macros/dynamic content from MS Office files.

It is part of a suite of programs developed by the AntiMalware Alliance.

Visit https://github.com/Anti-Malware-Alliance for more details
about our organisation and projects.
"""
from argparse import ArgumentParser
from os import rename, path, remove, listdir
from os.path import getsize, isdir
from zipfile import ZipFile
from shutil import make_archive, rmtree
from olefile import OleFileIO
from oletools.olevba import VBA_Parser
from xml.etree import ElementTree

from docubleach.ole_macros import detect_ppt_macros, ole_has_macros, remove_ppt_macros, zero_macro_streams

ooxml_formats = [
    "docx",
    "docm",
    "dotx",
    "dotm",
    "pptx",
    "pptm",
    "potx",
    "potm",
    "ppsx",
    "ppsm",
    "xlsx",
    "xlsm",
    "xltx",
    "xltm",
]

ooxml_macro_folders = {
    "do": "word",
    "pp": "ppt",
    "po": "ppt",
    "xl": "xl",
}

bff_formats = [
    "doc",
    "ppt",
    "xls",
]

ooxml_relationship_folders = {
    "do": ["/word/_rels"],
    "pp": [
        "/ppt/notesMasters/_rels",
        "/ppt/notesSlides/_rels",
        "/ppt/slideLayouts/_rels",
        "/ppt/slideMasters/_rels",
        "/ppt/slides/_rels"
    ],
    "po": [
        "/ppt/notesMasters/_rels",
        "/ppt/notesSlides/_rels",
        "/ppt/slideLayouts/_rels",
        "/ppt/slideMasters/_rels",
        "/ppt/slides/_rels"
    ],
    "xl": ["/xl/worksheets/_rels"]
}

FILESIZE_LIMIT = 209715200


def detect_ooxml_hyperlinks(file, notify=False):
    file_type = get_file_extension(file)
    namespace = {"ns": "http://schemas.openxmlformats.org/package/2006/relationships"}
    relationship_folders = ooxml_relationship_folders.get(file_type[:2])

    hyperlinks = []

    for relationship_folder in relationship_folders:
        if isdir(file + "_temp" + relationship_folder):
            for relationship_file in listdir(file + "_temp" + relationship_folder):
                tree = ElementTree.parse(file + "_temp" + relationship_folder + "/" + relationship_file)
                root = tree.getroot()
                for relationship in root.findall("ns:Relationship", namespace):
                    if relationship.get("TargetMode") == "External":
                        hyperlink = relationship.get("Target")
                        if hyperlink:
                            hyperlinks.append(hyperlink)

    if notify and len(hyperlinks) > 0:
        for hyperlink in hyperlinks:
            print("Found hyperlink: " + hyperlink)

    return hyperlinks


def detect_macros(file):
    file_type = get_file_extension(file)

    if file_type == "ppt":
        return detect_ppt_macros(file)

    if file_type in bff_formats:
        with OleFileIO(file, write_mode=False) as ole:
            return ole_has_macros(ole)

    return VBA_Parser(file).detect_macros()


def remove_macros(file, notify=False):
    file_type = get_file_extension(file)

    if file_type in ooxml_formats:
        unzip_file(file)
        detect_ooxml_hyperlinks(file, notify)
        remove_ooxml_macros(file, notify)
        rezip_file(file)

    if file_type in bff_formats:
        if file_type == "ppt":
            remove_ppt_macros(file, notify)
        else:
            remove_bff_macros(file, notify)


def remove_bff_macros(file, notify):
    with OleFileIO(file, write_mode=True) as ole:
        macros_found = zero_macro_streams(ole)

    if notify:
        if macros_found:
            print("Macros detected and removed.")
        else:
            print("No macros detected.")


def remove_ooxml_macros(file, notify):
    macros_found = False

    macro_folder = ooxml_macro_folders.get(get_file_extension(file)[:2])

    if path.exists(file + f"_temp/{macro_folder}/vbaProject.bin"):
        remove(file + f"_temp/{macro_folder}/vbaProject.bin")
        macros_found = True

    if path.exists(file + f"_temp/{macro_folder}/vbaData.xml"):
        remove(file + f"_temp/{macro_folder}/vbaData.xml")
        macros_found = True

    if notify:
        if macros_found:
            print("Macros detected and removed.")
        else:
            print("No macros detected.")


def unzip_file(file):
    rename(file, file + ".zip")

    with ZipFile(file + ".zip", 'r') as zip_ref:
        zip_ref.extractall(file + "_temp")

    remove(file + ".zip")


def rezip_file(file):
    make_archive(file, "zip", file + "_temp")
    rename(file + ".zip", file)
    rmtree(file + "_temp")


def validate_file(file):
    if get_file_extension(file) in ooxml_formats + bff_formats:
        if getsize(file) < FILESIZE_LIMIT:
            return True
        else:
            print("File exceeds size limit.")
            return False
    else:
        print("Unsupported file format.")
        return False


def get_file_extension(file):
    return file.split(".")[-1].lower()


def main():
    parser = ArgumentParser()
    parser.add_argument("file", help="file to be bleached")
    parser.add_argument("-c", help="notify if macros or potentially dangerous "
                                   "content is found", action="store_true")
    args = parser.parse_args()

    if validate_file(args.file):
        remove_macros(args.file, args.c)


if __name__ == "__main__":
    main()
