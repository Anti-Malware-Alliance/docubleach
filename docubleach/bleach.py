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
import zlib

from argparse import ArgumentParser
from os import rename, path, remove, listdir
from os.path import getsize, isdir
from shutil import make_archive, rmtree
from tempfile import NamedTemporaryFile
from zipfile import ZipFile
from olefile import OleFileIO
from oletools.olevba import VBA_Parser
from oletools.ppt_parser import PptParser
from xml.etree import ElementTree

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

bff_macro_folders = [
    "VBA",
    "Macros",
    "_VBA_PROJECT_CUR",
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

PPT_STREAM_NAME = "PowerPoint Document"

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


def macro_streams(ole):
    streams = []

    for stream in ole.listdir(streams=True):
        if stream[0] in bff_macro_folders:
            streams.append(stream)

    return streams


def stream_has_content(ole, stream):
    stream_size = ole.get_size(stream)
    stream_contents = ole.openstream(stream).read(stream_size)

    return stream_contents != bytes(bytearray(stream_size))


def ole_has_macros(ole):
    for stream in macro_streams(ole):
        if stream_has_content(ole, stream):
            return True

    return False


def zero_macro_streams(ole):
    macros_found = False

    for stream in macro_streams(ole):
        if stream_has_content(ole, stream):
            stream_size = ole.get_size(stream)
            ole.write_stream(stream, bytes(bytearray(stream_size)))
            macros_found = True

    return macros_found


def detect_macros(file):
    file_type = get_file_extension(file)

    if file_type == "ppt":
        return detect_ppt_macros(file)

    if file_type in bff_formats:
        with OleFileIO(file, write_mode=False) as ole:
            return ole_has_macros(ole)

    return VBA_Parser(file).detect_macros()


def detect_ppt_macros(file):
    with OleFileIO(file, write_mode=False) as ole:
        if ole_has_macros(ole):
            return True

        for _, blob in embedded_vba_projects(ole):
            with OleFileIO(blob) as project:
                if ole_has_macros(project):
                    return True

    return False


def is_vba_project(data):
    # storage records can also hold plain OLE or ActiveX data
    try:
        with OleFileIO(data) as project:
            return len(macro_streams(project)) > 0
    except Exception:
        return False


def embedded_vba_projects(ole):
    data = ole.openstream(PPT_STREAM_NAME).read(ole.get_size(PPT_STREAM_NAME))

    for storage in PptParser(ole, fast_fail=False).search_vba_storage():
        payload = data[storage.data_offset:storage.data_offset + storage.data_size]

        if storage.is_compressed:
            decompressor = zlib.decompressobj()
            payload = decompressor.decompress(payload) + decompressor.flush()

        if is_vba_project(payload):
            yield storage, payload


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


def bleach_vba_blob(blob):
    # olefile can only write to the streams of a real file, not to bytes in memory
    copy = NamedTemporaryFile(suffix=".bin", delete=False)
    copy.write(blob)
    copy.close()

    try:
        with OleFileIO(copy.name, write_mode=True) as ole:
            macros_found = zero_macro_streams(ole)

        with open(copy.name, "rb") as bleached:
            return bleached.read(), macros_found
    finally:
        remove(copy.name)


def remove_ppt_macros(file, notify=False):
    macros_found = False

    with OleFileIO(file, write_mode=True) as ole:
        macros_found = zero_macro_streams(ole)

        if ole.exists(PPT_STREAM_NAME):
            data = bytearray(ole.openstream(PPT_STREAM_NAME).read(ole.get_size(PPT_STREAM_NAME)))

            for storage, blob in embedded_vba_projects(ole):
                bleached, found = bleach_vba_blob(blob)
                macros_found = macros_found or found

                if storage.is_compressed:
                    payload = zlib.compress(bleached)

                    if len(payload) > storage.data_size:
                        raise IOError("bleached project does not fit its storage record")

                    # keep the record length unchanged by padding the
                    # compressed data with empty bytes
                    payload = payload + bytes(bytearray(storage.data_size - len(payload)))
                else:
                    payload = bleached

                data[storage.data_offset:storage.data_offset + storage.data_size] = payload

            ole.write_stream(PPT_STREAM_NAME, bytes(data))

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
