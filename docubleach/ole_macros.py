"""This module is designed to find and purge VBA projects stored in the
binary file formats of MS Office documents.

Legacy Word and Excel files keep their VBA projects in top-level storages.
Legacy PowerPoint files instead embed the VBA project as a standalone OLE
compound file inside a storage record of the "PowerPoint Document" stream,
usually compressed, so this module locates those records and decompresses
the embedded project when needed.

Macros are removed by replacing macro stream contents with empty bytes of
the same size, leaving every other byte of the file untouched.
"""
import zlib

from os import remove
from tempfile import NamedTemporaryFile

from olefile import OleFileIO
from oletools.ppt_parser import PptParser

PPT_STREAM_NAME = "PowerPoint Document"

# streams below these storages hold the macro code
bff_macro_folders = [
    "VBA",
    "Macros",
    "_VBA_PROJECT_CUR",
]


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
        # check if the stream is already empty (bleached)
        if stream_has_content(ole, stream):
            stream_size = ole.get_size(stream)
            ole.write_stream(stream, bytes(bytearray(stream_size)))
            macros_found = True

    return macros_found


def is_vba_project(data):
    # embedded storages can also hold plain OLE or ActiveX data, so only
    # data that parses as a compound file with macro storages counts
    try:
        with OleFileIO(data) as project:
            return len(macro_streams(project)) > 0
    except Exception:
        return False


def embedded_vba_projects(ole):
    """Yield the storage record and embedded project data of every VBA
    project found in the PowerPoint Document stream of a legacy file."""
    data = ole.openstream(PPT_STREAM_NAME).read(ole.get_size(PPT_STREAM_NAME))

    for storage in PptParser(ole, fast_fail=False).search_vba_storage():
        payload = data[storage.data_offset:storage.data_offset + storage.data_size]

        if storage.is_compressed:
            decompressor = zlib.decompressobj()
            payload = decompressor.decompress(payload) + decompressor.flush()

        if is_vba_project(payload):
            yield storage, payload


def bleach_vba_blob(blob):
    """Replace the macro stream contents of an embedded VBA project with
    empty bytes, preserving every stream size."""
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


def detect_ppt_macros(file):
    """True if a legacy PowerPoint file still holds macro streams, either
    in a top-level storage or in an embedded VBA project."""
    with OleFileIO(file, write_mode=False) as ole:
        if ole_has_macros(ole):
            return True

        for _, blob in embedded_vba_projects(ole):
            with OleFileIO(blob) as project:
                if ole_has_macros(project):
                    return True

    return False


def remove_ppt_macros(file, notify=False):
    """Replace the macro stream contents of every VBA project embedded in
    a legacy PowerPoint file, in place."""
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
