"""Update the existing XLSM package, preserving native workbook parts.

Development dependency: oletools==0.60.2 (includes olefile). Not needed by users.
MS-OVBA: module source is CP949 + CRLF; MODULEOFFSET=0 and _VBA_PROJECT
version=FFFF force Excel to compile edited source instead of running old p-code.
https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/ef7087ac-3974-4452-aab2-7dba2214d239
"""
import argparse
import io
import math
import re
import struct
import zipfile
from pathlib import Path

import olefile
from oletools.olevba import VBA_Project, decompress_stream

ROOT = Path(__file__).resolve().parents[1]
FREE, END, FAT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def compress(data):
    """MS-OVBA 2.4.1; verify with the independent oletools decoder."""
    output = bytearray(b'\x01')
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        packed = bytearray()
        pos = 0
        while pos < len(chunk):
            flag_pos = len(packed)
            packed.append(0)
            for bit in range(8):
                if pos == len(chunk):
                    break
                bits = max(4, (pos - 1).bit_length())
                limit = min((0xFFFF >> bits) + 3, len(chunk) - pos)
                best_len, best_offset = 0, 0
                # The input is small; bounded backwards search keeps the writer simple.
                for previous in range(pos - 1, -1, -1):
                    length = 0
                    while length < limit and chunk[previous + length] == chunk[pos + length]:
                        length += 1
                    if length > best_len:
                        best_len, best_offset = length, pos - previous
                    if best_len == limit:
                        break
                if best_len >= 3:
                    packed[flag_pos] |= 1 << bit
                    packed.extend(struct.pack('<H', ((best_offset - 1) << (16 - bits)) | (best_len - 3)))
                    pos += best_len
                else:
                    packed.append(chunk[pos])
                    pos += 1
        if len(packed) <= 4096:
            output.extend(struct.pack('<H', 0xB000 | (len(packed) - 1)))
            output.extend(packed)
        else:
            if len(chunk) != 4096:
                raise ValueError('Uncompressible partial chunk')
            output.extend(b'\xff\x3f' + chunk)
    assert decompress_stream(output) == data
    return bytes(output)


def write_cfb(streams):
    """Small CFB v3 writer; stream names include the VBA storage path."""
    paths = {()}
    for path in streams:
        paths.update(path[:n] for n in range(1, len(path) + 1))
    paths = [()] + sorted(paths - {()})
    ids = {path: i for i, path in enumerate(paths)}
    entries = [bytearray(128) for _ in paths]
    sectors, chains, mini, mini_fat = [], [], bytearray(), []

    def allocate(data):
        if not data:
            return END
        start = len(sectors)
        count = math.ceil(len(data) / 512)
        data = data.ljust(count * 512, b'\0')
        sectors.extend(data[i:i + 512] for i in range(0, len(data), 512))
        chains.extend([start + i + 1 for i in range(count - 1)] + [END])
        return start

    for path, entry in zip(paths, entries):
        name = (path[-1] if path else 'Root Entry').encode('utf-16le') + b'\0\0'
        if len(name) > 64:
            raise ValueError('CFB name too long')
        entry[:len(name)] = name
        struct.pack_into('<HBBIII', entry, 64, len(name), 5 if not path else (2 if path in streams else 1), 1, FREE, FREE, FREE)
        data = streams.get(path, b'')
        if 0 < len(data) < 4096:
            first = len(mini_fat)
            count = math.ceil(len(data) / 64)
            mini.extend(data.ljust(count * 64, b'\0'))
            mini_fat.extend([first + i + 1 for i in range(count - 1)] + [END])
        else:
            first = allocate(data)
        struct.pack_into('<IQ', entry, 116, first, len(data))

    def tree(children):
        if not children:
            return FREE
        middle = len(children) // 2
        root = ids[children[middle]]
        struct.pack_into('<II', entries[root], 68, tree(children[:middle]), tree(children[middle + 1:]))
        return root

    for parent in paths:
        children = [p for p in paths if p and p[:-1] == parent]
        children.sort(key=lambda p: (len(p[-1].encode('utf-16le')), p[-1].upper().encode('utf-16be')))
        struct.pack_into('<I', entries[ids[parent]], 76, tree(children))
    struct.pack_into('<IQ', entries[0], 116, allocate(bytes(mini)), len(mini))
    mini_first = allocate(b''.join(struct.pack('<I', x) for x in mini_fat).ljust(math.ceil(len(mini_fat) / 128) * 512, b'\xff'))
    dir_first = allocate(b''.join(entries))
    fat_count = 1
    while fat_count * 128 < len(sectors) + fat_count:
        fat_count += 1
    if fat_count > 109:
        raise ValueError('Workbook VBA project exceeds the small CFB writer limit')
    fat_start = len(sectors)
    fat = chains + [FAT] * fat_count
    fat.extend([FREE] * (fat_count * 128 - len(fat)))
    table = b''.join(struct.pack('<I', x) for x in fat)
    sectors.extend(table[i:i + 512] for i in range(0, len(table), 512))
    header = bytearray(512)
    header[:8] = bytes.fromhex('D0CF11E0A1B11AE1')
    struct.pack_into('<HHHHH', header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into('<IIIIIIIII', header, 40, 0, fat_count, dir_first, 0, 4096, mini_first, math.ceil(len(mini_fat) / 128), END, 0)
    struct.pack_into('<109I', header, 76, *list(range(fat_start, fat_start + fat_count)), *([FREE] * (109 - fat_count)))
    result = bytes(header) + b''.join(sectors)
    with olefile.OleFileIO(result) as check:
        assert {tuple(p): check.openstream(p).read() for p in check.listdir()} == streams
    return result


def patch_vba(binary, source_dir):
    with olefile.OleFileIO(binary) as ole:
        project = VBA_Project(ole, '', 'PROJECT', 'VBA/dir', relaxed=False)
        project.parse_project_stream()
        list(project.parse_modules())
        streams = {tuple(p): ole.openstream(p).read() for p in ole.listdir() if not p[-1].startswith('__SRP_')}
        directory = bytearray(decompress_stream(streams[('VBA', 'dir')]))
        cursor = 0
        for module in project.modules:
            file_name = 'ThisWorkbook.cls' if module.name == '현재_통합_문서' else module.filename
            source = (source_dir / file_name).read_text(encoding='utf-8').replace('\r\n', '\n').replace('\n', '\r\n')
            if f'Attribute VB_Name = "{module.name}"' not in source:
                raise ValueError(f'Module name mismatch: {file_name}')
            name = module.name.encode(project.codec)
            marker = struct.pack('<HI', 0x19, len(name)) + name
            cursor = directory.index(marker, cursor) + len(marker)
            offset_pos = directory.index(struct.pack('<HI', 0x31, 4), cursor) + 6
            assert struct.unpack_from('<I', directory, offset_pos)[0] == module.textoffset
            struct.pack_into('<I', directory, offset_pos, 0)
            streams[('VBA', module.streamname)] = compress(source.encode(project.codec))
        streams[('VBA', 'dir')] = compress(bytes(directory))
        streams[('VBA', '_VBA_PROJECT')] = bytes.fromhex('CC61FFFF000300')
    return write_cfb(streams)


def build(source, destination):
    with zipfile.ZipFile(source) as archive:
        parts = {item.filename: archive.read(item) for item in archive.infolist()}
        infos = archive.infolist()
    parts['xl/vbaProject.bin'] = patch_vba(parts['xl/vbaProject.bin'], ROOT / '0_excel_macro/src')
    result = io.BytesIO()
    with zipfile.ZipFile(result, 'w', zipfile.ZIP_DEFLATED) as archive:
        for info in infos:
            archive.writestr(info, parts[info.filename])
    destination.write_bytes(result.getvalue())
    print(f'Saved {destination}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    build(args.input, args.output)
