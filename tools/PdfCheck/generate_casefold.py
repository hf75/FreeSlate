"""Build the portable-collection folder index's Unicode default full case mappings.

Source files (the raw UTF-8 data and its license) live outside the product.
Use artifacts/pdf/sources or pass another cache folder as the first argument.
"""
import argparse
import hashlib
import pathlib
import struct

ROOT = pathlib.Path(__file__).resolve().parents[2]
TARGET = ROOT / 'src/FreeSlate'
SOURCE = 'https://www.unicode.org/Public/17.0.0/ucd/CaseFolding.txt'
LICENSE = 'https://www.unicode.org/license.txt'


def read(path, digest):
    data = path.read_bytes()
    if hashlib.sha256(data).hexdigest() != digest.lower():
        raise ValueError(f'Unexpected SHA-256 for {path.name}')
    return data.decode('utf-8')


def product(cache):
    mapping = {}
    for line in read(cache / 'CaseFolding-17.0.0.txt',
                     'ff8d8fefbf123574205085d6714c36149eb946d717a0c585c27f0f4ef58c4183').splitlines():
        content = line.partition('#')[0].strip()
        if not content:
            continue
        code, mode, text, _ = map(str.strip, content.split(';'))
        if mode in ('C', 'F'):
            mapping[int(code, 16)] = ''.join(chr(int(v, 16)) for v in text.split()).encode('utf-8')
    data = bytearray(struct.pack('<I', len(mapping)))
    for point, target in sorted(mapping.items()):
        data.extend(struct.pack('<IB', point, len(target)))
        data.extend(target)
    yield TARGET / 'Resources/PdfCaseFolding.bin', data
    license_text = read(cache / 'unicode-license.txt',
                        'e7a93b009565cfce55919a381437ac4db883e9da2126fa28b91d12732bc53d96')
    yield TARGET / 'Pdf/Unicode-NOTICE.txt', (
        'Unicode 17.0 full default case folding for PDF portable collections\n'
        'PdfCaseFolding.bin was derived from the C and F entries of\n'
        f'{SOURCE}\n{LICENSE}\n\n{license_text}').encode('utf-8')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('cache', type=pathlib.Path, nargs='?', default=ROOT / 'artifacts/pdf/sources')
    parser.add_argument('--check', action='store_true')
    args = parser.parse_args()
    for path, data in product(args.cache):
        if args.check:
            actual = path.read_bytes()
            if path.suffix == '.txt':
                actual = actual.replace(b'\r\n', b'\n')
            if actual != data:
                raise SystemExit(f'Stale Unicode data in {path}')
        else:
            path.write_bytes(data)
        print(path.name, len(data), hashlib.sha256(data).hexdigest())
