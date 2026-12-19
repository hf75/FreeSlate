"""Independent, byte-level audio comparisons. Run on locally generated samples only."""
import argparse
import io
import json
from pathlib import Path
import math
import struct
import subprocess
import tempfile
import wave

from test_sound import sound
import test_pdf as core


def ffmpeg(*args):
    return subprocess.check_output(["ffmpeg", "-nostdin", "-v", "error", *args], timeout=30)


def samples(channels, frames=8064):
    return b"".join(struct.pack("<h", round(23000 * math.sin((i + 17) * .029 * (c + 1)) + (i*37+c*71) % 512))
                    for i in range(frames) for c in range(channels))


def codecs():
    for kind, suffix, names in [
        ("WAVE", ".wav", "pcm_s16le pcm_u8 pcm_s24le pcm_s32le pcm_f32le pcm_f64le pcm_mulaw pcm_alaw adpcm_ima_wav adpcm_ms"),
        ("AIFF", ".aiff", "pcm_s8 pcm_s16be pcm_s24be pcm_s32be pcm_s16le pcm_f32be pcm_f64be pcm_mulaw pcm_alaw adpcm_ima_qt"),
        ("AU", ".au", "pcm_s8 pcm_s16be pcm_s24be pcm_s32be pcm_f32be pcm_f64be pcm_mulaw pcm_alaw"),
    ]:
        for name in names.split():
            yield kind, suffix, name


def compare(work, channels, family, suffix, codec):
    raw = work / "input.s16"
    raw.write_bytes(samples(channels))
    target = work / ("encoded" + suffix)
    ffmpeg("-y", "-ar", "22050", "-ac", str(channels), "-f", "s16le", "-i", raw,
           "-c:a", codec, "-bitexact", target)
    expected = ffmpeg("-i", target, "-f", "s16le", "-")
    payload = target.read_bytes()
    if family == "AIFF":
        family = payload[8:12].decode("ascii")
    source = work / "wrapped.pdf"
    data = sound(payload, b"/R 22050 /C %d /B 16 /E /Signed /CO /%s" % (channels, family.encode("ascii")))
    source.write_bytes(data)
    wav = work / (family + codec + str(channels) + ".wav")
    proc = subprocess.run([*core.CHECK, "extract-media", source, "0", "0", wav, "--wave"],
                          capture_output=True, timeout=30)
    assert source.read_bytes() == data
    record = dict(container=family, codec=codec, channels=channels, samples=len(expected)//2)
    if proc.returncode:
        return dict(**record, error=proc.stderr.decode(errors="replace").strip())
    with wave.open(str(wav)) as f:
        assert (f.getnchannels(), f.getframerate(), f.getsampwidth()) == (channels, 22050, 2)
        actual = f.readframes(f.getnframes())
    if actual == expected:
        return dict(**record, exact=True)
    # FFmpeg decodes through the final ADPCM block, including encoder
    # padding. Check every declared frame, then independently compare all
    # block samples in a second file with no optional length instruction.
    if codec in ("adpcm_ima_wav", "adpcm_ms") and len(expected) > len(actual):
        pos = 12
        while pos < len(payload) and payload[pos:pos+4] != b"fact":
            length, = struct.unpack_from("<I", payload, pos+4)
            pos += 8 + length + (length & 1)
        if pos + 12 > len(payload):
            raise ValueError("Missing length instruction")
        frames, = struct.unpack_from("<I", payload, pos+8)
        assert frames == 8064 and len(actual) == frames*channels*2 and actual == expected[:len(actual)]
        all_blocks = payload[:pos] + b"JUNK" + payload[pos+4:]
        extra = sound(all_blocks, b"/R 22050 /C %d /B 16 /E /Signed /CO /WAVE" % channels)
        source.write_bytes(extra)
        untrimmed = work / ("blocks" + wav.name)
        subprocess.run([*core.CHECK, "extract-media", source, "0", "0", untrimmed, "--wave"],
                       capture_output=True, timeout=30, check=True)
        assert source.read_bytes() == extra
        with wave.open(str(untrimmed)) as f:
            assert f.readframes(f.getnframes()) == expected
        return dict(**record, exact=True, declared=frames*channels, padding=(len(expected)-len(actual))//2)
    deltas = [abs(a[0]-b[0]) for a,b in zip(struct.iter_unpack("<h", actual), struct.iter_unpack("<h", expected))]
    return dict(**record, actual=len(actual)//2, different=sum(v > 0 for v in deltas), maximum=max(deltas, default=None))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path)
    parser.add_argument("--codec", nargs="+")
    args = parser.parse_args()
    version = ffmpeg("-version").decode(errors="replace").splitlines()[0]
    with tempfile.TemporaryDirectory() as work:
        records = [compare(Path(work), nch, family, suffix, codec)
                   for family, suffix, codec in codecs() for nch in (1, 2)
                   if not args.codec or codec in args.codec]
    failures = [r for r in records if not r.get("exact")]
    if args.out:
        args.out.write_text(json.dumps(dict(ffmpeg=version, cases=records), indent=2) + "\n", encoding="utf-8")
    print(version, len(records), "cases", sum(r["samples"] for r in records), "samples")
    for record in failures:
        print(record)
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
