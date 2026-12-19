"""Compare actual presentation timestamps after clipping, independently of the viewer."""
import argparse
import json
import re
import struct
from pathlib import Path
import subprocess
import tempfile

import test_pdf as core
from test_playback_source import ENV, media


def compare(work, suffix, codec, rate, variable, bf):
    path = work/("clock."+suffix)
    meta = work/"metadata.txt"
    meta.write_text(";FFMETADATA1\n[CHAPTER]\nTIMEBASE=1/1000\nSTART=0\nEND=640\ntitle=A\n"
                    "[CHAPTER]\nTIMEBASE=1/1000\nSTART=640\nEND=1440\ntitle=B\n", encoding="utf-8")
    inputs = ["-f","lavfi","-i",f"testsrc2=s=64x48:r={rate}:d=1.44",
              "-f","lavfi","-i","sine=frequency=250:duration=1.44","-i",str(meta)]
    options = ["-c:v",codec,"-bf",str(bf),"-c:a","aac","-map_chapters","2","-threads","1"]
    scale = 90000 if suffix == "mov" else 1000
    options += ["-movie_timescale",str(scale)]
    if variable:
        options += ["-vf",r"select=not(eq(mod(n\,4)\,2))","-fps_mode","vfr"]
    subprocess.run(["ffmpeg","-v","error","-nostdin","-y", *inputs,*options,path],
                   timeout=30, check=True)
    ref = json.loads(subprocess.check_output(
        ["ffprobe","-v","error","-of","json","-select_streams","v:0","-show_entries",
         "frame=best_effort_timestamp_time:format=duration:chapter=start_time:chapter_tags=title",path], timeout=30))
    # FFprobe's format.duration is based on the streams. An edit list may
    # extend the movie past the final sample. Keep the two signals separate.
    trace = subprocess.run(["ffprobe","-v","trace",path], capture_output=True, check=True, timeout=30)
    edit_lengths = [int(x) for x in re.findall(rb"\] duration=(\d+) time=-?\d+ rate=",trace.stderr)]
    raw = path.read_bytes()
    marker = raw.index(b"mvhd")
    movie_scale, movie_length = struct.unpack_from(">II",raw,marker+16)
    source = work/"movie.pdf"
    source.write_bytes(media(path.read_bytes()))
    profile = work/"settings.json"
    profile.write_text(json.dumps(dict(Embedded=True,Environment=ENV)))
    got = json.loads(subprocess.check_output([*core.CHECK,"media-plan",source,"0",profile],timeout=30))["timing"]
    pts = [float(f["best_effort_timestamp_time"]) for f in ref["frames"]]
    frames = got["FrameStarts"]
    duration = abs(got["Duration"]-float(ref["format"]["duration"]))
    agrees = got['TimeScale']==movie_scale==scale and got['Duration']==movie_length/scale
    # Encoder quantisation of an edit boundary can move it to the
    # neighbouring movie tick. Keep every observed offset in the report.
    edit_ticks = movie_length-max(edit_lengths)
    max_error = max(abs(a-b) for a,b in zip(pts, frames))
    labels = {c["tags"]["title"]:float(c["start_time"]) for c in ref["chapters"]}
    agree = got["Markers"] == labels
    return dict(suffix=suffix,codec=codec,rate=rate,variable=variable,bframes=bf,
                reference=len(pts),frames=len(frames),frame_error=max_error,duration_error=duration,
                markers=len(labels),same_markers=agree,
                scale=scale, movie_header=agrees, edit_difference_ticks=edit_ticks, movie_duration=got["Duration"],
                probe_duration=float(ref["format"]["duration"]),
                ok=len(pts)==len(frames) and agrees and abs(edit_ticks)<=1 and max_error<=.000001 and agree)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out",type=Path)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as temp:
        results = [compare(Path(temp),suffix,codec,rate,variable,bf)
                   for suffix in ("mp4","mov") for codec in ("libx264","mpeg4")
                   for rate in ("25","30000/1001") for variable in (False,True) for bf in (0,2)]
    args.out.write_text(json.dumps(results,indent=2)+"\n")
    print(len(results),"movies",sum(item["frames"] for item in results),"frames",
          sum(item["markers"] for item in results),"chapters",
          sum(not item["ok"] for item in results),"differences")
    print("Decoder vs movie duration differences", sum(item["duration_error"]>1e-6 for item in results),
          "max",max(item["duration_error"] for item in results))
    return int(any(not item["ok"] for item in results))


if __name__ == "__main__":
    raise SystemExit(main())
