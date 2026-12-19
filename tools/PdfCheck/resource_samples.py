"""Compare representative pixel samples at the Type 3 and legacy resource boundary."""
import io
import json
from pathlib import Path
import subprocess
import tempfile
from PIL import Image
import pymupdf as mu

from test_program_resources import procedure, inherited_form, RED,GREEN,BLUE,WHITE
from test_pdf import CHECK


def fixtures():
    for modern in (False,True):
        for slot,args,expected in [
                ("page",dict(stream=None,font=None),RED),("font",dict(stream=None),GREEN),
                ("procedure",dict(),BLUE if modern else GREEN),
                ("empty-procedure",dict(stream=b"<< >>"),WHITE if modern else GREEN),
                ("empty-font",dict(stream=None,font=b"<< >>"),WHITE),
                ("no-font-resource",dict(font=None),BLUE if modern else RED)]:
            yield ("2.0-" if modern else "1.7-")+slot,procedure(modern=modern,**args),(22,60),expected
    for name,args,expected in [("page",dict(),RED),("empty",dict(empty=True),WHITE),
                               ("missing",dict(missing=True),WHITE),("local",dict(legacy=True),GREEN)]:
        yield "1.7-form-"+name,inherited_form(**args),(60,45),expected


def compare():
    mu.TOOLS.mupdf_display_warnings(False)
    mu.TOOLS.mupdf_display_errors(False)
    with tempfile.TemporaryDirectory() as work:
        source=Path(work)/"input.pdf"
        out=Path(work)/"raster"
        samples=[]
        for name,data,point,wanted in fixtures():
            source.write_bytes(data)
            subprocess.run([*CHECK,"render",source,work,"72","1","--check-view"],capture_output=True,check=True,timeout=40)
            with Image.open(Path(work)/"page-1.png") as im:
                native=im.convert("RGB").getpixel(point)
            if native!=wanted:
                raise ValueError((name,native,wanted))
            with mu.open(stream=data,filetype="pdf") as pdf:
                mp=pdf[0].get_pixmap().pixel(*point)
            subprocess.run(["pdftoppm","-r","72","-singlefile","-png",source,out],capture_output=True,check=True,timeout=40)
            with Image.open(out.with_suffix(".png")) as im:
                pp=im.convert("RGB").getpixel(point)
            samples.append(dict(name=name,expected=wanted,native=native,mupdf=mp,poppler=pp))
    return dict(pymupdf=mu.VersionBind,poppler=subprocess.run(["pdftoppm","-v"],capture_output=True,text=True,
                timeout=15).stderr.splitlines()[0],samples=samples)


if __name__=="__main__":
    print(json.dumps(compare()))
