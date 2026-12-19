"""Independent D.1 and D.2 cross-check of all 12 standard Latin faces.

Run with PyMuPDF, ReportLab, FontTools, Pillow and the two local ISO copies.
The generated files and glyph names remain in a temporary directory.
"""
import json

import pymupdf as mu
from fontTools import agl
from PIL import ImageChops

from annex_encodings import latin, require
from catalog import LOCAL, ROOT
from test_annex_latin import FACES, TestLatinAliases
from test_associated import version2
from test_font_annex import font
import test_pdf as core


def document(names,modern):
    encoding = "/Encoding << /Differences [1 " + " ".join("/"+name for name in names) + "] >>"
    fonts = {number:font(face,encoding) for number,face in enumerate(FACES,5)}
    resources = b" ".join(b"/F%d %d 0 R"%(n,n) for n in fonts)
    # Each font gets one sheet area, 16 columns by 15 rows.
    fonts[3] = (core.PAGE[:-2] + b"/MediaBox [0 0 2304 2880] /Resources << /Font << " +
                resources + b" >> >> >>")
    program = bytearray(b"BT\n")
    for n in range(len(FACES)):
        program.extend(b"/F%d 24 Tf\n" % (n+5))
        for i in range(len(names)):
            x,y = origin(i,n)
            program.extend(b"1 0 0 1 %d %d Tm <%02x> Tj\n" % (x+9,2880-y-32,i+1))
    program.extend(b"ET")
    return version2(fonts,bytes(program)) if modern else core.pdf(bytes(program),fonts)


def origin(i,n):
    return 48*((n%3)*16 + i%16), 48*((n//3)*15 + i//16)


def survey():
    runner = TestLatinAliases()
    for version,path in [("1.7",LOCAL/"PDF32000_2008.pdf"),
                         ("2.0",ROOT/"spec/pdfs/ISO_32000-2_sponsored_EC3.pdf")]:
        modern = version == "2.0"
        with mu.open(path) as source:
            names = sorted({name for column in latin(source,modern) for _,name in column})
        require(len(names)==229,"Unexpected Latin repertoire")
        expected = [agl.toUnicode(name) for name in names]
        require(all(expected),"Unresolved AGL name")
        runner.render(document(names,modern))
        glyphs = runner.page["Glyphs"]
        require([g["Text"] for g in glyphs] == expected*len(FACES),"Character sequence mismatch")
        ink = ImageChops.invert(runner.pixels.convert("L"))
        blank,marks = 0,0
        for n in range(len(FACES)):
            for i,text in enumerate(expected):
                x,y = origin(i,n)
                cell = ink.crop((x,y,x+48,y+48))
                visible = cell.getextrema()[1]>23
                if text==" ":
                    require(not visible,f"Visible space at {n}/{i}")
                    blank += 1
                else:
                    require(visible and glyphs[n*len(names)+i]["Id"],f"Missing glyph at {n}/{i}")
                    marks += 1
        print(json.dumps(dict(version=version,faces=len(FACES),distinct=len(names),
                              glyphs=len(glyphs),visible=marks,spaces=blank)))


if __name__=="__main__":
    survey()
