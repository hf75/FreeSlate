namespace XlsxCheck.Checks;

/// <summary>What the cases of <see cref="OdfPlaceSteps"/> are compared with.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>
    /// Case by case the words, each with its left edge and its baseline in points: as LibreOffice 26.8 prints them, and for files of Office
    /// as the engine draws them by Office's rules.
    /// </summary>
    const string Measured = """
        letters count in whole twentieths of a point | end 150.2 78.3
        sizes in percent: one of a named style of letters is a share of the usual size, one of an automatic style of none | one 193.9 75.4, two 297.1 75.4, three 396.6 75.4, four 56.8 90.9
        raised letters move their line apart as LibreOffice does | aa 56.8 67.9, two 70.4 63.2, bb 83.8 67.9, three 70.4 79.5, cc 56.8 84.0, four 70.4 103.3, dd 92.6 84.0, five 71.8 118.2, ee 56.8 97.8, six 56.8 130.9
        small capitals as today | aa 56.8 67.9, bb 233.9 67.9
        small capitals as Word's | aa 56.8 67.9, bb 209.6 67.9
        italic letters at the end of a line keep room behind them | one 520.3 67.9, two 520.7 81.7, three 295.3 95.5, four 132.1 123.1
        hidden letters hold their line's height apart, where the file does not say otherwise | aa 56.8 67.9, bb 56.8 98.6, cc 56.8 116.3
        a space and a tab stop count for the height of their line | aa 56.8 67.9, bb 56.8 92.9, cc 56.8 120.5, dd 56.8 136.9
        or not, where the file says so | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3
        lines of a share of their height | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 102.4, dd 56.8 119.6, ee 56.8 129.3, ff 56.8 142.5
        lines of a share of their height, as they were | aa 56.8 67.9, bb 56.8 88.6, cc 56.8 109.3, dd 56.8 130.0, ee 56.8 139.7, ff 56.8 153.5
        what stands between lines of several sizes, wide | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 146.9, dd 56.8 195.1, ee 56.8 224.4, ff 56.8 289.6, gg 56.8 341.9
        and of lines with objects, wide | aa 56.8 67.9, bb 56.8 81.7, cc 85.2 154.8, dd 56.8 186.3, ee 85.2 251.5, ff 56.8 283.0, gg 56.8 365.3, hh 56.8 417.6
        tabs, signs of notes and fields among letters count as objects, wide | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 126.2, dd 56.8 174.5, ee 80.8 243.6, ff 56.8 292.0, gg 56.8 344.2
        what stands between lines of several sizes, narrow | aa 56.8 67.9, bb 56.8 79.3, cc 56.8 103.6, dd 56.8 123.9, ee 56.8 136.4, ff 56.8 160.7, gg 56.8 177.5
        and of lines with objects, narrow | aa 56.8 67.9, bb 56.8 79.3, cc 85.2 129.9, dd 56.8 150.8, ee 85.2 175.1, ff 56.8 189.5, gg 56.8 238.6, hh 56.8 261.5
        tabs, signs of notes and fields among letters count as objects, narrow | aa 56.8 67.9, bb 56.8 79.3, cc 56.8 106.9, dd 56.8 138.7, ee 80.8 167.2, ff 56.8 198.2, gg 56.8 215.8
        a picture in the line of a frame in the line | aa 56.8 141.8, bb 67.4 85.1, cc 142.1 85.1, dd 56.8 155.6
        a single span gives its letters to its paragraph's end, one of several does not | aa 56.8 67.9, bb 56.8 109.3, cc 56.8 123.1, dd 56.8 136.9
        margins in percent: a single one of all is none, that of a side a share of the one below | aa 56.8 67.9, bb 85.2 98.7, cc 85.2 140.9
        a border stands about the text with its indents, its padding between them and the text | aa 74.3 76.9, bb 87.9 76.9, cc 255.3 90.7, dd 283.6 90.7
        a line of blanks alone at a paragraph's end counts where a centered line stands | aa 291.0 67.9, bb 290.2 81.7
        or does not, where the file says so | aa 292.5 67.9, bb 291.8 81.7
        a blank after a line's break stays | aa 56.8 67.9, bb 65.8 81.7
        lines end between a space and a no-break space | aa 56.8 67.9, bb 76.4 67.9, cc 59.8 81.7
        lines of a page's grid of lines | aa 56.8 67.9, bb 56.8 82.7, cc 56.8 94.3, dd 56.8 107.7
        tab stops count from the indent | aa 93.7 67.9, bb 122.0 67.9, cc 93.7 81.7, dd 150.4 81.7, ee 178.7 81.7
        or from the text's edge, where the file says so | aa 93.7 67.9, bb 113.5 67.9, cc 93.7 81.7, dd 113.5 81.7, ee 141.9 81.7
        the usual distance of tab stops in a file of one piece that says none | aa 56.8 67.9, bb 92.2 67.9
        stops past the indent on the right, as today | aa 56.8 67.9, bb 56.8 95.5, cc 56.8 109.3, dd 186.6 109.3, ee 56.8 123.1
        stops past the indent on the right, TabOverflow=false | aa 56.8 67.9, bb 56.8 95.5, cc 56.8 109.3, dd 186.6 109.3, ee 56.8 123.1
        stops past the indent on the right, TabOverMargin=true | aa 56.8 67.9, bb 283.5 67.9, cc 56.8 81.7, dd 271.5 81.7, ee 56.8 95.5
        stops past the indent on the right, TabOverSpacing=true | aa 56.8 67.9, bb 283.5 67.9, cc 56.8 81.7, dd 271.5 81.7, ee 56.8 95.5
        numbers at a stop with a character of its own | aa 56.8 67.9, 12.5 186.6 67.9, 7,25 177.6 81.7, 12x5 186.6 95.5
        words are broken: as usual | aa 56.8 67.9, bb 164.0 123.1, zz 120.4 192.1
        words are broken: words of fourteen letters | aa 56.8 67.9, bb 188.0 136.9, zz 188.0 219.7
        words are broken: with six letters before the hyphen and behind it | aa 56.8 67.9, bb 87.1 136.9, zz 87.1 205.9
        words are broken: where two centimeters are left | aa 56.8 67.9, bb 120.4 136.9, zz 144.7 205.9
        words are broken: no word in capitals | aa 56.8 67.9, bb 164.0 123.1, zz 144.7 192.1
        words are broken: not the last word | aa 56.8 67.9, bb 164.0 123.1, zz 120.4 192.1
        words are broken: one line after another only | aa 56.8 67.9, bb 120.4 136.9, zz 144.7 205.9
        words are broken: in justified lines | aa 56.8 67.9, bb 170.5 123.1, zz 121.0 192.1
        words are broken: in justified lines whose spaces may grow | aa 56.8 67.9, bb 128.8 136.9, zz 206.2 205.9
        justified lines shrink their spaces where the file says so | aaaa 56.8 67.9, ffff 182.7 67.9, hhhh 227.7 67.9, llll 116.4 81.7, pppp 227.0 81.7
        but not where a paragraph says how far its own give way | aaaa 56.8 67.9, ffff 204.6 67.9, hhhh 56.8 81.7, llll 143.4 81.7, pppp 56.8 95.5
        styles LibreOffice brings itself | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 280.6 136.4
        an unknown style of an automatic one and of a paragraph is Standard, that of a common one none | aa 85.2 76.4, bb 85.2 98.7, cc 56.8 112.5, dd 85.2 134.8
        headings without a style are those of their level | aa 56.8 85.6, bb 113.5 110.4, cc 56.8 134.0
        a file of one piece without master pages: its common styles do not stand on each other | aa 85.2 67.9, bb 85.2 87.4, cc 56.8 101.2
        a hidden end joins a paragraph with the next | aa 56.8 67.9, bb 56.8 81.7, cc 71.8 81.7, dd 56.8 95.5
        paragraphs without a style in headers, footers, notes and cells | head 85.2 65.1, foot 56.8 782.6, aa 56.8 83.9, bb 56.8 97.7, note 119.5 764.1
        and in frames | aa 56.8 67.9, bb 226.9 100.0, cc 198.6 114.7
        labels of lists | 1. 70.9 67.9, aa 99.3 67.9, bb 99.3 81.7, cc 88.0 95.5, dd 88.0 109.3
        a list without a style has a sign | aa 92.8 67.9, bb 92.8 81.7, cc 110.8 95.5
        labels as large as a single span's letters | 1. 70.9 79.1, aa 99.3 79.1, 2. 70.9 95.5, bb 99.3 95.5
        a list in a frame has numbers of its own | 1. 70.9 67.9, 2. 70.9 109.3, aa 99.3 67.9, bb 326.0 81.7, cc 326.0 95.5, dd 99.3 95.5, ee 99.3 109.3
        which headings the outline numbers | 1) 56.8 67.9, 2) 56.8 109.3, aa 79.5 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 79.5 109.3
        headings in lists are items of those | 1. 70.9 67.9, 2) 56.8 81.7, 3. 70.9 95.5, aa 99.3 67.9, bb 79.5 81.7, cc 99.3 95.5
        the last distance of a header and a footer does not count | head 56.8 79.3, aa 56.8 101.6, foot 56.8 782.6
        but does where the file says so | head 56.8 79.3, aa 56.8 118.6, foot 56.8 765.6
        a header ends with the letters of its last line | head 56.8 67.9, aa 56.8 90.2
        an empty paragraph that begins a page stands on it | aa 56.8 67.9, 2:bb 56.8 101.5, 2:cc 56.8 126.7
        also where the page before is full | a0 56.8 67.9, 2:bb 56.8 101.5, 2:cc 56.8 126.7, 3:dd 56.8 82.1
        a page may be larger than the largest of Word | aa 56.8 67.9, bb 2199.1 81.7
        a text whose pages have another name begins with LibreOffice's own | aa 56.8 67.9, bb 56.8 81.7
        the last distance below the last note does not count | aa 56.8 67.9, one 64.3 751.7, two 64.3 783.0
        nor the room its line leaves | aa 56.8 67.9, one 64.3 765.7, two 64.3 783.0
        the room below a line does not count above its note | aa 56.8 67.9, bb 56.8 730.5, cc 56.8 758.1, one 65.8 782.6
        the line over the notes where a page says nothing of it, and where it has one | aa 56.8 67.9, one 65.8 782.6
        endnotes stand on pages of their own | aa 56.8 67.9, bb 56.8 81.7, 2:one 91.4 124.6, 2:two 94.8 138.4
        or right behind the text, where the file says so | aa 56.8 67.9, bb 56.8 81.7, one 63.1 109.3, two 66.4 123.1
        a frame in the line stands on it | aa 56.8 99.2, ff 70.4 67.9, bb 158.5 99.2, cc 56.8 113.0
        or hangs from its place | aa 56.8 85.1, ff 70.4 67.9, bb 158.5 85.1, cc 56.8 110.4
        or stands about the letters of the line | aa 56.8 82.3, ff 70.4 67.9, bb 158.5 82.3, cc 56.8 110.4
        or below it | aa 56.8 96.6, ff 70.4 67.9, bb 158.5 96.6, cc 56.8 110.4
        where nothing says how, its place counts | aa 56.8 85.1, ff 70.4 67.9, bb 158.5 85.1, cc 56.8 110.4
        a frame as high as its text leaves out the last distance only | aa 56.8 67.9, ff 56.8 81.7, bb 56.8 109.3, cc 56.8 123.1
        text beside a frame takes the wider side on the right | aa 255.2 67.9, bb 456.7 81.7, cc 177.7 109.3
        text beside a frame takes the wider side on the left | aa 56.8 67.9, bb 258.3 81.7, cc 177.7 109.3
        a frame without a style takes the common one of its kind | aa 144.9 99.2, ff 68.2 79.3, bb 56.8 113.0
        a break right after an object as wide as the line stays on its line | aa 56.8 67.9, ff 56.8 81.7, bb 56.8 110.1
        a frame reaches beyond the page as far as its file says | ff 14.3 39.6, aa 56.8 67.9
        a line at one side of a frame takes no room beside it | aa 141.9 67.9, ff 65.8 67.9
        the text of a header does not go round its frames, that of the page does | head 56.8 67.9, ff 56.8 67.9, aa 141.9 90.2, foot 56.8 782.6, gg 198.6 771.3
        nor does that of the page round frames that flow with the header's | head 56.8 67.9, ff 56.8 67.9, aa 56.8 90.2, foot 56.8 782.6, gg 198.6 771.3
        the other way round with the wrapping of old | head 141.9 67.9, ff 56.8 67.9, aa 56.8 90.2
        a frame kept in its cell, measured from the page | aa 56.8 67.9, bb 65.3 90.2, ff 311.9 95.9, cc 396.9 90.2, dd 65.3 155.4, ee 56.8 177.7
        a frame kept in its cell, measured from the page-content | aa 56.8 67.9, bb 65.3 90.2, ff 320.4 95.9, cc 306.2 90.2, dd 65.3 155.4, ee 56.8 177.7
        a frame kept in its cell, measured from the paragraph | aa 56.8 67.9, bb 65.3 90.2, ff 362.9 95.9, cc 306.2 90.2, dd 65.3 155.4, ee 56.8 177.7
        a frame that leaves its cell, measured from the page | aa 56.8 67.9, bb 65.3 90.2, ff 14.2 95.9, cc 306.2 90.2, dd 65.3 121.0, ee 56.8 143.3
        a frame that leaves its cell, measured from the page-content | aa 56.8 67.9, bb 65.3 90.2, ff 70.9 95.9, cc 306.2 90.2, dd 65.3 121.0, ee 56.8 143.3
        a frame that leaves its cell, measured from the paragraph | aa 56.8 67.9, bb 65.3 90.2, ff 362.9 95.9, cc 306.2 90.2, dd 65.3 121.0, ee 56.8 143.3
        a table within a cell that is part of the outer one | aa 62.5 74.1, bb 303.4 74.1, cc 423.9 74.1, dd 303.4 99.7, ee 423.9 99.7, ff 62.5 125.3, gg 303.4 125.3
        a row of at least 1 cm goes over a page's end by its lines | aa 56.8 285.8, r0 62.5 305.8, 2:r3 62.5 87.9, 2:bb 62.5 113.5, 2:cc 56.8 133.4
        a row of at least 2 cm goes over a page's end by its lines | aa 56.8 285.8, r0 62.5 305.8, 2:r3 62.5 87.9, 2:bb 62.5 113.5, 2:cc 56.8 133.4
        a row of at least 4 cm goes over a page's end by its lines | aa 56.8 285.8, r0 62.5 305.8, 2:r3 62.5 87.9, 2:bb 62.5 136.2, 2:cc 56.8 156.2
        a row of at least 4 cm goes over a page's end by its only line | aa 56.8 285.8, 2:r0 62.5 74.1, 2:bb 62.5 187.5, 2:cc 56.8 207.4
        the last distance in a cell counts | aa 62.5 74.1, bb 62.5 113.8, cc 56.8 144.8
        of the distances between two paragraphs of a shape the wider counts | aa 85.0 82.0, bb 85.0 115.7, cc 85.0 140.8
        names of styles count for nothing there | aa 85.0 82.0, bb 85.0 99.6, cc 85.0 114.2
        lines of a share of their height there | aa 85.0 88.9, bb 85.0 109.6, cc 85.0 120.0, dd 85.0 129.6
        tab stops there count from the paragraph's own margin | aa 99.2 82.0, bb 188.4 82.0, cc 221.4 82.0
        blanks at the end count for a line on the right there, not for one in the middle | aa 241.4 82.0, bb 164.1 95.8
        a block of text as wide as its widest line, left | aa 85.0 82.0, bb 85.0 95.8
        a block of text as wide as its widest line, center | aa 144.5 82.0, bb 144.5 95.8
        a block of text as wide as its widest line, right | aa 204.0 82.0, bb 204.0 95.8
        a shape that does not say so does not break its lines | aa 85.0 82.0, bb 340.4 82.0
        one that does breaks them, but a rectangle of the old kind never | aa 85.0 82.0, bb 205.9 95.8, cc 85.1 238.0, dd 340.5 238.0
        turned lines of shapes stand as a block along their direction, on the side the shape says | aa 116.3 141.8, aax 102.5 141.8, bb 201.4 156.6, bbx 187.6 156.6, cc 237.9 195.8, ccx 251.8 195.8, dd 323.0 226.8, ddx 336.8 226.8, ee 413.2 141.8, eex 399.4 141.8
        a shape itself turns lines with their letters only, its paragraphs those that keep them upright, and nothing turns those of a rectangle | aa 56.7 153.0, aax 56.7 166.8, bb 141.7 153.0, bbx 141.7 166.8, cc 286.4 141.8, ccx 272.6 141.8, dd 311.8 153.0, ddx 311.8 166.8, gg 396.9 153.0, ggx 396.9 166.8
        turned lines run on too where the shape does not say they break | aa 116.3 141.8, aax 102.5 141.8, bb 152.9 226.8, bbx 166.7 226.8, cc 286.4 141.8, ccx 272.6 141.8
        those of a frame of the text that run up begin as far down as they are long | aa 116.3 141.9, aax 102.6 141.9, bb 152.9 315.0, bbx 166.8 315.0
        a shape whose style stands on Frame holds a text of the document | aa 113.5 94.3, bb 113.5 135.4
        slides: tab stops from the paragraph's margin, and none at a hanging indent | aa 56.7 73.0, bb 130.4 73.0, cc 155.9 73.0, dd 56.7 93.2
        slides: letters are kerned not | end 56.7 93.2
        slides: letters are kerned where the file says so | end 239.1 73.0
        slides: raised letters without a size, and as large as said | aa 56.7 73.0, one 81.7 66.9, bb 104.1 73.0, two 129.1 77.5, cc 153.7 73.0
        slides: text shrinks to its shape in LibreOffice's steps | aa 56.7 64.5, bb 56.7 162.6, cc 56.7 179.2
        slides: signs of lists are not as large as their text | aa 85.0 73.0
        slides: lines of a shape break unless it says they do not, also those that are turned | aa 56.7 73.0, bb 106.6 93.2, cc 253.0 56.7, dd 232.8 106.7, ee 396.9 73.0, ff 521.8 73.0
        slides: lines that run down by the paragraphs stand at the height the shape says, and a word at a box turns none | aa 80.7 56.7, aax 60.5 56.7, bb 223.5 78.8, bbx 203.4 78.8, cc 366.4 102.9, ccx 346.2 102.9, dd 396.9 73.0, ddx 396.9 93.2
        drawings: a rectangle does not break its lines, a shape only where it says so | aa 56.7 73.0, bb 471.5 73.0, cc 56.7 243.1, dd 469.5 243.1, ee 56.7 413.2, ff 251.6 433.3
        links of a text without a style of their own | aa* 56.8 67.9 000000, bb* 70.4 67.9 000080, cc* 85.4 67.9 800000, dd* 99.1 67.9 008000
        links as the file has them | aa* 56.8 67.9 000000, bb* 70.4 67.9 804000
        links on slides | aa* 56.7 73.0 000000, bb* 81.7 73.0 000080
        letters of no color are white on what is dark, but not on LibreOffice's own blue | aa* 56.7 44.7 FFFFFF, bb* 56.7 101.4 000000, cc* 56.7 158.1 000000, dd* 56.7 214.8 FFFFFF, ee* 56.7 271.4 000000
        labels of no color of their own are black or white by their ground, whatever color the letters are | 1.* 56.7 73.0 000000, 2.* 56.7 93.2 000000, 3.* 56.7 113.3 0070C0, 4.* 340.2 73.0 FFFFFF, 5.* 340.2 93.2 FFFFFF, 6.* 340.2 113.3 0070C0
        a color said later shows letters that were clear below | aa* 56.8 67.9 C00000
        Word's own files: tab stops, small and raised letters | aa 93.5 67.9, bb 113.3 67.9, cc 56.6 81.7, dd 179.4 81.7, ee 56.6 95.5, ff 85.3 95.5
        Word's own files: lines and the end of a frame | aa 56.6 67.9, bb 56.6 81.7, cc 56.6 102.4, dd 56.6 123.1
        PowerPoint's own files: raised letters and tab stops | aa 57.0 73.9, one 82.0 68.7, bb 107.1 73.9, cc 57.0 95.7, dd 85.3 95.7
        """;
}
