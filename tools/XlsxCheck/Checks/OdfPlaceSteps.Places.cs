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
        stops past the edge of a section with a margin end there | aa 56.8 67.9, bb 385.0 67.9, cc 56.8 81.7, dd 385.0 81.7, ee 56.8 95.5, ff 474.2 95.5
        stops past the edge of a section with columns end there | aa 56.8 67.9, bb 271.6 67.9, cc 311.9 67.9, dd 526.7 67.9, ee 56.8 81.7, ff 474.2 81.7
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
        lines with a picture as the sign of a list, nothing said | aa 56.8 67.9, bb 99.3 81.7, cc 99.3 102.6, dd 56.8 123.4
        lines with a picture as the sign of a list, top of the line | aa 56.8 67.9, bb 99.3 81.7, cc 99.3 102.6, dd 56.8 123.4
        lines with a picture as the sign of a list, middle of the line | aa 56.8 67.9, bb 99.3 81.7, cc 99.3 102.6, dd 56.8 123.4
        lines with a picture as the sign of a list, middle of the char | aa 56.8 67.9, bb 99.3 85.2, cc 99.3 106.1, dd 56.8 123.4
        lines with a picture as the sign of a list, bottom of the char | aa 56.8 67.9, bb 99.3 88.8, cc 99.3 109.6, dd 56.8 123.4
        lines with a picture as the sign of a list, top of the baseline | aa 56.8 67.9, bb 99.3 81.7, cc 99.3 113.8, dd 56.8 145.8
        lines with a picture as the sign of a list, middle of the baseline | aa 56.8 67.9, bb 99.3 81.7, cc 99.3 103.4, dd 56.8 125.0
        lines with a picture as the sign of a list, bottom of the baseline | aa 56.8 67.9, bb 99.3 90.9, cc 99.3 113.8, dd 56.8 127.6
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
        the pages behind the first have the margins of their own page style | aa 70.9 67.9, 2:zz 423.3 123.1
        and their own size, in turn | aa 70.9 67.9, 2:zz 554.7 95.5, 3:bb 70.9 67.9
        a page break goes on with the page style that has its turn | aa 70.9 90.2, 2:bb 141.9 90.2, 3:cc 70.9 146.9, 4:dd 70.9 146.9
        also behind pages that came by themselves | aa 70.9 67.9, 2:zz 423.3 123.1, 3:bb 70.9 124.6
        columns on a later page have the width of its page style | aa 70.9 67.9, 2:zz 423.3 123.1, 2:bb 141.9 136.9, 2:cc 354.4 136.9
        a page style for right pages passes over the left ones, which count | 1 70.9 67.9, 2:3 113.5 67.9, 3:5 113.5 67.9, 2:bb 113.5 90.2, 2:5 128.5 90.2, 3:cc 113.5 90.2
        pages of a style named on the wrong side leave one out | 1 70.9 67.9, 2:3 113.5 67.9, 3:4 70.9 67.9, 2:bb 113.5 90.2, 2:4 128.5 90.2
        a text that begins with a left page has the number two and counts a page before it | 2 56.8 67.9, 3 71.8 90.2, bb 56.8 90.2, 2:3 141.9 67.9, 2:cc 141.9 90.2
        pages mirror by their own page style, not by the first one's | aa 70.9 67.9, 2:bb 28.5 67.9, 3:cc 85.2 67.9
        a table ends on the first page where that one's margin says, and goes on where the next one's says | aa 70.9 146.9, r0 70.9 160.7, 2:r7 70.9 166.7
        a frame stands on the page it names | aa 56.8 67.9, 2:ff 56.7 96.3, 2:l17 170.2 95.5, 3:l39 56.8 178.3
        the text goes on behind a page that a frame fills | aa 56.8 67.9, 2:ff 56.7 67.9, 3:l20 56.8 136.9, 4:l39 56.8 178.3
        frames stand on pages the text does not reach | aa 56.8 67.9, 3:ff 56.7 96.3
        a table runs across a frame that says how far it is from the left | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, a2 56.8 109.3, b2 297.7 109.3, zz 170.2 123.1
        a table runs across one in the middle | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, a2 56.8 109.3, b2 297.7 109.3, zz 56.8 123.1
        a table begins right of a frame at the left | aa 56.8 67.9, a0 170.2 81.7, b0 354.4 81.7, a2 170.2 109.3, b2 354.4 109.3, zz 170.2 123.1
        a table ends left of a frame at the right | aa 56.8 67.9, a0 56.8 81.7, b0 241.0 81.7, a2 56.8 109.3, b2 241.0 109.3, zz 56.8 123.1
        a table at the left moves right of a frame there | aa 56.8 67.9, a0 170.2 81.7, b0 311.9 81.7, a2 170.2 109.3, b2 311.9 109.3, zz 170.2 123.1
        a table at the right moves left of a frame there | aa 56.8 67.9, a0 141.9 81.7, b0 283.5 81.7, a2 141.9 109.3, b2 283.5 109.3, zz 56.8 123.1
        a table in the middle gets narrower | aa 56.8 67.9, a0 170.2 81.7, b0 304.8 81.7, a2 170.2 109.3, b2 304.8 109.3, zz 170.2 123.1
        a table runs across a frame with text at its wider side | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, a2 56.8 109.3, b2 297.7 109.3, zz 170.2 123.1
        a table begins below a frame without text beside it | aa 56.8 67.9, a0 56.8 141.6, b0 297.7 141.6, a2 56.8 169.2, b2 297.7 169.2, zz 56.8 183.0
        also one that would stand beside it | aa 56.8 67.9, a0 255.2 141.6, b0 397.0 141.6, a2 255.2 169.2, b2 397.0 169.2, zz 56.8 183.0
        each part of a table goes by the frames of its page | aa 56.8 67.9, a0 170.2 81.7, b0 354.4 81.7, 2:a30 56.8 274.9, 2:b30 297.7 274.9, 3:zz 56.8 67.9
        a table runs across a drawn shape without text beside it | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, zz 56.8 141.6
        a table runs across a frame of the drawing tools without text beside it | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, zz 56.8 141.7
        a table runs across a drawn shape at the left | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, zz 170.2 123.1
        a table runs across a frame of the drawing tools at the left | aa 56.8 67.9, a0 56.8 81.7, b0 297.7 81.7, zz 170.2 123.1
        a shape that holds a frame does not get narrower than it says | aa 56.8 67.9, bb 170.2 81.7, cc 170.2 95.5
        hidden sections begin and end no pages | aa 56.8 67.9, bb 56.8 81.7
        the page a hidden paragraph begins is that of what comes behind it | aa 56.8 67.9, 2:bb 56.8 67.9, 3:cc 56.8 67.9
        a frame of the page before hidden text | ff 170.1 153.0, bb 56.8 67.9
        a frame of the page before a table | ff 170.1 153.0, cell 56.8 82.1, bb 56.8 95.9
        a table stands apart from hidden text before it | aa 56.8 67.9, cell 56.8 95.9, bb 56.8 109.7
        thick lines that are one do not push the words away | aa 59.7 78.8, bb 300.5 78.8, cc 59.7 106.3, dd 300.5 106.3, ee 56.8 130.9
        thick lines of each cell of its own | aa 67.7 78.8, bb 308.5 78.8, cc 67.7 114.3, dd 308.5 114.3, ee 56.8 138.9
        a flat file that says nothing of its tables' lines | aa 59.7 78.8, bb 300.5 78.8, cc 59.7 106.3, dd 300.5 106.3, ee 56.8 130.9
        a flat file that has a usual look of tables but says nothing of their lines | aa 67.7 78.8, bb 308.5 78.8, cc 67.7 114.3, dd 308.5 114.3, ee 56.8 138.9
        a package that says nothing of its tables' lines | aa 67.7 78.8, bb 308.5 78.8, cc 67.7 114.3, dd 308.5 114.3, ee 56.8 138.9
        a row of cells with lines of their own goes over pages | l0 68.4 79.6, x0 309.4 79.6, l13 68.4 259.0, 2:l14 68.4 79.6, 2:l27 68.4 259.0, 3:l28 68.4 79.6, 3:l29 68.4 93.4, 3:zz 56.8 118.8
        also with a table in the cell | l0 80.1 91.2, x0 188.9 91.2, y0 309.4 79.6, l11 80.1 243.0, 2:l14 80.1 105.0, 3:l27 80.1 105.0, 3:zz 56.8 169.7
        a package whose usual look of tables says that their lines are one | aa 59.7 78.8, bb 300.5 78.8, cc 59.7 106.3, dd 300.5 106.3, ee 56.8 130.9
        columns that share a table of its own width | aa 56.8 67.9, bb 113.4 67.9, cc 255.2 67.9
        one of them says a length: a table of its own width | aa 56.8 67.9, bb 113.5 67.9, cc 283.5 67.9
        columns that share a table as wide as the page | aa 56.8 67.9, bb 137.1 67.9, cc 378.0 67.9
        one of them says a length: a table as wide as the page | aa 56.8 67.9, bb 194.4 67.9, cc 401.0 67.9
        a cell of loose lines goes over a page's end | l0 59.7 263.3, 2:l5 59.7 162.6, 2:bb 56.8 197.9
        and one of loose paragraphs | l0 59.7 254.8, 2:l3 59.7 160.9, 2:bb 56.8 196.2
        a cell of loose lines goes over a page's end, as in older files | l0 59.7 263.3, 2:l5 59.7 162.6, 2:bb 56.8 179.7
        and one of loose paragraphs, as in older files | l0 59.7 254.8, 2:l3 59.7 160.9, 2:bb 56.8 178.0
        a cell of loose lines goes over a page's end, its lines alone | l0 59.7 263.3, 2:l5 59.7 162.6, 2:bb 56.8 191.1
        and one of loose paragraphs, its lines alone | l0 59.7 254.8, 2:l3 59.7 160.9, 2:bb 56.8 189.4
        a cell of loose lines goes over a page's end, beginning bare | l0 59.7 254.8, 2:l5 59.7 133.4, 2:bb 56.8 168.7
        and one of loose paragraphs, beginning bare | l0 59.7 246.3, 2:l3 59.7 152.4, 2:bb 56.8 187.7
        a paragraph in a box goes over a page's end | l0 63.0 249.1, 2:l6 63.0 129.3, 2:bb 56.8 149.2
        paragraphs in one box go over a page's end | l0 63.0 249.1, 2:l6 63.0 129.3, 2:bb 56.8 149.2
        a paragraph in a box in a cell goes over a page's end | l0 65.8 252.4, 2:l6 65.8 132.6, 2:bb 56.8 155.9
        paragraphs in one box in a cell go over a page's end | l0 65.8 252.4, 2:l6 65.8 132.6, 2:bb 56.8 155.9
        a paragraph in a box goes over a page's end with distances | l0 63.0 257.6, 2:l6 63.0 129.3, 2:bb 56.8 154.9
        paragraphs in one box go over a page's end with distances | l0 63.0 257.6, 2:l6 63.0 213.8, 2:bb 56.8 239.4
        a paragraph in a box in a cell goes over a page's end with distances | l0 65.8 260.9, 2:l6 65.8 154.9, 2:bb 56.8 183.9
        paragraphs in one box in a cell go over a page's end with distances | l0 65.8 260.9, 2:l6 65.8 225.7, 2:bb 56.8 254.6
        a paragraph in a box goes over a page's end of loose lines | l0 63.0 249.1, 2:l6 63.0 156.9, 2:bb 56.8 183.7
        paragraphs in one box go over a page's end of loose lines | l0 63.0 249.1, 2:l6 63.0 156.9, 2:bb 56.8 183.7
        a paragraph in a box in a cell goes over a page's end of loose lines | l0 65.8 252.4, 2:l6 65.8 180.9, 2:bb 56.8 211.1
        paragraphs in one box in a cell go over a page's end of loose lines | l0 65.8 252.4, 2:l6 65.8 180.9, 2:bb 56.8 211.1
        rows lower than the padding of their cells | r0 59.7 71.3, r2 59.7 93.1, r4 59.7 115.0, bb 56.8 132.1
        the lines of a row above the note of one of them | l0 59.7 254.8, 2:l5 59.7 126.5, n0 64.3 281.3, 2:bb 56.8 143.6
        a long note of a row goes on with it | l0 59.7 254.8, 2:l5 59.7 126.5, n0 64.3 281.3, 2:n5 56.8 281.3
        the note of a line that goes on goes with it | l0 59.7 254.8, 2:l5 59.7 112.7, 2:n0 64.3 281.3, 2:bb 56.8 129.8
        paragraphs of one style that ask for it stand close | aa 56.8 79.3, bb 56.8 93.1, cc 56.8 106.9, dd 56.8 149.0, ee 56.8 191.2
        where only one of two asks for it | aa 56.8 79.3, bb 56.8 104.4, cc 56.8 146.6, dd 56.8 177.4
        in cells and headers | head 56.8 79.3, foot 56.8 768.8, aa 56.8 126.7, bb 56.8 140.5, cc 56.8 182.7
        lines below a frame as wide as the text | aa 56.8 147.3, bb 56.8 161.1, cc 56.8 174.9, dd 56.8 188.7
        lines below a frame as wide as the text of one and a half times their height | aa 56.8 154.2, bb 56.8 174.9, cc 56.8 195.6, dd 56.8 216.3
        lines below a frame as wide as the text of twice their height | aa 56.8 161.1, bb 56.8 188.7, cc 56.8 216.3, dd 56.8 243.9
        a frame in the line grows with its text, a shape in it | aa 56.8 67.9, f0 56.7 81.7, f3 56.7 123.1, bb 56.8 137.0
        columns of a part of the text begin level | aa 56.8 67.9, bb 56.8 110.1, cc 56.8 132.4, dd 311.9 110.1, ee 311.9 132.4
        also where it begins the page | bb 56.8 96.3, cc 56.8 118.6, dd 311.9 96.3, ee 311.9 118.6
        a column's break takes no line | aa 56.8 67.9, bb 56.8 110.1, cc 311.9 110.1, dd 311.9 123.9
        a label whose picture is missing keeps its room | aa 99.3 67.9, bb 56.8 81.7
        where lines end between signs | z0 115.7 81.7, z1 77.8 109.3, z2 56.8 136.9, z3 115.7 164.5, z4 78.4 205.9, z5 97.1 233.5, z6 97.1 261.1, z7 115.7 288.7, z8 97.1 316.3, z9 106.4 343.9, z10 56.8 385.3, z11 115.7 412.9, z12 115.7 440.5, z13 115.7 468.1, z14 69.1 509.5, z15 56.8 550.9
        and in a shape | z0 76.7 105.1, z1 56.7 165.6, z2 121.7 205.9, z3 76.7 286.5, z4 56.7 367.1, z5 91.6 427.6, z6 91.6 488.1, z7 76.7 568.7
        letters in a box on all sides | aa 56.8 74.6, bb 77.1 74.6, cc 98.8 74.6, dd 56.8 95.0
        letters in a box at the left alone | aa 56.8 67.9, bb 77.1 67.9, cc 92.1 67.9, dd 56.8 81.7
        letters in a box above alone | aa 56.8 74.6, bb 70.4 74.6, cc 85.4 74.6, dd 56.8 88.4
        letters in a box with sides of their own | aa 56.8 67.9, bb 81.9 67.9, cc 100.8 67.9, dd 56.8 81.7
        letters in a box without lines, which counts nothing | aa 56.8 67.9, bb 70.4 67.9, cc 85.4 67.9, dd 56.8 81.7
        letters in a box with a shadow | aa 56.8 74.6, bb 77.1 74.6, cc 104.4 74.6, dd 56.8 100.7
        letters in a box a shadow alone | aa 56.8 67.9, bb 70.4 67.9, cc 91.1 67.9, dd 56.8 87.4
        letters of two sizes share their box, two boxes that differ stand apart | aa 56.8 85.8, bb 77.1 85.8, cc 89.1 85.8, dd 124.7 85.8, ee 147.4 85.8, ff 56.8 108.8
        a box around letters goes over several lines | aa 56.8 74.6, bb 385.8 128.8, cc 407.8 128.8, dd 56.8 149.2
        also in lines aligned at the right | aa 77.8 74.6, bb 506.2 128.8, cc 528.1 128.8, dd 56.8 149.2
        a box around letters counts for the spacing of lines of 150% | aa 56.8 67.9, bb 128.4 101.9, cc 56.8 129.3, dd 56.8 150.0
        a box around letters counts for the spacing of lines of 80% | aa 56.8 65.5, bb 128.4 85.1, cc 56.8 98.2, dd 56.8 111.7
        a shadow of a paragraph without lines takes room | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 115.0
        the box that begins a section stands lower | aa 56.8 67.9, bb 63.5 95.0, cc 63.5 108.8, dd 56.8 129.3
        a shadow above it counts too, and a distance does as ever | aa 56.8 67.9, bb 69.1 106.3, cc 63.5 154.2, dd 56.8 174.7
        boxes before, in and behind a section are not one | aa 63.5 74.6, bb 63.5 108.3, cc 63.5 135.4, dd 56.8 155.9
        nor are those of a section within another | aa 56.8 67.9, bb 63.5 95.0, cc 63.5 128.8, dd 63.5 162.5
        the box of a second paragraph stands where it does elsewhere | aa 56.8 67.9, bb 56.8 81.7, cc 63.5 102.2, dd 56.8 122.6
        in a cell a section changes nothing | aa 56.8 67.9, bb 63.5 88.4, cc 63.5 115.5, dd 56.8 135.9
        a hidden section parts no boxes | aa 63.5 74.6, bb 63.5 88.4, cc 56.8 108.8
        the title of a table of contents is a section of its own | aa 56.8 67.9, bb 63.5 95.0, cc 63.5 128.8, dd 63.5 142.6, ee 56.8 163.0
        a box in a section stands lower on the next page too | aa 56.8 67.9, bb 63.5 95.0, 2:cc 518.1 164.0, 2:dd 56.8 184.5
        letters turned up | aa 56.8 80.2, two 81.7 74.7, bb 87.2 80.2, cc 56.8 106.2
        letters turned up, larger | aa 56.8 95.8, two 89.2 86.7, bb 96.4 95.8, cc 56.8 131.8
        letters turned down | aa 56.8 80.2, two 73.1 77.0, bb 87.2 80.2, cc 56.8 106.2
        letters turned not at all | aa 56.8 67.9, two 90.8 67.9, bb 111.8 67.9, cc 56.8 81.7
        letters turned up, set apart | aa 56.8 71.8, w 81.7 65.4, bb 87.2 71.8, cc 56.8 89.6
        letters of two sizes turned alike go on one behind the other | aa 56.8 124.7, two 89.2 158.0, four 89.2 90.0, bb 96.4 124.7, cc 56.8 189.5
        those turned another way stand beside them | aa 56.8 70.0, one 81.7 74.4, two 86.8 56.7, bb 101.1 70.0, cc 56.8 85.9
        a paragraph of turned letters | aa 56.8 67.9, two 68.0 88.5, bb 56.8 120.0, right 536.2 145.3, cc 56.8 156.5
        turned letters among lines of 150% | aa 56.8 67.9, two 77.0 95.4, bb 82.6 100.9, cc 56.8 133.8, dd 56.8 154.5, ee 56.8 175.2
        and at the beginning of a line of 150% | two 68.0 74.7, bb 73.6 80.2, cc 56.8 113.1, dd 56.8 133.8
        turned letters among lines of 80% | aa 56.8 65.5, two 77.0 90.7, bb 82.6 96.1, cc 56.8 112.1, dd 56.8 123.1, ee 56.8 136.6
        and at the beginning of a line of 80% | two 68.0 75.7, bb 73.6 81.2, cc 56.8 96.1, dd 56.8 109.6
        letters set apart end a line without that, end | q 395.5 81.7, x 526.4 81.7, z 533.5 95.5
        letters set apart end a line without that, center | q 336.0 81.7, x 466.9 81.7, z 295.1 95.5
        letters set apart end a line without that, justify | q 344.4 81.7, x 526.1 81.7, z 56.8 95.5
        what fits a line does not count it | aa 56.8 67.9, x 56.8 95.5, cc 56.8 109.3
        nor do letters in a drawing, end | q 210.6 44.7, x 211.7 64.8, z 217.8 85.0
        nor do letters in a drawing, center | q 207.6 44.7, x 171.2 64.8, z 137.2 85.0
        each page style keeps lines of its own | aa 56.8 71.7, bb 56.8 90.1, cc 56.8 108.5, dd 56.8 126.9, 2:ee 85.2 77.1, 2:ff 85.2 102.6, 2:gg 85.2 128.1
        lines as close as a share of their height | aa 56.8 75.4, bb 56.8 93.8, cc 56.8 112.2, dd 56.8 130.6, ee 56.8 149.0
        closer lines on such lines | aa 56.8 71.7, bb 56.8 90.1, cc 56.8 108.5, dd 56.8 126.9, ee 56.8 145.3
        the columns of a section stand on the page's lines | aa 56.8 71.7, bb 56.8 90.1, cc 56.8 108.5, dd 311.9 90.1, ee 311.9 108.5
        cells left out at the end of a row, collapsing | aa 62.5 81.6, bb 223.1 81.6, cc 383.7 81.6, dd 62.5 116.4, ee 62.5 151.2, ff 56.8 180.3
        a row without any cell, collapsing | aa 62.5 74.1, bb 62.5 114.0, cc 56.8 133.9
        cells beyond the columns are left out, collapsing | aa 62.5 74.1, bb 223.1 74.1, cc 383.7 74.1, dd 62.5 99.7, ee 56.8 119.6
        cells left out at the end of a row, separating | aa 63.0 81.6, bb 223.6 81.6, cc 384.2 81.6, dd 63.0 116.9, ee 63.0 152.2, ff 56.8 181.3
        a row without any cell, separating | aa 63.0 74.1, bb 63.0 114.0, cc 56.8 133.9
        cells beyond the columns are left out, separating | aa 63.0 74.1, bb 223.6 74.1, cc 384.2 74.1, dd 63.0 100.2, ee 56.8 120.1
        below a cell's last line stands what the letters of its paragraph ask for, 9pt | aa 62.5 71.3, bb 62.5 101.9, cc 56.8 121.8
        below a cell's last line stands what the letters of its paragraph ask for, 12pt | aa 62.5 74.1, bb 62.5 107.0, cc 56.8 127.0
        below a cell's last line stands what the letters of its paragraph ask for, 20pt | aa 62.5 81.6, bb 62.5 120.9, cc 56.8 140.8
        the heads of a table stand on every page of it | aa 56.8 67.9, h0 62.5 87.9, a0 62.5 144.6, a9 62.5 268.8, 2:h0 62.5 74.1, 2:a20 62.5 268.8, 3:h0 62.5 74.1, 3:b0 62.5 130.8, 4:h0 62.5 74.1, 4:bb 56.8 274.9
        also where the next row has no room below them | aa 56.8 67.9, h0 62.5 87.9, h2 62.5 201.3, 2:h0 62.5 74.1, 2:h2 62.5 187.5, 3:h0 62.5 74.1
        a fifth of the page is left for its text: high head | a0 56.8 200.6, a2 56.8 228.2, 2:a5 56.8 200.6
        a fifth of the page is left for its text: a head as high as the page | a0 56.8 249.3, a2 56.8 276.9, 2:a5 56.8 276.9
        a fifth of the page is left for its text: high foot | a0 56.8 90.2, a2 56.8 117.8, 2:a5 56.8 90.2
        a fifth of the page is left for its text: both | a0 56.8 130.4, a2 56.8 158.0, 2:a5 56.8 158.0
        items of newer lists in boxes, first lines ignored: false | aa 56.8 67.9, cc 119.2 96.9, dd 105.9 138.3, ff 71.9 196.2, gg 56.8 238.9
        items of newer lists in boxes, with a margin, first lines ignored: false | aa 56.8 67.9, 1. 83.3 96.9, bb 99.3 96.9, cc 141.9 96.9, dd 100.3 138.3, 2. 83.3 152.1, ee 99.3 152.1, ff 100.3 196.2, gg 56.8 252.7
        items of newer lists in boxes, with a margin and a first line, first lines ignored: false | aa 56.8 67.9, 1. 120.2 96.9, bb 141.9 96.9, cc 170.2 96.9, dd 100.3 138.3, 2. 120.2 152.1, ee 141.9 152.1, ff 120.2 165.9, gg 56.8 222.4
        items of newer, first line in lists in boxes, first lines ignored: false | aa 56.8 67.9, 1. 103.1 96.9, bb 127.7 96.9, cc 158.9 96.9, dd 88.9 138.3, 2. 103.1 152.1, ee 127.7 152.1, ff 71.9 196.2, gg 56.8 238.9
        items of newer, first line in lists in boxes, with a margin, first lines ignored: false | aa 56.8 67.9, 1. 114.4 96.9, bb 127.7 96.9, cc 170.2 96.9, dd 100.3 138.3, 2. 114.4 152.1, ee 127.7 152.1, ff 100.3 165.9, gg 56.8 222.4
        items of newer, first line in lists in boxes, with a margin and a first line, first lines ignored: false | aa 56.8 67.9, 1. 120.2 96.9, bb 141.9 96.9, cc 170.2 96.9, dd 100.3 138.3, 2. 120.2 152.1, ee 141.9 152.1, ff 120.2 165.9, gg 56.8 222.4
        items of older lists in boxes, first lines ignored: false | aa 56.8 67.9, 1. 83.3 96.9, bb 111.7 96.9, cc 141.9 96.9, dd 111.7 138.3, 2. 83.3 152.1, ee 111.7 152.1, ff 71.9 196.2, gg 56.8 238.9
        items of older lists in boxes, with a margin, first lines ignored: false | aa 56.8 67.9, 1. 111.7 96.9, bb 140.0 96.9, cc 170.2 96.9, dd 140.0 138.3, 2. 111.7 152.1, ee 140.0 152.1, ff 100.3 196.2, gg 56.8 252.7
        items of older lists in boxes, with a margin and a first line, first lines ignored: false | aa 56.8 67.9, 1. 131.5 96.9, bb 159.9 96.9, cc 198.6 96.9, dd 140.0 138.3, 2. 131.5 152.1, ee 159.9 152.1, ff 120.2 196.2, gg 56.8 252.7
        a first line of 0.7cm in a box, first lines ignored: false | aa 56.8 67.9, bb 120.2 96.9, cc 56.8 153.4
        a first line of -0.7cm in a box, first lines ignored: false | aa 56.8 67.9, bb 80.4 96.9, cc 56.8 153.4
        items of newer lists in boxes, first lines ignored: true | aa 56.8 67.9, cc 119.2 96.9, dd 105.9 138.3, ff 71.9 196.2, gg 56.8 238.9
        items of newer lists in boxes, with a margin, first lines ignored: true | aa 56.8 67.9, 1. 83.3 96.9, bb 127.7 96.9, cc 170.2 96.9, dd 100.3 138.3, 2. 83.3 152.1, ee 127.7 152.1, ff 100.3 196.2, gg 56.8 252.7
        items of newer lists in boxes, with a margin and a first line, first lines ignored: true | aa 56.8 67.9, 1. 100.3 96.9, bb 127.7 96.9, cc 170.2 96.9, dd 100.3 138.3, 2. 100.3 152.1, ee 127.7 152.1, ff 105.0 165.9, gg 56.8 222.4
        items of newer, first line in lists in boxes, first lines ignored: true | aa 56.8 67.9, 1. 103.1 96.9, bb 127.7 96.9, cc 158.9 96.9, dd 88.9 138.3, 2. 103.1 152.1, ee 127.7 152.1, ff 71.9 196.2, gg 56.8 238.9
        items of newer, first line in lists in boxes, with a margin, first lines ignored: true | aa 56.8 67.9, 1. 114.4 96.9, bb 156.0 96.9, cc 198.6 96.9, dd 100.3 138.3, 2. 114.4 152.1, ee 156.0 152.1, ff 100.3 165.9, gg 56.8 222.4
        items of newer, first line in lists in boxes, with a margin and a first line, first lines ignored: true | aa 56.8 67.9, 1. 100.3 96.9, bb 156.0 96.9, cc 198.6 96.9, dd 100.3 138.3, 2. 100.3 152.1, ee 156.0 152.1, ff 105.0 165.9, gg 56.8 222.4
        items of older lists in boxes, first lines ignored: true | aa 56.8 67.9, 1. 83.3 96.9, bb 97.9 96.9, cc 113.5 96.9, dd 96.5 138.3, 2. 83.3 152.1, ee 97.9 152.1, ff 71.9 196.2, gg 56.8 238.9
        items of older lists in boxes, with a margin, first lines ignored: true | aa 56.8 67.9, 1. 111.7 96.9, bb 126.3 96.9, cc 141.9 96.9, dd 124.8 138.3, 2. 111.7 152.1, ee 126.3 152.1, ff 100.3 196.2, gg 56.8 252.7
        items of older lists in boxes, with a margin and a first line, first lines ignored: true | aa 56.8 67.9, 1. 111.7 96.9, bb 126.3 96.9, cc 141.9 96.9, dd 124.8 138.3, 2. 111.7 152.1, ee 126.3 152.1, ff 105.0 196.2, gg 56.8 252.7
        a first line of 0.7cm in a box, first lines ignored: true | aa 56.8 67.9, bb 105.0 96.9, cc 56.8 153.4
        a first line of -0.7cm in a box, first lines ignored: true | aa 56.8 67.9, bb 80.4 96.9, cc 56.8 153.4
        room without lines: top | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3
        room without lines: left | aa 56.8 67.9, bb 70.9 81.7, cc 70.9 95.5, dd 56.8 109.3
        room without lines: bottom | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3
        room without lines: top left | aa 56.8 67.9, bb 70.9 95.9, cc 70.9 109.7, dd 56.8 123.5
        room without lines: top bottom | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3
        room without lines: left bottom | aa 56.8 67.9, bb 70.9 81.7, cc 70.9 95.5, dd 56.8 123.5
        room without lines: top left bottom right | aa 56.8 67.9, bb 70.9 95.9, cc 70.9 109.7, dd 56.8 137.6
        room above a ground alone | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5
        room above beside a line at the left | aa 56.8 67.9, bb 57.8 95.9, cc 56.8 109.7
        a box that begins a page keeps its distance | aa 71.9 97.2, 2:bb 71.9 97.2, 2:cc 71.9 133.7, 2:dd 56.8 171.1
        a box that begins a page keeps its distance, in files that drop it | aa 71.9 83.1, 2:bb 71.9 83.1, 2:cc 71.9 119.5, 2:dd 56.8 157.0
        a box that begins a page keeps its distance, also in those | aa 71.9 97.2, 2:bb 71.9 83.1, 2:cc 71.9 119.5, 2:dd 56.8 157.0
        a table's distance goes no further than its page | aa 56.8 67.9, 2:bb 56.8 82.1, 2:cc 56.8 104.4
        borders joined: true above, true below | aa 56.8 67.9, bb 71.9 96.9, cc 71.9 110.7, dd 56.8 139.6
        borders joined: true above, false below | aa 56.8 67.9, bb 71.9 96.9, cc 71.9 110.7, dd 56.8 139.6
        borders joined: false above, true below | aa 56.8 67.9, bb 71.9 96.9, cc 71.9 141.0, dd 56.8 169.9
        borders joined: false above, false below | aa 56.8 67.9, bb 71.9 96.9, cc 71.9 141.0, dd 56.8 169.9
        lines beside tables, today: a share of 150 % | aa 56.8 75.4, bb 56.8 108.1, cc 56.8 135.0, dd 56.8 169.5, ee 56.8 202.2
        lines beside tables, today: a share and a distance | aa 56.8 86.8, bb 56.8 133.6, cc 56.8 171.9, dd 56.8 231.9, ee 56.8 278.7
        lines beside tables, today: room between the lines | aa 56.8 75.4, bb 56.8 110.7, cc 56.8 151.8, dd 56.8 189.0, ee 56.8 224.3
        lines beside tables, once: a share of 150 % | aa 56.8 74.6, bb 56.8 100.6, cc 56.8 132.1, dd 56.8 165.3, ee 56.8 191.4
        lines beside tables, once: a share and a distance | aa 56.8 74.6, bb 56.8 103.7, cc 56.8 135.5, dd 56.8 171.8, ee 56.8 201.0
        lines beside tables, once: room between the lines | aa 56.8 74.6, bb 56.8 103.7, cc 56.8 138.3, dd 56.8 174.6, ee 56.8 203.8
        lines beside tables, with the lines of once: a share of 150 % | aa 56.8 75.4, bb 56.8 108.1, cc 56.8 146.5, dd 56.8 181.0, ee 56.8 213.7
        lines beside tables, with the lines of once: a share and a distance | aa 56.8 86.8, bb 56.8 133.6, cc 56.8 183.4, dd 56.8 243.4, ee 56.8 290.2
        lines beside tables, with the lines of once: room between the lines | aa 56.8 75.4, bb 56.8 110.7, cc 56.8 151.8, dd 56.8 189.0, ee 56.8 224.3
        a text made for a printer has lines as high as others where it is not there | w7 56.8 63.3, v7 56.8 71.3, w8 56.8 80.3, v8 56.8 89.5, w9 56.8 99.6, v9 56.8 110.0, w11 56.8 122.2, v11 56.8 134.8, w13 56.8 149.4, v13 56.8 164.3, w14 56.8 180.2, v14 56.8 196.3
        the same where the text names none | w7 56.8 63.3, v7 56.8 71.3, w8 56.8 80.3, v8 56.8 89.5, w9 56.8 99.6, v9 56.8 110.0, w11 56.8 122.2, v11 56.8 134.8, w13 56.8 149.4, v13 56.8 164.3, w14 56.8 180.2, v14 56.8 196.3
        levels a list says nothing of have numbers | 1) 73.8 67.9, aa 90.8 67.9, bb 110.8 81.7, cc 128.8 95.5, 2. 110.8 109.3, dd 128.8 109.3, 2) 73.8 123.1, ee 90.8 123.1
        also those above the one it describes | 1. 74.8 67.9, aa 92.8 67.9, 1) 73.8 81.7, bb 90.8 81.7, cc 128.8 95.5, dd 128.8 109.3, 2. 110.8 109.3, ee 92.8 123.1
        and all of a list that says nothing | 1. 74.8 67.9, aa 92.8 67.9, bb 110.8 81.7, cc 128.8 95.5, dd 128.8 109.3, 2. 110.8 109.3, ee 92.8 123.1
        a line below a frame as wide as the text, AddVerticalFrameOffsets=true | aa 56.8 67.9, ii 56.8 95.9, cc 56.8 144.0, dd 56.8 157.8
        the same in a cell, AddVerticalFrameOffsets=true | aa 56.8 67.9, ii 71.0 95.9, cc 56.8 144.0, dd 56.8 157.8
        the same in a frame, AddVerticalFrameOffsets=true | aa 56.8 67.9, bb 56.8 146.6, dd 71.8 95.9, cc 244.9 146.6, ee 71.8 144.0, ff 56.8 160.4
        words below a picture in a frame, AddVerticalFrameOffsets=true | aa 56.8 67.9, bb 56.8 152.3, cc 244.9 152.3, dd 71.8 149.7, ee 56.8 166.1
        a line below a frame as wide as the text, AddVerticalFrameOffsets=false | aa 56.8 67.9, ii 56.8 95.9, cc 56.8 129.9, dd 56.8 143.7
        the same in a cell, AddVerticalFrameOffsets=false | aa 56.8 67.9, ii 71.0 95.9, cc 56.8 129.9, dd 56.8 143.7
        the same in a frame, AddVerticalFrameOffsets=false | aa 56.8 67.9, bb 56.8 132.5, dd 71.8 95.9, cc 244.9 132.5, ee 71.8 129.9, ff 56.8 146.3
        words below a picture in a frame, AddVerticalFrameOffsets=false | aa 56.8 67.9, bb 56.8 138.2, cc 244.9 138.2, dd 71.8 135.6, ee 56.8 152.0
        columns with a gap are alike whatever else they say | aa 56.8 67.9, bb 157.0 67.9, cc 223.1 67.9, dd 323.3 67.9, ee 389.4 67.9, ff 489.6 67.9
        also where the gap is none | aa 56.8 67.9, bb 157.0 67.9, cc 217.4 67.9, dd 317.6 67.9, ee 378.0 67.9, ff 478.2 67.9
        a line in a column of the share 19916 | officers 56.8 67.9, him 203.2 67.9, yy 314.8 67.9, bb 56.8 81.7
        a line in a column of the share 19917 | officers 56.8 67.9, him 184.5 67.9, yy 293.2 67.9, bb 56.8 81.7
        a line in a column of the share 19923 | officers 56.8 67.9, him 184.5 67.9, yy 293.3 67.9, bb 56.8 81.7
        a line in a column of the share 19924 | officers 56.8 67.9, him 184.5 67.9, yy 293.3 67.9, bb 56.8 81.7
        a paragraph of a narrow column goes on whole in a wide one | aa 56.8 233.5, bb 387.0 81.7, cc 170.1 95.5
        a paragraph of a narrow column gives its last lines in a wide one | aa 56.8 192.1, bb 417.9 81.7, cc 170.1 95.5
        a paragraph of a narrow column gives two lines in a wide one | aa 56.8 219.7, bb 263.1 95.5, cc 170.1 109.3
        a table that may break | x4 56.8 123.1, a0 56.8 136.9, c2 56.8 274.9, 2:c3 56.8 67.9, 2:d5 56.8 150.7, 2:zz 56.8 164.5
        a table that may not | x4 56.8 123.1, 2:a0 56.8 67.9, 2:d3 56.8 274.9, 3:d4 56.8 67.9, 3:zz 56.8 95.5
        a table that may not and fits the next page | x4 56.8 123.1, 2:a0 56.8 67.9, 2:c3 56.8 219.7, 2:zz 56.8 233.5
        a table that may not, a paragraph kept with it | x4 56.8 123.1, 2:xx 56.8 67.9, 2:a0 56.8 81.7, 2:c3 56.8 233.5, 2:zz 56.8 247.3
        a table that may break, a paragraph kept with it | x4 56.8 123.1, xx 56.8 136.9, a0 56.8 150.7, c1 56.8 274.9, 2:c2 56.8 67.9, 2:zz 56.8 95.5
        a table kept with the next paragraph, 4 lines above | x3 56.8 109.3, 2:a0 56.8 67.9, 2:c3 56.8 219.7, 2:zz 56.8 233.5
        a table kept with the next paragraph that may not break, 4 lines above | x3 56.8 109.3, 2:a0 56.8 67.9, 2:c3 56.8 219.7, 2:zz 56.8 233.5
        a table kept with the next paragraph, 5 lines above | x4 56.8 123.1, a0 56.8 136.9, c2 56.8 274.9, 2:c3 56.8 67.9, 2:zz 56.8 81.7
        a table kept with the next paragraph that may not break, 5 lines above | x3 56.8 109.3, 2:a0 56.8 67.9, 2:c3 56.8 219.7, 2:zz 56.8 233.5
        a row higher than a page that may not split | x4 56.8 123.1, 2:a0 56.8 67.9, 2:a15 56.8 274.9, 3:a16 56.8 67.9, 3:zz 56.8 261.1
        such a row below a head | x4 56.8 123.1, 2:h0 56.8 67.9, 2:a0 56.8 81.7, 2:a14 56.8 274.9, 3:h0 56.8 67.9, 3:a15 56.8 81.7, 4:zz 56.8 67.9
        such a row below another | x4 56.8 123.1, b1 56.8 150.7, 2:a0 56.8 67.9, 2:a15 56.8 274.9, 3:a16 56.8 67.9, 3:zz 56.8 261.1
        such a row of paragraphs of 1 lines, 1 lines above | x0 56.8 67.9, a0 56.8 81.7, a14 56.8 274.9, 2:a15 56.8 67.9
        such a row of paragraphs of 1 lines, 2 lines above | x1 56.8 81.7, 2:a0 56.8 67.9, 2:a15 56.8 274.9, 3:a16 56.8 67.9
        such a row of paragraphs of 3 lines, 4 lines above | x3 56.8 109.3, a0 56.8 123.1, a11 56.8 274.9, 2:a12 56.8 67.9
        such a row of paragraphs of 3 lines, 5 lines above | x4 56.8 123.1, 2:a0 56.8 67.9
        such a row of paragraphs of 6 lines, 10 lines above | x9 56.8 192.1, a0 56.8 205.9, a5 56.8 274.9, 2:a6 56.8 67.9
        such a row of paragraphs of 6 lines, 11 lines above | x10 56.8 205.9, 2:a0 56.8 67.9, 2:a15 56.8 274.9
        such a row of a table that moved on | x14 56.8 261.1, 2:b0 56.8 67.9, 2:b1 56.8 81.7, 2:a0 56.8 95.5, 2:a13 56.8 274.9, 3:a14 56.8 67.9
        a paragraph kept with a table of one row that is kept with the next | x4 56.8 123.1, xx 56.8 136.9, a0 56.8 150.7, a9 56.8 274.9, 2:a10 56.8 67.9, 2:zz 56.8 123.1
        rows whose paragraphs keep with the next, as in Word: true | x7 56.8 164.5, 2:a0 56.8 67.9, 2:b0 56.8 123.1, 2:c3 56.8 219.7, 2:zz 56.8 233.5
        rows whose paragraphs keep with the next, as in Word: false | x7 56.8 164.5, a0 56.8 178.3, b0 56.8 233.5, b3 56.8 274.9, 2:c0 56.8 67.9, 2:zz 56.8 123.1
        two tables with a distance, 4 lines above | x3 56.8 109.3, a0 56.8 140.1, a5 56.8 209.1, b0 56.8 251.3, zz 56.8 276.4
        two tables with a distance, 9 lines above | x8 56.8 178.3, a0 56.8 209.1, a5 56.8 278.1, 2:b0 56.8 67.9, 2:zz 56.8 93.1
        a paragraph's last line alone behind a row's cut | x12 56.8 233.5, a0 56.8 247.3, a2 56.8 274.9, 2:a3 56.8 67.9, 2:zz 56.8 81.7
        a paragraph's first line alone before a row's cut | x14 56.8 261.1, a0 56.8 274.9, 2:a1 56.8 67.9, 2:zz 56.8 95.5
        lines of a row over a cut, Two | a0 56.8 67.9, a15 56.8 274.9, 2:a16 56.8 67.9, 2:a28 56.8 233.5, 2:zz 56.8 247.3
        lines of a row over a cut, Kept | a0 56.8 67.9, a15 56.8 274.9, 2:a16 56.8 67.9, 2:a28 56.8 233.5, 2:zz 56.8 247.3
        lines of a row over a cut, Whole | a0 56.8 67.9, a15 56.8 274.9, 2:a16 56.8 67.9, 2:a28 56.8 233.5, 2:zz 56.8 247.3
        lines of a row that may not split and is higher than a page | a0 56.8 67.9, a14 56.8 261.1, 2:a15 56.8 67.9, 2:a28 56.8 247.3, 2:zz 56.8 261.1
        a paragraph's first line may stand alone in such a row | a0 56.8 67.9, a15 56.8 274.9, 2:a16 56.8 67.9, 2:a29 56.8 247.3, 2:zz 56.8 261.1
        frames at a paragraph with 0.3 cm above behind one with 0.5 cm below | a0 56.8 67.9, b0 56.8 104.4, e0 198.6 95.9, f0 283.5 104.4, g0 368.6 104.4, cc 56.8 118.2, a1 56.8 132.0, b1 56.8 168.4, e1 198.6 159.9, f1 283.5 168.4, g1 368.6 168.4, dd 56.8 182.2
        frames at a paragraph with 0.5 cm above behind one with 0.3 cm below | a0 56.8 67.9, b0 56.8 104.4, e0 198.6 90.2, f0 283.5 104.4, g0 368.6 98.7, cc 56.8 118.2, a1 56.8 132.0, b1 56.8 168.4, e1 198.6 154.3, f1 283.5 168.4, g1 368.6 162.8, dd 56.8 182.2
        frames at a paragraph with 0.3 cm above behind one with 0.5 cm below, the wider distance alone | a0 56.8 67.9, b0 56.8 95.9, e0 198.6 95.9, f0 283.5 95.9, g0 368.6 104.4, cc 56.8 109.7, a1 56.8 123.5, b1 56.8 151.4, e1 198.6 151.4, f1 283.5 151.4, g1 368.6 159.9, dd 56.8 165.2
        frames at a paragraph with 0.5 cm above behind one with 0.3 cm below, the wider distance alone | a0 56.8 67.9, b0 56.8 95.9, e0 198.6 90.2, f0 283.5 95.9, g0 368.6 98.7, cc 56.8 109.7, a1 56.8 123.5, b1 56.8 151.4, e1 198.6 145.8, f1 283.5 151.4, g1 368.6 154.3, dd 56.8 165.2
        frames at a paragraph with 0.3 cm above behind one with 0.5 cm below, the former way | a0 56.8 67.9, b0 56.8 104.4, e0 198.6 81.7, f0 283.5 104.4, g0 368.6 90.2, cc 56.8 118.2, a1 56.8 132.0, b1 56.8 168.4, e1 198.6 145.8, f1 283.5 168.4, g1 368.6 154.3, dd 56.8 182.2
        frames at a paragraph with 0.5 cm above behind one with 0.3 cm below, the former way | a0 56.8 67.9, b0 56.8 104.4, e0 198.6 81.7, f0 283.5 104.4, g0 368.6 90.2, cc 56.8 118.2, a1 56.8 132.0, b1 56.8 168.4, e1 198.6 145.8, f1 283.5 168.4, g1 368.6 154.3, dd 56.8 182.2
        frames at a paragraph with 0.3 cm above behind one with 0.5 cm below, the former way and the wider distance alone | a0 56.8 67.9, b0 56.8 95.9, e0 198.6 81.7, f0 283.5 95.9, g0 368.6 90.2, cc 56.8 109.7, a1 56.8 123.5, b1 56.8 151.4, e1 198.6 137.3, f1 283.5 151.4, g1 368.6 145.8, dd 56.8 165.2
        frames at a paragraph with 0.5 cm above behind one with 0.3 cm below, the former way and the wider distance alone | a0 56.8 67.9, b0 56.8 95.9, e0 198.6 81.7, f0 283.5 95.9, g0 368.6 90.2, cc 56.8 109.7, a1 56.8 123.5, b1 56.8 151.4, e1 198.6 137.3, f1 283.5 151.4, g1 368.6 145.8, dd 56.8 165.2
        a list that goes on behind another, by LibreOffice/26.8.0.0 | 1. 56.8 67.9, 2. 56.8 81.7, 1) 56.8 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:ee 85.2 81.7
        a list that goes on behind another, by OpenOffice.org/3.0 | 1. 56.8 67.9, 2. 56.8 81.7, 1) 56.8 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:ee 85.2 81.7
        a list that goes on behind another, by StarOffice/8 | 1. 56.8 67.9, 2. 56.8 81.7, 1) 56.8 95.5, 2:3. 56.8 67.9, 2:dd 85.2 67.9, 2:1. 56.8 81.7, 2:ee 85.2 81.7
        a list that goes on behind another, by OpenOffice.org/2.0 | 1. 56.8 67.9, 2. 56.8 81.7, 1) 56.8 95.5, 2:3. 56.8 67.9, 2:dd 85.2 67.9, 2:1. 56.8 81.7, 2:ee 85.2 81.7
        a table within a cell, thick lines left, collapsing | aa 58.2 85.9, bb 86.9 85.9, cc 58.2 102.5, dd 86.9 102.5, ee 58.2 69.3, kk 58.2 119.1, zz 56.8 134.3
        a table within a cell, thick lines top, collapsing | aa 58.2 90.9, bb 86.9 90.9, cc 58.2 107.5, dd 86.9 107.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
        a table within a cell, thick lines left top, collapsing | aa 58.2 90.9, bb 86.9 90.9, cc 58.2 107.5, dd 86.9 107.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
        a table within a cell, thick lines right bottom, collapsing | aa 58.2 85.9, bb 86.9 85.9, cc 58.2 102.5, dd 86.9 102.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
        a table within a cell, thick lines left, separating | aa 63.2 85.9, bb 86.9 85.9, cc 63.2 102.5, dd 86.9 102.5, ee 58.2 69.3, kk 58.2 119.1, zz 56.8 134.3
        a table within a cell, thick lines top, separating | aa 58.2 90.9, bb 86.9 90.9, cc 58.2 107.5, dd 86.9 107.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
        a table within a cell, thick lines left top, separating | aa 63.2 90.9, bb 86.9 90.9, cc 63.2 107.5, dd 86.9 107.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
        a table within a cell, thick lines right bottom, separating | aa 58.2 85.9, bb 86.9 85.9, cc 58.2 102.5, dd 86.9 102.5, ee 58.2 69.3, kk 58.2 124.1, zz 56.8 139.3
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
        slides: shrinking texts with empty paragraphs and lines | aa 28.3 37.6, ab 28.3 115.8, ba 170.1 61.9, bb 170.1 118.3, ca 311.8 41.8, cb 311.8 118.5, da 453.5 32.7, db 453.5 109.2, ea 595.3 32.6, eb 595.3 118.2, fa 28.3 179.4, fb 28.3 254.3, ga 170.1 184.8, gb 170.1 255.7, ha 311.8 199.6, hb 311.8 251.6, ia 453.5 197.2, ib 453.5 261.4
        slides: list paragraphs without places of their own | bax 175.5 41.1, aay 40.0 72.5, bay 175.5 72.5, abx 326.0 41.1, bbx 461.5 41.1, aby 326.0 72.5, bby 461.5 72.5, bcx 681.1 41.1, acy 546.3 72.5, bcy 681.1 72.5, adx 70.9 239.5, bdx 206.4 239.5, ady 70.9 271.0, bdy 206.4 271.0, aex 283.5 239.5, bex 419.0 239.5, aey 283.5 271.0, bey 419.0 271.0, afx 581.1 239.5, bfx 712.7 239.5, afy 581.1 271.0, bfy 712.7 271.0
        slides: list paragraphs that hang | bax 189.7 41.1, aay 54.2 72.5, bay 189.7 72.5, abx 340.2 41.1, bbx 475.7 41.1, aby 340.2 72.5, bby 475.7 72.5, bcx 695.2 41.1, acy 560.5 72.5, bcy 695.2 72.5, adx 85.0 239.5, bdx 220.5 239.5, ady 85.0 271.0, bdy 220.5 271.0, aex 297.6 239.5, bex 433.1 239.5, aey 297.6 271.0, bey 433.1 271.0, afx 595.3 239.5, bfx 726.9 239.5, afy 595.3 271.0, bfy 726.9 271.0
        slides: list paragraphs with an indent | bax 198.2 41.1, aay 62.7 72.5, bay 198.2 72.5, abx 348.7 41.1, bbx 484.2 41.1, aby 348.7 72.5, bby 484.2 72.5, bcx 703.7 41.1, acy 569.0 72.5, bcy 703.7 72.5, adx 93.5 239.5, bdx 229.0 239.5, ady 93.5 271.0, bdy 229.0 271.0, aex 306.1 239.5, bex 441.6 239.5, aey 306.1 271.0, bey 441.6 271.0, afx 603.8 239.5, bfx 735.4 239.5, afy 603.8 271.0, bfy 735.4 271.0
        slides: list paragraphs that hang over the edge | bax 175.5 41.1, aay 40.0 72.5, bay 175.5 72.5, abx 311.8 41.1, bbx 447.3 41.1, aby 311.8 72.5, bby 447.3 72.5, bcx 681.1 41.1, acy 546.3 72.5, bcy 681.1 72.5, adx 56.7 239.5, bdx 192.2 239.5, ady 56.7 271.0, bdy 192.2 271.0, aex 283.5 239.5, bex 419.0 239.5, aey 283.5 271.0, bey 419.0 271.0, afx 566.9 239.5, bfx 698.5 239.5, afy 566.9 271.0, bfy 698.5 271.0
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
