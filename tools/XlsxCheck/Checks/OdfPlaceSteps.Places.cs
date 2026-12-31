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
        a row that may not split with a table of 18 rows | x2 56.8 95.5, a0 56.8 109.3, a12 56.8 274.9, 2:a13 56.8 67.9, 2:a17 56.8 123.1
        a row that may not split with a table of rows of 5 lines | x2 56.8 95.5, a0 56.8 109.3, a12 56.8 274.9, 2:a13 56.8 67.9, 2:a28 56.8 274.9, 3:a29 56.8 67.9
        a row that may not split with a table between lines | x2 56.8 95.5, a0 56.8 109.3, a12 56.8 274.9, 2:a13 56.8 67.9, 2:a21 56.8 178.3
        a row that may not split with a table above lines | x2 56.8 95.5, 2:a0 56.8 67.9, 2:a15 56.8 274.9, 3:a16 56.8 67.9
        a row that may not split with a table of a row that may not split | x2 56.8 95.5, a0 56.8 109.3, a12 56.8 274.9, 2:a13 56.8 67.9, 2:a17 56.8 123.1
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
        a letter over 2 lines | A 56.8 95.5, bb 83.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 83.4 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 56.8 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww5 56.8 136.9, after 56.8 150.7
        a letter over 3 lines | A 56.8 109.3, bb 98.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww5 56.8 136.9, after 56.8 150.7
        a letter over 5 lines | A 56.8 136.9, bb 127.5 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 127.5 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 127.5 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 127.5 123.1, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww5 127.5 136.9, after 56.8 150.7
        a letter over a single line | Abb 56.8 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 56.8 95.5, after 56.8 150.7
        a letter over lines at a distance | A 56.8 109.3, bb 115.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 115.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 115.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        letters over lines | x 56.8 96.7, bb 129.9 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 129.9 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 129.9 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        a word over lines | p 56.8 97.0, bb 88.5 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 85.5 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 85.5 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        letters over lines set apart | xy 56.8 96.7, bb 121.2 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 118.2 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        a letter over lines, in the look of a common style | A* 56.8 109.3 FF0000, bb 98.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 109.3, after 56.8 150.7
        a letter over lines with a look of its own | A* 56.8 109.3 0000FF, bb 98.2 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.2 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.2 109.3, after 56.8 150.7
        a letter over lines, center | A 93.3 109.3, bb 134.6 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww1 149.6 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 142.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 142.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 121.4 123.1, after 56.8 150.7
        a letter over lines, center, a word on the first | A 67.3 109.3, bb 108.6 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 142.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 142.1 109.3, after 56.8 150.7
        a letter over lines, end | A 129.9 109.3, bb 171.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww1 186.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 186.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 186.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 186.1 123.1, after 56.8 150.7
        a letter over lines, end, a word on the first | A 77.8 109.3, bb 119.2 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 186.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 186.1 109.3, after 56.8 150.7
        a letter over lines of an indented paragraph | A 70.9 109.3, bb 112.2 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 112.2 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 112.2 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 99.3 123.1, after 56.8 150.7
        a letter over lines of 150% | A 56.8 123.1, bb 112.8 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 112.8 102.4, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 112.8 123.1, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 143.8, after 56.8 185.2
        a letter over lines of 80% | A 56.8 101.4, bb 89.7 79.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 89.7 90.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 89.7 101.4, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 112.4, after 56.8 136.9
        a letter over lines of 20pt | A 56.8 126.5, bb 116.4 86.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 116.4 106.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 116.4 126.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 146.5, after 56.8 181.7
        a letter over lines of larger letters | A 56.8 118.5, bb 107.9 89.2, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 107.9 104.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 107.9 118.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 132.3, after 56.8 159.9
        a letter with a foot over lines, DropCapPunctuation=true | g 56.8 109.3, bb 97.6 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 97.6 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 97.6 109.3, after 56.8 150.7
        a letter with a foot over lines, DropCapPunctuation=false | g 56.8 96.9, bb 85.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 85.4 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 85.4 109.3, after 56.8 150.7
        a letter with a foot over lines,  | g 56.8 96.9, bb 85.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 85.4 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 85.4 109.3, after 56.8 150.7
        a letter with a foot over lines, no settings | g 56.8 109.3, bb 97.6 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 97.6 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 97.6 109.3, after 56.8 136.9
        a word with a foot over lines | g 56.8 96.9, bb 88.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 85.4 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 85.4 109.3, after 56.8 150.7
        a letter over lines of a paragraph of 1 | wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww1 80.4 81.7, after 56.8 95.5
        a letter over lines of a paragraph of 2 | A 56.8 95.5, bb 83.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww1 98.4 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 83.4 95.5, after 56.8 109.3
        a letter over lines whose first is broken | A 56.8 109.3, bb 98.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 56.8 123.1, after 56.8 164.5
        a letter over lines behind a field | 1 56.8 81.7, Abb 65.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 56.8 95.5, after 56.8 150.7
        a letter over lines in a frame | A 56.8 109.3, q 98.1 81.7, tu 98.1 109.3, op 86.1 123.1, beside 56.8 280.2
        a letter over lines in a frame too narrow for it | rs 74.4 81.7, beside 56.8 280.2
        a letter over lines of turned text | A 145.1 70.6, q 158.9 97.2, op 145.1 111.5, beside 56.8 166.8
        a letter over lines in a cell | A 56.8 109.3, bb 98.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        a letter over lines in a list, label-alignment | 1. 70.9 81.7, A 90.8 109.3, bb 132.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 132.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 132.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 90.8 123.1, after 56.8 150.7
        a letter over lines in a list, label-width-and-position | 1. 70.9 81.7, A 90.8 109.3, bb 132.1 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 132.1 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 132.1 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 90.8 123.1, after 56.8 150.7
        a letter over lines in a box | A 71.9 124.5, bb 113.2 96.9, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 113.2 110.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 113.2 124.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 71.9 138.3, after 56.8 181.0
        a letter over lines beside a frame | ff 56.8 81.7, A 93.7 109.3, bb 134.9 81.7, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 134.9 95.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 134.9 109.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 123.1, after 56.8 150.7
        a letter over lines below 12 others | x11 56.8 219.7, A 56.8 261.1, bb 98.1 233.5, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 247.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 261.1
        a letter over lines below 13 others | x12 56.8 233.5, A 56.8 274.9, bb 98.1 247.3, wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 274.9, 2:wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww4 56.8 67.9, 2:zz 56.8 81.7
        a letter over lines below 14 others | x13 56.8 247.3, 2:A 56.8 95.5, 2:bb 98.1 67.9, 2:wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 95.5, 2:zz 56.8 123.1
        a letter over lines below 15 others | x14 56.8 261.1, 2:A 56.8 95.5, 2:bb 98.1 67.9, 2:wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww3 98.1 95.5, 2:zz 56.8 123.1
        a heading kept with a paragraph that begins with a letter over lines | x12 56.8 233.5, 2:hh 56.8 67.9, 2:A 56.8 109.3, 2:bb 98.1 81.7, 2:wwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww2 98.1 95.5, 2:zz 56.8 136.9
        a list that names the headings' numbering | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2.1. 85.2 109.3, cc 113.5 109.3, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:2.2. 85.2 81.7, 2:ee 113.5 81.7, 2:3. 56.8 95.5, 2:ff 85.2 95.5
        a list that names the headings' numbering by any name | aa 92.8 67.9, 1. 56.8 95.5, bb 85.2 95.5, 1.1. 85.2 109.3, cc 113.5 109.3, 2:dd 92.8 67.9, 2:1.2. 85.2 81.7, 2:ee 113.5 81.7, 2:2. 56.8 95.5, 2:ff 85.2 95.5
        a list style that is the headings' numbering | 1) 56.8 67.9, aa 85.2 67.9, 2) 56.8 95.5, bb 85.2 95.5, 2.1) 85.2 109.3, cc 113.5 109.3, 2:1) 56.8 67.9, 2:dd 85.2 67.9, 2:2.2) 85.2 81.7, 2:ee 113.5 81.7, 2:3) 56.8 95.5, 2:ff 85.2 95.5
        a list style behind the headings' numbering | 1) 56.8 67.9, aa 85.2 67.9, 2) 56.8 95.5, bb 85.2 95.5, 2.1) 85.2 109.3, cc 113.5 109.3, 2:1) 56.8 67.9, 2:dd 85.2 67.9
        the headings' numbering behind a list style | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2.1. 85.2 109.3, cc 113.5 109.3, 2:1. 56.8 67.9, 2:dd 85.2 67.9
        a list style of the headings' name among the automatic ones | aa 56.8 67.9, bb 56.8 95.5, cc 56.8 109.3, 2:dd 56.8 67.9
        a list of the headings' numbering that goes on behind another | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:2.2. 85.2 81.7, 2:ee 113.5 81.7, 2:3. 56.8 95.5, 2:ff 85.2 95.5
        headings behind a list of theirs, by NeoOffice/2.2 | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:1.1. 85.2 81.7, 2:ee 113.5 81.7, 2:2. 56.8 95.5, 2:ff 85.2 95.5
        headings behind a list that goes on, by NeoOffice/2.2 | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2:3. 56.8 67.9, 2:dd 85.2 67.9, 2:3.1. 85.2 81.7, 2:ee 113.5 81.7, 2:4. 56.8 95.5, 2:ff 85.2 95.5
        headings behind a list of theirs, by NeoOffice/3.1 | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:2.2. 85.2 81.7, 2:ee 113.5 81.7, 2:3. 56.8 95.5, 2:ff 85.2 95.5
        headings behind a list that goes on, by NeoOffice/3.1 | 1. 56.8 67.9, aa 85.2 67.9, 2. 56.8 95.5, bb 85.2 95.5, 2:1. 56.8 67.9, 2:dd 85.2 67.9, 2:2.2. 85.2 81.7, 2:ee 113.5 81.7, 2:3. 56.8 95.5, 2:ff 85.2 95.5
        the level a paragraph has by its style | 1. 56.8 67.9, hh 85.2 67.9, 1.1. 85.2 81.7, ii 113.5 81.7, 2:1.2. 85.2 67.9, 2:aa 113.5 67.9, 3:1.3. 85.2 67.9, 3:bb 113.5 67.9, 4:cc 56.8 67.9, 5:dd 56.8 67.9, 6:ee 56.8 67.9, 6:ff 56.8 81.7
        whose the second level is: another style of the level before it | 1. 56.8 67.9, hh 85.2 67.9, 1.1. 85.2 81.7, ii 113.5 81.7, 2:1.2. 85.2 67.9, 2:aa 113.5 67.9, 3:1.3. 85.2 67.9, 3:bb 113.5 67.9
        whose the second level is: another style of the level behind it | 1. 56.8 67.9, hh 85.2 67.9, 1.1. 85.2 81.7, ii 113.5 81.7, 2:aa 56.8 67.9, 3:2. 56.8 67.9, 3:bb 85.2 67.9
        whose the second level is: another style of the level that names no list | 1. 56.8 67.9, hh 85.2 67.9, 1.1. 85.2 81.7, ii 113.5 81.7, 2:aa 56.8 67.9, 3:bb 56.8 67.9
        whose the second level is: the level's style names the headings' numbering | 1. 56.8 67.9, hh 85.2 67.9, 1.1. 85.2 81.7, ii 113.5 81.7, 2:1.2. 85.2 67.9, 2:aa 113.5 67.9, 3:bb 113.5 67.9
        a level without numbers above one with them | aa 56.8 67.9, 1. 85.2 81.7, bb 113.5 81.7, 2. 85.2 95.5, cc 113.5 95.5, dd 56.8 109.3, 2:1. 85.2 67.9, 2:ee 113.5 67.9
        a heading without a number over two lines, 0.762cm and -0.762cm | aa 56.8 67.9, bb 118.7 81.7, cc 56.8 95.5, dd 56.8 109.3
        a heading without a number over two lines, 2cm and 0.5cm | aa 127.7 67.9, bb 234.4 81.7, cc 56.8 95.5, dd 56.8 109.3
        a note's sign 1 in the room of the hanging indent | yy 86.3 771.5, second 56.8 783.0
        a note's sign 1 without a hanging indent | yy 91.3 771.5, second 73.8 783.0
        a note's sign 1 with no gap behind it | yy 74.3 771.5, second 56.8 783.0
        an endnote's sign 1 | 2:yy 86.3 66.1, 2:second 56.8 77.6
        a note's sign WWWWW in the room of the hanging indent | yy 116.4 771.5, second 56.8 783.0
        a note's sign WWWWW without a hanging indent | yy 133.4 771.5, second 73.8 783.0
        a note's sign WWWWW with no gap behind it | yy 116.4 771.5, second 56.8 783.0
        an endnote's sign WWWWW | 2:yy 116.4 66.1, 2:second 56.8 77.6
        a note's sign with letters around it | yy 86.3 771.5, second 56.8 783.0
        a note that begins with a tab | yy 114.7 771.5, second 56.8 783.0
        a note's sign in a line aligned center | yy 307.5 771.5, second 283.9 783.0
        a note's sign in a line aligned end | yy 528.8 771.5, second 511.0 783.0
        a margin beside a frame of 3cm | aa 184.4 81.7, bb 179.9 123.1, cc 260.5 136.9, after 56.8 150.7
        a hanging indent beside a frame of 3cm | aa 156.0 81.7, bb 139.6 123.1, cc 220.2 136.9, after 56.8 150.7
        a first line beside a frame of 3cm | aa 170.2 81.7, bb 504.5 109.3, cc 56.8 136.9, after 56.8 150.7
        a margin beside a frame of 1.5cm | aa 99.3 81.7, bb 341.1 109.3, cc 421.7 123.1, after 56.8 136.9
        a hanging indent beside a frame of 1.5cm | aa 113.4 81.7, bb 423.9 109.3, cc 502.3 123.1, after 56.8 136.9
        a first line beside a frame of 1.5cm | aa 127.7 81.7, bb 381.4 109.3, cc 419.5 123.1, after 56.8 136.9
        a margin beside a frame of 1cm | aa 99.3 81.7, bb 341.1 109.3, cc 421.7 123.1, after 56.8 136.9
        a hanging indent beside a frame of 1cm | aa 99.3 81.7, bb 369.4 109.3, cc 462.0 123.1, after 56.8 136.9
        a first line beside a frame of 1cm | aa 113.5 81.7, bb 286.6 109.3, cc 338.9 123.1, after 56.8 136.9
        a margin in a box beside a frame | aa 191.0 88.4, bb 186.5 129.8, cc 267.1 143.6, after 56.8 164.0
        a margin beside a frame with text at its right alone | aa 184.4 81.7, bb 179.9 123.1, cc 260.5 136.9, after 56.8 150.7
        a negative margin beside a frame | aa 28.5 81.7, bb 464.2 109.3, cc 471.7 123.1, after 56.8 136.9
        a right margin beside a frame at the right | aa 56.8 81.7, bb 379.2 109.3, cc 97.1 136.9, after 56.8 150.7
        a margin from right to left beside a frame | after 56.8 150.7
        a list item beside a frame, the newer way | 1. 156.0 81.7, aa 184.4 81.7, bb 179.9 123.1, cc 260.5 136.9, after 56.8 150.7
        a list item beside a frame, the older way | 1. 156.0 81.7, aa 184.4 81.7, bb 179.9 123.1, cc 260.5 136.9, after 56.8 150.7
        a line without room beside frames of 2 and 4 cm | aa 56.8 195.1, bb 258.3 236.5, after 56.8 250.3
        a line without room between frames that touch, 2 and 4 cm | aa 56.8 195.1, bb 258.3 236.5, after 56.8 250.3
        a line without room beside frames of 4 and 2 cm | aa 283.5 138.4, bb 459.8 207.4, after 56.8 221.2
        a line without room between frames that touch, 4 and 2 cm | aa 340.2 138.4, bb 379.2 221.2, after 56.8 235.0
        a line without room beside frames of 3 and 3 cm | aa 56.8 166.8, bb 258.3 208.2, after 56.8 222.0
        a line without room between frames that touch, 3 and 3 cm | aa 56.8 166.8, bb 258.3 208.2, after 56.8 222.0
        a line without room beside a frame that begins lower | aa 283.5 81.7, bb 218.0 228.4, after 56.8 242.2
        indents in letters | aa 80.8 67.9, bb 96.8 89.2, cc 80.8 104.7, dd 116.8 173.7, ee 77.8 187.5, ff 85.2 201.3, gg 117.8 215.1, hh 92.8 228.9, end 56.8 242.7
        the indents of list items in letters | 1. 149.5 67.9, aa 170.2 67.9, 2. 88.4 81.7, bb 113.5 81.7
        a picture without an address, paragraph | anchor 56.8 81.7, after 56.8 95.5
        a frame that holds nothing, paragraph | anchor 56.8 81.7, after 56.8 95.5
        a picture that is not there, paragraph | before 56.8 67.9, anchor 56.8 138.4, after 56.8 152.2
        a picture without an address, as-char | anchor 56.8 81.7, after 56.8 95.5
        a frame that holds nothing, as-char | anchor 56.8 81.7, after 56.8 95.5
        a picture that is not there, as-char | before 56.8 67.9, anchor 170.2 127.2, after 56.8 141.0
        a picture with a line of 0.5pt and 0cm within it, left | before 56.8 67.9, anchor 141.9 81.7, second 141.9 95.5, after 141.9 109.3
        a picture with a line of 0.5pt and 0cm within it, center | before 56.8 67.9, anchor 56.8 132.7, second 56.8 146.5, after 56.8 160.3
        a picture with a line of 6pt and 0cm within it, left | before 56.8 67.9, anchor 141.9 81.7, second 141.9 95.5, after 141.9 109.3
        a picture with a line of 6pt and 0cm within it, center | before 56.8 67.9, anchor 56.8 132.7, second 56.8 146.5, after 56.8 160.3
        a picture with a line of 3pt and 0.2cm within it, left | before 56.8 67.9, anchor 141.9 81.7, second 141.9 95.5, after 141.9 109.3
        a picture with a line of 3pt and 0.2cm within it, center | before 56.8 67.9, anchor 56.8 132.7, second 56.8 146.5, after 56.8 160.3
        a table on a page of two columns with a gap | before 56.8 67.9, aa 56.8 81.7, bb 173.7 81.7, after 56.8 95.5
        a table in a section of two columns with a gap | before 56.8 67.9, aa 56.8 81.7, bb 173.7 81.7, inside 56.8 95.5
        a table on a page of two columns with a gap that say their room | before 56.8 67.9, aa 56.8 81.7, bb 173.7 81.7, after 56.8 95.5
        a table in a section of two columns with a gap that say their room | before 56.8 67.9, aa 56.8 81.7, bb 173.7 81.7, inside 56.8 95.5
        a table on a page of a narrow column first | before 56.8 67.9, aa 56.8 81.7, bb 133.5 81.7, after 56.8 95.5
        a table in a section of a narrow column first | before 56.8 67.9, aa 56.8 81.7, bb 133.5 81.7, inside 56.8 95.5
        a table on a page of three columns | before 56.8 67.9, aa 56.8 81.7, bb 127.7 81.7, after 56.8 95.5
        a table in a section of three columns | before 56.8 67.9, aa 56.8 81.7, bb 127.7 81.7, inside 56.8 95.5
        notes of a section's columns, a flat file that says nothing | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 304.9 81.7, l9 304.9 136.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6
        notes of a section's columns, a flat file that wants them across | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 304.9 81.7, l9 304.9 136.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6
        notes of a section's columns, a flat file that does not | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 56.8 150.7, l9 56.8 205.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6
        notes of a section's columns, a package that says nothing | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 56.8 150.7, l9 56.8 205.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6
        notes of a section's columns, a package that wants them across | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 304.9 81.7, l9 304.9 136.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6
        columns with notes at their feet, and what follows them | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 56.8 150.7, l9 56.8 205.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6, 2:after 56.8 67.9
        columns with notes across the page, and what follows them | before 56.8 67.9, l0 56.8 81.7, l4 56.8 136.9, l5 304.9 81.7, l9 304.9 136.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6, after 56.8 150.7
        columns that need not end level have their notes at their feet | before 56.8 67.9, l0 56.8 81.7, l9 56.8 205.9, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6, 2:after 56.8 67.9
        what follows them begins the next page once, also where it says so | before 56.8 67.9, l9 56.8 205.9, three 65.8 782.6, 2:after 56.8 67.9
        a section on two pages whose last part has no notes | l0 56.8 67.9, one 65.8 782.6, l56 304.9 136.9, 2:l119 304.9 164.5, 2:after 56.8 192.1
        a section on two pages, the notes of both columns below both | before 56.8 67.9, l0 56.8 81.7, l40 56.8 633.7, l70 304.9 385.3, one 65.8 755.0, two 65.8 768.8, three 65.8 782.6, 2:four 65.8 782.6, 2:l119 304.9 219.7, 2:after 56.8 233.5
        notes on pages with columns | l0 56.8 67.9, one 65.8 768.8, l40 56.8 619.9, two 65.8 782.6, l70 304.9 343.9, three 313.9 782.6
        a long note goes on below the next column | l0 56.8 67.9, one 65.8 699.8, l44 56.8 675.1, zwei 65.8 713.6, l70 304.9 412.9, three 313.9 782.6
        rows in level columns | a0 59.7 85.1, a1 59.7 132.7, a2 307.7 85.1, a3r 424.6 132.7, after 56.8 177.4
        rows cut between level columns | a0 59.7 85.1, a1 59.7 132.7, a1b 59.7 146.5, a1c 307.7 85.1, a2 307.7 105.1, after 56.8 163.6
        rows that may not be cut between level columns | a0 59.7 85.1, a1 59.7 132.7, a2 307.7 85.1, after 56.8 177.4
        a row cut between level columns | a0 59.7 85.1, a0d 59.7 126.5, a0e 307.7 85.1, a0h 307.7 126.5, after 56.8 143.6
        words and a row that may not be cut | w0 56.8 81.7, a0 59.7 126.5, a0h 59.7 223.1, x0 304.9 81.7, x2 304.9 109.3, after 56.8 240.2
        head rows in level columns | a0 59.7 105.1, a2 59.7 145.1, a3 307.7 105.1, a5 307.7 145.1, after 56.8 162.2
        two tables in level columns | a0 59.7 85.1, a2 59.7 125.1, w0 56.8 142.2, w1 304.9 81.7, b0 307.7 98.9, b2 307.7 138.9, after 56.8 156.0
        rows in columns that need not end level | a0 59.7 85.1, a4 59.7 165.1, after 56.8 182.2
        rows on two pages with level columns | v0 56.8 619.9, a0 59.7 678.5, 2:a19 59.7 171.3, 2:a20 307.7 71.3, 2:a23 307.7 131.3, 2:x0 304.9 148.4, 2:x3 304.9 189.8, 2:after 56.8 203.6
        a frame beside lines in level columns | w0 56.8 81.7, ff 56.8 123.1, anchor 141.9 123.1, x0 304.9 81.7, x3 304.9 123.1, after 141.9 136.9
        a frame at the beginning of level columns | ff 56.8 81.7, anchor 56.8 138.7, x0 304.9 81.7, x5 304.9 150.7, after 56.8 164.5
        frames in level columns on two pages | v0 56.8 619.9, ff 304.9 619.9, anchor 304.9 676.9, x0 304.9 690.7, 2:x11 56.8 123.1, 2:gg 56.8 136.9, 2:other 304.9 67.9, 2:z0 304.9 81.7, 2:z8 304.9 192.1, 2:after 56.8 205.9
        columns that say no width: three in a table of a width of its own | co0 56.8 67.9, co1 170.1 67.9, co2 245.8 67.9
        columns that say no width: five in a table of a width of its own | co0 56.8 67.9, co1 124.8 67.9, co2 179.2 67.9, co3 222.8 67.9, co4 257.5 67.9
        columns that say no width: one centimetre and two in a table of a width of its own | co0 56.8 67.9, co1 85.2 67.9, co2 241.1 67.9
        columns that say no width: two and one centimetre in a table of a width of its own | co0 56.8 67.9, co1 212.7 67.9, co2 368.6 67.9
        columns that say no width: three in a table of the width of the page | co0 56.8 67.9, co1 217.4 67.9, co2 378.0 67.9
        columns that say no width: five in a table of the width of the page | co0 56.8 67.9, co1 153.1 67.9, co2 249.5 67.9, co3 345.9 67.9, co4 442.2 67.9
        columns that say no width: one centimetre and two in a table of the width of the page | co0 56.8 67.9, co1 217.4 67.9, co2 378.0 67.9
        columns that say no width: two and one centimetre in a table of the width of the page | co0 56.8 67.9, co1 217.4 67.9, co2 378.0 67.9
        columns that say no width: three in a table of a share of the page | co0 56.8 67.9, co1 153.1 67.9, co2 249.5 67.9
        columns that say no width: five in a table of a share of the page | co0 56.8 67.9, co1 114.6 67.9, co2 172.4 67.9, co3 230.2 67.9, co4 288.0 67.9
        columns that say no width: one centimetre and two in a table of a share of the page | co0 56.8 67.9, co1 153.1 67.9, co2 249.5 67.9
        columns that say no width: two and one centimetre in a table of a share of the page | co0 56.8 67.9, co1 153.1 67.9, co2 249.5 67.9
        columns of 16 cm in a table at the left: just as wide | co0 56.8 67.9, co1 79.5 67.9, co2 110.7 67.9, co3 167.4 67.9, co4 255.2 67.9
        columns of 16 cm in a table at the left: a hair less | co0 56.8 67.9, co1 80.3 67.9, co2 112.3 67.9, co3 169.4 67.9, co4 257.2 67.9
        columns of 16 cm in a table at the left: less | co0 56.8 67.9, co1 78.9 67.9, co2 108.9 67.9, co3 162.4 67.9, co4 244.8 67.9
        columns of 16 cm in a table at the left: more | co0 56.8 67.9, co1 80.6 67.9, co2 113.3 67.9, co3 172.9 67.9, co4 265.0 67.9
        columns of 16 cm in a table in the middle: just as wide | co0 70.9 67.9, co1 93.7 67.9, co2 124.8 67.9, co3 181.6 67.9, co4 269.4 67.9
        columns of 16 cm in a table in the middle: a hair less | co0 71.0 67.9, co1 94.6 67.9, co2 126.5 67.9, co3 183.6 67.9, co4 271.5 67.9
        columns of 16 cm in a table in the middle: less | co0 85.2 67.9, co1 107.2 67.9, co2 137.2 67.9, co3 190.8 67.9, co4 273.1 67.9
        columns of 16 cm in a table in the middle: more | co0 59.7 67.9, co1 83.4 67.9, co2 116.2 67.9, co3 175.7 67.9, co4 267.9 67.9
        columns of 16 cm in a table from margin to margin: just as wide | co0 56.8 67.9, co1 80.9 67.9, co2 114.1 67.9, co3 174.3 67.9, co4 267.6 67.9
        columns of 16 cm in a table from margin to margin: a hair less | co0 56.8 67.9, co1 80.9 67.9, co2 114.1 67.9, co3 174.3 67.9, co4 267.6 67.9
        columns of 16 cm in a table from margin to margin: less | co0 56.8 67.9, co1 80.9 67.9, co2 114.1 67.9, co3 174.3 67.9, co4 267.6 67.9
        columns of 16 cm in a table from margin to margin: more | co0 56.8 67.9, co1 80.9 67.9, co2 114.1 67.9, co3 174.3 67.9, co4 267.6 67.9
        words of a frame whose shadow falls right and down | ff 146.4 100.8, hh 200.4 142.2, bb 500.0 192.1, zz 56.8 205.9
        words of a frame whose shadow falls left and down | ff 154.9 100.8, hh 208.9 142.2, bb 500.0 192.1, zz 56.8 205.9
        words of a frame whose shadow falls right and up | ff 146.4 109.3, hh 200.4 150.7, bb 500.0 192.1, zz 56.8 205.9
        words of a frame whose shadow falls left and up | ff 154.9 109.3, hh 208.9 150.7, bb 500.0 192.1, zz 56.8 205.9
        words of a frame whose shadow falls down | ff 146.4 100.8, hh 200.4 142.2, bb 500.0 192.1, zz 56.8 205.9
        a frame as high as its words, its shadow 0.4cm 0.4cm | ff 226.9 67.9, hh 280.9 109.3, bb 56.8 134.5, zz 56.8 148.3
        a frame in the line, its shadow 0.4cm 0.4cm | aa 56.8 141.8, ff 70.4 67.9, hh 124.4 109.3, bb 215.2 141.8, zz 56.8 155.6
        a frame at the right, its shadow 0.4cm 0.4cm | ff 397.0 67.9, hh 451.0 109.3, bb 459.8 192.1, zz 56.8 205.9
        a frame as high as its words, its shadow -0.4cm -0.4cm | ff 238.2 79.3, hh 292.2 120.7, bb 56.8 134.5, zz 56.8 148.3
        a frame in the line, its shadow -0.4cm -0.4cm | aa 56.8 141.8, ff 81.8 79.3, hh 135.8 120.7, bb 215.2 141.8, zz 56.8 155.6
        a frame at the right, its shadow -0.4cm -0.4cm | ff 408.3 79.3, hh 462.3 120.7, bb 459.8 192.1, zz 56.8 205.9
        text round a shape whose shadow falls right and down | bb 177.7 205.9, zz 56.8 219.7
        text round a drawn picture whose shadow falls right and down | bb 177.7 205.9, zz 56.8 219.7
        text round a shape whose shadow falls left and up | bb 500.0 205.9, zz 56.8 219.7
        text round a drawn picture whose shadow falls left and up | bb 500.0 205.9, zz 56.8 219.7
        text round a shape whose shadow falls soft all round | bb 218.0 219.7, zz 56.8 233.5
        text round a drawn picture whose shadow falls soft all round | bb 218.0 219.7, zz 56.8 233.5
        text round a shape whose shadow falls not seen | bb 500.0 192.1, zz 56.8 205.9
        text round a drawn picture whose shadow falls not seen | bb 500.0 192.1, zz 56.8 205.9
        text round a shape whose shadow falls somewhere | bb 500.0 192.1, zz 56.8 205.9
        text round a drawn picture whose shadow falls somewhere | bb 500.0 192.1, zz 56.8 205.9
        text round a shape whose shadow falls somewhere and softly | bb 218.0 219.7, zz 56.8 233.5
        text round a drawn picture whose shadow falls somewhere and softly | bb 218.0 219.7, zz 56.8 233.5
        text round a drawn picture with a line | bb 500.0 205.9, zz 56.8 219.7
        text round a drawn picture with the border of a frame | bb 500.0 192.1, zz 56.8 205.9
        text round a picture of the text with the line of a shape | bb 500.0 192.1, zz 56.8 205.9
        text round a picture of the text with a border | bb 500.0 192.1, zz 56.8 205.9
        text round a shape with a line and a shadow | bb 218.0 219.7, zz 56.8 233.5
        empty ends of cells in a text that came from Word | r1 59.7 111.8, r2 59.7 158.6, r3 59.7 232.9, r4 59.7 327.7, r5 59.7 374.4, r6 59.7 428.2, r7 59.7 475.0, r8 59.7 535.5, zz 56.8 552.6
        empty ends of cells in any other | r1 59.7 125.6, r2 59.7 186.1, r3 59.7 260.4, r4 59.7 355.2, r5 59.7 450.6, r6 59.7 504.4, r7 59.7 593.2, r8 59.7 653.7, zz 56.8 670.9
        empty ends of cells in a text that says no settings | r1 59.7 111.8, r2 59.7 158.6, r3 59.7 232.9, r4 59.7 327.7, r5 59.7 374.4, r6 59.7 428.2, r7 59.7 475.0, r8 59.7 535.5, zz 56.8 552.6
        labels that show nothing, with what follows them: true | aa 113.5 67.9, bb 88.2 81.7, cc 85.2 95.5, dd 198.6 109.3, ee 113.5 123.1, zz 56.8 136.9
        labels that show nothing, with what follows them: false | aa 85.2 67.9, bb 85.2 81.7, cc 85.2 95.5, dd 141.9 109.3, ee 113.5 123.1, zz 56.8 136.9
        labels longer than their line, kept whole: true | Part 453.6 67.9, uu 453.6 81.7, Sect 439.5 95.5, aaa 425.3 123.1, xx 56.8 150.7, yy 141.9 164.5, zz 56.8 178.3
        labels longer than their line, kept whole: false | Part 453.6 67.9, uu 453.6 95.5, Sect 439.5 109.3, aaa 425.3 136.9, xx 56.8 164.5, yy 141.9 178.3, zz 56.8 192.1
        a break of columns where there are none, as one of pages: true | aa 56.8 67.9, 2:bb 56.8 67.9, 2:cc 56.8 81.7, 2:dd 56.8 95.5
        a break of columns where there are none, as one of pages: false | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3
        a note without a body | aa 56.8 67.9, bb 73.9 67.9, two 65.8 782.6
        a note with an empty body | aa 56.8 67.9, bb 73.9 67.9, two 65.8 782.6
        a note with an empty paragraph | aa 56.8 67.9, bb 73.9 67.9, two 65.8 782.6
        a table that names no column | aa 56.8 67.9, cc 56.8 81.7, dd 56.8 95.5, zz 56.8 109.3
        a table with a row without cells | aa 56.8 67.9, cc 56.8 81.7, dd 56.8 109.3, zz 56.8 123.1
        a frame that does not say what holds it stands in the line | before 56.8 67.9, aa 56.8 138.6, ff 80.4 91.7, bb 169.9 138.6, after 56.8 152.4
        whatever its style says of that | before 56.8 67.9, aa 56.8 81.7, ff 70.4 121.3, bb 158.5 81.7, after 56.8 178.0
        a shape that does not say it belongs to its paragraph | before 56.8 67.9, aa 56.8 81.7, ff 151.9 110.0, bb 73.4 81.7, after 56.8 95.5
        a frame at a letter that does not say from where counts from its paragraph | before 56.8 67.9, aa 56.8 81.7, ff 113.5 110.1, bb 73.4 81.7, after 56.8 95.5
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
        presentation: letters of many sizes, at the right edge | x0 330.9 34.7, x1 323.4 45.2, x2 339.8 56.8, x3 319.5 69.9, x4 345.2 86.8, x5 310.2 108.3, x6 384.6 141.5, x7 290.4 184.5
        presentation: letters are kerned where the file has no common style for shapes | end 217.8 48.2
        presentation: and not where it has one, whatever the shape names | end 230.3 44.7
        presentation: small capitals, raised and lowered letters | AAAA 28.4 50.1, BB1 84.9 50.1, CCC 49.7 76.8, dd 28.3 95.4, ee 28.3 125.0, ff 28.4 159.7, gg 28.3 181.0, HHH 28.3 198.3, ii 28.3 227.9
        graphics: letters of many sizes, at the right edge | x0 330.9 34.7, x1 323.4 45.2, x2 339.8 56.8, x3 319.5 69.9, x4 345.2 86.8, x5 310.2 108.3, x6 384.6 141.5, x7 290.4 184.5
        graphics: letters are kerned where the file has no common style for shapes | end 217.8 48.2
        graphics: and not where it has one, whatever the shape names | end 230.3 44.7
        graphics: small capitals, raised and lowered letters | AAAA 28.4 50.1, BB1 84.9 50.1, CCC 49.7 76.8, dd 28.3 95.4, ee 28.3 125.0, ff 28.4 159.7, gg 28.3 181.0, HHH 28.3 198.3, ii 28.3 227.9
        presentation: a style that is not there is the usual one | aa 85.0 87.2, bb 85.0 107.3, cc 425.2 87.2, dd 490.1 127.5
        presentation: a file without the usual style has LibreOffice's own | aa* 63.8 76.6 FFFFFF, bb* 63.8 96.7 FFFFFF, cc* 403.9 76.6 FFFFFF, dd* 468.9 116.9 FFFFFF
        presentation: a shape breaks its lines where nothing says otherwise | aa 56.7 73.0, bb 56.7 93.2, cc 396.9 73.0, dd 591.7 93.2
        presentation: letters that no style gives a size | aa 56.7 78.4, bb 56.7 105.2
        graphics: a style that is not there is the usual one | aa 85.0 87.2, bb 85.0 107.3, cc 425.2 87.2, dd 490.1 127.5
        graphics: a file without the usual style has LibreOffice's own | aa* 63.8 76.6 FFFFFF, bb* 63.8 96.7 FFFFFF, cc* 403.9 76.6 FFFFFF, dd* 468.9 116.9 FFFFFF
        graphics: a shape breaks its lines where nothing says otherwise | aa 56.7 73.0, bb 56.7 93.2, cc 396.9 73.0, dd 591.7 93.2
        graphics: letters that no style gives a size | aa 56.7 78.4, bb 56.7 105.2
        text higher than its shape of a flat file, justify | f0a 56.7 129.7, f1a 283.5 112.3, f2a 510.2 94.8, f2c 510.2 135.1, s0a 56.7 299.8, s1a 283.5 282.3, s2a 510.2 264.8, s2c 510.2 305.2, w0a 56.7 469.9, w1a 283.5 452.4, w2a 510.2 434.9, w2c 510.2 475.2
        text higher than its shape of a flat file, left | f0a 56.7 129.7, f1a 283.5 112.3, f2a 510.2 94.8, f2c 510.2 135.1, s0a 56.7 299.8, s1a 283.5 282.3, s2a 510.2 264.8, s2c 510.2 305.2, w0a 56.7 469.9, w1a 283.5 452.4, w2a 510.2 434.9, w2c 510.2 475.2
        text higher than its shape of a flat file, center | f0a 129.2 129.7, f1a 356.0 112.3, f2a 582.7 94.8, f2c 582.7 135.1, s0a 127.2 299.8, s1a 354.0 282.3, s2a 580.8 264.8, s2c 580.8 305.2, w0a 125.2 469.9, w1a 352.0 452.4, w2a 578.8 434.9, w2c 578.8 475.2
        text higher than a shape drawn in a text of a flat file | s0a 56.7 153.0, s1a 170.1 145.0, s2a 283.5 137.1, l0a 56.7 266.4, l1a 170.1 258.4, l2a 283.5 250.5
        text higher than its shape of a package, justify | f0a 56.7 129.7, f1a 283.5 112.3, f2a 510.2 94.8, f2c 510.2 135.1, s0a 56.7 299.8, s1a 283.5 282.3, s2a 510.2 264.8, s2c 510.2 305.2, w0a 56.7 469.9, w1a 283.5 452.4, w2a 510.2 434.9, w2c 510.2 475.2
        text higher than its shape of a package, left | f0a 56.7 129.7, f1a 283.5 129.7, f2a 510.2 129.7, f2c 510.2 170.0, s0a 56.7 299.8, s1a 283.5 282.3, s2a 510.2 264.8, s2c 510.2 305.2, w0a 56.7 469.9, w1a 283.5 469.9, w2a 510.2 469.8, w2c 510.2 510.2
        text higher than its shape of a package, center | f0a 129.2 129.7, f1a 356.0 129.7, f2a 582.7 129.7, f2c 582.7 170.0, s0a 127.2 299.8, s1a 354.0 282.3, s2a 580.8 264.8, s2c 580.8 305.2, w0a 125.2 469.9, w1a 352.0 469.9, w2a 578.8 469.8, w2c 578.8 510.2
        text higher than a shape drawn in a text of a package | s0a 56.7 153.0, s1a 170.1 145.0, s2a 283.5 137.1, l0a 56.7 266.4, l1a 170.1 258.4, l2a 283.5 250.5
        words wider than a shape that does not break them | aa 226.8 73.0, bb 641.5 73.0, cc 435.2 93.2, dd 641.7 113.3
        in the middle of a shape whose own paragraphs are centered | aa 51.8 73.0, bb 466.6 73.0, cc 260.3 93.2, dd 466.8 113.3
        words wider than a shape drawn in a text | aa 283.5 124.6, bb 538.9 124.6, cc 412.0 138.4, dd 539.2 152.2
        empty paragraphs at the end do not make text smaller, top | a0 28.3 68.7, a4 28.3 128.7, b0 170.1 68.7, b4 170.1 128.7, c0 311.8 68.7, c4 311.8 128.7, d0 453.5 67.4, d4 453.5 120.6, e0 595.3 84.0, e4 595.3 137.3
        lines closer than single ones, top | a0 28.3 73.0, a1 28.3 93.2, b0 170.1 73.0, b1 170.1 93.2
        empty paragraphs at the end do not make text smaller, middle | a0 28.3 73.7, a4 28.3 133.7, b0 170.1 68.7, b4 170.1 128.7, c0 311.8 68.7, c4 311.8 128.7, d0 453.5 69.9, d4 453.5 123.2, e0 595.3 84.9, e4 595.3 138.2
        lines closer than single ones, middle | a0 28.3 95.4, a1 28.3 115.5, b0 170.1 95.4, b1 170.1 115.5
        empty paragraphs at the end do not make text smaller, bottom | a0 28.3 78.7, a4 28.3 138.7, b0 170.1 68.7, b4 170.1 128.6, c0 311.8 68.7, c4 311.8 128.6, d0 453.5 72.5, d4 453.5 125.7, e0 595.3 85.8, e4 595.3 139.1
        lines closer than single ones, bottom | a0 28.3 117.8, a1 28.3 137.9, b0 170.1 117.8, b1 170.1 137.9
        the sizes that text shrinks to, a little | x0 212.4 69.4, x1 161.7 171.4, x2 136.5 279.2, x3 118.4 388.5, x4 89.8 495.6
        the sizes that text shrinks to, much | x0 161.7 54.8, x1 129.3 161.7, x2 107.6 270.9, x3 96.7 382.0, x4 75.2 491.2
        the sizes that text shrinks to, very much | x0 100.7 42.6, x1 78.9 151.8, x2 68.1 263.0, x3 64.3 375.6, x4 53.5 486.9
        slides: the empty line behind a last break and the letters of tabs | a0 28.3 171.9, b0 141.7 158.6, c0 255.1 161.1, d0 368.5 174.4, e0 481.9 192.1, f0 595.3 171.9
        shapes drawn in a text: the empty line behind a last break and the letters of tabs | a0 56.7 234.8, b0 136.0 214.1, c0 215.4 218.0, d0 294.8 238.7, e0 374.1 248.6, f0 453.5 234.8
        shapes with little text, which say so | a0 77.4 81.4, a1 316.0 81.4, a2 684.5 81.4, a3 77.4 265.4, a4 316.0 265.4, a5 684.5 265.4, a6 77.4 449.5, a7 316.0 449.5, a8 684.5 449.5
        shapes with much text, which say so | a0 77.4 106.4, a1 347.0 98.0, a2 503.5 98.0, a3 77.4 205.0, a4 347.0 225.1, a5 503.5 225.1, a6 77.4 303.6, a7 347.0 352.2, a8 503.5 352.2
        shapes with little text, which do not say | a0 77.4 81.4, a1 316.0 81.4, a2 684.5 81.4, a3 77.4 265.4, a4 316.0 265.4, a5 684.5 265.4, a6 77.4 449.5, a7 316.0 449.5, a8 684.5 449.5
        shapes with much text, which do not say | a0 77.4 106.4, a1 347.0 98.0, a2 503.5 98.0, a3 77.4 205.0, a4 347.0 225.1, a5 503.5 225.1, a6 77.4 303.6, a7 347.0 352.2, a8 503.5 352.2
        shapes with little text, which do not grow | a0 77.4 85.5, a1 332.6 85.5, a2 667.9 85.5, a3 77.4 260.5, a4 332.6 260.5, a5 667.9 260.5, a6 77.4 435.5, a7 332.6 435.5, a8 667.9 435.5
        shapes with much text, which do not grow | a0 77.4 85.5, a1 332.6 85.5, a2 517.9 85.5, a3 77.4 230.3, a4 332.6 240.4, a5 517.9 240.4, a6 77.4 375.1, a7 332.6 395.2, a8 517.9 395.2
        frames that grow to both sides of their lines | aa 272.7 73.0, bb 340.2 186.4, cc 207.2 299.8
        texts of a slide that name no parent | x0* 97.5 123.8 C00000, x1* 283.9 164.6 0000C0, x2* 545.8 74.8 00A000, x3* 650.3 123.8 C00000
        texts of a slide that name a parent that is not there | x0* 97.5 123.8 C00000, x1* 283.9 164.6 0000C0, x2* 545.8 74.8 00A000, x3* 650.3 123.8 C00000
        texts of a slide that name no style that is there | x0* 97.5 123.8 C00000, x1* 283.9 164.6 0000C0, x2* 545.8 74.8 00A000, x3* 650.3 123.8 C00000
        texts of a slide that name the usual parent | x0* 97.5 123.8 C00000, x1* 283.9 164.6 0000C0, x2* 545.8 74.8 00A000, x3* 650.3 123.8 C00000
        a slide with several titles | x0* 182.6 109.6 C00000, x1* 210.9 251.3 C00000, x2* 239.3 393.1 C00000
        cells of a table on a slide that names no template | aa* 65.2 84.1 000000, bb* 292.0 78.7 000000, cc* 518.7 78.7 000000
        cells of a table on a slide that names one the file has | aa* 76.5 89.7 C00000, bb* 303.3 78.9 C00000, cc* 530.1 78.9 C00000
        cells of a table on a slide that names one it does not have | aa* 65.2 84.1 000000, bb* 292.0 78.7 000000, cc* 518.7 78.7 000000
        cells of a table on a slide that names the default one the file has | aa* 76.5 89.7 C00000, bb* 303.3 78.9 C00000, cc* 530.1 78.9 C00000
        cells of a table on a slide that names the default one it does not have | aa* 76.5 89.7 0000C0, bb* 303.3 78.9 0000C0, cc* 530.1 78.9 0000C0
        a paragraph that begins a page | 2:bb 56.8 87.9
        a paragraph behind one that ends a page | 2:bb 56.8 87.9
        a paragraph that names its page's style | 2:bb 56.8 87.9
        a section that begins a page | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph in a section that begins a page | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph that begins a page in a text of Word 2013 | 2:bb 56.8 67.9
        a paragraph behind one that ends a page in a text of Word 2013 | 2:bb 56.8 67.9
        a paragraph that names its page's style in a text of Word 2013 | 2:bb 56.8 87.9
        a section that begins a page in a text of Word 2013 | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph in a section that begins a page in a text of Word 2013 | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph that begins a page in an older text of Word | 2:bb 56.8 87.9
        a paragraph behind one that ends a page in an older text of Word | 2:bb 56.8 87.9
        a paragraph that names its page's style in an older text of Word | 2:bb 56.8 87.9
        a section that begins a page in an older text of Word | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph in a section that begins a page in an older text of Word | 2:bb 56.8 87.9, 2:cc 56.8 101.7
        a paragraph that begins a page in a text of Word 2013 where the wider distance counts | 2:bb 56.8 67.9
        a paragraph behind one that ends a page in a text of Word 2013 where the wider distance counts | 2:bb 56.8 67.9
        a paragraph that names its page's style in a text of Word 2013 where the wider distance counts | 2:bb 56.8 79.9
        a section that begins a page in a text of Word 2013 where the wider distance counts | 2:bb 56.8 79.9, 2:cc 56.8 93.7
        a paragraph in a section that begins a page in a text of Word 2013 where the wider distance counts | 2:bb 56.8 79.9, 2:cc 56.8 93.7
        a paragraph that begins a page in an older text of Word where the wider distance counts | 2:bb 56.8 79.9
        a paragraph behind one that ends a page in an older text of Word where the wider distance counts | 2:bb 56.8 79.9
        a paragraph that names its page's style in an older text of Word where the wider distance counts | 2:bb 56.8 79.9
        a section that begins a page in an older text of Word where the wider distance counts | 2:bb 56.8 79.9, 2:cc 56.8 93.7
        a paragraph in a section that begins a page in an older text of Word where the wider distance counts | 2:bb 56.8 79.9, 2:cc 56.8 93.7
        a paragraph that begins a page where nothing counts at the top | 2:bb 56.8 67.9
        a paragraph behind one that ends a page where nothing counts at the top | 2:bb 56.8 67.9
        a paragraph that names its page's style where nothing counts at the top | 2:bb 56.8 67.9
        a section that begins a page where nothing counts at the top | 2:bb 56.8 67.9, 2:cc 56.8 81.7
        a paragraph in a section that begins a page where nothing counts at the top | 2:bb 56.8 67.9, 2:cc 56.8 81.7
        a paragraph whose page has the number 0 | aa 56.8 67.9, 1 70.4 67.9, 2:bb 56.8 67.9, 2:0 71.8 67.9
        a paragraph whose page has the number 7 | aa 56.8 67.9, 1 70.4 67.9, 2:bb 56.8 67.9, 2:7 71.8 67.9
        a paragraph whose page has the number auto | aa 56.8 67.9, 1 70.4 67.9, 2:bb 56.8 67.9, 2:2 71.8 67.9
        a table whose page has the number 0 | aa 56.8 67.9, 1 70.4 67.9, 2:cc 56.8 67.9, 2:bb 56.8 81.7, 2:2 71.8 81.7
        words in elements of other names | aa 56.8 67.9, bb 70.4 67.9, cc 85.4 67.9, dd 56.8 81.7, ee 71.8 81.7, ff 85.4 81.7, gg 96.2 81.7, hh 111.2 81.7, ii 56.8 95.5, jj 66.4 95.5, kk 85.2 95.5, ll 100.2 95.5, mm 109.8 95.5
        words of slides in elements of other names | aa 28.3 44.7, bb 53.3 44.7, cc 78.4 44.7, dd 28.3 64.8, ee 53.3 64.8, ff 78.4 64.8, gg 93.3 64.8, hh 118.3 64.8, ii 28.3 85.0, jj 41.3 85.0, kk 63.8 85.0, ll 86.7 85.0, mm 99.7 85.0
        letters of a font that is named with its features | aa 56.8 67.9, iiii 70.4 67.9, bb 102.2 67.9
        letters of slides of a font that is named with its features | aa 28.3 44.7, iiii 53.4 44.7, bb 101.6 44.7
        a page that begins behind a section without columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3, 2:ee 56.8 67.9, 2:ff 56.8 81.7
        a page that begins with a section behind one without columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3, 2:ee 56.8 67.9, 2:ff 304.9 67.9, 2:gg 56.8 81.7
        breaks of columns within a section without columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3, ee 56.8 123.1
        a break of columns behind a section without columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3, ee 56.8 123.1
        a page that begins behind a section with columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 304.9 81.7, 2:ee 56.8 67.9, 2:ff 56.8 81.7
        a page that begins with a section behind one with columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 304.9 81.7, 2:ee 56.8 67.9, 2:ff 304.9 67.9, 2:gg 56.8 81.7
        breaks of columns within a section with columns | aa 56.8 67.9, bb 56.8 81.7, cc 304.9 81.7, dd 304.9 95.5, ee 56.8 109.3
        a break of columns behind a section with columns | aa 56.8 67.9, bb 56.8 81.7, cc 304.9 81.7, dd 56.8 95.5, ee 56.8 109.3
        a page that begins within a section with columns | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5, dd 56.8 109.3, 2:ee 56.8 67.9, 2:ff 56.8 81.7, 2:gg 304.9 67.9, 2:hh 56.8 95.5
        a break of columns in a text without any | aa 56.8 67.9, bb 56.8 81.7, cc 56.8 95.5
        rows with a min-row-height, lines all round, collapsing | aa 56.8 67.9, bb 56.8 92.7, cc 56.8 132.7, dd 56.8 167.7
        rows with a min-row-height, lines below, collapsing | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 132.7, dd 56.8 167.7
        rows with a row-height, lines all round, collapsing | aa 56.8 67.9, bb 56.8 92.7, cc 56.8 132.7, dd 56.8 167.7
        rows with a row-height, lines below, collapsing | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 132.7, dd 56.8 167.7
        rows with a min-row-height, lines all round, separating | aa 56.8 67.9, bb 62.8 92.7, cc 62.8 132.7, dd 56.8 161.7
        rows with a min-row-height, lines below, separating | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 126.7, dd 56.8 161.7
        rows with a row-height, lines all round, separating | aa 56.8 67.9, bb 62.8 92.7, cc 62.8 132.7, dd 56.8 161.7
        rows with a row-height, lines below, separating | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 126.7, dd 56.8 161.7
        rows with a min-row-height, lines all round, collapsing where that counts too | aa 56.8 67.9, bb 56.8 92.7, cc 56.8 146.7, dd 56.8 195.7
        rows with a min-row-height, lines below, collapsing where that counts too | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 140.7, dd 56.8 183.7
        rows with a row-height, lines all round, collapsing where that counts too | aa 56.8 67.9, bb 56.8 92.7, cc 56.8 135.7, dd 56.8 173.7
        rows with a row-height, lines below, collapsing where that counts too | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 135.7, dd 56.8 173.7
        rows with a min-row-height, lines all round, separating where that counts too | aa 56.8 67.9, bb 62.8 92.7, cc 62.8 146.7, dd 56.8 189.7
        rows with a min-row-height, lines below, separating where that counts too | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 134.7, dd 56.8 177.7
        rows with a row-height, lines all round, separating where that counts too | aa 56.8 67.9, bb 62.8 92.7, cc 62.8 135.7, dd 56.8 167.7
        rows with a row-height, lines below, separating where that counts too | aa 56.8 67.9, bb 56.8 86.7, cc 56.8 129.7, dd 56.8 167.7
        the line behind a last break: all in one span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break: the break in a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 113.9
        the line behind a last break: two breaks behind a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 123.1
        the line behind a last break: all in one span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 113.9
        the line behind a last break: the break in a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 113.9
        the line behind a last break: two breaks behind a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 123.1
        the line behind a last break goes by the letters before it: all in one span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break goes by the letters before it: the break in a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break goes by the letters before it: two breaks behind a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 123.1
        the line behind a last break goes by the letters before it: all in one span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break goes by the letters before it: the break in a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break goes by the letters before it: two breaks behind a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 123.1
        the line behind a last break goes by the paragraph's end: all in one span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 127.7
        the line behind a last break goes by the paragraph's end: the break in a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 113.9
        the line behind a last break goes by the paragraph's end: two breaks behind a span | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 123.1
        the line behind a last break goes by the paragraph's end: all in one span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 120.8
        the line behind a last break goes by the paragraph's end: the break in a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 120.8
        the line behind a last break goes by the paragraph's end: two breaks behind a span, the end with a style of its own | aa 56.8 67.9, bb 56.8 89.2, cc 56.8 130.0
        a label's letters where the level says letters | aa 56.8 67.9, 1. 85.2 83.6, bb 113.5 83.6, cc 56.8 97.8
        a label's letters where the level names a common style | aa 56.8 67.9, 1. 85.2 98.6, bb 113.5 98.6, cc 56.8 116.3
        a label's letters where the level names an automatic style | aa 56.8 67.9, 1. 85.2 83.6, bb 113.5 83.6, cc 56.8 97.8
        a label's letters where nothing is said | aa 56.8 67.9, 1. 85.2 83.6, bb 113.5 83.6, cc 56.8 97.8
        a label's letters where the level says letters, with the looks of the paragraph's end | aa 56.8 67.9, 1. 85.2 89.2, bb 113.5 89.2, cc 56.8 104.7
        a label's letters where the level names a common style, with the looks of the paragraph's end | aa 56.8 67.9, 1. 85.2 98.6, bb 113.5 98.6, cc 56.8 116.3
        a label's letters where the level names an automatic style, with the looks of the paragraph's end | aa 56.8 67.9, 1. 85.2 89.2, bb 113.5 89.2, cc 56.8 104.7
        a label's letters where nothing is said, with the looks of the paragraph's end | aa 56.8 67.9, 1. 85.2 89.2, bb 113.5 89.2, cc 56.8 104.7
        the room and the lines of cells on slides | a0 36.8 44.9, b0 36.8 58.4, a1 235.3 44.9, b1 235.3 58.4, a2 453.5 39.3, b2 453.5 52.7, a3 28.3 210.8, b3 28.3 224.2, a4 226.8 152.6, b4 226.8 166.1, a5 425.2 153.7, b5 425.2 168.1, a6 28.3 266.0, b6 28.3 279.5, a7 226.8 266.0, b7 226.8 279.5
        words of cells on slides turned by the direction of their paragraphs | a0 44.3 28.3, b0 30.9 28.3
        turned words of cells on slides | a0 44.9 104.9, b0 58.4 104.9, a1 237.7 113.4, b1 251.1 113.4, a2 493.5 113.4, b2 507.0 113.4, a3 154.1 226.8, b3 167.6 226.8, a4 237.7 190.9, b4 251.1 190.9, a5 436.1 155.1, b5 449.5 155.1, a6 55.6 263.6, b6 42.2 263.6, a7 242.7 255.1, b7 229.3 255.1, a8 498.6 255.1, b8 485.1 255.1, a9 159.2 368.5, b9 145.7 368.5, a10 242.7 401.0, b10 229.3 401.0, a11 441.2 433.6, b11 427.7 433.6
        a shape turned by 30 degrees in a line | aa 56.8 67.9, bb 56.8 156.7, cc 207.9 156.7, dd 56.8 170.5
        a picture turned by 30 degrees in a line | aa 56.8 67.9, bb 56.8 118.7, cc 202.4 118.7, dd 56.8 132.5
        a shape turned by 90 degrees in a line | aa 56.8 67.9, bb 56.8 169.7, cc 151.4 169.7, dd 56.8 183.5
        a picture turned by 90 degrees in a line | aa 56.8 67.9, bb 56.8 118.7, cc 202.4 118.7, dd 56.8 132.5
        a shape turned by 135 degrees in a line | aa 56.8 67.9, bb 56.8 168.9, cc 201.5 168.9, dd 56.8 182.7
        a picture turned by 135 degrees in a line | aa 56.8 67.9, bb 56.8 118.7, cc 202.4 118.7, dd 56.8 132.5
        a frame of a page page across and page down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page page across and page down, drawn | aa 56.8 67.9, ff 8.5 153.0
        a frame of a page page-content across and page-content down | aa 56.8 67.9, ff 65.3 209.7
        a frame of a page page-content across and page-content down, drawn | aa 56.8 67.9, ff 65.2 209.7
        a frame of a page paragraph across and page down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page paragraph across and page down, drawn | aa 56.8 67.9, ff 8.5 153.0
        a frame of a page char across and page down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page char across and page down, drawn | aa 56.8 67.9, ff 8.5 153.0
        a frame of a page paragraph-content across and page down | aa 56.8 67.9, ff 65.3 153.0
        a frame of a page paragraph-content across and page down, drawn | aa 56.8 67.9, ff 65.2 153.0
        a frame of a page paragraph-start-margin across and page down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page paragraph-start-margin across and page down, drawn | aa 56.8 67.9, ff 8.5 153.0
        a frame of a page paragraph-end-margin across and page down | aa 56.8 67.9, ff 547.2 153.0
        a frame of a page paragraph-end-margin across and page down, drawn | aa 56.8 67.9, ff 547.1 153.0
        a frame of a page page across and paragraph down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page page across and paragraph down, drawn | aa 56.8 67.9, ff 8.5 153.0
        a frame of a page page across and paragraph-content down | aa 56.8 67.9, ff 8.6 209.7
        a frame of a page page across and paragraph-content down, drawn | aa 56.8 67.9, ff 8.5 209.7
        a frame of a page page across and char down | aa 56.8 67.9, ff 8.6 153.0
        a frame of a page page across and char down, drawn | aa 56.8 67.9, ff 8.5 153.0
        words of lines where nothing is said | ab0 56.7 101.4, ab1 333.7 100.0, ab2 728.6 71.0, ab3 73.0 396.9, ab4 153.8 226.8, ab5 435.7 384.3, ab6 757.4 240.8
        words of connectors (line) where nothing is said | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words of connectors (standard) where nothing is said | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words of connectors (curve) where nothing is said | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words of lines in the middle | ab0 56.7 91.3, ab1 337.7 90.8, ab2 733.8 79.7, ab3 63.0 396.9, ab4 163.8 226.8, ab5 429.2 392.0, ab6 762.3 249.6
        words of connectors (line) in the middle | ab0 56.7 91.3, ab1 340.2 133.8, ab2 595.3 133.8, ab3 255.1 332.2, ab4 510.2 332.2
        words of connectors (standard) in the middle | ab0 56.7 91.3, ab1 340.2 133.8, ab2 595.3 133.8, ab3 255.1 332.2, ab4 510.2 332.2
        words of connectors (curve) in the middle | ab0 56.7 91.3, ab1 340.2 133.8, ab2 595.3 133.8, ab3 255.1 332.2, ab4 510.2 332.2
        words of lines at the bottom | ab0 56.7 81.2, ab1 341.7 81.6, ab2 739.0 88.3, ab3 52.9 396.9, ab4 173.9 226.8, ab5 422.8 399.8, ab6 767.2 258.4
        words of connectors (line) at the bottom | ab0 56.7 81.2, ab1 340.2 166.3, ab2 595.3 166.3, ab3 255.1 393.0, ab4 510.2 393.0
        words of connectors (standard) at the bottom | ab0 56.7 81.2, ab1 340.2 166.3, ab2 595.3 166.3, ab3 255.1 393.0, ab4 510.2 393.0
        words of connectors (curve) at the bottom | ab0 56.7 81.2, ab1 340.2 166.3, ab2 595.3 166.3, ab3 255.1 393.0, ab4 510.2 393.0
        words of lines at the right | ab0 225.1 101.4, ab1 504.5 173.3, ab2 612.7 140.6, ab3 73.0 256.8, ab4 153.8 366.8, ab5 288.7 261.8, ab6 528.6 368.0
        words of connectors (line) at the right | ab0 225.1 101.4, ab1 508.5 101.4, ab2 707.0 101.4, ab3 395.1 271.4, ab4 735.3 271.4
        words of connectors (standard) at the right | ab0 225.1 101.4, ab1 508.5 101.4, ab2 707.0 101.4, ab3 395.1 271.4, ab4 735.3 271.4
        words of connectors (curve) at the right | ab0 225.1 101.4, ab1 508.5 101.4, ab2 707.0 101.4, ab3 395.1 271.4, ab4 735.3 271.4
        words of lines centered | ab0 56.7 101.4, ab1 333.7 100.0, ab2 728.6 71.0, ab3 73.0 396.9, ab4 153.8 226.8, ab5 435.7 384.3, ab6 757.4 240.8
        words of connectors (line) centered | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words of connectors (standard) centered | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words of connectors (curve) centered | ab0 56.7 101.4, ab1 340.2 101.4, ab2 595.3 101.4, ab3 255.1 271.4, ab4 510.2 271.4
        words on a picture, a rectangle and an ellipse of graphics where nothing is said | aa 170.1 73.0, bb 170.1 93.2, cc 170.1 243.1, dd 170.1 263.3, ee 170.1 413.2, ff 170.1 433.3
        words on a picture, a rectangle and an ellipse of graphics that break lines and grow | aa 170.1 73.0, bb 170.1 93.2, cc 170.1 243.1, dd 170.1 263.3, ee 170.1 413.2, ff 170.1 433.3
        words on a picture, a rectangle and an ellipse of graphics in the middle | aa 98.9 95.4, bb 98.9 115.5, cc 99.9 265.5, dd 99.9 285.6, ee 98.9 435.5, ff 98.9 455.7
        words on a picture, a rectangle and an ellipse of graphics at the bottom right | aa 27.6 117.8, bb 27.6 137.9, cc 29.6 287.8, dd 29.6 308.0, ee 27.6 457.9, ff 27.6 478.1
        words on a picture, a rectangle and an ellipse of presentation where nothing is said | aa 170.1 73.0, bb 170.1 93.2, cc 170.1 243.1, dd 170.1 263.3, ee 170.1 413.2, ff 170.1 433.3
        words on a picture, a rectangle and an ellipse of presentation that break lines and grow | aa 170.1 73.0, bb 170.1 93.2, cc 170.1 243.1, dd 170.1 263.3, ee 170.1 413.2, ff 170.1 433.3
        words on a picture, a rectangle and an ellipse of presentation in the middle | aa 98.9 95.4, bb 98.9 115.5, cc 99.9 265.5, dd 99.9 285.6, ee 98.9 435.5, ff 98.9 455.7
        words on a picture, a rectangle and an ellipse of presentation at the bottom right | aa 27.6 117.8, bb 27.6 137.9, cc 29.6 287.8, dd 29.6 308.0, ee 27.6 457.9, ff 27.6 478.1
        a dimension's words where nothing is said | ab0 202.6 90.6, ab1 556.9 135.8, ab2 135.8 392.7, ab3 317.4 392.7, ab4 539.8 301.1, ab5 717.5 430.8
        a dimension's words further off | ab0 202.6 70.8, ab1 556.9 155.6, ab2 155.6 392.7, ab3 297.5 392.7, ab4 548.6 283.4, ab5 717.5 410.9
        a dimension's words on the other side | ab0 202.6 144.8, ab1 556.9 90.4, ab2 90.4 392.7, ab3 371.5 392.7, ab4 515.5 349.5, ab5 717.5 484.9
        a dimension's words below the line | ab0 202.6 99.4, ab1 556.9 144.6, ab2 144.6 392.7, ab3 326.2 392.7, ab4 535.8 309.0, ab5 717.5 439.6
        a dimension's words on the line | ab0 202.6 95.0, ab1 556.9 140.2, ab2 140.2 392.7, ab3 321.8 392.7, ab4 537.8 305.0, ab5 717.5 435.1
        a dimension's words across | ab0 216.9 91.2, ab1 571.1 155.6, ab2 135.6 387.0, ab3 298.0 386.8, ab4 552.3 308.1, ab5 749.8 431.4
        a dimension's words before it | ab0 93.9 90.6, ab1 679.7 135.8, ab2 135.8 284.1, ab3 317.4 501.4, ab4 446.1 254.3, ab5 717.5 430.8
        a dimension's words behind it | ab0 311.3 90.6, ab1 434.0 135.8, ab2 135.8 501.4, ab3 317.4 284.0, ab4 633.4 347.9, ab5 753.5 430.8
        a dimension's words with room around | ab0 216.7 84.9, ab1 542.7 121.6, ab2 121.6 406.9, ab3 311.7 378.5, ab4 555.0 302.3, ab5 717.5 425.1
        a dimension's words in a text where nothing is said | aa 56.8 67.9, ab 206.0 158.3
        a dimension's words in a text further off | aa 56.8 67.9, ab 206.0 155.8
        a dimension's words in a text on the other side | aa 56.8 67.9, ab 206.0 248.2
        digits between letters from right to left | א 147.1 80.7, 11 113.3 80.7, ב 90.6 80.7, 22 56.8 80.7, c 170.6 80.7, 33 179.0 80.7, ג 194.0 80.7, ee 212.7 80.7, zz 56.8 96.9
        digits between letters from right to left on a slide | א 146.9 80.7, 11 113.2 80.7, ב 90.3 80.7, 22 56.7 80.7, c 170.6 80.7, 33 178.9 80.7, ג 193.9 80.7, ee 212.7 80.7
        digits between letters from right to left from right to left | א 522.5 80.7, 11 488.8 80.7, ב 466.0 80.7, 22 432.2 80.7, c 404.4 80.7, 33 412.7 80.7, ג 385.7 80.7, ee 367.5 80.7, zz 56.8 96.9
        digits between letters from right to left from right to left on a slide | א 607.5 80.7, 11 573.8 80.7, ב 550.9 80.7, 22 517.3 80.7, c 489.4 80.7, 33 497.7 80.7, ג 470.6 80.7, ee 452.5 80.7
        digits before letters from right to left | 11 56.8 80.7, א 127.9 80.7, 22 94.2 80.7, ב 71.4 80.7, zz 56.8 96.9
        digits before letters from right to left on a slide | 11 56.7 80.7, א 128.2 80.7, 22 94.5 80.7, ב 71.7 80.7
        digits before letters from right to left from right to left | 11 512.3 80.7, א 488.8 80.7, 22 455.0 80.7, ב 432.3 80.7, zz 56.8 96.9
        digits before letters from right to left from right to left on a slide | 11 597.5 80.7, א 573.8 80.7, 22 540.1 80.7, ב 517.3 80.7
        brackets around both | א 56.8 80.7, b 87.3 80.7, ב 96.4 80.7, ג 126.2 80.7, d 151.8 80.7, ד 160.9 80.7, e 189.7 80.7, zz 56.8 96.9
        brackets around both on a slide | א 56.7 80.7, b 87.3 80.7, ב 96.3 80.7, ג 126.2 80.7, d 152.0 80.7, ד 161.0 80.7, e 189.9 80.7
        brackets around both from right to left | א 522.4 80.7, b 492.2 80.7, ב 469.4 80.7, ג 434.0 80.7, d 403.8 80.7, ד 381.9 80.7, e 352.4 80.7, zz 56.8 96.9
        brackets around both from right to left on a slide | א 607.4 80.7, b 577.3 80.7, ב 554.4 80.7, ג 518.9 80.7, d 488.8 80.7, ד 466.8 80.7, e 437.4 80.7
        signs between both | א 56.8 80.7, • 80.4 80.7, b 98.8 80.7, € 107.8 80.7, ב 116.9 80.7, + 139.6 80.7, c 149.4 80.7, ג 157.8 80.7, zz 56.8 96.9
        signs between both on a slide | א 56.7 80.7, • 80.3 80.7, b 98.8 80.7, € 107.7 80.7, ב 116.7 80.7, + 139.6 80.7, c 149.4 80.7, ג 157.7 80.7
        signs between both from right to left | א 522.4 80.7, • 504.1 80.7, b 490.5 80.7, € 469.9 80.7, ב 447.1 80.7, + 422.2 80.7, c 409.3 80.7, ג 390.6 80.7, zz 56.8 96.9
        signs between both from right to left on a slide | א 607.4 80.7, • 589.0 80.7, b 575.6 80.7, € 554.9 80.7, ב 532.1 80.7, + 507.2 80.7, c 494.3 80.7, ג 475.5 80.7
        blanks in a row | א 102.2 80.7, ב 57.0 80.7, c 155.8 80.7, ג 170.1 80.7, d 226.4 80.7, zz 56.8 96.9
        blanks in a row on a slide | א 102.0 80.7, ב 56.7 80.7, c 155.7 80.7, ג 170.0 80.7, d 226.3 80.7
        blanks in a row from right to left | א 522.4 80.7, ב 477.1 80.7, c 434.2 80.7, ג 400.5 80.7, d 349.5 80.7, zz 56.8 96.9
        blanks in a row from right to left on a slide | א 607.4 80.7, ב 562.1 80.7, c 519.3 80.7, ג 485.4 80.7, d 434.5 80.7
        digits and signs beside letters of Asia | a 56.8 72.2, 11 65.1 72.2, 漢 79.7 72.2, 22 103.1 72.2, 字 118.1 72.2, • 141.6 72.2, b 150.7 72.2, € 159.7 72.2, c 168.7 72.2, zz 56.8 86.0
        digits and signs beside letters of Asia from right to left | a 421.4 72.2, 11 429.7 72.2, 漢 444.2 72.2, 22 467.6 72.2, 字 482.6 72.2, • 506.1 72.2, b 515.2 72.2, € 524.2 72.2, c 533.2 72.2, zz 56.8 86.0
        signs beside Thai letters | a 56.8 80.7, 11 65.1 80.7, ก 79.7 80.7, 22 101.4 80.7, ข 116.4 80.7, • 138.6 80.7, b 157.0 80.7, zz 56.8 96.9
        signs beside Thai letters on a slide | a 56.7 80.7, 11 65.0 80.7, ก 80.0 80.7, 22 101.8 80.7, ข 116.8 80.7, • 139.0 80.7, b 157.4 80.7
        signs beside Thai letters from right to left | a 432.4 80.7, 11 440.7 80.7, ก 455.2 80.7, 22 477.0 80.7, ข 492.0 80.7, • 514.1 80.7, b 532.5 80.7, zz 56.8 96.9
        signs beside Thai letters from right to left on a slide | a 516.9 80.7, 11 525.2 80.7, ก 540.2 80.7, 22 562.0 80.7, ข 577.0 80.7, • 599.2 80.7, b 617.6 80.7
        lines of letters from left to right in a paragraph from right to left | aa 72.9 67.9, bb 174.9 81.7, cc 527.6 95.5
        labels from right to left that go by the page | 11 496.1 67.9, aa 442.9 67.9, 22 484.1 81.7, bb 441.5 81.7, 33 490.1 95.5, cc 442.9 95.5, 44 496.1 109.3, dd 484.0 109.3, 55 496.1 123.1, ee 485.4 123.1, 66 453.6 136.9, ff 445.8 136.9, 77 498.3 150.7, gg 441.5 150.7
        labels from right to left that go by the lines | 11 484.5 67.9, aa 442.9 67.9, 22 496.1 81.7, bb 441.5 81.7, 33 490.1 95.5, cc 442.9 95.5, 44 484.1 109.3, dd 472.0 109.3, 55 484.1 123.1, ee 473.4 123.1, 66 453.6 136.9, ff 445.8 136.9, 77 498.3 150.7, gg 441.5 150.7
        labels from right to left of LibreOffice 7 | 11 496.1 67.9, aa 442.9 67.9, 22 484.1 81.7, bb 441.5 81.7, 33 490.1 95.5, cc 442.9 95.5, 44 496.1 109.3, dd 484.0 109.3, 55 496.1 123.1, ee 485.4 123.1, 66 453.6 136.9, ff 445.8 136.9, 77 498.3 150.7, gg 441.5 150.7
        labels from right to left of a program nobody knows | 11 484.5 67.9, aa 442.9 67.9, 22 496.1 81.7, bb 441.5 81.7, 33 490.1 95.5, cc 442.9 95.5, 44 484.1 109.3, dd 472.0 109.3, 55 484.1 123.1, ee 473.4 123.1, 66 453.6 136.9, ff 445.8 136.9, 77 498.3 150.7, gg 441.5 150.7
        labels from right to left of a file without settings | 11 484.5 67.9, aa 442.9 67.9, 22 496.1 81.7, bb 441.5 81.7, 33 490.1 95.5, cc 442.9 95.5, 44 484.1 109.3, dd 472.0 109.3, 55 484.1 123.1, ee 473.4 123.1, 66 453.6 136.9, ff 445.8 136.9, 77 498.3 150.7, gg 441.5 150.7
        places of own frames from right to left | ab0 492.9 67.9, cd0 478.8 67.9, ab1 549.6 115.7, cd1 478.8 115.7, ab2 492.9 163.5, cd2 478.8 163.5, ab3 67.7 211.3, cd3 478.8 211.3, ab4 549.6 259.1, cd4 478.8 259.1, ab5 124.4 306.9, cd5 478.8 306.9, ab6 521.2 354.7, cd6 478.8 354.7
        places of lone frames from right to left | ab0 425.2 67.9, cd0 478.8 67.9, ab1 481.9 115.7, cd1 478.8 115.7, ab2 425.2 163.5, cd2 478.8 163.5, ab3 0.0 211.3, cd3 478.8 211.3, ab4 481.9 259.1, cd4 478.8 259.1, ab5 56.7 306.9, cd5 478.8 306.9, ab6 453.5 354.7, cd6 478.8 354.7
        places of shape frames from right to left | ab0 425.2 67.9, cd0 478.8 67.9, ab1 481.9 115.7, cd1 478.8 115.7, ab2 425.2 163.5, cd2 478.8 163.5, ab3 0.0 211.3, cd3 478.8 211.3, ab4 481.9 259.1, cd4 478.8 259.1, ab5 56.7 306.9, cd5 478.8 306.9, ab6 453.5 354.7, cd6 478.8 354.7
        places of own frames from right to left that count from the left | ab0 152.8 67.9, cd0 478.8 67.9, ab1 96.1 115.7, cd1 478.8 115.7, ab2 152.8 163.5, cd2 478.8 163.5, ab3 96.1 211.3, cd3 478.8 211.3, ab4 577.9 259.1, cd4 478.8 259.1, ab5 124.4 306.9, cd5 478.8 306.9, ab6 521.2 354.7, cd6 478.8 354.7
        places of lone frames from right to left that count from the left | ab0 85.1 67.9, cd0 478.8 67.9, ab1 28.4 115.7, cd1 478.8 115.7, ab2 85.1 163.5, cd2 478.8 163.5, ab3 28.4 211.3, cd3 478.8 211.3, ab4 510.2 259.1, cd4 478.8 259.1, ab5 56.7 306.9, cd5 478.8 306.9, ab6 453.5 354.7, cd6 478.8 354.7
        places of shape frames from right to left that count from the left | ab0 85.1 67.9, cd0 478.8 67.9, ab1 28.4 115.7, cd1 478.8 115.7, ab2 85.1 163.5, cd2 478.8 163.5, ab3 28.4 211.3, cd3 478.8 211.3, ab4 510.2 259.1, cd4 478.8 259.1, ab5 56.7 306.9, cd5 478.8 306.9, ab6 453.5 354.7, cd6 478.8 354.7
        sides of paragraphs from right to left on a slide | ab0 551.1 44.7, 1 605.0 44.7, ab1 551.1 87.2, 2 605.0 87.2, ab2 56.7 129.7, 3 110.6 129.7, ab3 56.7 172.2, 4 110.6 172.2, ab4 551.1 214.8, 5 605.0 214.8, ab5 303.9 257.3, 6 357.8 257.3
        sides of paragraphs from right to left on a slide in a file of LibreOffice 7 | ab0 551.1 44.7, 1 605.0 44.7, ab1 56.7 87.2, 2 110.6 87.2, ab2 551.1 129.7, 3 605.0 129.7, ab3 56.7 172.2, 4 110.6 172.2, ab4 551.1 214.8, 5 605.0 214.8, ab5 303.9 257.3, 6 357.8 257.3
        a shape that has its direction from its common style | ab0 593.6 44.7, ab1 593.6 87.2, ab2 56.7 129.7, ab3 56.7 172.2, ab4 593.6 214.8, ab5 325.2 257.3
        a shape that has its direction from its own style | ab0 56.7 44.7, ab1 56.7 87.2, ab2 593.6 129.7, ab3 56.7 172.2, ab4 593.6 214.8, ab5 325.2 257.3
        a shape that has its direction from another style than the common one | ab0 593.6 44.7, ab1 593.6 87.2, ab2 56.7 129.7, ab3 56.7 172.2, ab4 593.6 214.8, ab5 325.2 257.3
        words of frames in paragraphs | ab00 85.2 67.9, cd00 111.5 67.9, ab01 85.2 98.7, cd01 111.5 98.7, ab02 85.2 129.5, cd02 111.5 129.5, ab03 177.1 160.3, cd03 203.4 160.3, ab10 85.1 191.1, cd10 111.4 191.1, ab11 85.1 221.9, cd11 110.9 221.9, ab12 85.1 252.7, cd12 111.4 252.7, ab13 85.1 283.5, cd13 111.4 283.5, ab20 85.1 314.3, cd20 111.4 314.3, ab21 85.1 345.1, cd21 111.4 345.1, ab22 85.1 375.9, cd22 111.4 375.9, ab23 85.1 406.7, cd23 111.4 406.7, ab30 85.2 437.5, cd30 111.5 437.5, ab31 85.2 468.3, cd31 111.5 468.3, ab32 85.2 499.1, cd32 111.5 499.1, ab33 177.1 529.9, cd33 203.4 529.9
        columns and words of tables on a page | aa0 59.7 70.8, bb0 79.3 70.8, cc0 173.2 70.8, dd0 192.9 70.8, aa1 59.7 104.1, bb1 79.3 104.1, cc1 173.2 104.1, dd1 192.9 104.1, aa2 59.7 137.4, bb2 79.3 137.4, cc2 173.2 137.4, dd2 192.9 137.4, aa3 299.6 170.7, bb3 319.2 170.7, cc3 186.0 170.7, dd3 205.6 170.7
        places of tables | aa0 88.0 70.8, bb0 201.6 70.8, aa1 258.1 104.1, bb1 371.7 104.1, aa2 158.9 137.4, bb2 272.5 137.4, aa3 88.0 170.7, bb3 241.1 170.7
        words of frames in paragraphs from right to left | ab00 460.5 67.9, cd00 486.9 67.9, ab01 460.5 98.7, cd01 486.9 98.7, ab02 368.6 129.5, cd02 394.9 129.5, ab03 460.5 160.3, cd03 486.9 160.3, ab10 368.5 191.1, cd10 394.8 191.1, ab11 368.5 221.9, cd11 394.4 221.9, ab12 368.5 252.7, cd12 394.8 252.7, ab13 368.5 283.5, cd13 394.8 283.5, ab20 368.5 314.3, cd20 394.8 314.3, ab21 368.5 345.1, cd21 394.8 345.1, ab22 368.5 375.9, cd22 394.8 375.9, ab23 368.5 406.7, cd23 394.8 406.7, ab30 368.6 437.5, cd30 395.0 437.5, ab31 460.5 468.3, cd31 486.9 468.3, ab32 368.6 499.1, cd32 395.0 499.1, ab33 460.5 529.9, cd33 486.9 529.9
        columns and words of tables on a page from right to left | aa0 299.6 70.8, bb0 319.2 70.8, cc0 186.0 70.8, dd0 205.6 70.8, aa1 299.6 104.1, bb1 319.2 104.1, cc1 186.0 104.1, dd1 205.6 104.1, aa2 59.7 137.4, bb2 79.3 137.4, cc2 173.2 137.4, dd2 192.9 137.4, aa3 299.6 170.7, bb3 319.2 170.7, cc3 186.0 170.7, dd3 205.6 170.7
        places of tables from right to left | aa0 349.0 70.8, bb0 234.0 70.8, aa1 519.0 104.1, bb1 404.1 104.1, aa2 419.9 137.4, bb2 304.9 137.4, aa3 448.2 170.7, bb3 293.8 170.7
        a table runs as its cells | aa0 299.6 70.8, bb0 319.2 70.8, cc0 186.0 70.8, dd0 205.6 70.8
        a table in a cell runs as that does | aa0 302.5 87.4, bb0 322.1 87.4, cc0 188.9 87.4, dd0 208.5 87.4, ee 514.3 70.8, ff 527.9 70.8
        own frames of a page from right to left | ab0 549.6 103.5, ab1 450.4 160.2, ab2 67.7 216.9, ab3 138.6 273.6, ab4 478.8 330.3, ab5 322.9 387.0, ab6 96.1 443.7, ab7 138.6 500.4, zz 485.4 67.9
        own frames of a page from right to left that says places count from the left | ab0 549.6 103.5, ab1 450.4 160.2, ab2 67.7 216.9, ab3 138.6 273.6, ab4 478.8 330.3, ab5 322.9 387.0, ab6 96.1 443.7, ab7 138.6 500.4, zz 485.4 67.9
        own frames at the edges of their page | ab0 482.0 110.6, ab1 0.1 195.7, ab2 226.9 14.2, ab3 340.2 825.0, zz 56.8 67.9
        drawn frames of a page from right to left | ab0 481.9 103.5, ab1 382.7 160.2, ab2 0.0 216.9, ab3 70.8 273.6, ab4 411.0 330.3, ab5 255.1 387.0, ab6 28.4 443.7, ab7 70.8 500.4, zz 485.4 67.9
        drawn frames of a page from right to left that says places count from the left | ab0 481.9 103.5, ab1 382.7 160.2, ab2 0.0 216.9, ab3 70.8 273.6, ab4 411.0 330.3, ab5 255.1 387.0, ab6 28.4 443.7, ab7 70.8 500.4, zz 485.4 67.9
        drawn frames at the edges of their page | ab0 552.7 110.6, ab1 -0.1 195.7, ab2 226.7 14.2, ab3 340.1 836.3, zz 56.8 67.9
        shapes as narrow as their words keep their side | ab0 56.7 67.9, cd0 251.6 67.9, ab1 521.0 110.0, cd1 56.8 110.1, ab2 288.9 152.2, cd2 56.8 152.2, ab3 203.8 194.3, cd3 251.6 194.4
        rubies over their letters, a wide one | v0 56.8 68.0, x0 56.8 88.7, y0 106.1 88.7, v1 56.8 102.5, x1 56.8 123.2, y1 106.1 123.2, v2 56.8 137.0, x2 56.8 157.7, y2 106.1 157.7, v3 56.8 171.5, x3 56.8 192.2, y3 106.1 192.2, v4 56.8 206.0, x4 56.8 226.7, y4 106.1 226.7, zz 56.8 240.4
        a ruby over its letters at the left, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 72.1 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        a ruby over its letters at the center, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 80.4 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        a ruby over its letters at the right, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 88.8 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        rubies over their letters, a narrow one | v0 56.8 68.0, x0 56.8 88.7, y0 160.2 88.7, v1 56.8 102.5, x1 56.8 123.2, y1 160.2 123.2, v2 56.8 137.0, x2 56.8 157.7, y2 160.2 157.7, v3 56.8 171.5, x3 56.8 192.2, y3 160.2 192.2, v4 56.8 206.0, x4 56.8 226.7, y4 160.2 226.7, zz 56.8 240.4
        a ruby over its letters at the left, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 72.1 76.2, zz 159.4 88.7
        a ruby over its letters at the center, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 108.3 76.2, zz 159.4 88.7
        a ruby over its letters at the right, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 144.5 76.2, zz 159.4 88.7
        rubies over their letters, letters of Asia | v0 56.8 68.0, x0 56.8 86.8, y0 114.8 86.8, v1 56.8 100.6, x1 56.8 119.5, y1 114.8 119.5, v2 56.8 133.3, x2 56.8 152.1, y2 114.8 152.1, v3 56.8 165.9, x3 56.8 184.8, y3 114.8 184.8, v4 56.8 198.6, x4 56.8 217.4, y4 114.8 217.4, zz 56.8 231.2
        a ruby over its letters at the left, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 72.1 75.7, zz 114.1 86.8
        a ruby over its letters at the center, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 84.1 75.7, zz 114.1 86.8
        a ruby over its letters at the right, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 96.1 75.7, zz 114.1 86.8
        rubies under their letters, a wide one | v0 56.8 68.0, x0 56.8 81.8, y0 106.1 81.8, v1 56.8 102.5, x1 56.8 116.3, y1 106.1 116.3, v2 56.8 137.0, x2 56.8 150.8, y2 106.1 150.8, v3 56.8 171.5, x3 56.8 185.3, y3 106.1 185.3, v4 56.8 206.0, x4 56.8 219.8, y4 106.1 219.8, zz 56.8 240.4
        a ruby under its letters at the left, a wide one | vv 56.8 68.0, xx 56.8 81.8, ab 72.1 81.8, alongerone 72.1 90.0, zz 105.4 81.8
        a ruby under its letters at the center, a wide one | vv 56.8 68.0, xx 56.8 81.8, ab 80.4 81.8, alongerone 72.1 90.0, zz 105.4 81.8
        a ruby under its letters at the right, a wide one | vv 56.8 68.0, xx 56.8 81.8, ab 88.8 81.8, alongerone 72.1 90.0, zz 105.4 81.8
        rubies under their letters, a narrow one | v0 56.8 68.0, x0 56.8 81.8, y0 160.2 81.8, v1 56.8 102.5, x1 56.8 116.3, y1 160.2 116.3, v2 56.8 137.0, x2 56.8 150.8, y2 160.2 150.8, v3 56.8 171.5, x3 56.8 185.3, y3 160.2 185.3, v4 56.8 206.0, x4 56.8 219.8, y4 160.2 219.8, zz 56.8 240.4
        a ruby under its letters at the left, a narrow one | vv 56.8 68.0, xx 56.8 81.8, aaaa 72.1 81.8, over 72.1 90.0, zz 159.4 81.8
        a ruby under its letters at the center, a narrow one | vv 56.8 68.0, xx 56.8 81.8, aaaa 72.1 81.8, over 108.3 90.0, zz 159.4 81.8
        a ruby under its letters at the right, a narrow one | vv 56.8 68.0, xx 56.8 81.8, aaaa 72.1 81.8, over 144.5 90.0, zz 159.4 81.8
        rubies under their letters, letters of Asia | v0 56.8 68.0, x0 56.8 81.8, y0 114.8 81.8, v1 56.8 100.7, x1 56.8 114.5, y1 114.8 114.5, v2 56.8 133.5, x2 56.8 147.3, y2 114.8 147.3, v3 56.8 166.2, x3 56.8 180.0, y3 114.8 180.0, v4 56.8 199.0, x4 56.8 212.8, y4 114.8 212.8, zz 56.8 231.7
        a ruby under its letters at the left, letters of Asia | vv 56.8 68.0, xx 56.8 81.8, 漢字名 72.1 81.8, かん 72.1 88.6, zz 114.1 81.8
        a ruby under its letters at the center, letters of Asia | vv 56.8 68.0, xx 56.8 81.8, 漢字名 72.1 81.8, かん 84.1 88.6, zz 114.1 81.8
        a ruby under its letters at the right, letters of Asia | vv 56.8 68.0, xx 56.8 81.8, 漢字名 72.1 81.8, かん 96.1 88.6, zz 114.1 81.8
        rubies somewhere their letters, a wide one | v0 56.8 68.0, x0 56.8 88.7, y0 106.1 88.7, v1 56.8 102.5, x1 56.8 123.2, y1 106.1 123.2, v2 56.8 137.0, x2 56.8 157.7, y2 106.1 157.7, v3 56.8 171.5, x3 56.8 192.2, y3 106.1 192.2, v4 56.8 206.0, x4 56.8 226.7, y4 106.1 226.7, zz 56.8 240.4
        a ruby somewhere its letters at the left, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 72.1 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        a ruby somewhere its letters at the center, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 80.4 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        a ruby somewhere its letters at the right, a wide one | vv 56.8 68.0, xx 56.8 88.7, ab 88.8 88.7, alongerone 72.1 76.2, zz 105.4 88.7
        rubies somewhere their letters, a narrow one | v0 56.8 68.0, x0 56.8 88.7, y0 160.2 88.7, v1 56.8 102.5, x1 56.8 123.2, y1 160.2 123.2, v2 56.8 137.0, x2 56.8 157.7, y2 160.2 157.7, v3 56.8 171.5, x3 56.8 192.2, y3 160.2 192.2, v4 56.8 206.0, x4 56.8 226.7, y4 160.2 226.7, zz 56.8 240.4
        a ruby somewhere its letters at the left, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 72.1 76.2, zz 159.4 88.7
        a ruby somewhere its letters at the center, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 108.3 76.2, zz 159.4 88.7
        a ruby somewhere its letters at the right, a narrow one | vv 56.8 68.0, xx 56.8 88.7, aaaa 72.1 88.7, over 144.5 76.2, zz 159.4 88.7
        rubies somewhere their letters, letters of Asia | v0 56.8 68.0, x0 56.8 86.8, y0 114.8 86.8, v1 56.8 100.6, x1 56.8 119.5, y1 114.8 119.5, v2 56.8 133.3, x2 56.8 152.1, y2 114.8 152.1, v3 56.8 165.9, x3 56.8 184.8, y3 114.8 184.8, v4 56.8 198.6, x4 56.8 217.4, y4 114.8 217.4, zz 56.8 231.2
        a ruby somewhere its letters at the left, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 72.1 75.7, zz 114.1 86.8
        a ruby somewhere its letters at the center, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 84.1 75.7, zz 114.1 86.8
        a ruby somewhere its letters at the right, letters of Asia | vv 56.8 68.0, xx 56.8 86.8, 漢字名 72.1 86.8, かん 96.1 75.7, zz 114.1 86.8
        a ruby beside its letters | vv 56.8 68.0, xx 56.8 81.8, 漢字名 72.1 81.8, か 107.2 76.6, zz 120.1 81.8, nn 56.8 95.6
        a ruby that goes to the next line | mm 56.8 68.0, aaaa 56.8 88.7, bbbb 86.8 88.7, over 56.8 76.2, nn 204.2 88.7
        a ruby over more than a line | vv 56.8 68.0, aa 56.8 88.7, over 56.8 76.2, bb 289.9 102.5, zz 306.7 102.5
        a ruby of letters of Asia over more than a line | vv 56.8 68.0, かん 56.8 75.7, zz 296.8 99.8
        room between letters of Asia and others in a paragraph | vv 56.8 67.9, a 78.4 94.5, 字 86.1 94.5, 1 107.7 94.5, 名 116.1 94.5, 交 149.1 94.5, א 170.8 94.5, 仮 186.8 94.5, д 208.4 94.5, 文 216.9 94.5, nn 56.8 110.7
        room between letters of Asia and others in a paragraph that says none | vv 56.8 67.9, a 74.8 94.5, 字 80.1 94.5, 1 98.1 94.5, 名 104.1 94.5, 交 131.1 94.5, א 149.1 94.5, 仮 165.2 94.5, д 183.2 94.5, 文 189.3 94.5, nn 56.8 110.7
        room between letters of Asia and others in a paragraph that is justified | vv 56.8 67.9, a 78.4 94.5, 字 86.1 94.5, 1 107.7 94.5, 名 116.1 94.5, 交 149.1 94.5, א 170.8 94.5, 仮 186.8 94.5, д 208.4 94.5, 文 216.9 94.5, nn 56.8 110.7
        room beside what a field shows | vv 56.8 67.9, 1 74.8 86.0, aa 83.2 86.0, 字 96.2 86.0, bb 141.9 86.0, 名 156.9 86.0, cc 186.3 86.0, nn 56.8 99.8
        room at the edges of rubies | vv 56.8 67.9, aa 56.8 86.0, cc 87.8 86.0, bb 123.1 86.0, dd 96.4 110.0, ee 131.9 110.0, 文 144.9 110.0, ff 168.4 110.0, nn 56.8 129.8
        blanks and signs behind tabs, breaks and fields | vv 56.8 67.9, aa 88.2 86.0, bb 59.8 117.8, cc 86.2 135.8, dd 92.1 153.9, ee 87.7 171.9, ff 80.2 190.0, nn 56.8 203.8
        a field behind letters from right to left in a paragraph | א 56.8 80.7, zz 56.8 96.9
        a field between letters from right to left in a paragraph | א 100.3 80.7, ב 56.9 80.7, 1 79.8 80.7, zz 56.8 96.9
        a field among all letters in a paragraph | א 56.8 80.7, ב 141.6 80.7, ג 102.2 80.7, a 93.9 80.7, zz 56.8 96.9
        a field alone in a paragraph | 1 56.8 67.9, zz 56.8 81.7
        a field between signs in a paragraph | 1 63.8 67.9, - 56.8 67.9, + 72.8 67.9, zz 56.8 81.7
        a field before letters from right to left in a paragraph | 1 56.8 80.7, א 71.8 80.7, zz 56.8 96.9
        a field between letters from left to right in a paragraph | a 56.8 67.9, 1 65.1 67.9, b 74.1 67.9, zz 56.8 81.7
        a field beside digits in a paragraph | א 144.8 80.7, 23 111.1 80.7, 45 56.8 80.7, zz 56.8 96.9
        lines of both directions in a paragraph | א 56.8 80.7, 11 56.8 96.9, b 71.3 96.9, 22 56.8 123.5, ב 71.9 123.5, ג 79.8 152.4, zz 56.8 168.6
        a field behind letters from right to left in a paragraph from right to left | א 522.5 80.7, zz 56.8 96.9
        a field between letters from right to left in a paragraph from right to left | א 522.5 80.7, ב 479.1 80.7, 1 502.0 80.7, zz 56.8 96.9
        a field among all letters in a paragraph from right to left | א 522.5 80.7, ב 466.3 80.7, ג 426.9 80.7, a 489.0 80.7, zz 56.8 96.9
        a field alone in a paragraph from right to left | 1 525.5 80.7, zz 56.8 96.9
        a field between signs in a paragraph from right to left | 1 509.4 80.7, - 529.9 80.7, + 484.4 80.7, zz 56.8 96.9
        a field before letters from right to left in a paragraph from right to left | 1 525.5 80.7, א 487.1 80.7, zz 56.8 96.9
        a field between letters from left to right in a paragraph from right to left | a 508.1 80.7, 1 516.5 80.7, b 532.5 80.7, zz 56.8 96.9
        a field beside digits in a paragraph from right to left | א 522.5 80.7, 23 488.8 80.7, 45 434.5 80.7, zz 56.8 96.9
        lines of both directions in a paragraph from right to left | א 522.5 80.7, 11 512.3 109.7, b 498.9 109.7, 22 512.3 138.6, ב 489.6 138.6, ג 475.4 167.6, zz 56.8 183.7
        letters of several sizes of a paragraph that says no alignment | aa 56.8 79.1, bb 70.4 79.1, cc 97.4 79.1, dd 56.8 102.4, ee 71.8 102.4, ff 85.4 102.4, gg 56.8 127.4, hh 71.8 127.4, ii 88.1 127.4, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes of a paragraph that says no alignment on a vertical page | aa 520.5 56.8, bb 516.2 70.5, cc 521.9 97.5, dd 496.4 56.8, ee 492.9 71.8, ff 496.4 85.5, gg 470.5 56.8, hh 475.4 71.8, ii 466.2 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        letters of several sizes aligned auto | aa 56.8 79.1, bb 70.4 79.1, cc 97.4 79.1, dd 56.8 102.4, ee 71.8 102.4, ff 85.4 102.4, gg 56.8 127.4, hh 71.8 127.4, ii 88.1 127.4, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes aligned auto on a vertical page | aa 520.5 56.8, bb 516.2 70.5, cc 521.9 97.5, dd 496.4 56.8, ee 492.9 71.8, ff 496.4 85.5, gg 470.5 56.8, hh 475.4 71.8, ii 466.2 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        letters of several sizes aligned baseline | aa 56.8 79.1, bb 70.4 79.1, cc 97.4 79.1, dd 56.8 102.4, ee 71.8 102.4, ff 85.4 102.4, gg 56.8 127.4, hh 71.8 127.4, ii 88.1 127.4, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes aligned baseline on a vertical page | aa 516.2 56.8, bb 516.2 70.5, cc 516.2 97.5, dd 492.9 56.8, ee 492.9 71.8, ff 492.9 85.5, gg 467.9 56.8, hh 467.9 71.8, ii 467.9 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        letters of several sizes aligned top | aa 56.8 67.9, bb 70.4 79.1, cc 97.4 64.2, dd 56.8 95.5, ee 71.8 102.4, ff 85.4 95.5, gg 56.8 116.2, hh 71.8 112.5, ii 88.1 127.4, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes aligned top on a vertical page | aa 527.4 56.8, bb 516.2 70.5, cc 531.1 97.5, dd 499.8 56.8, ee 492.9 71.8, ff 499.8 85.5, gg 479.1 56.8, hh 482.8 71.8, ii 467.9 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        letters of several sizes aligned middle | aa 56.8 74.8, bb 70.4 79.1, cc 97.4 73.4, dd 56.8 99.0, ee 71.8 102.4, ff 85.4 99.0, gg 56.8 124.8, hh 71.8 120.0, ii 88.1 129.1, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes aligned middle on a vertical page | aa 520.5 56.8, bb 516.2 70.5, cc 521.9 97.5, dd 496.4 56.8, ee 492.9 71.8, ff 496.4 85.5, gg 470.5 56.8, hh 475.4 71.8, ii 466.2 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        letters of several sizes aligned bottom | aa 56.8 81.7, bb 70.4 79.1, cc 97.4 82.6, dd 56.8 102.4, ee 71.8 102.4, ff 85.4 102.4, gg 56.8 133.4, hh 71.8 127.4, ii 88.1 130.8, jj 56.8 147.2, ll 76.4 147.2, nn 56.8 161.0
        letters of several sizes aligned bottom on a vertical page | aa 513.6 56.8, bb 516.2 70.5, cc 512.7 97.5, dd 492.9 56.8, ee 492.9 71.8, ff 492.9 85.5, gg 461.9 56.8, hh 467.9 71.8, ii 464.5 88.1, jj 448.1 56.8, ll 448.1 76.4, nn 434.3 56.8
        tables of a text with the common style from right to left | aa0 229.5 70.8, bb0 59.7 70.8, aa1 59.7 104.1, bb1 173.2 104.1, aa2 59.7 137.4, bb2 173.2 137.4, aa3 229.5 170.7, bb3 59.7 170.7
        tables of a text with the common style from left to right | aa0 59.7 70.8, bb0 173.2 70.8, aa1 59.7 104.1, bb1 173.2 104.1, aa2 59.7 137.4, bb2 173.2 137.4, aa3 229.5 170.7, bb3 59.7 170.7
        tables of a text with a common style like the page | aa0 59.7 70.8, bb0 173.2 70.8, aa1 59.7 104.1, bb1 173.2 104.1, aa2 59.7 137.4, bb2 173.2 137.4, aa3 229.5 170.7, bb3 59.7 170.7
        tables of a text with the default style from right to left | aa0 229.5 70.8, bb0 59.7 70.8, aa1 59.7 104.1, bb1 173.2 104.1, aa2 59.7 137.4, bb2 173.2 137.4, aa3 229.5 170.7, bb3 59.7 170.7
        tables of a text with no common style | aa0 229.5 70.8, bb0 59.7 70.8, aa1 59.7 104.1, bb1 173.2 104.1, aa2 59.7 137.4, bb2 173.2 137.4, aa3 229.5 170.7, bb3 59.7 170.7
        places by a letter of frames of a paragraph | ab0 56.7 84.9, ab1 255.1 155.4, ab2 453.5 225.9, ab3 85.1 296.4, zz 56.8 349.9
        places by a letter of frames of a char | ab0 185.1 84.9, ab1 142.6 155.4, ab2 100.0 225.9, ab3 213.4 296.4, zz 56.8 349.9
        lines on a text grid, big | aa 56.8 85.3, bb 56.8 119.6, cc 143.4 209.6, dd 56.8 239.6, ee 56.8 265.3
        with the room for ruby below, big | aa 56.8 75.3, bb 56.8 109.6, cc 143.4 199.6, dd 56.8 229.6, ee 56.8 255.3
        lines on a text grid, huge | aa 56.8 85.3, bb 56.8 143.2, cc 403.2 503.2, dd 56.8 563.2, ee 56.8 595.3
        with the room for ruby below, huge | aa 56.8 75.3, bb 56.8 133.2, cc 403.2 493.2, dd 56.8 553.2, ee 56.8 585.3
        lines on a text grid, wide | aa 56.8 85.3, bb 56.8 115.3, cc 338.2 160.3, dd 56.8 205.3, ee 56.8 265.3
        with the room for ruby below, wide | aa 56.8 75.3, bb 56.8 105.3, cc 338.2 150.3, dd 56.8 195.3, ee 56.8 255.3
        lines on a text grid, close | aa 56.8 85.3, bb 56.8 115.3, cc 338.2 145.3, dd 56.8 175.3, ee 56.8 205.3
        with the room for ruby below, close | aa 56.8 75.3, bb 56.8 105.3, cc 338.2 135.3, dd 56.8 165.3, ee 56.8 195.3
        lines on a text grid, exact | aa 56.8 85.3, bb 56.8 112.8, cc 338.2 137.8, dd 56.8 172.8, ee 56.8 205.3
        with the room for ruby below, exact | aa 56.8 75.3, bb 56.8 102.8, cc 338.2 127.8, dd 56.8 162.8, ee 56.8 195.3
        lines on a text grid, least | aa 56.8 85.3, bb 56.8 122.8, cc 338.2 167.8, dd 56.8 212.8, ee 56.8 265.3
        with the room for ruby below, least | aa 56.8 75.3, bb 56.8 112.8, cc 338.2 157.8, dd 56.8 202.8, ee 56.8 255.3
        lines on a text grid, nothing | aa 56.8 85.3, bb 56.8 112.2, cc 338.2 136.0, dd 56.8 172.2, ee 56.8 205.3
        with the room for ruby below, nothing | aa 56.8 75.3, bb 56.8 102.2, cc 338.2 126.0, dd 56.8 162.2, ee 56.8 195.3
        lines on a text grid, off | aa 56.8 85.3, bb 56.8 102.2, cc 338.2 116.0, dd 56.8 129.8, ee 56.8 175.3
        with the room for ruby below, off | aa 56.8 75.3, bb 56.8 102.2, cc 338.2 116.0, dd 56.8 129.8, ee 56.8 165.3
        lines on a text grid, apart | aa 56.8 85.3, bb 56.8 145.3, cc 338.2 175.3, dd 56.8 235.3, ee 56.8 295.3
        with the room for ruby below, apart | aa 56.8 75.3, bb 56.8 135.3, cc 338.2 165.3, dd 56.8 225.3, ee 56.8 285.3
        letters of two sizes in a line of a text grid | aa 56.8 85.3, bb 70.4 89.6, cc 97.4 85.3, dd 56.8 115.3
        the distance above what begins a page with a text grid | aa 56.8 85.3, 2:bb 56.8 115.3, 2:cc 56.8 145.3
        a page has no more lines than its text grid | a0 56.8 295.3, a9 56.8 565.3, 2:a10 56.8 295.3, 3:a20 56.8 295.3, 3:a24 56.8 415.3
        nor below notes, where it begins at the top | a0 56.8 81.0, a9 56.8 351.0, 2:a10 56.8 81.0, 2:a19 56.8 351.0
        but in texts that go by Word | a0 56.8 81.0, a10 56.8 381.0, a20 56.8 681.0, a23 56.8 771.0, 2:a24 56.8 81.0
        between a header and a footer | head 56.8 67.9, a0 56.8 295.3, a9 56.8 565.3, foot 56.8 782.6, 2:a10 56.8 295.3
        a text grid that says no heights | a0 56.8 145.3, a9 56.8 415.3, a19 56.8 715.3, 2:a20 56.8 145.3
        lines of a text grid beside a frame | ff 56.8 76.2, aa 198.6 85.3, bb 198.6 115.3, cc 56.8 145.3
        lines of a text grid below a frame | ff 56.8 76.2, aa 56.8 145.3, bb 56.8 175.3, cc 56.8 205.3
        objects in lines of a text grid | aa 56.8 85.3, bb 101.8 85.3, cc 88.2 130.3, dd 56.8 175.3
        a table on a text grid | aa 56.8 85.3, c0 60.8 149.6, d0 301.7 145.3, e0 301.7 175.3, c1 60.8 239.6, e1 301.7 265.3, bb 56.8 325.3
        a table over pages with a text grid | aa 56.8 85.3, c0 60.8 145.3, e0 301.7 175.3, c3 60.8 415.3, 2:c13 60.8 655.3, 2:e13 301.7 685.3, 2:bb 56.8 745.3
        a table on a text grid with lines as high as their letters | aa 56.8 85.3, c0 60.8 148.4, d0 301.7 137.2, e0 301.7 167.2, c1 60.8 208.4, e1 301.7 227.2, bb 56.8 265.3
        a table over pages with a text grid with lines as high as their letters | aa 56.8 85.3, c0 60.8 137.2, e0 301.7 167.2, c3 60.8 317.2, 2:c13 60.8 227.2, 2:e13 301.7 257.2, 2:bb 56.8 295.3
        a frame that leaves room for its text | l9 56.8 192.1, fra 56.8 205.9, wrd 56.8 275.9, 2:n1 56.8 67.9
        a frame that leaves no room for its text | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame too high for the rest of the page | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 159.9, 2:n1 56.8 173.7
        a frame whose margin finds no room | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 159.9, 2:n1 56.8 173.7
        a frame below the beginning of its paragraph | l9 56.8 192.1, fra 56.8 215.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame below the first line of its paragraph | l9 56.8 192.1, wrd 56.8 205.9, fra 56.8 219.9, 2:n1 56.8 67.9
        a frame that text could stand beside, but as wide as the text | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        two frames, the second beyond the page's end | l9 56.8 192.1, fra 56.8 205.9, frb 56.8 255.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame that text runs through stays beside it | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame at an empty paragraph | l9 56.8 192.1, fra 56.8 205.9, 2:n1 56.8 67.9, 2:n2 56.8 81.7
        a frame at an empty paragraph with distances | l9 56.8 192.1, fra 56.8 205.9, 2:n1 56.8 67.9, 2:n2 56.8 81.7
        a frame at a paragraph with distances | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 101.7
        a frame at a list item | l9 56.8 192.1, fra 56.8 205.9, 2:1 68.2 67.9, 2:wrd 85.2 67.9, 2:n1 56.8 81.7
        a frame at a paragraph with lines around it | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 59.8 70.9, 2:n1 56.8 87.7
        a frame at a letter | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 149.9, 2:n1 56.8 163.7
        a frame at a letter of an empty paragraph | l9 56.8 192.1, fra 56.8 205.9, 2:n1 56.8 67.9
        the next paragraph's frame | l9 56.8 192.1, fra 56.8 205.9, 2:n0 56.8 67.9, 2:frb 56.8 81.7, 2:n1 56.8 125.5
        a frame above several lines | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:x3 56.8 109.3, 2:n1 56.8 123.1
        a frame between the lines | l9 56.8 192.1, wrd 56.8 205.9, fra 56.8 219.9, 2:x1 56.8 67.9, 2:x3 56.8 95.5
        a frame between lines that keep two together | l9 56.8 192.1, 2:wrd 56.8 67.9, 2:fra 56.8 81.9, 2:x1 56.8 149.9, 2:x3 56.8 177.5
        a frame with room for one line that does not stand alone | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:x3 56.8 109.3
        a frame at lines that stay together | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 127.9, 2:x3 56.8 169.3
        a picture and what is kept with it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 149.9, 2:cap 56.8 163.7
        a picture alone and what is kept with it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:cap 56.8 163.7, 2:n1 56.8 177.5
        a picture alone whose own line has room and what is kept with it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:cap 56.8 151.7, 2:n1 56.8 165.5
        a heading before a frame and its text | l9 56.8 192.1, 2:hea 56.8 67.9, 2:fra 56.8 81.7, 2:wrd 56.8 151.7
        a heading before a frame alone | l9 56.8 192.1, hea 56.8 205.9, fra 56.8 219.7, 2:n1 56.8 67.9
        a frame as high as the page | fra 56.8 67.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame as high as the page at lines that stay together | fra 56.8 67.9, 2:wrd 56.8 67.9, 2:x3 56.8 109.3, 2:n1 56.8 123.1
        a frame as high as the page on a page that begins with it | l2 56.8 95.5, 2:fra 56.8 67.9, 3:wrd 56.8 67.9, 3:n1 56.8 81.7
        a frame in a column | l9 56.8 192.1, fra 56.8 205.9, wrd 311.9 205.9, n0 311.9 219.7
        empty lines beside a frame as wide as the text | fra 56.8 95.5, wrb 56.8 196.9, n1 56.8 210.7
        empty lines beside a frame a twip narrower than the text | fra 56.8 95.5, wrb 56.8 155.5, n1 56.8 169.3
        a frame and its text in a cell | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame alone in a cell | l9 56.8 192.1, 2:fra 56.8 67.9, 2:n1 56.8 163.7
        a frame alone in a cell beside a longer one | l9 56.8 192.1, fra 56.8 205.9, ca0 297.7 205.9, 2:ca9 297.7 109.3, 2:n1 56.8 123.1
        a frame too high for the page and its text in a cell | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame too high for the page alone in a cell beside a longer one | l9 56.8 192.1, 2:fra 56.8 67.9, 2:ca0 297.7 67.9, 2:ca9 297.7 192.1
        a frame in a cell of a row that may not split | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 149.9, 2:n1 56.8 163.7
        a frame at a letter in a cell | l9 56.8 192.1, hea 56.8 205.9, 2:fra 56.8 67.9, 2:wrd 56.8 135.9
        a frame behind other text of a cell | l9 56.8 192.1, hea 56.8 205.9, fra 56.8 219.7, 2:wrd 56.8 67.9
        a frame too high behind other text of a cell | l9 56.8 192.1, hea 56.8 205.9, 2:fra 56.8 67.9, 2:wrd 56.8 147.9
        cells with a frame on a new page | l9 56.8 192.1, ca1 56.8 219.7, 2:fra 56.8 67.9, 2:ca2 56.8 147.7, 2:frb 56.8 161.5, 2:n1 56.8 205.3
        a frame and its text in a cell, kept within it | l9 56.8 192.1, fra 56.8 205.9, 2:wrd 56.8 67.9, 2:n1 56.8 81.7
        a frame alone in a cell, kept within it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:n1 56.8 163.7
        a frame alone in a cell beside a longer one, kept within it | l9 56.8 192.1, fra 56.8 205.9, ca0 297.7 205.9, 2:ca9 297.7 109.3, 2:n1 56.8 123.1
        a frame too high for the page and its text in a cell, kept within it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 159.9, 2:n1 56.8 173.7
        a frame too high for the page alone in a cell beside a longer one, kept within it | l9 56.8 192.1, fra 56.8 205.9, ca0 297.7 205.9, 2:ca9 297.7 109.3
        a frame in a cell of a row that may not split, kept within it | l9 56.8 192.1, 2:fra 56.8 67.9, 2:wrd 56.8 149.9, 2:n1 56.8 163.7
        a frame at a letter in a cell, kept within it | l9 56.8 192.1, hea 56.8 205.9, 2:fra 56.8 67.9, 2:wrd 56.8 135.9
        a frame behind other text of a cell, kept within it | l9 56.8 192.1, hea 56.8 205.9, fra 56.8 219.7, 2:wrd 56.8 67.9
        a frame too high behind other text of a cell, kept within it | l9 56.8 192.1, hea 56.8 205.9, 2:fra 56.8 67.9, 2:wrd 56.8 147.9
        cells with a frame on a new page, kept within it | l9 56.8 192.1, ca1 56.8 219.7, 2:fra 56.8 67.9, 2:ca2 56.8 147.7, 2:frb 56.8 161.5, 2:n1 56.8 205.3
        a frame above the beginning of a cell | l1 56.8 81.7, fra 56.8 89.5, wrd 56.8 129.5, ca2 56.8 163.3, n1 56.8 177.1
        a picture above the beginning of a cell | l1 56.8 81.7, wrd 56.8 137.5, ca2 56.8 171.3, n1 56.8 185.1
        a frame above the beginning of a frame's text | l1 56.8 81.7, fra 56.8 89.5, wrd 56.8 129.5, ca2 56.8 163.3, n1 56.8 222.7
        a picture above the beginning of a frame's text | l1 56.8 81.7, wrd 56.8 137.5, ca2 56.8 171.3, n1 56.8 222.7
        a picture above the beginning of the text of a frame in the line | l1 56.8 81.7, wrd 56.8 137.5, ca2 56.8 171.3, n1 56.8 208.9
        a frame below the beginning of a cell | l1 56.8 81.7, fra 56.8 101.5, wrd 56.8 141.5, ca2 56.8 175.3, n1 56.8 189.1
        a picture below the beginning of a cell | l1 56.8 81.7, wrd 56.8 149.5, ca2 56.8 183.3, n1 56.8 197.1
        a frame below the beginning of a frame's text | l1 56.8 81.7, fra 56.8 101.5, wrd 56.8 141.5, ca2 56.8 175.3, n1 56.8 222.7
        a picture below the beginning of a frame's text | l1 56.8 81.7, wrd 56.8 149.5, ca2 56.8 183.3, n1 56.8 222.7
        a picture below the beginning of the text of a frame in the line | l1 56.8 81.7, wrd 56.8 149.5, ca2 56.8 183.3, n1 56.8 208.9
        a low row holds its first line | aa 56.8 67.9, a0 59.7 85.1, !a1, !a4, r0 144.7 85.1, zz 56.8 96.4
        a row lower than the distances of its cells | aa 56.8 67.9, !a0, !a4, !r0, zz 56.8 86.5
        a row of an exact height, its cells aligned to the top | aa 56.8 67.9, a0 59.7 85.1, a1 59.7 98.9, !a3, !a4, r0 144.7 85.1, zz 56.8 113.4
        a row of an exact height, its cells aligned to the middle | aa 56.8 67.9, a0 59.7 85.1, a1 59.7 98.9, !a3, !a4, r0 144.7 90.7, zz 56.8 113.4
        a row of an exact height, its cells aligned to the bottom | aa 56.8 67.9, a0 59.7 85.1, a1 59.7 98.9, !a3, !a4, r0 144.7 96.3, zz 56.8 113.4
        one paragraph in a row of an exact height | aa 56.8 67.9, b1 59.7 85.1, b7 74.7 98.9, !b19, r0 144.7 85.1, n1 59.7 116.3, zz 56.8 136.1
        a cell over two rows of an exact height | aa 56.8 67.9, a0 59.7 85.1, a2 59.7 112.7, !a4, r0 144.7 85.1, r1 144.7 107.8, zz 56.8 130.4
        a cell over a low and a higher row | aa 56.8 67.9, a0 59.7 85.1, a4 59.7 140.3, r0 144.7 85.1, r1 144.7 102.1, zz 56.8 167.3
        a table in a row of an exact height | aa 56.8 67.9, a0 59.7 85.1, a1 59.7 98.9, !a3, r0 144.7 85.1, zz 56.8 113.4
        spaces that end lines | a0 512.5 67.9, b0 526.8 81.7, c0 524.5 95.5, d0 511.8 109.3, e0 527.5 123.1, f0 528.8 136.9, g0 526.8 150.7, h0 449.4 178.3, i0 529.4 178.3, j0 529.4 205.9, k0 526.7 219.7, a1 284.6 233.5, b1 291.8 247.3, c1 290.6 261.1, d1 284.2 274.9, e1 292.1 288.7, f1 292.8 302.5, g1 291.8 316.3, h1 273.2 343.9, i1 353.2 343.9, j1 313.2 371.5, k1 321.2 385.3
        spaces that end lines and hang as Word's do | a0 527.5 67.9, b0 526.8 81.7, c0 527.5 95.5, d0 526.8 109.3, e0 527.5 123.1, f0 528.8 136.9, g0 526.8 150.7, h0 449.4 178.3, i0 529.4 178.3, j0 529.4 205.9, k0 526.7 219.7, a1 292.1 233.5, b1 291.8 247.3, c1 292.1 261.1, d1 291.8 274.9, e1 292.1 288.7, f1 292.8 302.5, g1 291.8 316.3, h1 273.2 343.9, i1 353.2 343.9, j1 313.2 371.5, k1 321.2 385.3
        spaces that end spread lines | a0 56.8 67.9, b0 526.7 67.9, c0 56.8 81.7, d0 526.7 81.7, e0 56.8 95.5, f0 528.7 95.5
        a frame that is not to be printed | aa 56.8 67.9, bb 56.8 121.7, cc 56.8 154.3, dd 124.2 154.3, !fra, !frb
        a frame that is to be printed | aa 56.8 67.9, bb 56.8 121.7, cc 56.8 154.3, dd 124.2 154.3, fra 56.8 81.7, !frb
        a control that is not to be printed | aa 56.8 67.9, bb 56.8 81.7, !lab
        a control that is to be printed | aa 56.8 67.9, bb 56.8 81.7, lab 198.5 107.5
        the head of a table in a cell | x2 56.8 95.5, h0 56.8 109.3, a0 56.8 123.1, a11 56.8 274.9, 2:h0 56.8 67.9, 2:a12 56.8 81.7, 2:a19 56.8 178.3, 2:zz 56.8 192.1
        two heads of a table in a cell | x2 56.8 95.5, h0 56.8 109.3, h1 56.8 123.1, a0 56.8 136.9, 2:h0 56.8 67.9, 2:h1 56.8 81.7, 2:a11 56.8 95.5, 3:h0 56.8 67.9, 3:h1 56.8 81.7, 3:a25 56.8 95.5, 3:a29 56.8 150.7
        the heads of a table and of one within it | x2 56.8 95.5, k0 56.8 109.3, h0 56.8 123.1, a0 56.8 136.9, 2:k0 56.8 67.9, 2:h0 56.8 81.7, 2:a11 56.8 95.5
        a table in a cell that begins with its head at the end of a page | x13 56.8 247.3, h0 56.8 261.1, a0 56.8 274.9, 2:h0 56.8 67.9, 2:a1 56.8 81.7
        a table in a cell below lines of the cell | x2 56.8 95.5, a0 56.8 109.3, a4 56.8 164.5, h0 56.8 178.3, 2:h0 56.8 67.9
        slides: tabs of paragraphs with margins | a0 85.0 41.1, b0 198.4 41.1, a1 85.0 56.8, b1 182.8 56.8, a2 311.8 41.1, b2 453.5 41.1, a3 311.8 56.8, b3 453.5 56.8
        drawings: tabs of paragraphs with margins | a0 85.0 41.1, b0 198.4 41.1, a1 85.0 56.8, b1 182.8 56.8, a2 311.8 41.1, b2 453.5 41.1, a3 311.8 56.8, b3 453.5 56.8
        shapes in texts: tabs of paragraphs with margins | a0 141.8 98.2, b0 226.8 98.2, a1 141.8 114.3, b1 212.8 114.3, a2 368.5 98.2, b2 481.9 98.2, a3 368.5 114.3, b3 481.9 114.3
        slides: tabs whose stop lies at the end of the line or beyond it | a0 28.3 41.1, b0 63.8 41.1, a1 28.3 56.8, b1 63.8 56.8, b2 113.4 72.5, b3 283.5 56.8, b4 494.6 72.5, b5 735.6 41.1, c5 538.6 56.8, b6 680.3 72.5, c6 701.6 72.5, a7 124.0 154.5, b7 106.3 170.2, c7 134.3 185.9, a8 474.8 154.5, b8 439.4 170.2, c8 495.4 185.9, a9 538.6 154.5, b9mmm 538.6 170.2
        drawings: tabs whose stop lies at the end of the line or beyond it | a0 28.3 41.1, b0 63.8 41.1, a1 28.3 56.8, b1 63.8 56.8, b2 113.4 72.5, b3 283.5 56.8, b4 494.6 72.5, b5 735.6 41.1, c5 538.6 56.8, b6 680.3 72.5, c6 701.6 72.5, a7 124.0 154.5, b7 106.3 170.2, c7 134.3 185.9, a8 474.8 154.5, b8 439.4 170.2, c8 495.4 185.9, a9 538.6 154.5, b9mmm 538.6 170.2
        shapes in texts: tabs whose stop lies at the end of the line or beyond it | a0 85.1 98.2, b0 113.4 98.2, a1 85.1 114.3, b1 113.4 114.3, b2 113.4 130.5, b3 340.1 114.3, b4 524.5 130.5, b5 382.9 98.2, c5 383.6 114.3, b6 255.1 146.6, c6 340.1 146.6, a7 170.1 211.6, b7 166.2 227.7, c7 177.6 243.9, a8 510.2 211.6, b8 502.6 227.7, c8 525.4 243.9, a9 198.4 211.6, b9mmm 342.5 211.6
        slides: links are one piece | a0 28.3 41.1, b0 28.3 56.8, c0 149.0 56.8, d0 167.9 56.8, e0 28.3 72.5, f0 219.4 72.5, g0 283.5 41.1, h0 287.3 85.3, i0 538.6 41.1, j0 538.6 101.0, a1 83.3 154.5, b1 50.5 170.2, c1 171.2 170.2, d1 190.1 170.2, e1 40.4 185.9, f1 231.4 185.9, g1 389.1 154.5, h1 391.0 198.7, i1 646.5 154.5, j1 646.5 214.4, a2 134.3 267.8, b2 72.6 283.6, c2 193.3 283.6, d2 212.2 283.6, e2 52.4 299.3, f2 243.4 299.3, g2 490.7 267.8, h2 494.6 312.0, i2 750.6 267.8, j2 754.4 327.8
        drawings: links are one piece | a0 28.3 41.1, b0 28.3 56.8, c0 149.0 56.8, d0 167.9 56.8, e0 28.3 72.5, f0 219.4 72.5, g0 283.5 41.1, h0 287.3 85.3, i0 538.6 41.1, j0 538.6 101.0, a1 83.3 154.5, b1 50.5 170.2, c1 171.2 170.2, d1 190.1 170.2, e1 40.4 185.9, f1 231.4 185.9, g1 389.1 154.5, h1 391.0 198.7, i1 646.5 154.5, j1 646.5 214.4, a2 134.3 267.8, b2 72.6 283.6, c2 193.3 283.6, d2 212.2 283.6, e2 52.4 299.3, f2 243.4 299.3, g2 490.7 267.8, h2 494.6 312.0, i2 750.6 267.8, j2 754.4 327.8
        a footer is one piece | a0 28.3 41.1, b0 28.3 56.8, a1 287.7 41.1, b1 389.1 56.8, a2 547.0 41.1, b2 749.8 56.8
        slides: blanks before a break, and lines without words | a0 28.3 41.1, b0 75.1 41.1, c0 28.3 56.8, d0 74.3 56.8, e0 28.3 72.5, a1 108.6 88.3, b1 155.3 88.3, c1 105.1 104.0, d1 151.0 104.0, e1 133.9 119.7, a2 188.8 135.5, b2 235.5 135.5, c2 181.8 151.2, d2 227.8 151.2, e2 235.6 166.9, a3 28.3 182.7, b3 182.1 182.7, c3 28.3 198.4, d3 135.7 198.4, e3 28.3 214.1, f0 283.5 51.6, f1 283.5 70.5, f2 283.5 89.4, g0 538.6 64.7, g1 538.6 111.8, g2 538.6 159.0, h0 28.3 158.7, h1 28.3 177.6, i0 283.5 185.9, i1 283.5 233.1
        drawings: blanks before a break, and lines without words | a0 28.3 41.1, b0 75.1 41.1, c0 28.3 56.8, d0 74.3 56.8, e0 28.3 72.5, a1 108.6 88.3, b1 155.3 88.3, c1 105.1 104.0, d1 151.0 104.0, e1 133.9 119.7, a2 188.8 135.5, b2 235.5 135.5, c2 181.8 151.2, d2 227.8 151.2, e2 235.6 166.9, a3 28.3 182.7, b3 182.1 182.7, c3 28.3 198.4, d3 135.7 198.4, e3 28.3 214.1, f0 283.5 51.6, f1 283.5 70.5, f2 283.5 89.4, g0 538.6 64.7, g1 538.6 111.8, g2 538.6 159.0, h0 28.3 158.7, h1 28.3 177.6, i0 283.5 185.9, i1 283.5 233.1
        shapes in texts: blanks before a break, and lines without words | a0 85.1 98.2, b0 127.0 98.2, c0 85.1 114.3, d0 127.0 114.3, e0 85.1 130.5, a1 154.5 146.6, b1 196.4 146.6, c1 151.0 162.8, d1 192.9 162.8, e1 177.6 178.9, a2 224.0 195.1, b2 265.9 195.1, c2 217.0 211.2, d2 258.9 211.2, e2 266.8 227.4, a3 85.1 243.5, b3 219.6 243.5, c3 85.1 259.7, d3 179.8 259.7, e3 85.1 275.8, f0 340.1 109.0, f1 340.1 128.3, f2 340.1 147.7, g0 198.4 122.4, g1 198.4 170.8, g2 198.4 219.2, h0 85.1 215.5, h1 85.1 234.5, i0 340.1 242.9, i1 340.1 290.3
        slides: empty items of lists show their sign and are as high as it | a0 51.0 56.8, a1 306.1 56.8, a2 306.1 88.3, a3 561.3 72.3
        drawings: empty items of lists show their sign and are as high as it | a0 51.0 56.8, a1 306.1 56.8, a2 306.1 88.3, a3 561.3 72.3
        slides: numbers in the letters' own font | 888) 93.7 78.4, a0 148.4 78.4, a1 431.8 78.4
        slides: margins of paragraphs in lists | a0 128.4 73.0, b0 141.7 93.2, c0 175.1 113.3
        slides: the widths of letters that shrink to fit, 8 lines | x0 253.9 63.2
        slides: the widths of letters that shrink to fit, 9 lines | x0 229.4 62.4
        slides: the widths of letters that shrink to fit, 10 lines | x0 202.8 61.7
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
