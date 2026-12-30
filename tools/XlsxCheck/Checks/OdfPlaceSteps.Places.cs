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
