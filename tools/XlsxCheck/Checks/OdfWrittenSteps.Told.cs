namespace XlsxCheck.Checks;

/// <summary>What the files of <see cref="OdfWrittenSteps"/> have to say.</summary>
public sealed partial class OdfWrittenSteps
{
    const string Told = """
        signs of one style -> note-class=footnote citation-style-name=Footnote_20_Symbol citation-body-style-name=Sign; note-class=endnote citation-style-name=Default_20_Paragraph_20_Font citation-body-style-name=Default_20_Paragraph_20_Font | name=Footnote_20_Symbol parent-style-name=Sign sign=footnote | true
        signs with looks of their own -> note-class=footnote citation-style-name=Footnote_20_Symbol citation-body-style-name=Default_20_Paragraph_20_Font; note-class=endnote citation-style-name=Default_20_Paragraph_20_Font citation-body-style-name=Default_20_Paragraph_20_Font | name=Footnote_20_Symbol sign=footnote | true
        a tab behind signs that hang -> note-class=footnote citation-style-name=Footnote_20_Symbol citation-body-style-name=Sign; note-class=endnote citation-style-name=Default_20_Paragraph_20_Font citation-body-style-name=Default_20_Paragraph_20_Font | name=Footnote_20_Symbol parent-style-name=Sign sign=footnote | false
        a tab behind signs that do not hang -> note-class=footnote citation-style-name=Footnote_20_Symbol citation-body-style-name=Sign; note-class=endnote citation-style-name=Default_20_Paragraph_20_Font citation-body-style-name=Default_20_Paragraph_20_Font | name=Footnote_20_Symbol parent-style-name=Sign sign=footnote | true
        signs that hang without a tab -> note-class=footnote citation-style-name=Footnote_20_Symbol citation-body-style-name=Sign; note-class=endnote citation-style-name=Default_20_Paragraph_20_Font citation-body-style-name=Default_20_Paragraph_20_Font | name=Footnote_20_Symbol parent-style-name=Sign sign=footnote | true
        ways to count -> num-format=a num-letter-sync=true; num-format=一, 二, 三, ...; num-format=一, 二, 三, ... numFmt=chineseCounting; num-format=一, 二, 三, ... numFmt=chineseCountingThousand; num-format=壹, 贰, 叁, ...; num-format=일, 이, 삼, ...; num-format=하나, 둘, 셋, ...; num-format=壱, 弐, 参, ...; num-format=01, 02, 03, ...; num-format=甲, 乙, 丙, ...
        a level of Word 6 -> num-format=1 |  | legacy=6pt 18pt | label-followed-by=nothing; label-followed-by=listtab margin-left=28.35pt |  | none
        a bullet without a sign -> num-format= numFmt=bullet |  |  | label-followed-by=nothing; label-followed-by=listtab margin-left=28.35pt |  | none
        a number without a sign whose text stands at its stop -> num-format= |  |  | label-followed-by=nothing; label-followed-by=nothing list-tab-stop-position=28.35pt margin-left=28.35pt suff=tab |  | none
        a stop at the indent beside an indent of the paragraph's own -> num-format=1 |  |  | label-followed-by=nothing; label-followed-by=listtab list-tab-stop-position=36pt margin-left=36pt |  | margin-left=0pt
        a paragraph's own stop of a number -> num-format=1 |  |  | label-followed-by=nothing; label-followed-by=listtab margin-left=28.35pt |  | margin-left=0pt
        a label with letters of its own -> style-name=ListLabel_20_1 num-format=1 |  |  | label-followed-by=nothing; label-followed-by=listtab margin-left=28.35pt | name=ListLabel_20_1 sign=label | none
        a bullet with letters of its own ->  | style-name=ListLabel_20_1 bullet-char=x |  | label-followed-by=nothing; label-followed-by=listtab margin-left=28.35pt | name=ListLabel_20_1 sign=label | none
        a bullet whose picture is missing -> num-format= numFmt=bullet | 
        fields that count -> ==aa; ==bb 1)cc; ==dd 2)ee a)ff; ==1.gg; ==2.hh
        a number before larger letters -> ==aa; marker-style-name=T2 ==bb; ==cc | font-size=24pt; font-size=8pt; font-size=12pt
        a line behind a last break -> ==aa; marker-style-name=T2 ==bb; ==cc | font-size=24pt; font-size=8pt; font-size=12pt
        larger letters without either -> ==aa; ==bb; ==cc | font-size=24pt; font-size=8pt; font-size=12pt
        digits and signs in runs from right to left -> rtl=Courier New
        digits and signs in runs from right to left of a paragraph from right to left -> rtl=0; rtl=Courier New
        two paragraphs in a frame -> anchor-type=paragraph x=200pt y=5pt width=113.4pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100 |  | stroke=none border=none padding=0pt margin-right=7.1pt
        words turned in a frame -> anchor-type=paragraph x=200pt y=5pt width=113.4pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100 textDirection=btLr |  | stroke=none border=none padding=0pt margin-right=7.1pt
        a frame that begins a page -> anchor-type=paragraph x=200pt y=5pt width=113.4pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100 |  | stroke=none border=none padding=0pt margin-right=7.1pt
        a frame with lines round it -> anchor-type=paragraph x=191.6pt y=5pt width=130.35pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100 pBdr=top=single,8,6,auto left=single,8,6,auto bottom=single,8,6,auto right=single,8,6,auto |  | border=1pt solid #000000 padding-left=7.4pt padding-right=7.55pt margin-right=7.1pt
        a frame whose paragraphs have lines of their own -> anchor-type=paragraph x=200pt y=5pt width=113.4pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100 |  | stroke=none border=none padding=0pt margin-right=7.1pt
        a frame in a header -> anchor-type=paragraph x=200pt y=5pt framePr=w=2268 h=1134 hRule=atLeast hSpace=142 vSpace=100 wrap=around vAnchor=text hAnchor=margin x=4000 y=100
        a floating table -> anchor-type=paragraph x=150pt y=10pt tblpPr=leftFromText=141 rightFromText=141 topFromText=50 vertAnchor=text horzAnchor=margin tblpX=3000 tblpY=200 |  | 
        a floating table that keeps off others -> anchor-type=paragraph x=150pt y=10pt tblpPr=leftFromText=141 rightFromText=141 topFromText=50 vertAnchor=text horzAnchor=margin tblpX=3000 tblpY=200 | allow-overlap=false | 
        a floating table of an older document -> anchor-type=paragraph x=149.5pt y=10pt tblpPr=leftFromText=141 rightFromText=141 topFromText=50 vertAnchor=text horzAnchor=margin tblpX=3000 tblpY=200 |  | 
        a floating table before a table -> holder=1 | x=150pt y=10pt
        a section with a header of its own -> name=Standard next-style-name=Section_20_2 next=Standard; name=Section_20_2 | page=Section_20_2
        a section with another margin -> name=Standard next-style-name=Section_20_2 next=Standard; name=Section_20_2 | page=Section_20_2
        a section with a first page of its own -> name=Standard next-style-name=Page_20_2 next=Standard; name=Section_20_2; name=Page_20_2 | page=Section_20_2
        a section with a header behind several pages -> name=Standard next-style-name=Page_20_2 next=Standard; name=Section_20_2; name=Page_20_2 next-style-name=Section_20_2 | page=Section_20_2
        a section that counts anew -> page=Section_20_2 pageNumber=7
        an empty end of a section before a paragraph -> ended=End ==bb |  | ==aa; ==bb
        an empty end of a section before a table ->  | ended=End | ==aa; ==bb; ==cc; ==dd
        an empty end of a section that has a box -> ==aa; ==; ==bb
        an empty end of a section with a ground -> ==aa; ==; ==bb
        a page break that ends a section, mode 14 -> break-before=auto
        a page break that ends a section, mode 15 -> break-before=page; break-before=auto
        the grid of another program -> layout-grid-mode=line layout-grid-base-height=18pt layout-grid-ruby-height=12pt layout-grid-lines=10 layout-grid-ruby-below=true | false | true
        lines on a grid -> layout-grid-mode=line layout-grid-base-height=20pt layout-grid-ruby-height=0pt
        a table with thick lines around it on two pages -> tblBorders=top=single,24,auto left=single,24,auto bottom=single,24,auto right=single,24,auto insideH=single,4,auto insideV=single,4,auto | nil=top
        lines between paragraphs, bb -> pBdr=between=double,6,5,FF0000 join-border=false border-top=1pt solid #000000 border-bottom=1pt solid #000000
        lines between paragraphs, gg -> pBdr=none join-border=true
        rows with least heights -> min-row-height=51pt; row-height=43pt | false
        a table without an indent -> width=226.8pt align=left margin-left=0pt
        a table with an indent -> width=226.8pt align=left margin-left=28.35pt
        a table at the right -> width=226.8pt align=right margin-left=0pt
        a table with double lines of an older document -> width=226.8pt align=left margin-left=0pt tblInd=none
        a table with room between its cells -> width=226.8pt align=left margin-left=0pt tblCellSpacing=100
        a table in a footnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=none align=left margin-left=0pt
        a table in a endnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=none align=left margin-left=0pt
        a table that begins a footnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=none align=left margin-left=0pt
        a table that begins a endnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=none align=left margin-left=0pt
        an indented table in a footnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=567 align=left margin-left=0pt
        an indented table in a endnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | tblInd=567 align=left margin-left=0pt
        a centered table in a footnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | jc=center align=left margin-left=0pt
        a centered table in a endnote -> tbl=1 anchor-type=as-char width=226.8pt | holder=1 | jc=center align=left margin-left=0pt
        words set apart as the document wants it -> compatibilityMode=15 noPunctuationKerning strictFirstAndLastChars
        how words are parted, mode 14 -> hyphenate=true hyphenation-zone=425 hyphenation-no-caps=true | hyphenation-ladder-count=2 | compatibilityMode=14
        how words are parted, mode 15 -> hyphenate=true hyphenation-zone=no-limit hyphenation-no-caps=true; hyphenate=true hyphenation-zone=360 hyphenation-no-caps=true | hyphenation-ladder-count=2 hyphenation-keep=page | compatibilityMode=15
        a box that reaches beyond the page -> x=540pt y=800pt width=100pt height=60pt
        a shape with an outline of its own -> wrapPolygon=10800,0 10800,21600 21600,21600 21600,0 10800,0
        an outline of a shape with effects -> effectExtent=10pt 0pt 20pt 5pt | margin-left=10pt margin-right=20pt margin-bottom=5pt
        a shape turned in the line -> anchor-type=as-char | margin-left=0.503pt margin-top=10.503pt margin-right=0.503pt margin-bottom=10.503pt
        a turned shape narrower than its bounds -> anchor-type=as-char effectExtent=-20pt 20pt -20pt 20pt | margin-left=0pt margin-top=20pt margin-right=0pt margin-bottom=20pt
        a drawing of a cell measured from the page -> x=20pt y=10pt | horizontal-rel=page vertical-rel=page-content flow-with-text=true
        a drawing of a cell measured from the margins -> x=20pt y=10pt | horizontal-rel=paragraph vertical-rel=page-content flow-with-text=true
        a drawing of a cell that stands outside of it -> x=300pt y=40pt | horizontal-rel=page vertical-rel=paragraph flow-with-text=false
        a box higher than its text -> x=100pt y=30pt width=120pt | min-height=13.7988pt
        a box wider than its turned text -> x=100pt y=30pt width=14.1739pt height=90pt | 
        a box that does not break its text -> x=456.2476pt y=30pt | min-height=13.7988pt min-width=25.6524pt
        a text box with a shadow -> x=148.5pt y=10.5pt width=130.071pt height=70.071pt shadow=0pt 0pt 7.071pt 7.004pt |  | border=3pt solid #c00000 shadow=visible shadow=#808080 7.071pt 7.071pt margin-left=9pt margin-top=0pt margin-right=8.933pt margin-bottom=0pt
        a text box with a shadow up and left -> x=142.929pt y=4.929pt width=127.071pt height=67.071pt shadow=7.071pt 7.071pt 0pt 0pt |  | stroke=none border=none shadow=visible shadow=#808080 -7.071pt -7.071pt margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a text box with a shadow at the right -> x=351.8961pt y=8.5pt width=130.071pt height=70.071pt shadow=0pt 0pt 7.004pt 7.004pt |  | border=3pt solid #c00000 shadow=visible shadow=#808080 7.071pt 7.071pt margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a text box with a shadow in the line -> width=127.071pt height=67.071pt shadow=0pt 0pt 7.071pt 7.071pt |  | stroke=none border=none shadow=visible shadow=#808080 7.071pt 7.071pt margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a shape with a line and a shadow ->  | x=150pt y=12pt width=120pt height=60pt shadow=0pt 0pt 7.071pt 7.004pt | stroke=solid stroke-width=3pt shadow=visible margin-left=9pt margin-top=0pt margin-right=8.933pt margin-bottom=0pt
        a shape with a soft shadow ->  | x=150pt y=12pt width=120pt height=60pt shadow=4pt 8pt 12pt 8pt | stroke=none shadow=visible margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a picture with a line -> x=150pt y=12pt width=120pt height=60pt |  | stroke=solid stroke-width=3pt shadow=hidden margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a picture with a line and a shadow -> x=150pt y=12pt width=120pt height=60pt shadow=0pt 0pt 7.071pt 7.071pt |  | stroke=solid stroke-width=3pt shadow=visible margin-left=0pt margin-top=0pt margin-right=0pt margin-bottom=0pt
        a picture with a line at the right -> x=358.9pt y=10pt width=120pt height=60pt |  | stroke=solid stroke-width=3pt shadow=hidden margin-left=0pt margin-top=0pt margin-right=3pt margin-bottom=0pt
        a picture with a line in the line -> width=120pt height=60pt |  | stroke=solid stroke-width=3pt shadow=hidden margin-left=3pt margin-top=3pt margin-right=3pt margin-bottom=3pt
        a picture with a line at the right of an older document -> x=358.9pt y=13pt width=120pt height=60pt |  | stroke=solid stroke-width=3pt shadow=hidden margin-left=0pt margin-top=0pt margin-right=3pt margin-bottom=0pt
        a paragraph that begins a page by a break of its own, mode 14 ->  | break-before=page margin-top=20pt br=first
        a paragraph that begins a page by a break that ends the one before, mode 14 ->  | break-before=page margin-top=0pt before=400 br=last
        a paragraph that begins a page by a break before it, mode 14 ->  | break-before=page margin-top=20pt
        a paragraph that begins a page by a section before it, mode 14 -> master-page-name=Standard | margin-top=20pt
        a paragraph that begins a page by an empty end of a section before it, mode 14 -> master-page-name=Standard | margin-top=23pt before=400
        a paragraph that begins a page by a break of its own, mode 15 -> master-page-name=Standard | break-before=page margin-top=20pt br=first
        a paragraph that begins a page by a break that ends the one before, mode 15 ->  | break-before=page margin-top=0pt before=400 br=last
        a paragraph that begins a page by a break before it, mode 15 ->  | break-before=page margin-top=0pt before=400
        a paragraph that begins a page by a section before it, mode 15 -> master-page-name=Standard | margin-top=20pt
        a paragraph that begins a page by an empty end of a section before it, mode 15 -> master-page-name=Standard | margin-top=23pt before=400
        a break of its own behind a first page ->  | break-before=page margin-top=20pt
        a field that names a style as Word shows it -> ref-name=my title ==old | ==aa; ==oldbb
        letters over lines in a list -> lines=3 length=1 line=828 sz=108 position=-9
        fonts by several names -> name=Times New Roman font-family='Times New Roman' font-family-generic=roman font-pitch=variable unlisted=1; name=Nowhere font-family=Nowhere, Nobody, Arial font-family-generic=swiss font-pitch=variable; name=Unsaid font-family=Unsaid; name=Missing font-family=Missing font-family-generic=roman font-pitch=variable
        lines at least nothing high -> none
        an index in columns -> name=Alphabetical Index1 | ==zz; ==; ==aa, 1; ==bb, 2; ==cc, 3; ==yy
        words of the cell aa ->  | padding-left=10pt padding-top=5pt padding-right=2pt padding-bottom=3pt textarea-vertical-align=top | font-independent-line-spacing=true
        words of the cell bb ->  | padding-left=7.2pt padding-top=3.6pt padding-right=7.2pt padding-bottom=3.6pt textarea-vertical-align=middle | font-independent-line-spacing=true
        words of the cell cc ->  | padding-left=7.2pt padding-top=3.6pt padding-right=7.2pt padding-bottom=3.6pt textarea-vertical-align=bottom | font-independent-line-spacing=true
        words of the cell dd -> rotation-angle=90 | padding-left=3pt padding-top=10pt padding-right=5pt padding-bottom=2pt textarea-vertical-align=top textarea-horizontal-align=left | font-independent-line-spacing=true
        words of the cell ee -> rotation-angle=270 | padding-left=3.6pt padding-top=7.2pt padding-right=3.6pt padding-bottom=7.2pt textarea-vertical-align=middle textarea-horizontal-align=center | font-independent-line-spacing=true
        words of the cell ff -> rotation-angle=90 | padding-left=3.6pt padding-top=7.2pt padding-right=3.6pt padding-bottom=7.2pt textarea-vertical-align=bottom textarea-horizontal-align=right | font-independent-line-spacing=true
        dates and times -> data-style-name=N1 type=datetime1; data-style-name=N2 type=datetime2; data-style-name=N3 type=datetime3; data-style-name=N3 type=datetime4; data-style-name=N4 type=datetime5; data-style-name=N3 type=datetime6; data-style-name=N4 type=datetime7; data-style-name=N1 type=datetime8; data-style-name=N1 type=datetime9; data-style-name=MN1 type=datetimeFigureOut | data-style-name=N5 type=datetime10; data-style-name=N6 type=datetime11; data-style-name=N7 type=datetime12; data-style-name=N8 type=datetime13
        forms of dates -> day+.month+.year+; day-of-week+, day. month+* year+; day. month+* year+; day. month* year+ | hours:minutes; hours:minutes:seconds; hours:minutesam-pm; hours:minutes:secondsam-pm
        full-width numbers -> num-format=１, ２, ３, ...
        full-width numbers with a period -> num-format=１, ２, ３, ... num-suffix=．
        text that has shrunk -> shrink-to-fit=true | lnSpcReduction=20000 | spcBef=50% spcAft=20% margin-top=10.8pt margin-bottom=4.32pt
        text that may shrink but has not -> shrink-to-fit=false | normAutofit=1 | spcBef=50% spcAft=20% margin-top=10.8pt margin-bottom=4.32pt
        text that may shrink and need not -> shrink-to-fit=true |  | spcBef=50% spcAft=20% margin-top=10.8pt margin-bottom=4.32pt
        """;
}
