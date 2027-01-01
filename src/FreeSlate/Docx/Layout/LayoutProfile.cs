namespace FreeSlate.Docx.Layout;

/// <summary>
/// How Word lays the document out by its compatibility settings (catalog: settings.compatibility): the compatibility
/// mode (w:compatSetting compatibilityMode; Word 2013 and later lay out in mode 15, earlier versions in theirs) and the
/// layout options of w:compat, read once and named by what they change. The places that follow a switch say how it
/// was measured.
/// </summary>
/// <param name="mode">The compatibility mode to lay out in, the document's (see <see cref="DocumentContext.CompatibilityMode"/>).</param>
public sealed class LayoutProfile(DocumentContext context, int mode)
{
    /// <summary>
    /// The words a text says how it was made for with where it comes from an OpenDocument file of a program but Word (a
    /// w:compatSetting of the name openDocument, which Word passes over); null for the documents of Word. Such texts go by the
    /// rules their authors saw, measured with LibreOffice, where these differ from Word's.
    /// </summary>
    readonly string[]? openDocument = context.CompatSetting("openDocument")?.Split('.');

    /// <summary>Whether the text comes from an OpenDocument file of a program but Word (see <see cref="Odf.OdfWords"/>).</summary>
    public bool OpenDocument => openDocument != null;

    /// <summary>
    /// Whether the extra of a paragraph's first line stands above it, the wider of it and the extra of the line before counting, as
    /// the programs did it first; else a line's extra stands below it alone.
    /// </summary>
    public bool FormerLineSpacing => Says("former");

    /// <summary>
    /// Whether text goes around the drawings of its own paragraph and of those before it only, as the programs did it first; else the
    /// lines of earlier paragraphs too go around a drawing that reaches up to them.
    /// </summary>
    public bool FormerWrapping => Says("formerWrap");

    /// <summary>
    /// Whether tabs and spaces leave the height of their line to what else stands in it, as OpenDocument texts say that go by Word's rules
    /// there (IgnoreTabsAndBlanksForLineCalculation); else a large one makes the line as high as a letter of its size.
    /// </summary>
    public bool PassesBlanks => Says("passBlanks");

    /// <summary>
    /// Whether hidden letters, breaks and tabs make their line as high as they were if they showed, as OpenDocument texts have it that do
    /// not say otherwise (IgnoreHiddenCharsForLineCalculation).
    /// </summary>
    public bool CountsHidden => Says("hiddenCounts");

    /// <summary>
    /// Whether the first line of a paragraph keeps its height where the spacing is less than single, the lines after it giving way
    /// above their letters; else every line gives way, its baseline at 80 % of its height.
    /// </summary>
    public bool FirstLinesStayWhole => Says("wholeFirst");

    /// <summary>
    /// Whether the text is laid out on the raster of a printer of 600 dots an inch, its letters as large as whole dots make them.
    /// </summary>
    public bool Coarse => Says("coarse");

    /// <summary>How large the small capitals of OpenDocument texts are, as a share of the text's size.</summary>
    public double SmallCapsShare => Says("smallCaps66") ? 0.66 : 0.8;

    /// <summary>
    /// Whether the tab stops at equal distances count from the paragraph's left indent rather than from the edge of the text (see
    /// <see cref="ParagraphFormat.StopsFrom"/>).
    /// </summary>
    public bool StopsFromIndent => Says("stopsFromIndent");

    /// <summary>
    /// Whether a table cell leaves out the space after its last paragraph, and the extra of its last line (measured with LibreOffice:
    /// OpenDocument texts say so for either, the older ones by saying nothing).
    /// </summary>
    public bool CellsDropSpaceAfter => Says("cellsDropSpace");
    public bool CellsDropLineExtra => Says("cellsDropExtra") || CellsDropSpaceAfter;

    /// <summary>Whether no cell begins with the space before its first paragraph, nor the rest of one that a page's end cut.</summary>
    public bool CellsBeginBare => Says("cellsBeginBare");

    /// <summary>Whether what stands above a paragraph falls away at the top of the page it begins by its own wish.</summary>
    public bool BreaksDrop => Says("breaksDrop");

    /// <summary>Whether drawings placed from their paragraph count from the end of the one before, above what that one has below it.</summary>
    public bool DrawingsFromBefore => Says("fromBefore");

    /// <summary>Whether a row of a table is kept with the next one where its first paragraph is.</summary>
    public bool RowsKeep => !OpenDocument || Says("rowsKeep");

    /// <summary>
    /// Whether letters over several lines reach down to the last line's baseline with all of their ink, what of it lies below their own baseline
    /// too, or stand on it (measured with LibreOffice, a text's DropCapPunctuation).
    /// </summary>
    public bool CapitalsReach => Says("capitalsReach");

    /// <summary>
    /// Whether how a label is aligned means the sides of the page, also in paragraphs from right to left (measured with LibreOffice, a text's
    /// ListLabelAlignmentIgnoresDirection, which its files before 26.8 do not say).
    /// </summary>
    public bool LabelsKeepSides => Says("labelsKeepSides");

    /// <summary>
    /// Whether the lines of table cells are as high as their letters where the page has a text grid; the first of each paragraph stands on it all the same
    /// (measured with LibreOffice, a text's AdjustTableLineHeightsToGridHeight).
    /// </summary>
    public bool CellsOffGrid => Says("cellsOffGrid");

    /// <summary>Whether a first line that goes below a drawing has its paragraph's space before there once more.</summary>
    public bool PushedKeepsSpace => Says("pushedKeeps");

    /// <summary>Whether drawings stand on pages by their numbers rather than at paragraphs.</summary>
    public bool PagedDrawings => Says("paged");

    bool Says(string word) => openDocument?.Contains(word) == true;

    // Paragraph spacing and line heights.

    /// <summary>
    /// Whether paragraphs add their spaces after and before (w:doNotUseHTMLParagraphAutoSpacing) rather than overlap
    /// them (see <see cref="DocumentContext.Between"/>).
    /// </summary>
    public bool AddsSpacing { get; } = context.Compat("doNotUseHTMLParagraphAutoSpacing");

    /// <summary>
    /// Whether exact line heights put the text at their top instead of centering it: w:noExtraLineSpacing (measured
    /// with docx/local/c2-exact* and c3-exact, in every mode).
    /// </summary>
    public bool ExactFromTop { get; } = context.Compat("noExtraLineSpacing");

    /// <summary>
    /// Whether raised and lowered text (w:position) stays out of the line height: w:noSpaceRaiseLower, which Word
    /// follows before Word 2013 only (catalog: settings.compatibility, measured with docx/local/c2-legacy*: text 6 pt
    /// up and down in modes 11 to 14).
    /// </summary>
    public bool NoSpaceRaiseLower { get; } = mode < 15 && context.Compat("noSpaceRaiseLower");

    /// <summary>
    /// How the document takes line heights from fonts (w:noLeading, w:suppressTopSpacingWP; before Word 2013 only, and in OpenDocument
    /// texts whose settings leave the fonts' external leading out).
    /// </summary>
    public LineHeights LineHeights { get; } = context.CompatSetting("openDocument")?.Split('.') is { } rules
        ? rules.Contains("coarse") ? rules.Contains("noLeading") ? LineHeights.OpenCoarseNoLeading : LineHeights.OpenCoarse : rules.Contains("noLeading") ? LineHeights.OpenNoLeading : LineHeights.Open
        : mode >= 15 ? LineHeights.Word
        : context.Compat("suppressTopSpacingWP") ? LineHeights.WordPerfect
        : context.Compat("noLeading") ? LineHeights.NoLeading : LineHeights.Word;

    /// <summary>
    /// Whether the first line on a page loses room above its text where its line height is exact or at least:
    /// w:suppressTopSpacing (see Paginator.TopTrim).
    /// </summary>
    public bool SuppressTopSpacing { get; } = context.Compat("suppressTopSpacing");

    /// <summary>
    /// Whether the first line on a page, at least as high as its rule says or on the document grid, has its natural
    /// ascent above its baseline: w:suppressSpacingAtTopOfPage, before Word 2013 only (see Paginator.TopTrim).
    /// </summary>
    public bool SuppressSpacingAtTop { get; } = mode < 15 && context.Compat("suppressSpacingAtTopOfPage");

    /// <summary>
    /// Whether a paragraph after a page break keeps what its space before has beyond the space after of the paragraph
    /// before it: before Word 2013 (see Paginator.Place).
    /// </summary>
    public bool PageBreakKeepsSpaceBefore { get; } = mode < 15;

    /// <summary>
    /// Whether the space after the paragraph that ends a section of columns is shared out among them where the
    /// paragraph has text: before Word 2013.
    /// </summary>
    public bool SharesSectionEndSpace { get; } = mode < 15;

    /// <summary>
    /// Whether lines in table cells keep the document grid's line pitch: w:adjustLineHeightInTable (see
    /// TableLayout.Layout).
    /// </summary>
    public bool AdjustsLineHeightInTables { get; } = context.Compat("adjustLineHeightInTable");

    /// <summary>
    /// Whether contextual spacing drops the space between paragraphs of one style in table cells too: from Word 2013 on
    /// always, before unless w:allowSpaceOfSameStyleInTable.
    /// </summary>
    public bool ContextualSpacingInCells { get; } = !(mode < 15 && context.Compat("allowSpaceOfSameStyleInTable"));

    // Characters.

    /// <summary>
    /// Whether a backslash in Japanese text (w:lang w:eastAsia ja) shows as a yen sign, unless its font is an East Asian
    /// one: w:doNotLeaveBackslashAlone (measured with docx/local/c2-backslash and c3-yen: Arial, Times New Roman and
    /// Courier New change, MS Mincho, MS Gothic, Yu Gothic, Meiryo, SimSun and Malgun Gothic keep the backslash).
    /// </summary>
    public bool YenBackslash { get; } = context.Compat("doNotLeaveBackslashAlone");

    /// <summary>
    /// Whether spaces beside spaces and East Asian characters take half an em and character units count a run's
    /// character spacing twice (w:balanceSingleByteDoubleByteWidth, see ParagraphLayout.Balance).
    /// </summary>
    public bool BalanceSpaces { get; } = context.Compat("balanceSingleByteDoubleByteWidth");

    /// <summary>Whether small capitals take Word for the Macintosh's sizes: w:mwSmallCaps, before Word 2013 only (see RunStyles.MacSmallCapsSize).</summary>
    public bool MacSmallCaps { get; } = mode < 15 && context.Compat("mwSmallCaps");

    /// <summary>
    /// Whether runs kern by the fonts' GPOS tables, with OpenType features, rather than their kern tables: from Word
    /// 2013 on unless w:compatSetting enableOpenTypeFeatures says no (measured: as in the OpenDocument texts Word opens),
    /// in Word 2010's mode where it says so (see RunStyles.Create).
    /// </summary>
    public bool OpenTypeKerning { get; } = mode >= 14 && (context.CompatSetting("enableOpenTypeFeatures") ?? (mode >= 15 ? "1" : "0")) is "1" or "true" or "on";

    /// <summary>
    /// Whether runs take no OpenType features (ligatures, alternates, number forms, stylistic sets): before Word 2010
    /// (see WordFonts.Features).
    /// </summary>
    public bool NoOpenTypeFeatures { get; } = mode < 14;

    /// <summary>Whether a line may end at a space with no-break spaces beside it: before Word 2010 (measured in modes 12, 14 and 15).</summary>
    public bool BreaksBesideNoBreakSpaces { get; } = mode < 14;

    // Lines.

    /// <summary>
    /// Whether ideographic spaces (U+3000) at a line's end trail it as spaces do, hanging past the edge: before Word 2013
    /// (measured with docx/local/isp-both-12: "tttest（" justified to the margin, twelve ideographic spaces past it,
    /// "）" on the next line; docx/external/libreoffice/extras-uiwriter/tdf128375).
    /// </summary>
    public bool IdeographicTrails { get; } = mode < 15;

    /// <summary>Whether a line may break after a hyphen (U+2010) as after a hyphen-minus: from Word 2013 on.</summary>
    public bool BreaksAfterHyphen { get; } = mode >= 15;

    /// <summary>
    /// Whether punctuation that may not begin a line hangs past its end in paragraphs of any alignment, also where their
    /// runs have an East Asian language without East Asian text: before Word 2013; from then on in justified
    /// paragraphs with East Asian text.
    /// </summary>
    public bool PunctuationHangsAnywhere { get; } = mode < 15;

    /// <summary>
    /// Whether the part of a hyphenated word needs room for the wider of the hyphen and the letter after the break, not
    /// the hyphen alone: before Word 2013.
    /// </summary>
    public bool HyphenTakesNextLetter { get; } = mode < 15;

    /// <summary>
    /// Whether lines hyphenate only where they would end further than 0.25 in from their end, whatever
    /// w:hyphenationZone says: from Word 2013 on; OpenDocument texts say how far themselves.
    /// </summary>
    public bool FixedHyphenationZone { get; } = mode >= 15 && context.CompatSetting("openDocument") == null;

    /// <summary>
    /// Whether justified lines squeeze their spaces to take a word, or a word's hyphenated part, that does not quite
    /// fit: from Word 2013 on; in OpenDocument texts where they say so (measured with LibreOffice).
    /// </summary>
    public bool SqueezesJustifiedLines { get; } = mode >= 15 && context.CompatSetting("openDocument")?.Split('.').Contains("shrink") != false;

    /// <summary>
    /// Whether punctuation compression squeezes each mark by no more than 32 times what each gap of the line would
    /// stretch, from Word 2013 on, rather than by half a mark in all (see ParagraphLayout.CompressesPunctuation).
    /// </summary>
    public bool CompressionByGaps { get; } = mode >= 15;

    /// <summary>
    /// What a space takes beyond the other characters of a line spread between all of them, in its own width: 0.6
    /// before Word 2013, 0.45 from then on (see ParagraphLayout.Align).
    /// </summary>
    public double DistributedSpaceShare { get; } = mode < 15 ? 0.6 : 0.45;

    /// <summary>
    /// Whether justification fills the spaces' extras first, then the boundaries', the rest going to every gap alike:
    /// from Word 2013 on; before, extras the line has no room for go (see ParagraphLayout.Distribute).
    /// </summary>
    public bool PhasedDistribution { get; } = mode >= 15;

    /// <summary>
    /// Whether justified lines that end with a manual line break are stretched: unless w:doNotExpandShiftReturn (catalog:
    /// settings.compatibility, measured with docx/local/compat15-*).
    /// </summary>
    public bool ExpandsLineBreaks { get; } = !context.Compat("doNotExpandShiftReturn");

    /// <summary>
    /// Whether the tab after a list number passes the hanging indent for a custom stop after it: w:doNotUseIndentAsNumberingTabStop, before
    /// Word 2013 only (see ParagraphLayout.TabStop); in OpenDocument texts unless they say otherwise.
    /// </summary>
    public bool NumberTabSkipsIndent => OpenDocument ? Says("skipIndent") : mode < 15 && context.Compat("doNotUseIndentAsNumberingTabStop");

    /// <summary>
    /// Whether a custom tab stop past the right indent holds past the column's edge too, the line then reaching 22 in:
    /// before Word 2013; from then on up to the edge, the line not breaking next to tabs past the indent. OpenDocument texts say it
    /// (TabOverMargin).
    /// </summary>
    public bool TabStopsPastEdge => OpenDocument ? Says("tabsPast") : mode < 15;

    /// <summary>
    /// Whether an OpenDocument text says that a left tab stop past the right indent holds up to the text's edge and any other one where it
    /// is, as from Word 2013 on (TabOverSpacing); else what a stop past the indent aligns ends at the indent.
    /// </summary>
    public bool TabStopsReachEdge => Says("tabsReach");

    /// <summary>
    /// Whether a tab to a left stop at or past the text's edge fills its line in an OpenDocument text, what follows it going on in the next
    /// line (TabOverflow); else the tab goes to the next line with it.
    /// </summary>
    public bool TabsFillLines => Says("tabsFill");

    /// <summary>
    /// Whether the empty paragraph a cell of an OpenDocument text ends with behind a table within it is as high as any other
    /// (CollapseEmptyCellPara), unless it is only there because Word needs one; else it takes no room, as in Word.
    /// </summary>
    public bool KeepsCellEnds => Says("cellsKeepEnds");

    /// <summary>
    /// Whether the labels of lists in an OpenDocument text stay on one line, however long they are (UnbreakableNumberings); else they go on in
    /// the next line where their own ends.
    /// </summary>
    public bool LabelsWhole => Says("labelsWhole");

    /// <summary>
    /// Whether spaces at the end of a paragraph or before a line break count where lines are centered or right aligned: in OpenDocument
    /// texts that do not say MsWordCompTrailingBlanks.
    /// </summary>
    public bool CountsTrailingSpaces => OpenDocument && !Says("blanksHang");

    /// <summary>
    /// Whether a first line indented or hanging beside a drop cap moves by the cap's whole room, its tab stop with it:
    /// before Word 2013; from then on hanging lines start at the room, indented ones that far past it.
    /// </summary>
    public bool DropCapShiftsFirstLine { get; } = mode < 15;

    /// <summary>
    /// Whether the room beside floating objects counts its parts by their width before the indent, those beside objects
    /// wrapped along their polygons taking text from 9 pt: before Word 2013; from then on by their width after it, from
    /// 18 pt, the first where the line's first word fits (see ParagraphLayout.MinimumSegment).
    /// </summary>
    public bool WrapRoomBeforeIndent { get; } = mode < 15;

    /// <summary>
    /// Whether a line taller than the height it was placed for keeps clear of the objects beside the rest of it too,
    /// laid out again with its own height: from Word 2013 on.
    /// </summary>
    public bool TallLinesClearObjects { get; } = mode >= 15;

    /// <summary>
    /// Whether a floating drawing reaches into a line only where it reaches the line's text, not into what more than single
    /// spacing adds below it: from Word 2013 on (see Paginator.Room).
    /// </summary>
    public bool DrawingsReachText { get; } = mode >= 15;

    /// <summary>
    /// Whether the text of a turned cell aligned to its middle or its bottom moves across it by the room its margins leave too (see
    /// TableLayout), not by the room its lines leave alone: from Word 2013 on.
    /// </summary>
    public bool TurnedAlignWithinMargins { get; } = mode >= 15;

    /// <summary>
    /// Whether the paragraph mark goes to a line of its own after an object in a field that is wider than the line:
    /// before Word 2013.
    /// </summary>
    public bool MarkWrapsAfterWideFields { get; } = mode < 15;

    /// <summary>
    /// Whether a horizontal rule without the paragraph mark on its line stands in a line only 2.52 pt higher and lower
    /// than itself, whatever the spacing: before Word 2013; from then on in one as high as the mark's (Vml.Rule).
    /// </summary>
    public bool RulesSizeTheirLines { get; } = mode < 15;

    /// <summary>
    /// Whether a line of drawings without the paragraph mark is as high as they are, without spacing's extra, one a
    /// line break ends having the break's font: before Word 2013; from then on the mark's.
    /// </summary>
    public bool DrawingLinesWithoutMark { get; } = mode < 15;

    /// <summary>
    /// Whether text snaps to the cells of a character grid (w:docGrid linesAndChars or snapToChars): before Word 2013
    /// (see ParagraphLayout.SnapCell).
    /// </summary>
    public bool CharacterGridCells { get; } = mode < 15;

    // Pages, columns and notes.

    /// <summary>
    /// Whether the paragraph mark after a page break that ends its paragraph goes to the next page, an empty line
    /// there: w:splitPgBreakAndParaMark, before Word 2013 only (measured with docx/local/compat12-* and c2-legacy*).
    /// </summary>
    public bool SplitPageBreak { get; } = mode < 15 && context.Compat("splitPgBreakAndParaMark");

    /// <summary>
    /// Whether a page break in the paragraph that ends a section goes unseen where the next section goes on on the same
    /// page: before Word 2013, unless w:splitPgBreakAndParaMark (see Paginator.BreakUnseen).
    /// </summary>
    public bool ContinuousSectionsHidePageBreaks { get; } = mode < 15 && !context.Compat("splitPgBreakAndParaMark");

    /// <summary>
    /// Whether a continuous section break balances the columns above it: from Word 2013 on always, before unless
    /// w:noColumnBalance.
    /// </summary>
    public bool BalancesColumns { get; } = !(mode < 15 && context.Compat("noColumnBalance"));

    /// <summary>
    /// Whether a column break leaves the columns of its section on the page as they are: neither the text before it nor the text after
    /// it is shared out, and the next section begins below the longest column (measured in sections of two and three columns; mode 14
    /// balances them all the same, docx/local/hbu-14-*).
    /// </summary>
    public bool BreaksKeepColumns { get; } = mode >= 15;

    /// <summary>
    /// Whether balancing the columns of a section that begins at the page's top breaks a paragraph where it must
    /// where the rules of page breaks find no place for a column's end, as at the top of a page: before Word 2013
    /// (see Paginator.BalanceBreaksHere).
    /// </summary>
    public bool BalanceBreaksAtPageTop { get; } = mode < 15;

    /// <summary>
    /// Whether a line that ends with a hyphen goes on with the line after it rather than end a column (measured with
    /// docx/local/hyph-d): from Word 2013 on, unless the document allows hyphens at the bottom
    /// (w:compatSetting allowHyphenationAtTrackBottom; docx/external/libreoffice/extras-ooxmlexport/
    /// tdf160518_allowHyphenationAtTrackBottom: "at-" ends page 1; tdf160518_useWord2013TrackBottomHyphenation moves
    /// the line, as without the setting; powertools/HC048-Excerpt: in mode 14 "termi-" ends a page). With
    /// useWord2013TrackBottomHyphenation 0 the line breaks anew instead (<see cref="HyphenBreaksAnew"/>). Paragraphs of
    /// OpenDocument texts say it themselves (<see cref="ParagraphFormat.HyphenKeep"/>).
    /// </summary>
    public bool HyphenMoves { get; } = mode >= 15 && context.CompatSetting("openDocument") == null && context.CompatSetting("allowHyphenationAtTrackBottom") is not ("1" or "true")
        && context.CompatSetting("useWord2013TrackBottomHyphenation") is not ("0" or "false");

    /// <summary>
    /// Whether a column's last line that would end with an automatic hyphen breaks anew before that word, from Word 2016
    /// on (w:compatSetting useWord2013TrackBottomHyphenation 0, mode 15, unless allowHyphenationAtTrackBottom;
    /// LibreOffice's extras-ooxmlexport/tdf165354: page 1 ends "except that it has an" and "atmosphere" begins page 2,
    /// where "an at-" would have fitted).
    /// </summary>
    public bool HyphenBreaksAnew { get; } = mode >= 15 && context.CompatSetting("openDocument") == null && context.CompatSetting("allowHyphenationAtTrackBottom") is not ("1" or "true")
        && context.CompatSetting("useWord2013TrackBottomHyphenation") is "0" or "false";

    /// <summary>
    /// Whether a page's last line above the notes needs room for its paragraph's space after and its own extra spacing too: from Word 2013 on. OpenDocument
    /// texts of other programs leave both out there as at a page's end (measured with LibreOffice: lines of 200 % above the note they refer to).
    /// </summary>
    public bool NotesNeedSpaceAfter { get; } = mode >= 15 && context.CompatSetting("openDocument") == null;

    /// <summary>
    /// Whether footnotes beneath the text (w:pos beneathText) stand above the endnotes on a page they share: before Word
    /// 2013; from then on below them.
    /// </summary>
    public bool FootnotesAboveEndnotes { get; } = mode < 15;

    /// <summary>
    /// Whether the footnotes' continuation notice takes its room below the last note of every page with notes, where
    /// the settings list it: before Word 2013 (see Paginator.SeparatorHeight).
    /// </summary>
    public bool CountsContinuationNotice { get; } = mode < 15;

    /// <summary>
    /// Whether notes that go on from the page before stand under the continuation separator, as before Word 2013; from then on under the
    /// separator of any others (see Paginator.PlaceNotes), but in OpenDocument texts that have words for it.
    /// </summary>
    public bool ContinuesUnderOwnSeparator { get; } = mode < 15 || context.CompatSetting("openDocument")?.Split('.').Contains("backward") == true;

    // Tables.

    /// <summary>
    /// Whether tables of the text have their first cell's text at their indent and their percentage width with their
    /// cells' margins: before Word 2013 (see TableLayout.Legacy).
    /// </summary>
    public bool TablesIndentedByText { get; } = mode < 15;

    /// <summary>
    /// Whether a floating table's horizontal position places its cells' text, the table out by its insets, and counts
    /// its indent (w:tblInd): before Word 2013 (see Paginator.PlaceFloatingTable).
    /// </summary>
    public bool FloatingTablesByText { get; } = mode < 15;

    /// <summary>
    /// Whether a table anchored to the page or the margin breaks where it would at the paragraph after it, as many
    /// lines down: before Word 2013; from then on at the bottom margin, its first row past it where it begins a page
    /// without text before it, else on the next page.
    /// </summary>
    public bool PageTablesBreakAsText { get; } = mode < 15;

    /// <summary>Whether floating tables stay whole where they stand: w:doNotBreakWrappedTables.</summary>
    public bool KeepsWrappedTablesWhole { get; } = context.Compat("doNotBreakWrappedTables");

    /// <summary>
    /// Whether the text after a floating table that breaks over pages goes on beside and below its first part, each
    /// further part at the top of the next page: w:compatSetting allowTextAfterFloatingTableBreak, from Word 2013 on
    /// (see Paginator.PlaceFloatingTable).
    /// </summary>
    public bool TextAfterFloatingTableBreak { get; } = mode >= 15 && context.CompatSetting("allowTextAfterFloatingTableBreak") is "1" or "true" or "on";

    /// <summary>
    /// Whether a table goes below every floating object and frame it would overlap, whatever their wrapping, also those
    /// anchored after it on the page: from Word 2013 on; before only below those kept free above and below and those
    /// that leave it less than half its width right of them (see Paginator.BelowFloats).
    /// </summary>
    public bool TablesBelowAllFloats { get; } = mode >= 15;

    /// <summary>
    /// Whether header rows with room for no row below them go on with the table to the next page: from Word 2013 on;
    /// before they stay and repeat there.
    /// </summary>
    public bool HeaderRowsGoOn { get; } = mode >= 15;

    /// <summary>Whether widow control and keeping with the next paragraph hold where rows split: from Word 2013 on.</summary>
    public bool SplitRowsKeepLines { get; } = mode >= 15;

    /// <summary>
    /// Whether a paragraph whose drawing that text goes around would reach past a row's cut goes on with it: from Word
    /// 2013 on (see RowBox.AnchorsReach).
    /// </summary>
    public bool AnchorsReachPastCut { get; } = mode >= 15;

    // Frames and drawings.

    /// <summary>
    /// Whether a text frame, or a floating table, without a vertical position stands at its paragraph whatever its
    /// anchor: before Word 2013 (see Paginator.VerticalAnchor).
    /// </summary>
    public bool UnplacedFramesAtParagraph { get; } = mode < 15;

    /// <summary>
    /// Whether a frame's inline shapes are drawn at its left edge, as far below the page's top as the frame stands
    /// below where its paragraph would stand: before Word 2013 (see PlacedLine.InlineOrigin).
    /// </summary>
    public bool FrameShapesAtFrameEdge { get; } = mode < 15;

    /// <summary>
    /// Whether a paragraph whose floating table reaches beside its first line has that line below the page frames over
    /// the column's edges it meets: before Word 2013.
    /// </summary>
    public bool FramesLowerTableParagraphs { get; } = mode < 15;

    /// <summary>
    /// Whether a paragraph's space after counts against the floating table it stands with and the drawings wrapped top
    /// and bottom below it, the paragraph going below them where it reaches them: before Word 2013.
    /// </summary>
    public bool SpaceAfterMeetsFloats { get; } = mode < 15;

    /// <summary>
    /// Whether text goes right of an object whose wrapText "left" leaves no room left of it: before Word 2013 (see
    /// Paginator.Exclusion.OtherSide).
    /// </summary>
    public bool WrapsLeftOnOtherSide { get; } = mode < 15;

    /// <summary>
    /// Whether the room beside a text frame takes text only where it is an inch wide: before Word 2013 (see
    /// Paginator.FrameRoom).
    /// </summary>
    public bool FrameRoomFromInch { get; } = mode < 15;

    /// <summary>
    /// Whether low kashida justification stretches lines of left-to-right text that is kerned or takes ligatures, as
    /// justified ones: from Word 2013 on; before, it leaves them as they broke, as medium and high kashida justification
    /// always do (see ParagraphLayout.Align).
    /// </summary>
    public bool LowKashidaStretchesShaped { get; } = mode >= 15;

    /// <summary>
    /// Whether a floating table that may not overlap others moves up off a drawing of the header or footer that its part
    /// on a page reaches: from Word 2013 on (see Paginator.PlaceFloatingTable).
    /// </summary>
    public bool FloatingTablesClearStoryDrawings { get; } = mode >= 15;

    /// <summary>
    /// Whether a floating drawing in a table cell of layoutInCell 0 stands outside the cell, from the column: before
    /// Word 2013; from then on every one is laid out in its cell (see TableLayout.InCell).
    /// </summary>
    public bool HonorsLayoutInCell { get; } = mode < 15;

    /// <summary>Whether a paragraph that ends a section counts as empty with hidden text or a field's codes in it: before Word 2013 (see Paginator.HoldsNothing).</summary>
    public bool SectionEndsPassHidden { get; } = mode < 15;

    /// <summary>
    /// Whether a row grows down to the effect extent and the distance below a drawing in a cell that text goes around: from Word 2013 on;
    /// before only to the drawing's own bottom (measured with 4 pt of extent and 1.5 and 5 pt of distance below a picture in modes 12, 14 and 15).
    /// </summary>
    public bool RowsHoldDrawingMargins { get; } = mode >= 15;

    /// <summary>
    /// Whether floating drawings take their places as before Word 2013: alignments in the column count from the
    /// paragraph's indents, an aligned drawing placed down by an offset standing its effect extent lower; one aligned
    /// left or right on the page stands in the margin beside the text; a VML shape aligned one way and placed by an
    /// offset the other moves on by its line's reach; one that text goes around, placed from its paragraph or line,
    /// stays on the page down too (see Paginator.Anchored).
    /// </summary>
    public bool AnchorsAsWord2010 { get; } = mode < 15;

    /// <summary>
    /// Whether a drawing that may not overlap another and moves with its paragraph first goes its own height down:
    /// before Word 2013 (see Paginator.Clear).
    /// </summary>
    public bool OverlapStepsDown { get; } = mode < 15;

    /// <summary>
    /// Whether a drawing that text goes around, placed from its paragraph or line, stays between the margins: from Word
    /// 2013 on (see Paginator.Unpinned).
    /// </summary>
    public bool KeepsDrawingsInMargins { get; } = mode >= 15;

    /// <summary>
    /// Whether a cell cuts the drawings in it that text goes around at its edges: from Word 2013 on.
    /// </summary>
    public bool CellsCutWrappedDrawings { get; } = mode >= 15;

    /// <summary>
    /// Shapes and groups in the text of a table's cell that reach past its right line begin as far further left, at its left line at most
    /// (measured with shapes 78 to 150 pt wide in cells of 100 pt with margins of 20 pt, in modes 12 and 14; in mode 15 they are cut there).
    /// </summary>
    public bool CellsMoveShapesIn { get; } = mode < 15;

    /// <summary>
    /// Whether an object that wraps text and moves with its paragraph, held up by the bottom margin, takes the
    /// paragraph to the next page where it then reaches above the bottom of its line: from Word 2013 on.
    /// </summary>
    public bool HeldDrawingsTakeParagraph { get; } = mode >= 15;

    /// <summary>
    /// Whether the drawings of a paragraph that moves on stand from where it ends up, not where it stood: from Word 2013
    /// on.
    /// </summary>
    public bool DrawingsFollowMovedParagraph { get; } = mode >= 15;

    /// <summary>
    /// Whether an object taller than the page's body, whatever its wrapping, leaves the paragraph's first line where it
    /// would stand without it and takes the lines after it below it: from Word 2013 on; before only one wrapped along
    /// its polygon.
    /// </summary>
    public bool TallDrawingsTakeLines { get; } = mode >= 15;

    /// <summary>
    /// Whether a drawing that text does not go around stands from its paragraph's first line and its own line where the
    /// paragraph's floating objects pushed them: before Word 2013.
    /// </summary>
    public bool PushedLinesMoveDrawings { get; } = mode < 15;

    /// <summary>
    /// Whether a drawing turned across its line swaps its box's sides: from Word 2010 on (see Drawings.Box). In OpenDocument texts of other programs
    /// it takes the bounds it has as it is turned (measured with LibreOffice).
    /// </summary>
    public bool TurnedDrawingsSwapSides => swapsSides && !OpenDocument;

    readonly bool swapsSides = mode >= 14;

    /// <summary>
    /// Whether an inline shape's or group's extent is drawn as far again right and down as its effect extents, the line
    /// keeping its room: Word 2007 and older (modes 11 and 12, and documents without a mode).
    /// </summary>
    public bool ShapesShiftedByEffects { get; } = mode <= 12;

    /// <summary>
    /// Whether turned lines in boxes stand on Word's device as before Word 2013: from the edge they start from, lines
    /// down the box stacking from its right edge (see PageRenderer.TurnedOnDots).
    /// </summary>
    public bool TurnedLinesAsWord2010 { get; } = mode < 15;

    /// <summary>Whether underlines go on under the spaces that end a line: w:ulTrailSpace.</summary>
    public bool UnderlinesTrailingSpaces { get; } = context.Compat("ulTrailSpace");
}
