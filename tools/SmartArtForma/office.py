"""How Office calls the definitions of the same meaning: macros and files ask for them by its ids, and by their places in its
lists. Only names, taken from what Excel tells of its lists (Application.SmartArtLayouts and the like)."""

LAYOUTS = """
    default AlternatingHexagons pList1 LinedList vList2 list1 hList1 SquareAccentList hList2 bList2 hList9 VerticalActionList IncreasingCircleProcess
    PieProcess hProcess7 lProcess2 pList2 hList7 PictureStrips vList4 AlternatingPictureBlocks vList3 PictureAccentList vList5 chevron2
    VerticalAccentList vList6 hList6 BlockDescendingList IconCircleLabelList hList3 process4 VerticalCurvedList pyramid2 target3 hierarchy3
    VerticalCircleList hierarchy4 process1 StepUpProcess StepDownProcess NumberedLinearArrowProcess process3 hProcess10 hProcess4 hProcess9
    IncreasingArrowsProcess hProcess3 hProcess6 BulletTimeline BulletTimelineInverted CircleAccentTimeline hProcess11 chevron1 hChevron3 lProcess3
    SubStepProcess PhasedProcess RandomtoResultProcess process2 vProcess5 lProcess1 CircleArrowProcess process5 bProcess3 bProcess4
    AscendingPictureAccentProcess arrow2 DescendingProcess bProcess2 equation1 equation2 funnel1 gear1 arrow6 arrow4 arrow5 arrow1 cycle2 cycle1
    cycle5 cycle6 cycle3 cycle7 cycle8 chart3 radial6 radial1 radial5 radial3 cycle4 RadialCluster orgChart1 NameandTitleOrganizationalChart
    HalfCircleOrganizationChart CirclePictureHierarchy hierarchy1 hierarchy6 HorizontalOrganizationChart HorizontalMultiLevelHierarchy hierarchy2
    hierarchy5 balance1 CircleRelationship HexagonCluster OpposingIdeas PlusandMinus ReverseList arrow3 pyramid4 target2 radial4 radial2 target1 venn1
    venn3 venn2 matrix3 matrix1 matrix2 pyramid1 pyramid3 AccentedPicture CircularPictureCallout SnapshotPictureList SpiralPicture CaptionedPictures
    BendingPictureCaption BendingPictureSemiTransparentText BendingPictureBlocks BendingPictureCaptionList TitledPictureBlocks PictureGrid
    PictureAccentBlocks AlternatingPictureCircles TitlePictureLineup PictureLineup FramedTextPicture BubblePictureList AlternatingCircleProcess
    NumberedDotsHorizontal NumberedDotsVertical SmallDotsHorizontal SmallDotsVertical MeetTheTeam MeetTheTeamCard MeetTheTeamCardVertical
    MeetTheTeamOval TextCardSideLineNumbered TextCardSideLineIcon TextCardSideLineQuote TextCardSideLineWideImage TextCardShortLine
    TextCardShortLineNumber TextCardShortLineQuote TextCardShortLineWide HorizontalActionList NumberedTitleCardList NumberedTitleList
""".split()
STYLES = "simple1 simple2 simple3 simple4 simple5 3d1 3d2 3d3 3d4 3d5 3d6 3d7 3d8 3d9".split()
COLORS = """
    accent0_1 accent0_2 accent0_3 colorful1 colorful2 colorful3 colorful4 colorful5 accent1_1 accent1_2 accent1_3 accent1_4 accent1_5 accent2_1
    accent2_2 accent2_3 accent2_4 accent2_5 accent3_1 accent3_2 accent3_3 accent3_4 accent3_5 accent4_1 accent4_2 accent4_3 accent4_4 accent4_5
    accent5_1 accent5_2 accent5_3 accent5_4 accent5_5 accent6_1 accent6_2 accent6_3 accent6_4 accent6_5
""".split()

# When they came, which the ids say; all others with Office 2007.
SINCE = {
    "2008": """
        AlternatingHexagons LinedList SquareAccentList IncreasingCircleProcess PictureStrips AlternatingPictureBlocks PictureAccentList VerticalAccentList
        VerticalCurvedList VerticalCircleList CircleAccentTimeline AscendingPictureAccentProcess RadialCluster NameandTitleOrganizationalChart
        HalfCircleOrganizationChart HorizontalMultiLevelHierarchy HexagonCluster AccentedPicture CircularPictureCallout CaptionedPictures
        BendingPictureCaption BendingPictureSemiTransparentText BendingPictureBlocks BendingPictureCaptionList TitledPictureBlocks PictureGrid
        PictureAccentBlocks AlternatingPictureCircles TitlePictureLineup PictureLineup BubblePictureList
    """.split(),
    "2009": """
        CircleArrowProcess CirclePictureHierarchy ReverseList
    """.split(),
    "2009/2": """
        3d8
    """.split(),
    "2009/3": """
        PieProcess BlockDescendingList StepUpProcess IncreasingArrowsProcess SubStepProcess PhasedProcess RandomtoResultProcess DescendingProcess
        HorizontalOrganizationChart CircleRelationship OpposingIdeas PlusandMinus SnapshotPictureList SpiralPicture FramedTextPicture
    """.split(),
    "2024": """
        VerticalActionList IconCircleLabelList NumberedLinearArrowProcess BulletTimeline BulletTimelineInverted AlternatingCircleProcess MeetTheTeam
        MeetTheTeamCard MeetTheTeamCardVertical MeetTheTeamOval HorizontalActionList NumberedTitleCardList NumberedTitleList
    """.split(),
    "2026": """
        NumberedDotsHorizontal NumberedDotsVertical SmallDotsHorizontal SmallDotsVertical TextCardSideLineNumbered TextCardSideLineIcon
        TextCardSideLineQuote TextCardSideLineWideImage TextCardShortLine TextCardShortLineNumber TextCardShortLineQuote TextCardShortLineWide
    """.split(),
}


def id_of(kind, key):
    """The id Office knows a definition by."""
    since = next((when for when, keys in SINCE.items() if key in keys), "2005/8")
    return f"urn:microsoft.com/office/officeart/{since}/{kind}/{key}"
