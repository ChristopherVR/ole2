/**
 * Layouts whose drawings were compared with those of PowerPoint.
 *
 * @module ppt/diagram/proven
 */

const OFFICE = 'urn:microsoft.com/office/officeart/';
/** Identifier of a layout. PowerPoint puts `#1` behind that of a newer one in the older file format. */
export const layoutId = (id: string): string => id.replace(/#\d{1,4}$/, '');
/**
 * Layouts for which all places, sizes and texts came out as in PowerPoint for all graphics that
 * were measured. Other built-in layouts differ somewhere, so that they are not drawn here.
 */
const PROVEN: Readonly<Record<string, string>> = {
	'2005/8/layout':
		'default|hProcess9|hProcess3|chevron1|hList1|radial6|cycle4|hierarchy3|StepDownProcess|pList1|vList2|list1|hList2|bList2|hList9|hProcess7|lProcess2|pList2|hList7|vList4|vList3|vList5|chevron2|vList6|hList6|hList3|process4|pyramid2|target3|hierarchy4|architecture|process1|process3|hProcess10|hProcess4|hProcess6|hProcess11|chevronAccent+Icon|hChevron3|lProcess3|process2|vProcess5|lProcess1|process5|bProcess3|arrow2|bProcess2|equation1|equation2|funnel1|gear1|arrow6|arrow4|arrow1|cycle2|cycle1|cycle5|cycle6|cycle3|cycle7|cycle8|chart3|radial1|radial5|radial3|orgChart1|pictureOrgChart+Icon|hierarchy1|hierarchy2|balance1|arrow3|pyramid4|target2|radial4|target1|venn1|venn3|venn2|rings+Icon|matrix3|matrix1|matrix2|pyramid1|pyramid3',
	'urn:diagrams.loki3.com':
		'TabbedArc+Icon|VaryingWidthList',
	'2008/layout':
		'AlternatingHexagons|LinedList|SquareAccentList|IncreasingCircleProcess|PictureStrips|AlternatingPictureBlocks|PictureAccentList|CircleAccentTimeline|HalfCircleOrganizationChart|HorizontalMultiLevelHierarchy|HexagonCluster|CaptionedPictures|BendingPictureCaption|BendingPictureSemiTransparentText|BendingPictureCaptionList|PictureGrid|PictureAccentBlocks|AlternatingPictureCircles|TitlePictureLineup|PictureLineup|BubblePictureList',
	'2009/3/layout':
		'PieProcess|StepUpProcess|IncreasingArrowsProcess|PhasedProcess|HorizontalOrganizationChart|CircleRelationship|OpposingIdeas|PlusandMinus|FramedTextPicture',
	'2009/layout':
		'CircleArrowProcess|ReverseList',
	'2011/layout':
		'TabList|InterconnectedBlockProcess|ConvergingText|HexagonRadial|RadialPictureList|ThemePictureAccent|ThemePictureGrid|ThemePictureAlternatingAccent',
	'2024/layout':
		'VerticalActionList|IconCircleLabelList|AlternatingCircleProcess|MeetTheTeam|MeetTheTeamCardVertical|MeetTheTeamOval|NumberedTitleCardList|NumberedTitleList',
	'2026/layout':
		'NumberedDotsHorizontal|SmallDotsHorizontal|SmallDotsVertical|TextCardSideLineNumbered|TextCardSideLineIcon|TextCardSideLineQuote|TextCardSideLineWideImage|TextCardShortLine|TextCardShortLineQuote|TextCardShortLineWide',
};
export const isProven = (id: string): boolean => {
	const at = id.lastIndexOf('/');
	const base = id.startsWith(OFFICE) ? id.slice(OFFICE.length, at) : id.slice(0, at);
	return Object.hasOwn(PROVEN, base) && PROVEN[base]!.split('|').includes(id.slice(at + 1));
};
