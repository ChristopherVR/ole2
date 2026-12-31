/**
 * Layouts whose drawings were compared with those of PowerPoint.
 *
 * @module ppt/diagram/proven
 */

const OFFICE = 'urn:microsoft.com/office/officeart/';
/**
 * Layouts for which all places, sizes and texts came out as in PowerPoint for all graphics that
 * were measured. Other built-in layouts differ somewhere, so that they are not drawn here.
 */
/** Identifier of a layout. PowerPoint puts `#1` behind that of a newer one in the older file format. */
export const layoutId = (id: string): string => id.replace(/#\d{1,4}$/, '');
const PROVEN: Readonly<Record<string, string>> = {
	'2005/8/layout':
		'default|pList1|vList2|list1|hList1|bList2|lProcess2|pList2|hList7|vList4|vList3|vList5|hList3|process4|target3|process1|hProcess4|hProcess11|chevronAccent+Icon|hChevron3|lProcess3|process2|vProcess5|lProcess1|process5|bProcess3|arrow2|equation1|funnel1|arrow6|arrow4|cycle2|cycle1|cycle5|cycle6|cycle3|chart3|radial6|radial1|radial3|orgChart1|pictureOrgChart+Icon|hierarchy1|hierarchy2|arrow3|pyramid4|target1|venn1|venn3|venn2|rings+Icon|matrix3|matrix1|matrix2',
	'2008/layout':
		'LinedList|SquareAccentList|IncreasingCircleProcess|PictureStrips|AlternatingPictureBlocks|PictureAccentList|CaptionedPictures|BendingPictureCaption|BendingPictureSemiTransparentText|BendingPictureCaptionList|PictureGrid|PictureAccentBlocks|PictureLineup',
	'2009/3/layout':
		'StepUpProcess|IncreasingArrowsProcess|PhasedProcess|DescendingProcess|HorizontalOrganizationChart|CircleRelationship|PlusandMinus|FramedTextPicture',
	'2009/layout':
		'CircleArrowProcess|CirclePictureHierarchy|ReverseList',
	'2011/layout':
		'TabList|InterconnectedBlockProcess|RadialPictureList|ThemePictureAccent|ThemePictureGrid|ThemePictureAlternatingAccent',
	'2024/layout':
		'NumberedTitleCardList|NumberedTitleList',
};
export const isProven = (id: string): boolean => {
	const at = id.lastIndexOf('/');
	const base = id.startsWith(OFFICE) ? id.slice(OFFICE.length, at) : id.slice(0, at);
	return Object.hasOwn(PROVEN, base) && PROVEN[base]!.split('|').includes(id.slice(at + 1));
};
