/**
 * Names and identifiers of the SmartArt layouts, quick styles and colours that
 * PowerPoint 16 has built in. PowerPoint takes the definition from its own
 * stock when a graphic names one of these and brings no definition itself.
 *
 * @module ppt/ooxml/smart-art-catalog
 */

export interface PptSmartArtDefinitionName {
	/** Such as 'urn:microsoft.com/office/officeart/2005/8/layout/process1'. */
	readonly id: string;
	/** English name in PowerPoint. */
	readonly name: string;
	readonly category: string;
}

/** Layouts by the start of their identifier and their category, as `end of the identifier=name`. */
const LAYOUTS: Readonly<Record<string, readonly (readonly [category: string, names: string])[]>> = {
	'urn:microsoft.com/office/officeart/2005/8/layout': [
		['list', 'default=Basic Block List|pList1=Picture Caption List|vList2=Vertical Bullet List|list1=Vertical Box List|hList1=Horizontal Bullet List|hList2=Picture Accent List|bList2=Bending Picture Accent List|hList9=Stacked List|lProcess2=Grouped List|pList2=Horizontal Picture List|hList7=Continuous Picture List|vList4=Vertical Picture List|vList3=Vertical Picture Accent List|vList5=Vertical Block List|hList6=Trapezoid List|hList3=Table List'],
		['process', 'hProcess7=Detailed Process|chevron2=Vertical Chevron List|vList6=Vertical Arrow List|process4=Segmented Process|process1=Basic Process|StepDownProcess=Step Down Process|process3=Accent Process|hProcess10=Picture Accent Process|hProcess4=Alternating Flow|hProcess9=Continuous Block Process|hProcess3=Continuous Arrow Process|hProcess6=Process Arrows|hProcess11=Basic Timeline|chevron1=Basic Chevron Process|chevronAccent+Icon=Chevron Accent Process|hChevron3=Closed Chevron Process|lProcess3=Chevron List|process2=Vertical Process|vProcess5=Staggered Process|lProcess1=Process List|process5=Basic Bending Process|bProcess3=Repeating Bending Process|bProcess4=Vertical Bending Process|arrow2=Upward Arrow|bProcess2=Circular Bending Process'],
		['pyramid', 'pyramid2=Pyramid List|pyramid4=Segmented Pyramid|pyramid1=Basic Pyramid|pyramid3=Inverted Pyramid'],
		['relationship', 'target3=Target List|equation1=Equation|equation2=Vertical Equation|funnel1=Funnel|gear1=Gear|arrow6=Arrow Ribbon|arrow4=Opposing Arrows|arrow5=Converging Arrows|arrow1=Diverging Arrows|chart3=Basic Pie|radial1=Basic Radial|radial5=Diverging Radial|radial3=Radial Venn|cycle4=Cycle Matrix|balance1=Balance|arrow3=Counterbalance Arrows|target2=Nested Target|radial4=Converging Radial|radial2=Radial List|target1=Basic Target|venn1=Basic Venn|venn3=Linear Venn|venn2=Stacked Venn|rings+Icon=Interconnected Rings'],
		['hierarchy', 'hierarchy3=Hierarchy List|hierarchy4=Table Hierarchy|architecture=Architecture Layout|orgChart1=Organization Chart|pictureOrgChart+Icon=Picture Organization Chart|hierarchy1=Hierarchy|hierarchy6=Labeled Hierarchy|hierarchy2=Horizontal Hierarchy|hierarchy5=Horizontal Labeled Hierarchy'],
		['cycle', 'cycle2=Basic Cycle|cycle1=Text Cycle|cycle5=Block Cycle|cycle6=Nondirectional Cycle|cycle3=Continuous Cycle|cycle7=Multidirectional Cycle|cycle8=Segmented Cycle|radial6=Radial Cycle'],
		['matrix', 'matrix3=Basic Matrix|matrix1=Titled Matrix|matrix2=Grid Matrix'],
	],
	'urn:microsoft.com/office/officeart/2008/layout': [
		['list', 'AlternatingHexagons=Alternating Hexagons|SquareAccentList=Square Accent List|IncreasingCircleProcess=Increasing Circle Process|PictureStrips=Picture Strips|VerticalAccentList=Vertical Accent List|VerticalCurvedList=Vertical Curved List|VerticalCircleList=Vertical Circle List'],
		['hierarchy', 'LinedList=Lined List|NameandTitleOrganizationalChart=Name and Title Organization Chart|HalfCircleOrganizationChart=Half Circle Organization Chart|HorizontalMultiLevelHierarchy=Horizontal Multi-Level Hierarchy'],
		['picture', 'AlternatingPictureBlocks=Alternating Picture Blocks|PictureAccentList=Titled Picture Accent List|HexagonCluster=Hexagon Cluster|AccentedPicture=Accented Picture|CircularPictureCallout=Circular Picture Callout|CaptionedPictures=Captioned Pictures|BendingPictureCaption=Bending Picture Caption|BendingPictureSemiTransparentText=Bending Picture Semi-Transparent Text|BendingPictureBlocks=Bending Picture Blocks|BendingPictureCaptionList=Bending Picture Caption List|TitledPictureBlocks=Titled Picture Blocks|PictureGrid=Picture Grid|PictureAccentBlocks=Picture Accent Blocks|AlternatingPictureCircles=Alternating Picture Circles|TitlePictureLineup=Title Picture Lineup|PictureLineup=Picture Lineup|BubblePictureList=Bubble Picture List'],
		['process', 'CircleAccentTimeline=Circle Accent Timeline|AscendingPictureAccentProcess=Ascending Picture Accent Process'],
		['relationship', 'RadialCluster=Radial Cluster'],
	],
	'urn:diagrams.loki3.com': [
		['list', 'BracketList=Vertical Bracket List|VaryingWidthList=Varying Width List'],
		['relationship', 'TabbedArc+Icon=Tabbed Arc'],
	],
	'urn:microsoft.com/office/officeart/2011/layout': [
		['list', 'TabList=Tab List'],
		['process', 'InterconnectedBlockProcess=Interconnected Block Process|ConvergingText=Converging Text|CircleProcess=Circle Process'],
		['cycle', 'HexagonRadial=Hexagon Radial'],
		['picture', 'RadialPictureList=Radial Picture List|Picture Frame=Picture Frame|ThemePictureAccent=Theme Picture Accent|ThemePictureGrid=Theme Picture Grid|ThemePictureAlternatingAccent=Theme Picture Alternating Accent'],
	],
	'urn:microsoft.com/office/officeart/2024/layout': [
		['list', 'VerticalActionList=Vertical Action List|IconCircleLabelList=Icon Circle Label List'],
		['process', 'NumberedLinearArrowProcess=Numbered Linear Arrow Process|BulletTimeline=Bullet Timeline|BulletTimelineInverted=Bullet Timeline Inverted'],
		['timeline', 'AlternatingCircleProcess=Alternating Circle Process'],
		['meettheteam', 'MeetTheTeam=Meet The Team|MeetTheTeamCard=Meet The Team Card|MeetTheTeamCardVertical=Meet The Team Card Vertical|MeetTheTeamOval=Meet The Team Oval'],
		['textcard', 'HorizontalActionList=Horizontal Action List|NumberedTitleCardList=Numbered Card List|NumberedTitleList=Numbered Title List'],
	],
	'urn:microsoft.com/office/officeart/2009/3/layout': [
		['list', 'PieProcess=Pie Process|BlockDescendingList=Descending Block List'],
		['process', 'StepUpProcess=Step Up Process|IncreasingArrowsProcess=Increasing Arrows Process|SubStepProcess=Sub-Step Process|PhasedProcess=Phased Process|RandomtoResultProcess=Random to Result Process|DescendingProcess=Descending Process'],
		['hierarchy', 'HorizontalOrganizationChart=Horizontal Organization Chart'],
		['relationship', 'CircleRelationship=Circle Relationship|OpposingIdeas=Opposing Ideas|PlusandMinus=Plus and Minus'],
		['picture', 'SnapshotPictureList=Snapshot Picture List|SpiralPicture=Spiral Picture|FramedTextPicture=Framed Text Picture'],
	],
	'urn:microsoft.com/office/officeart/2009/layout': [
		['process', 'CircleArrowProcess=Circle Arrow Process'],
		['hierarchy', 'CirclePictureHierarchy=Circle Picture Hierarchy'],
		['relationship', 'ReverseList=Reverse List'],
	],
	'urn:microsoft.com/office/officeart/2026/layout': [
		['timeline', 'NumberedDotsHorizontal=Numbered Dots Horizontal|NumberedDotsVertical=Numbered Dots Vertical|SmallDotsHorizontal=Small Dots Horizontal|SmallDotsVertical=Small Dots Vertical'],
		['textcard', 'TextCardSideLineNumbered=Text Card Side Line Numbered|TextCardSideLineIcon=Text Card Side Line Icon|TextCardSideLineQuote=Text Card Side Line Quote|TextCardSideLineWideImage=Text Card Side Line Wide Image|TextCardShortLine=Text Card Short Line|TextCardShortLineNumber=Text Card Short Line Number|TextCardShortLineQuote=Text Card Short Line Quote|TextCardShortLineWide=Text Card Short Line Wide'],
	],
};
const OFFICE = 'urn:microsoft.com/office/officeart/';
const STYLES = "2005/8:simple1=Simple Fill|2005/8:simple2=White Outline|2005/8:simple3=Subtle Effect|2005/8:simple4=Moderate Effect|2005/8:simple5=Intense Effect|2005/8:3d1=Polished|2005/8:3d2=Inset|2005/8:3d3=Cartoon|2005/8:3d4=Powder|2005/8:3d5=Brick Scene|2005/8:3d6=Flat Scene|2005/8:3d7=Metallic Scene|2009/2:3d8=Sunset Scene|2005/8:3d9=Bird's Eye Scene";
const COLORS =
	"accent0_1=Dark 1 Outline|accent0_2=Dark 2 Outline|accent0_3=Dark 2 Fill|colorful1=Colorful - Accent Colors|colorful2=Colorful Range - Accent Colors 2 to 3|colorful3=Colorful Range - Accent Colors 3 to 4|colorful4=Colorful Range - Accent Colors 4 to 5|colorful5=Colorful Range - Accent Colors 5 to 6|accent1_1=Colored Outline - Accent 1|accent1_2=Colored Fill - Accent 1|accent1_3=Gradient Range - Accent 1|accent1_4=Gradient Loop - Accent 1|accent1_5=Transparent Gradient Range - Accent 1|accent2_1=Colored Outline - Accent 2|accent2_2=Colored Fill - Accent 2|accent2_3=Gradient Range - Accent 2|accent2_4=Gradient Loop - Accent 2|accent2_5=Transparent Gradient Range - Accent 2|accent3_1=Colored Outline - Accent 3|accent3_2=Colored Fill - Accent 3|accent3_3=Gradient Range - Accent 3|accent3_4=Gradient Loop - Accent 3|accent3_5=Transparent Gradient Range - Accent 3|accent4_1=Colored Outline - Accent 4|accent4_2=Colored Fill - Accent 4|accent4_3=Gradient Range - Accent 4|accent4_4=Gradient Loop - Accent 4|accent4_5=Transparent Gradient Range - Accent 4|accent5_1=Colored Outline - Accent 5|accent5_2=Colored Fill - Accent 5|accent5_3=Gradient Range - Accent 5|accent5_4=Gradient Loop - Accent 5|accent5_5=Transparent Gradient Range - Accent 5|accent6_1=Colored Outline - Accent 6|accent6_2=Colored Fill - Accent 6|accent6_3=Gradient Range - Accent 6|accent6_4=Gradient Loop - Accent 6|accent6_5=Transparent Gradient Range - Accent 6";

const entries = (text: string, id: (short: string) => string, category: (short: string) => string): PptSmartArtDefinitionName[] =>
	text.split('|').map((item) => {
		const at = item.indexOf('=');
		return Object.freeze({ id: id(item.slice(0, at)), name: item.slice(at + 1), category: category(item.slice(0, at)) });
	});

export const smartArtLayouts: readonly PptSmartArtDefinitionName[] = Object.freeze(
	Object.entries(LAYOUTS).flatMap(([base, groups]) => groups.flatMap(([category, names]) => entries(names, (short) => `${base}/${short}`, () => category))),
);
export const smartArtStyles: readonly PptSmartArtDefinitionName[] = Object.freeze(entries(STYLES, (short) => OFFICE + short.replace(':', '/quickstyle/'), (short) => (short.includes('simple') ? 'simple' : '3D')));
export const smartArtColors: readonly PptSmartArtDefinitionName[] = Object.freeze(
	entries(COLORS, (short) => `${OFFICE}2005/8/colors/${short}`, (short) => (short.startsWith('accent0') ? 'mainScheme' : short.startsWith('colorful') ? 'colorful' : short.slice(0, short.indexOf('_')))),
);
