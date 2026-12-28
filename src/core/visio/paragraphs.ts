import type { VisioParagraph, VisioTextRun } from './model';
import { number, sectionRows, type Cells, type Report, type Sheet } from './sheet';
import { tabStops } from './shape-sections';
import type { Resources } from './style';

export interface ParagraphMarker {
	offset: number;
	index: string;
}
const BULLETS: Record<number, string> = { 1: '•', 2: '◆', 3: '■', 4: '☐', 5: '❖', 6: '➤', 7: '✓' };
/** What Visio draws for them: a character in a font of its own, whatever the font of the text. */
const BULLET_GLYPHS: Record<number, { text: string; fontFamily: string }> = {
	1: { text: '·', fontFamily: 'Symbol' },
	2: { text: 'o', fontFamily: 'Courier New' },
	3: { text: '§', fontFamily: 'Wingdings' },
	4: { text: 'q', fontFamily: 'Wingdings' },
	5: { text: 'v', fontFamily: 'Wingdings' },
	6: { text: 'Ø', fontFamily: 'Wingdings' },
	7: { text: 'ü', fontFamily: 'Wingdings' },
};
/** A bullet larger than this, in inches, is damaged data. */
export const MAX_BULLET_SIZE = 100;
/** A line spacing larger than this, in inches or times the size of the letters, is damaged data. */
export const MAX_LINE_SPACING = 100;
/** BulletFontSize: a length, a negative share of the first character's size, or 0 for 1 pt. */
const bulletFontSize = (size: number, fontSize: number): number =>
	Math.min(MAX_BULLET_SIZE, size > 0 ? size : size < 0 ? -size * fontSize : 1 / 72);
function paragraphStyle(
	cells: Cells,
	fontFamily: string,
	fontSize: number,
	resources: Resources,
	report: Report,
): Omit<VisioParagraph, 'start' | 'end'> {
	const align = number(cells, 'HorzAlign', 1, report),
		spacing = number(cells, 'SpLine', -1.2, report);
	const bulletType = number(cells, 'Bullet', 0, report),
		customBullet = cells.get('BulletStr')?.value;
	const builtIn = customBullet ? undefined : BULLET_GLYPHS[bulletType];
	const bulletText = bulletType ? customBullet || BULLETS[bulletType] : undefined;
	if (bulletType && !bulletText)
		report('unsupported-bullet', `Bullet style ${bulletType} is unsupported and was omitted.`);
	const fontId = cells.get('BulletFont')?.value;
	const bulletFont =
		fontId && fontId !== '0'
			? (resources.fonts.get(fontId) ?? (!/^\d+$/.test(fontId) ? fontId : undefined))
			: undefined;
	return {
		horizontalAlign:
			align === 1
				? 'center'
				: align === 2
					? 'right'
					: align === 3
						? 'justify'
						: align === 4
							? 'distributed'
							: 'left',
		indentLeft: number(cells, 'IndLeft', 0, report),
		indentRight: number(cells, 'IndRight', 0, report),
		indentFirst: number(cells, 'IndFirst', 0, report),
		spaceBefore: number(cells, 'SpBefore', 0, report),
		spaceAfter: number(cells, 'SpAfter', 0, report),
		lineSpacing: {
			kind: spacing < 0 ? 'multiple' : 'exact',
			value: Math.min(MAX_LINE_SPACING, Math.abs(spacing)),
		},
		direction: number(cells, 'Flags', 0, report) === 1 ? 'rtl' : 'ltr',
		...(bulletText
			? {
					bullet: {
						text: bulletText,
						fontFamily: bulletFont ?? fontFamily,
						fontSize: bulletFontSize(number(cells, 'BulletFontSize', -1, report), fontSize),
						offset: number(cells, 'TextPosAfterBullet', 0, report),
						...(builtIn
							? { glyph: { text: builtIn.text, fontFamily: bulletFont ?? builtIn.fontFamily } }
							: {}),
					},
				}
			: {}),
	};
}
/** Visio saves every cell of a row after the first; without them it draws letters or lines on each other. */
export const reportIncompleteRow = (report: Report): void =>
	report(
		'incomplete-text-format',
		'Part of a text has an incomplete format, which Microsoft Visio draws with letters or lines on top of each other. It is shown readable here.',
	);
/** Keep paragraph offsets separate from runs so formatting markers never become displayed text. */
export function textParagraphs(
	text: string,
	markers: ParagraphMarker[],
	sheet: Sheet,
	fontFamily: string,
	fontSize: number,
	resources: Resources,
	report: Report,
	runs: VisioTextRun[] = [],
	consume: () => void = () => {},
	tabMarkers: ParagraphMarker[] = [],
): VisioParagraph[] {
	if (!text) return [];
	const rows = new Map(sectionRows(sheet, 'Paragraph').map((row) => [row.index, row.cells]));
	const defaults = rows.get('0') ?? new Map();
	const tabRows = new Map(sectionRows(sheet, 'Tabs').map((row) => [row.index, row.cells]));
	let tabIndex = '0',
		tabMarker = 0;
	const paragraphs: VisioParagraph[] = [];
	let start = 0,
		markerIndex = 0,
		styleIndex = '0',
		runIndex = 0,
		runStart = 0;
	const append = (end: number) => {
		consume();
		while (markerIndex < markers.length && markers[markerIndex]!.offset <= start)
			styleIndex = markers[markerIndex++]!.index;
		while (tabMarker < tabMarkers.length && tabMarkers[tabMarker]!.offset <= start)
			tabIndex = tabMarkers[tabMarker++]!.index;
		const tabs = tabStops(tabRows.get(tabIndex) ?? new Map(), report);
		const style = rows.get(styleIndex);
		if (!style && styleIndex !== '0')
			report('missing-paragraph-style', `Paragraph style ${styleIndex} could not be resolved.`);
		if (style && styleIndex !== '0' && !style.has('SpLine')) reportIncompleteRow(report);
		while (runIndex < runs.length - 1 && runStart + runs[runIndex]!.text.length <= start)
			runStart += runs[runIndex++]!.text.length;
		const firstRun = runs[runIndex];
		paragraphs.push({
			start,
			end,
			...paragraphStyle(
				style ?? defaults,
				firstRun?.fontFamily ?? fontFamily,
				firstRun?.fontSize ?? fontSize,
				resources,
				report,
			),
			...(tabs.length ? { tabs } : {}),
		});
	};
	for (const match of text.matchAll(/\r\n|\r|\n/g)) {
		append(match.index);
		start = match.index + match[0].length;
	}
	if (start < text.length) append(text.length);
	return paragraphs;
}
