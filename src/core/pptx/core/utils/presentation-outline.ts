import type { SlideBuilder } from '../builders/sdk/SlideBuilder';
import type { TextStyleInput } from '../builders/sdk/types';
import { textHeight } from '../../designer/text';

interface OutlineChart {
	type: 'bar' | 'column' | 'line';
	categories: readonly string[];
	series: readonly { name: string; values: readonly number[] }[];
}

export interface PresentationOutlineSlide {
	title: string;
	/** An editable list. Beside a chart or table it becomes a column of takeaways. */
	bullets?: readonly string[] | undefined;
	notes?: string | undefined;
	/** An editable table with column headings in its first row. */
	table?: readonly (readonly string[])[] | undefined;
	/** A native PowerPoint chart. One number per category in each series. */
	chart?: OutlineChart | undefined;
}

function plain(value: unknown, max = 2000): string {
	if (typeof value !== 'string' || value.length > max) throw new Error('Invalid slide text');
	return value;
}

const ink = '#17324D';
const palette = ['#126E82', '#C75B26', '#5D5498', '#337047', '#A63759', '#4669A4'];

function addVisual(builder: SlideBuilder, slide: PresentationOutlineSlide, split: boolean) {
	const { table, chart } = slide;
	const x = split ? 512 : 64;
	const width = 1216 - x;
	if (table && chart) throw new Error('Use one table or chart per slide');
	if (table) {
		const columns = table[0]?.length;
		if (!Array.isArray(table) || table.length > 10 || !columns || columns > 6)
			throw new Error('Slide tables need 1 to 10 rows and 1 to 6 columns');
		const height = Math.min(76, Math.floor(500 / table.length));
		const rows = table.map((row, r) => {
			if (!Array.isArray(row) || row.length !== columns)
				throw new Error('Every table row needs the same number of columns');
			return {
				height,
				cells: row.map((value) => ({
					text: plain(value, 160),
					style: {
						fontSize: split || columns > 4 ? 14 : 18,
						bold: !r,
						color: r ? ink : '#FFFFFF',
						verticalAlignment: 'middle' as const,
					},
					fill: { type: 'solid' as const, color: !r ? ink : r % 2 ? '#EAF2F5' : '#F7FAFB' },
				})),
			};
		});
		builder.addTable(
			{ rows, firstRow: true, style: 'none' },
			{ x, y: 164, width, height: rows.length * height },
		);
	} else if (chart) {
		const { type, categories, series } = chart;
		if (
			!['column', 'bar', 'line'].includes(type) ||
			!Array.isArray(categories) ||
			!categories.length ||
			categories.length > 24 ||
			!Array.isArray(series) ||
			!series.length ||
			series.length > 6
		)
			throw new Error('Use a column, bar or line chart with 1 to 24 categories and 1 to 6 series');
		builder.addChart(
			type === 'line' ? 'line' : 'bar',
			{
				categories: categories.map((category) => plain(category, 120)),
				series: series.map(({ name, values }, i) => {
					if (
						!Array.isArray(values) ||
						values.length !== categories.length ||
						!values.every(Number.isFinite)
					)
						throw new Error('Each series needs one numeric value per category');
					return {
						name: plain(name, 120),
						values: [...values],
						color: palette[i],
						...(type === 'line' && {
							line: { width: 2.5 },
							marker: { symbol: 'circle' as const, size: 6 },
						}),
					};
				}),
				...(type === 'line' ? {} : { barDirection: type === 'bar' ? 'bar' : 'col' }),
				// Keep PowerPoint's Edit Data available in the saved file.
				embedWorkbook: true,
				axes: {
					catAx: { font: { size: categories.length <= 8 ? 14 : 10, color: ink } },
					valAx: { font: { size: 12, color: ink } },
				},
				...(categories.length * series.length <= 10 && {
					dataLabels: {
						showValue: true,
						position: type === 'line' ? 't' : 'outEnd',
						font: { size: 14, bold: true, color: ink },
					},
				}),
				hasLegend: true,
				legendFont: { size: 14, color: ink },
				legendPosition: 'b',
			},
			{ x, y: 164, width, height: 500 },
		);
	}
}

/** Pick a readable starting size for the layout. The fit check estimates font metrics. */
function fit(text: string, width: number, height: number, size: number, bold: boolean) {
	for (; size > 20; size -= 2) {
		const needed = textHeight(
			{
				type: 'text',
				id: 'outline',
				text,
				x: 0,
				y: 0,
				width,
				height,
				textStyle: { fontSize: size, bold },
			},
			{ width },
		);
		if (needed !== undefined && needed <= height) break;
	}
	return size;
}

function addTitle(builder: SlideBuilder, title: string, cover: boolean) {
	const frame = cover
		? { x: 96, y: 236, width: 1088, height: 248 }
		: { x: 64, y: 30, width: 1152, height: 112 };
	const style: TextStyleInput = {
		bold: true,
		color: cover ? '#FFFFFF' : ink,
		fontSize: fit(title, frame.width, frame.height, cover ? 60 : 42, true),
		alignment: cover ? 'center' : 'left',
		verticalAlignment: 'middle',
	};
	if (cover) builder.setBackground({ type: 'solid', color: ink });
	builder.addPlaceholder(cover ? 'ctrTitle' : 'title', [{ text: title, style }], frame);
}

function addList(builder: SlideBuilder, bullets: readonly string[], split: boolean) {
	const text = bullets.map((item) => plain(item).replace(/[\r\n]+/gu, ' ')).join('\n');
	const width = split ? 408 : 1152;
	const gap = bullets.length <= 5 ? 18 : 6;
	builder.addText(text, {
		x: 64,
		y: 164,
		width,
		height: 500,
		fontSize: fit(text, width - 40, 500 - gap * (bullets.length - 1), split ? 26 : 30, false),
		color: ink,
		autoFit: 'shrinkText',
	});
	const body = builder.build().elements.at(-1);
	// The builder splits on line breaks. Apply one native bullet per paragraph.
	if (body?.type !== 'text') return;
	body.textStyle = {
		...body.textStyle,
		paragraphMarginLeft: 30,
		paragraphIndent: -30,
		paragraphSpacingAfter: gap,
	};
	for (const [i, segment] of (body.textSegments ?? []).entries()) {
		if (segment.isParagraphBreak || (i && !body.textSegments?.[i - 1]?.isParagraphBreak)) continue;
		segment.bulletInfo = { char: '•' };
	}
}

/** Build a 16:9 deck from editable titles, lists and data, with optional speaker notes. */
export async function createPresentationFromOutline(
	slides: readonly PresentationOutlineSlide[],
	options: { title?: string } = {},
): Promise<Uint8Array> {
	if (!Array.isArray(slides) || !slides.length || slides.length > 200)
		throw new Error('A presentation outline has 1 to 200 slides');
	const { PresentationBuilder } = await import('../builders/sdk/PresentationBuilder');
	const { handler, data, createSlide } = await PresentationBuilder.create({
		...(options.title ? { title: options.title } : {}),
	});
	try {
		for (const [index, slide] of slides.entries()) {
			const bullets = slide.bullets ?? [];
			if (!Array.isArray(bullets)) throw new Error('Slide bullets must be a list');
			const visual = !!(slide.table || slide.chart);
			const split = visual && bullets.length > 0;
			const cover = index === 0 && !visual && !bullets.length;
			const builder = createSlide(
				cover ? 'Title Slide' : split ? 'Two Content' : 'Title and Content',
			);
			addTitle(builder, plain(slide.title, 500), cover);
			if (bullets.length) addList(builder, bullets, split);
			addVisual(builder, slide, split);
			if (slide.notes) builder.setNotes(plain(slide.notes, 20_000));
			data.slides.push(builder.build());
		}
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}
