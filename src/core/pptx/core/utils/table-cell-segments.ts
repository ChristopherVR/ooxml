// Convert table runs in points to shape text in pixels, and back. Both the editor
// and the headless exporters use the same paragraph boundaries and explicit run flags.
import type {
	PptxTableCell,
	PptxTableCellParagraph,
	PptxTableCellStyle,
	PptxTableCellTextRun,
	TableCellRunSource,
	TextSegment,
	TextStyle,
	XmlObject,
} from '../types';

/** One cell's source markup, aligned with its runs. */
export interface TableCellSource {
	/** The source `a:p` of each paragraph, in order. */
	paragraphs: XmlObject[];
	/** For each entry of `textRuns`, its source run (`undefined` for a paragraph break). */
	runs: Array<Omit<TableCellRunSource, 'style'> | undefined>;
}

/** A run source with the style the run was read as. */
function withRunStyle(
	source: Omit<TableCellRunSource, 'style'> | undefined,
	style: TextStyle,
): TableCellRunSource | undefined {
	return source ? { ...source, style: { ...style } } : undefined;
}

/** Shape text sizes are px; table runs and cell styles are points. */
const PX_PER_PT = 96 / 72;

const RUN_STYLE_KEYS = [
	'bold',
	'italic',
	'underline',
	'strikethrough',
	'color',
	'fontFamily',
	'baseline',
	'characterSpacing',
	'language',
	'textCaps',
] as const;

/** The run-level formatting of a cell run, as a shape text style. */
export function cellRunSegmentStyle(run: PptxTableCellTextRun): TextStyle {
	const style: TextStyle = {};
	for (const key of RUN_STYLE_KEYS) {
		const value = run[key];
		if (value !== undefined) {
			(style as Record<string, unknown>)[key] = value;
		}
	}
	if (run.fontSize !== undefined) {
		style.fontSize = run.fontSize * PX_PER_PT;
	}
	return style;
}

/** The text-level fields of a cell style, as a shape text run style. */
function cellStyleRunStyle(style: PptxTableCellStyle | undefined): TextStyle {
	const run: TextStyle = {};
	if (!style) {
		return run;
	}
	for (const key of ['bold', 'italic', 'underline', 'color', 'colorRef', 'fontFamily'] as const) {
		if (style[key] !== undefined) {
			(run as Record<string, unknown>)[key] = style[key];
		}
	}
	if (style.fontSize !== undefined) {
		run.fontSize = style.fontSize * PX_PER_PT;
	}
	return run;
}

/** A segment's formatting as a cell run (sizes back in points). */
function segmentCellRun(segment: TextSegment): PptxTableCellTextRun {
	const run: PptxTableCellTextRun = { text: segment.text };
	const style = segment.style ?? {};
	for (const key of RUN_STYLE_KEYS) {
		const value = style[key];
		if (value !== undefined) {
			(run as unknown as Record<string, unknown>)[key] = value;
		}
	}
	if (typeof style.fontSize === 'number') {
		run.fontSize = Math.round((style.fontSize / PX_PER_PT) * 100) / 100;
	}
	return run;
}

/** A paragraph's own layout as the `paragraphProperties` the shape writer reads. */
function paragraphProperties(paragraph: PptxTableCellParagraph | undefined): TextStyle | undefined {
	if (!paragraph) {
		return undefined;
	}
	const { endParaFontSize: _endParaFontSize, ...layout } = paragraph;
	return Object.keys(layout).length > 0 ? (layout as TextStyle) : undefined;
}

function paragraphBreak(style: TextStyle): TextSegment {
	return { text: '\n', isParagraphBreak: true, style };
}

/** Read a cell's stored runs, retaining the source markup when editing. */
export function tableCellRunSegments(
	cell: PptxTableCell,
	source?: TableCellSource,
	paragraphs = cell.paragraphs,
): TextSegment[] {
	const segments: TextSegment[] = [];
	let paragraphIndex = 0;
	let paragraphStart = true;
	const push = (segment: TextSegment): void => {
		if (paragraphStart) {
			const layout = paragraphProperties(paragraphs?.[paragraphIndex]);
			if (layout) {
				segment.paragraphProperties = layout;
			}
			const paragraph = source?.paragraphs[paragraphIndex];
			if (paragraph) {
				segment.tableParagraph = paragraph;
			}
			paragraphStart = false;
		}
		segments.push(segment);
	};
	const nextParagraph = (style: TextStyle): void => {
		if (paragraphStart) {
			push({ text: '', style: { ...style } });
		}
		segments.push(paragraphBreak({ ...style }));
		paragraphIndex++;
		paragraphStart = true;
	};
	const runs = cell.textRuns;
	if (runs?.length) {
		let lastStyle: TextStyle = cellStyleRunStyle(cell.style);
		runs.forEach((run, index) => {
			if (run.isParagraphBreak) {
				nextParagraph(lastStyle);
				return;
			}
			const runSource = source?.runs[index];
			if (run.isLineBreak) {
				const tableRun = withRunStyle(runSource, lastStyle);
				push({
					text: '\n',
					isLineBreak: true,
					style: { ...lastStyle },
					...(tableRun ? { tableRun } : {}),
				});
				return;
			}
			lastStyle = cellRunSegmentStyle(run);
			const segment: TextSegment = { text: run.text, style: lastStyle };
			const tableRun = withRunStyle(runSource, lastStyle);
			if (tableRun) {
				segment.tableRun = tableRun;
				if (tableRun.tag === 'a:fld') {
					// A field stays atomic: typing beside it never grows it.
					const type = tableRun.xml['@_type'];
					segment.fieldType = typeof type === 'string' && type ? type : 'field';
				}
			}
			push(segment);
		});
		if (paragraphStart) {
			push({ text: '', style: { ...lastStyle } });
		}
		return segments;
	}
	const base = cellStyleRunStyle(cell.style);
	(cell.text ?? '').split('\n').forEach((line, index) => {
		if (index > 0) {
			nextParagraph(base);
		}
		push({ text: line, style: { ...base } });
	});
	return segments;
}

/** The cell runs a renderer paints for these segments. */
export function cellRunsFromSegments(segments: readonly TextSegment[]): PptxTableCellTextRun[] {
	const runs: PptxTableCellTextRun[] = [];
	for (const segment of segments) {
		if (segment.isParagraphBreak) {
			runs.push({ text: '', isParagraphBreak: true });
		} else if (segment.isLineBreak) {
			runs.push({ text: '', isLineBreak: true });
		} else if (segment.text.length > 0) {
			runs.push(segmentCellRun(segment));
		}
	}
	return runs;
}
