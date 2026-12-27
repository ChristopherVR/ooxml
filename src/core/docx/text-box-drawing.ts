// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// How a simple text box (the form `write-text-box.ts` writes and patches) is drawn after an edit:
// its frame and paragraphs, so the editor shows what saving will write.
import type { DrawingFill } from '../drawingml/index';
import type { InlineImage, Paragraph, TextRun } from './model';
import type { ShapeSpec } from './shape-model';
import {
	normalizeWordArtColor,
	WORD_ART_FONT,
	WORD_ART_SIZE_PT,
	type WordArtStyle,
} from '../drawingml/word-art';
import { wordArtColorIn } from '../drawingml/word-art-gradient';
import { WORD_2010_NS } from './ligatures';
import { lineSources } from '../drawingml/text-lines';
import type { TextEffectColor } from './text-effects';

const solid = (value: string): DrawingFill => ({
	kind: 'solid',
	color: { kind: 'srgb', value, transforms: [] },
});

/** The outline `write-text-box.ts` writes: 0.75 pt black, or none. */
const outline = (border: boolean): NonNullable<ShapeSpec['line']> =>
	border ? { widthEmu: 9525, fill: solid('000000') } : { fill: { kind: 'none' } };

/** How a line of WordArt looks where the document has none to go by. */
const NEW_LINE: Omit<Paragraph, 'id' | 'runs'> = { type: 'paragraph', align: 'center' };
const NEW_RUN: Partial<TextRun> = {
	fontFamily: WORD_ART_FONT,
	fontSize: WORD_ART_SIZE_PT,
	bold: true,
};

/**
 * A run of WordArt in `style` with the font and the other formatting it had. The style draws its own
 * effects, so only those it cannot name, such as an outline in a theme colour, stay on the run.
 */
function wordArtRun(text: string, style: WordArtStyle, previous: Partial<TextRun> = NEW_RUN) {
	const { colorTheme: _theme, textFill: _fill, textReflection: _reflection, ...run } = previous;
	for (const key of ['textOutline', 'textShadow', 'textGlow'] as const)
		if (run[key]?.color?.srgb) delete run[key];
	const solid = !style.gradient && normalizeWordArtColor(style.fillColor);
	return {
		...run,
		text,
		color: `#${style.fill}`,
		...(solid && {
			textFill: {
				color: {
					[solid.kind === 'scheme' ? 'scheme' : 'srgb']: solid.value,
					...Object.fromEntries(
						wordArtColorIn(solid, WORD_2010_NS).transforms.map(({ name, value }) => [
							name,
							Number(value),
						]),
					),
				} as TextEffectColor,
			},
		}),
	};
}

/**
 * The frame and paragraphs of a simple text box holding `lines` with or without an outline. What
 * the box had before (`previous`) is kept where the edit does not change it: its frame when the
 * outline is unchanged, its paragraphs, insets and anchor when the lines are.
 */
export function simpleTextBoxDrawing(
	lines: readonly string[],
	border: boolean,
	previous: Pick<InlineImage, 'shape' | 'textBoxContent' | 'textBoxText' | 'textBoxBorder'> = {},
): Required<Pick<InlineImage, 'shape' | 'textBoxContent'>> {
	const wordArt = previous.textBoxContent?.wordArt;
	const frame: ShapeSpec = previous.shape ?? {
		preset: 'rect',
		fill: wordArt ? { kind: 'none' } : solid('FFFFFF'),
		line: outline(border),
		editable: false,
		textEditable: false,
	};
	const shape =
		previous.shape && (previous.textBoxBorder !== false) === border
			? frame
			: { ...frame, line: outline(border) };
	const sameLines =
		previous.textBoxContent && JSON.stringify(previous.textBoxText ?? []) === JSON.stringify(lines);
	const before = wordArt
		? (previous.textBoxContent?.blocks ?? []).filter((block) => block.type === 'paragraph')
		: [];
	const look = before.find((block) => block.runs[0])?.runs[0];
	const shown = lines.length ? lines : [''];
	const matched = lineSources(
		shown,
		before.map(({ runs }) => runs.map(({ text }) => text).join('')),
	);
	const blocks: Paragraph[] = shown.map((line, index) => {
		const id = `txbx-p${index}`;
		if (!wordArt) return { type: 'paragraph', id, runs: [{ text: line }] };
		const source = before[matched[index] ?? 0];
		const paragraph = source ?? NEW_LINE;
		const run = source?.runs[0] ?? look;
		return { ...paragraph, id, runs: [wordArtRun(line, wordArt, run)] };
	});
	return {
		shape,
		textBoxContent: sameLines
			? previous.textBoxContent!
			: {
					anchor: 't',
					insetLeftEmu: 91440,
					insetTopEmu: 45720,
					insetRightEmu: 91440,
					insetBottomEmu: 45720,
					...previous.textBoxContent,
					blocks,
				},
	};
}
