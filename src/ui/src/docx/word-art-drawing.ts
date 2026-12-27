// Draws WordArt with a transform, and that of this editor with a gradient, as one picture of its
// letters. Loaded with the first such WordArt of a document (`story-render.ts`).
import {
	renderWordArtSvg,
	WARP_PATH_GENERATORS,
	WORD_ART_SIZE_PT,
	type WordArtSvgOptions,
} from 'ooxml-core/drawingml';
import { diagramColorTheme, EMU_PER_PIXEL, type TextBoxContent } from 'ooxml-core/docx';
import { officeWordArt, type WordArtDocument } from 'ooxml-core/docx/ui';
import { resolveWordArtTheme } from 'ooxml-core/drawingml/word-art-edit';
import { bendWordArt } from '../word-art-envelope';

const PX_PER_POINT = 96 / 72;
let sequence = 0;

type Drawn = Pick<WordArtSvgOptions, 'style' | 'lines' | 'fontPx' | 'font' | 'outlinePx'>;

/** The WordArt of this editor, whose style says how it looks. */
function ownLetters({ wordArt: style, blocks }: TextBoxContent): Drawn | undefined {
	if (!style) return undefined;
	const paragraphs = blocks.flatMap((block) => (block.type === 'paragraph' ? [block] : []));
	return {
		style,
		lines: paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')),
		fontPx: (paragraphs[0]?.runs[0]?.fontSize ?? WORD_ART_SIZE_PT) * PX_PER_POINT,
	};
}

/** WordArt of Word, whose letters say how it looks. */
function officeLetters(content: TextBoxContent, document: WordArtDocument = {}): Drawn | undefined {
	const look = officeWordArt(content, document);
	if (!look) return undefined;
	const { text, style, font, sizePt, outlineEmu, caps } = look;
	return {
		style: resolveWordArtTheme(style, diagramColorTheme(document.theme)),
		lines: (caps ? text.toLocaleUpperCase() : text).split('\n'),
		fontPx: sizePt * PX_PER_POINT,
		outlinePx: outlineEmu / EMU_PER_PIXEL,
		...(font.family && { font }),
	};
}

/** Puts the drawing in place of `letters`; what cannot be drawn so leaves them. */
export function drawWordArt(
	letters: HTMLElement,
	content: TextBoxContent,
	{
		widthPx,
		heightPx,
		rotation,
	}: { widthPx: number; heightPx: number; rotation?: number | undefined },
	document: WordArtDocument = {},
): void {
	const drawn = ownLetters(content) ?? officeLetters(content, document);
	const { warp, gradient } = drawn?.style ?? {};
	const bent = !!warp && Object.hasOwn(WARP_PATH_GENERATORS, warp.preset);
	if (!drawn?.lines.some(Boolean) || !(bent || (gradient && content.wordArt))) return;
	const inset = (emu: number | undefined, usual: number) => (emu ?? usual) / EMU_PER_PIXEL;
	const element = letters.ownerDocument.createElement('div');
	element.className = 'dve-text-box-content';
	element.style.padding = '0';
	// The paragraphs of a turned box are turned on their own; so is what stands for them.
	if (rotation) element.style.transform = `rotate(${rotation}deg)`;
	element.innerHTML = renderWordArtSvg({
		...drawn,
		id: `dve-word-art-${++sequence}`,
		width: widthPx,
		height: heightPx,
		insets: {
			left: inset(content.insetLeftEmu, 91440),
			top: inset(content.insetTopEmu, 45720),
			right: inset(content.insetRightEmu, 91440),
			bottom: inset(content.insetBottomEmu, 45720),
		},
		wrap: content.wrap !== 'none',
	});
	letters.replaceWith(element);
	void bendWordArt(element);
}
