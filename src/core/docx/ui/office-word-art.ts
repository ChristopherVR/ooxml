// WordArt made in Word: a text box whose letters have an outline, a gradient, an effect or a
// transform, in any font. This gives what the WordArt dialog shows of its paragraphs, and changes in
// them only what the dialog changed, so everything else is saved as it was.
import { lineSources } from '../../drawingml/text-lines';
import { spreadText } from '../../drawingml/text-spread';
import {
	WORD_ART_OUTLINE_EMU,
	WORD_ART_SHADOW,
	WORD_ART_SIZE_PT,
	normalizeWordArtColor,
	wordArtRgb,
	type WordArtStyle,
	type WordArtText,
} from '../../drawingml/word-art';
import {
	wholeGradient,
	wordArtColorIn,
	wordArtOpacity,
	wordArtSolidFill,
	wordArtSrgb,
	type GradientPaintSource,
} from '../../drawingml/word-art-gradient';
import { wordArtColors } from '../../drawingml/word-art-theme';
import type { DrawingColor } from '../../drawingml/types';
import { resolveThemeFontReference } from '../default-theme';
import { diagramColorTheme } from '../diagram-theme';
import { WORD_2010_NS } from '../ligatures';
import type { DocumentModel, Paragraph, TextBoxContent, TextRun } from '../model';
import { resolveRunFormatting } from '../run-formatting';
import { isEffectOff, resolveTextEffectColor } from '../text-effect-color';
import type { TextEffectColor } from '../text-effects';
import type { ThemeCatalog } from '../theme-model';
import { schemeColorName, wordThemeColorName } from '../word-art';

/** WordArt as the dialog shows it, with what drawing it needs besides. */
export interface OfficeWordArtText extends WordArtText {
	font: { family: string; bold: boolean; italic: boolean };
	sizePt: number;
	outlineEmu: number;
	/** All in capitals (`w:caps`). */
	caps: boolean;
}

/** What a document says about letters: its colours and its styles. */
export type WordArtDocument = Pick<DocumentModel, 'theme' | 'paragraphStyles' | 'characterStyles'>;

const EFFECTS = ['textFill', 'textOutline', 'textShadow', 'textGlow', 'textReflection'] as const;
/** What makes a run more than letters: its text is not the dialog's to change. */
const NOT_LETTERS =
	/^(?:field.*|formField|note.*|image|break|equation|ruby|symbols?|positionalTab)$/;
const OPAQUE = 100_000;

/** Text of a tracked deletion is still there, but it is not what the WordArt says. */
const isDeleted = ({ revision }: TextRun) =>
	revision?.kind === 'delete' || revision?.kind === 'moveFrom';
const textOf = ({ runs }: Paragraph) =>
	runs.map((run) => (isDeleted(run) ? '' : run.text)).join('');

/** The paragraphs of a box when all it holds is letters. */
function lettersOf(content: TextBoxContent | undefined): Paragraph[] | undefined {
	const blocks = content?.blocks ?? [];
	const plain = blocks.every(
		(block): block is Paragraph =>
			block.type === 'paragraph' &&
			block.runs.every((run) => !Object.keys(run).some((key) => NOT_LETTERS.test(key))),
	);
	return plain && !content?.link && blocks.some((block) => textOf(block as Paragraph))
		? (blocks as Paragraph[])
		: undefined;
}

/** An effect colour as DrawingML has it, and back: `w14` counts transparency, not opacity. */
const drawingColor = ({ srgb, scheme, ...modifiers }: TextEffectColor): DrawingColor =>
	wordArtColorIn(
		{
			kind: srgb ? 'srgb' : 'scheme',
			value: srgb?.toUpperCase() ?? scheme ?? '',
			transforms: Object.entries(modifiers).map(([name, value]) => ({
				name,
				value: String(value),
			})),
		},
		WORD_2010_NS,
	);
const effectColor = (color: DrawingColor): TextEffectColor =>
	({
		[color.kind === 'srgb' ? 'srgb' : 'scheme']: color.value,
		...Object.fromEntries(
			wordArtColorIn(color, WORD_2010_NS).transforms.map(({ name, value }) => [
				name,
				Number(value),
			]),
		),
	}) as TextEffectColor;

/** The fill of a run, in what the dialog can hold of it. */
function fillOf(run: TextRun, theme: ThemeCatalog | undefined): GradientPaintSource {
	const rgb = wordArtColors(diagramColorTheme(theme));
	const { textFill, color, colorTheme } = run;
	if (textFill?.gradient) {
		const { gradient } = textFill;
		return { fill: rgb(gradient.stops?.[0]?.color ?? wordArtSrgb(gradient.end)), gradient };
	}
	if (textFill?.none)
		return wordArtSolidFill(
			{ ...wordArtSrgb('FFFFFF'), transforms: [{ name: 'alpha', value: '0' }] },
			rgb,
		);
	const own = textFill?.color && normalizeWordArtColor(drawingColor(textFill.color));
	if (own) return wordArtSolidFill(own, rgb);
	const named =
		colorTheme && colorTheme.tint === undefined && colorTheme.shade === undefined
			? normalizeWordArtColor({
					kind: 'scheme',
					value: schemeColorName(colorTheme.token),
					transforms: [],
				})
			: undefined;
	if (named) return wordArtSolidFill(named, rgb);
	const plain = wordArtRgb(color?.replace('#', ''));
	return wordArtSolidFill(
		plain ? wordArtSrgb(plain) : { kind: 'scheme', value: 'tx1', transforms: [] },
		rgb,
	);
}

/**
 * What the WordArt dialog shows of `content`, with the colours and styles of `document`; undefined for a plain
 * text box and for one that holds more than letters.
 */
export function officeWordArt(
	content: TextBoxContent | undefined,
	document: WordArtDocument = {},
): OfficeWordArtText | undefined {
	const paragraphs = lettersOf(content);
	const runs =
		paragraphs?.flatMap((paragraph) =>
			paragraph.runs.filter((run) => run.text && !isDeleted(run)),
		) ?? [];
	const [run] = runs;
	const warp = content?.textWarp;
	const { theme } = document;
	if (!paragraphs || !run || !(warp || runs.some((item) => EFFECTS.some((key) => item[key]))))
		return undefined;
	const hex = (color: TextEffectColor | undefined, usual = '000000') =>
		(resolveTextEffectColor(color, theme)?.srgb ?? usual).toUpperCase();
	const { textOutline: line, textShadow: shadow, textGlow: glow, textReflection: mirror } = run;
	const paragraph = paragraphs.find(({ runs: own }) => own.includes(run));
	const look = resolveRunFormatting(run, {
		runCatalog: document.characterStyles,
		paragraphCatalog: document.paragraphStyles,
		paragraphStyleId: paragraph?.style,
	});
	const style: WordArtStyle = { ...fillOf({ ...run, ...look }, theme) };
	if (line && !line.none && !line.custom) style.outline = hex(line.color);
	if (shadow && !isEffectOff(shadow)) style.shadow = hex(shadow.color);
	if (glow && !isEffectOff(glow))
		style.glow = {
			color: hex(glow.color, '4472C4'),
			radiusEmu: glow.rad,
			opacity: OPAQUE - (glow.color?.alpha ?? 0),
		};
	if (mirror && !mirror.none)
		style.reflection = {
			...{ blurRadiusEmu: mirror.blurRad, distanceEmu: mirror.dist, scaleY: mirror.sy },
		};
	if (warp) style.warp = warp;
	return {
		text: paragraphs.map(textOf).join('\n'),
		style,
		font: {
			family:
				resolveThemeFontReference(theme, look.fontTheme?.ascii, 'ascii') ??
				look.fontFamily ??
				look.fontFamilyHAnsi ??
				'',
			...{ bold: !!look.bold, italic: !!look.italic },
		},
		sizePt: look.fontSize ?? WORD_ART_SIZE_PT,
		outlineEmu: line?.widthEmu ?? WORD_ART_OUTLINE_EMU,
		caps: !!look.caps,
	};
}

/** `run` with the parts of `next` that differ from `prior`. */
function restyled(run: TextRun, next: WordArtStyle, prior: WordArtStyle): TextRun {
	const same = (read: (style: WordArtStyle) => unknown) =>
		JSON.stringify(read(next)) === JSON.stringify(read(prior));
	const result = { ...run };
	if (!same(({ fill, fillColor, gradient }) => [gradient ?? fillColor ?? fill, !!gradient])) {
		const gradient = wholeGradient(next);
		const color = normalizeWordArtColor(next.fillColor) ?? wordArtSrgb(next.fill);
		if (gradient) result.textFill = { custom: true, gradient };
		else {
			result.textFill = wordArtOpacity(color) ? { color: effectColor(color) } : { none: true };
			// What an application without Word 2010's effects shows.
			result.color = `#${next.fill}`;
			delete result.colorTheme;
			const token = color.kind === 'scheme' && !color.transforms.length && color.value;
			if (token)
				result.colorTheme = {
					token: wordThemeColorName(token) as NonNullable<TextRun['colorTheme']>['token'],
				};
		}
	}
	if (!same((style) => style.outline)) {
		const {
			none: _none,
			custom: _custom,
			...line
		} = run.textOutline ?? {
			widthEmu: WORD_ART_OUTLINE_EMU,
		};
		const srgb = wordArtRgb(next.outline);
		if (srgb)
			result.textOutline = {
				...line,
				widthEmu: line.widthEmu || WORD_ART_OUTLINE_EMU,
				color: { srgb },
			};
		else delete result.textOutline;
	}
	if (!same((style) => style.shadow)) {
		const { blurRad, dist, dir, opacity } = WORD_ART_SHADOW;
		const old = isEffectOff(run.textShadow) ? undefined : run.textShadow;
		const srgb = wordArtRgb(next.shadow);
		const alpha = old ? old.color?.alpha : OPAQUE - opacity;
		if (srgb)
			result.textShadow = {
				...(old ?? { blurRad, dist, dir }),
				color: { srgb, ...(alpha !== undefined && { alpha }) },
			};
		else delete result.textShadow;
	}
	if (!same((style) => style.glow)) {
		const { glow } = next;
		const srgb = wordArtRgb(glow?.color);
		if (glow && srgb)
			result.textGlow = {
				rad: glow.radiusEmu,
				color: { srgb, alpha: OPAQUE - (glow.opacity ?? 40_000) },
			};
		else delete result.textGlow;
	}
	if (!same((style) => style.reflection)) {
		const { reflection } = next;
		if (reflection)
			result.textReflection = {
				...{ blurRad: reflection.blurRadiusEmu ?? 0, dist: reflection.distanceEmu ?? 0 },
				...{ endPos: OPAQUE, sy: reflection.scaleY ?? -OPAQUE },
			};
		else delete result.textReflection;
	}
	return result;
}

/**
 * `paragraph` with `text`: what stays keeps its run, and a run left without text goes. One that was
 * empty takes the look of `letters`.
 */
function withText(paragraph: Paragraph, text: string, letters: Paragraph): Paragraph {
	if (textOf(paragraph) === text) return paragraph;
	const { revision: _revision, ...look } = letters.runs.find((run) => !isDeleted(run))!;
	const runs = paragraph.runs.some((run) => !isDeleted(run))
		? paragraph.runs
		: [...paragraph.runs, { ...look, text: '' }];
	const parts = spreadText(
		runs.filter((run) => !isDeleted(run)).map((run) => run.text),
		text,
	);
	const next = runs.map((run) => {
		if (isDeleted(run)) return run;
		const { literalSoftHyphens: _hyphens, ...rest } = run;
		return { ...rest, text: parts.shift()! };
	});
	const kept = next.filter((run) => run.text);
	return { ...paragraph, runs: kept.length ? kept : next.slice(0, 1) };
}

/** The paragraphs of the changed text, each like the one its line was in. */
function rewritten(paragraphs: readonly Paragraph[], text: string): Paragraph[] {
	const letters = paragraphs.find((paragraph) => textOf(paragraph))!;
	const lines = text.split('\n');
	const owners = paragraphs.flatMap((paragraph) =>
		textOf(paragraph)
			.split('\n')
			.map((line) => ({ line, paragraph })),
	);
	if (lines.length === owners.length) {
		// A paragraph with line breaks keeps them.
		let at = 0;
		return paragraphs.map((paragraph) => {
			const count = textOf(paragraph).split('\n').length;
			return withText(paragraph, lines.slice(at, (at += count)).join('\n'), letters);
		});
	}
	const sources = lineSources(
		lines,
		owners.map(({ line }) => line),
	);
	const used = new Set<string>();
	const ids = new Set(paragraphs.map(({ id }) => id));
	return lines.map((line, index) => {
		const source = owners[sources[index] ?? 0]!.paragraph;
		let { id } = source;
		for (let copy = 1; used.has(id) || (id !== source.id && ids.has(id)); copy++)
			id = `${source.id}-${copy}`;
		used.add(id);
		if (id === source.id) return withText(source, line, letters);
		// A bookmark or a permission stays with the first of the two.
		const { bookmarks: _marks, bookmarkAnchors: _anchors, permissions: _rights, ...copy } = source;
		return withText({ ...copy, id }, line, letters);
	});
}

/** `content` with what differs between `next` and the WordArt it holds. */
export function editOfficeWordArt(
	content: TextBoxContent,
	next: WordArtText,
	document?: WordArtDocument,
): TextBoxContent {
	const paragraphs = lettersOf(content);
	const prior = officeWordArt(content, document);
	if (!paragraphs || !prior) return content;
	const blocks = (next.text === prior.text ? paragraphs : rewritten(paragraphs, next.text)).map(
		(paragraph) => ({
			...paragraph,
			runs: paragraph.runs.map((run) => restyled(run, next.style, prior.style)),
		}),
	);
	const { textWarp: _warp, wordArt: _style, ...rest } = content;
	const { warp } = next.style;
	return { ...rest, ...(warp && { textWarp: warp }), blocks };
}
