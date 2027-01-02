/**
 * notes-html.ts: framework-agnostic HTML <-> segment bridge for the rich
 * speaker-notes contentEditable editor, shared by every binding.
 *
 * {@link seedNotesEditor} fills the editor and remembers the segments it was
 * filled with. Each run and paragraph in the DOM names the one it shows, and
 * the browser copies that name when it splits a line or a run, so
 * {@link parseSegmentsFromRichEditor} reads back the original segment with only
 * the text and the bold, italic, underline or strikethrough that changed. What
 * the editor cannot show (language, superscript, theme colours, fields,
 * paragraph spacing) survives, and what it only shows (the notes master's
 * defaults) is never saved. Text with no original, such as a paste, takes its
 * format from its CSS.
 */

import type { PptxTextStyleLevels, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { srgbHexColor } from 'ooxml-core/pptx';

import { resolveHyperlinkHref } from '../hyperlink-security';
import { notesEquationMarkup } from './notes-equation';
import { applyNotesLevelDefaults, resolveNotesLevelStyle } from './notes-style-cascade';
import {
	INDENT_PX,
	PX_TO_PT,
	escapeHtml,
	normalizeSegments,
	paragraphBreak,
	paragraphFields,
	segmentsToParagraphs,
	withoutEquation,
	withoutParagraphFields,
} from './notes-utils';
import {
	mathText,
	rememberEquations,
	rememberedEquation,
	withoutDrawnMath,
} from './pasted-equations';

/** What an editor was filled with, by the index its runs and paragraphs carry. */
interface NotesSeed {
	token: string;
	/** The segments as they are saved. */
	segments: TextSegment[];
	/** The same segments as shown, with the notes master's defaults. */
	shown: TextSegment[];
}

const seeds = new WeakMap<HTMLElement, NotesSeed>();

/** Show `segments` in a contentEditable editor; `notesStyle` only affects how they look. */
export function seedNotesEditor(
	editor: HTMLElement,
	segments: TextSegment[],
	notesStyle?: PptxTextStyleLevels,
): void {
	const originals = normalizeSegments(segments);
	const shown = applyNotesLevelDefaults(originals, resolveNotesLevelStyle(notesStyle, 0));
	// Random, so a run pasted from another slide's notes is not taken for one of these.
	const token = crypto.getRandomValues(new Uint32Array(2)).join('-');
	seeds.set(editor, { token, segments: originals, shown });
	rememberEquations(token, originals);
	// Built by the serialiser below: text is escaped, links and CSS values are allow-listed.
	editor.innerHTML = segmentsToEditorHtml(shown, token);
}

/**
 * Whitelist of CSS values safe to inline into a `style` attribute that the
 * browser will then parse for a contentEditable surface. Values from PPTX text
 * styles flow through this gate before being interpolated; anything containing
 * CSS-attribute control characters (semicolons, quotes, parens, angle brackets)
 * is dropped to prevent CSS-injection or attribute-break-out.
 */
const CSS_VALUE_SAFE = /^[a-zA-Z0-9 _,.\-+#'%/]{1,100}$/u;
function isCssValueSafe(value: string | number | undefined | null): boolean {
	if (value === undefined || value === null) {
		return false;
	}
	const str = String(value);
	return str.length > 0 && CSS_VALUE_SAFE.test(str);
}

/* ------------------------------------------------------------------ */
/*  Reading the editor back                                            */
/* ------------------------------------------------------------------ */

const FLAGS = ['bold', 'italic', 'underline', 'strikethrough'] as const;

/** The format the DOM gives a piece of text. */
interface DomFormat extends Pick<TextStyle, (typeof FLAGS)[number]> {
	color?: string;
	fontSize?: number;
	fontFamily?: string;
	hyperlink?: string;
	/** Index of the seeded run the text is in. */
	run?: number | undefined;
}

const TAG_FLAGS: Readonly<Record<string, (typeof FLAGS)[number]>> = {
	b: 'bold',
	strong: 'bold',
	i: 'italic',
	em: 'italic',
	u: 'underline',
	a: 'underline',
	s: 'strikethrough',
	strike: 'strikethrough',
	del: 'strikethrough',
};

/** A CSS font size in pixels; relative sizes have no meaning in the file. */
function fontSizePx(value: string): number | undefined {
	const { size, unit } = /^(?<size>\d+(?:\.\d+)?)(?<unit>px|pt)$/u.exec(value)?.groups ?? {};
	return size && Number(size) > 0 ? Number(size) / (unit === 'pt' ? PX_TO_PT : 1) : undefined;
}

function readFormat(element: HTMLElement, inherited: DomFormat): DomFormat {
	const format = { ...inherited };
	const tag = element.tagName.toLowerCase();
	const flag = Object.hasOwn(TAG_FLAGS, tag) ? TAG_FLAGS[tag] : undefined;
	if (flag) {
		format[flag] = true;
	}
	if (tag === 'a') {
		const href = resolveHyperlinkHref(element.getAttribute('href') ?? undefined);
		if (href) {
			format.hyperlink = href;
		}
	}
	const css = element.style;
	if (css.fontWeight) {
		format.bold = css.fontWeight === 'bold' || Number(css.fontWeight) >= 600;
	}
	if (css.fontStyle) {
		format.italic = css.fontStyle === 'italic';
	}
	const decoration = `${css.textDecoration} ${css.textDecorationLine}`;
	if (decoration.includes('underline')) {
		format.underline = true;
	}
	if (decoration.includes('line-through')) {
		format.strikethrough = true;
	}
	// The colour every link is shown in is not the text's own.
	const color = tag === 'a' ? undefined : srgbHexColor(css.color);
	if (color) {
		format.color = `#${color}`;
	}
	const fontSize = fontSizePx(css.fontSize);
	if (fontSize) {
		format.fontSize = fontSize;
	}
	const family = css.fontFamily
		.split(',')[0]!
		.trim()
		.replace(/^["']|["']$/gu, '');
	if (family && !/^(?:inherit|initial|unset|system-ui|serif|sans-serif|monospace)$/u.test(family)) {
		format.fontFamily = family;
	}
	return format;
}

/** The style of a piece no segment was seeded for. A link is shown underlined as it is. */
function ownStyle({ run: _run, ...style }: DomFormat): TextStyle {
	if (style.hyperlink) {
		delete style.underline;
	}
	return style;
}

/** The seeded segment behind `text`, with what the DOM shows differently from how it was shown. */
function editedRun(
	original: TextSegment,
	shown: TextSegment,
	text: string,
	format: DomFormat,
): TextSegment {
	const segment = withoutParagraphFields(original);
	const { style } = segment;
	const link = resolveHyperlinkHref(shown.style.hyperlink);
	for (const flag of FLAGS) {
		const was = Boolean(shown.style[flag]) || (flag === 'underline' && Boolean(link));
		const now = Boolean(format[flag]);
		if (was !== now && !(flag === 'underline' && now && format.hyperlink)) {
			style[flag] = now;
			if (style.authoredRunStyle) {
				style.authoredRunStyle = { ...style.authoredRunStyle, [flag]: now };
			}
		}
	}
	if (format.hyperlink && format.hyperlink !== link) {
		style.hyperlink = format.hyperlink;
		delete style.hyperlinkRId;
		delete style.hyperlinkAction;
		delete style.hyperlinkTooltip;
	}
	segment.text = text;
	if (text !== original.text) {
		// A field whose text was edited is that text.
		delete segment.fieldType;
		delete segment.fieldGuid;
		delete segment.fieldGuidAttr;
		delete segment.fieldParagraphPropertiesXml;
		// The same goes for an equation.
		return withoutEquation(segment);
	}
	return segment;
}

/** The equation that a locked `piece` of the editor shows, seeded or pasted. */
export function shownEquation(editor: HTMLElement, piece: HTMLElement): TextSegment | undefined {
	const { run = '', equation } = piece.dataset;
	const [token, index] = run.split(':');
	const seed = seeds.get(editor);
	const seeded = seed && token === seed.token ? seed.segments[Number(index)] : undefined;
	if (seeded) return seeded.equationXml ? seeded : undefined;
	return equation === undefined ? undefined : rememberedEquation(run);
}

const BLOCK = /^(?:div|p|li|h[1-6]|blockquote|pre)$/u;

interface ReadParagraph {
	/** The paragraph's own fields, for its first segment. */
	fields: Partial<TextSegment>;
	margin?: number | undefined;
	runs: TextSegment[];
	last?: { run: number | undefined; format: string } | undefined;
}

/**
 * @param seeded The editor that `root` is a piece of a copy of.
 * @param styleOf What is taken of the style of text that was not seeded.
 */
export function parseSegmentsFromRichEditor(
	root: HTMLElement,
	seeded: HTMLElement = root,
	styleOf: (style: TextStyle) => TextStyle = (style) => style,
): TextSegment[] {
	const seed = seeds.get(seeded);
	const seededIndex = (value: string | undefined): number | undefined => {
		const [token, index] = value?.split(':') ?? [];
		return seed && token === seed.token && seed.segments[Number(index)] ? Number(index) : undefined;
	};
	const paragraphs: ReadParagraph[] = [];
	let current: ReadParagraph | undefined;

	const blockParagraph = (block: HTMLElement): ReadParagraph => {
		const { para, bulletType, indentLevel } = block.dataset;
		const index = seededIndex(para);
		if (index !== undefined) {
			const carrier = seed!.segments[index]!;
			return {
				fields: paragraphFields(carrier),
				margin: carrier.style.paragraphMarginLeft,
				runs: [],
			};
		}
		return {
			fields:
				bulletType === 'bullet'
					? { bulletInfo: { char: '•' } }
					: bulletType === 'numbered'
						? { bulletInfo: { autoNumType: 'arabicPeriod' } }
						: {},
			margin: (Number.parseInt(indentLevel ?? '', 10) || 0) * INDENT_PX || undefined,
			runs: [],
		};
	};
	const close = (): void => {
		if (current) {
			paragraphs.push(current);
		}
		current = undefined;
	};
	const add = (segment: TextSegment, format: DomFormat): void => {
		current ??= { fields: {}, runs: [] };
		const { run, ...look } = format;
		const key = JSON.stringify(look);
		const previous = current.runs.at(-1);
		if (
			previous &&
			run !== undefined &&
			// Two copies of an equation are two equations.
			!segment.equationXml &&
			!segment.isLineBreak &&
			!previous.isLineBreak &&
			current.last?.run === run &&
			current.last.format === key
		) {
			// The browser split one run into several text nodes.
			const text = previous.text + segment.text;
			current.runs[current.runs.length - 1] = editedRun(
				seed!.segments[run]!,
				seed!.shown[run]!,
				text,
				format,
			);
			return;
		}
		current.runs.push(segment);
		current.last = { run, format: key };
	};

	const addText = (text: string, inherited: DomFormat): void => {
		if (!text) {
			return;
		}
		const { run } = inherited;
		add(
			run === undefined
				? { text, style: styleOf(ownStyle(inherited)) }
				: editedRun(seed!.segments[run]!, seed!.shown[run]!, text, inherited),
			inherited,
		);
	};

	const walk = (node: Node, inherited: DomFormat, block: HTMLElement): void => {
		if (node.nodeType === Node.TEXT_NODE) {
			addText(node.textContent ?? '', inherited);
			return;
		}
		if (node instanceof Element && node.localName === 'math') {
			addText(mathText(node), inherited);
			return;
		}
		if (!(node instanceof HTMLElement) || node.dataset.notesMarker !== undefined) {
			return;
		}
		const run = seededIndex(node.dataset.run);
		if (node.tagName === 'BR') {
			if (endsBlock(node, block)) {
				// The browser's placeholder for an empty line or a line break at the end.
				current ??= { fields: {}, runs: [] };
			} else if (block === root) {
				current ??= { fields: {}, runs: [] };
				close();
			} else {
				const source = run ?? inherited.run;
				const style = source === undefined ? {} : seed!.segments[source]!.style;
				add(
					run === undefined
						? { text: '\n', style: { ...style }, isLineBreak: true }
						: withoutParagraphFields(seed!.segments[run]!),
					{},
				);
			}
			return;
		}
		if (run !== undefined && node.dataset.equation !== undefined) {
			// The maths shown is not text: the piece is the equation, with the format it has now.
			const format = readFormat(node, { ...inherited, run });
			const original = seed!.segments[run]!;
			add(editedRun(original, seed!.shown[run]!, original.text, format), format);
			return;
		}
		const pasted =
			node.dataset.equation === undefined ? undefined : rememberedEquation(node.dataset.run);
		if (pasted) {
			const style = styleOf(ownStyle(readFormat(node, inherited)));
			add({ ...pasted, style }, style);
			return;
		}
		const isBlock = BLOCK.test(node.tagName.toLowerCase());
		if (isBlock) {
			// A block that only wraps other blocks is not a line of its own.
			if (current?.runs.length) {
				close();
			}
			current = blockParagraph(node);
		}
		const format = readFormat(node, run === undefined ? inherited : { ...inherited, run });
		for (const child of isBlock ? node.childNodes : withoutDrawnMath(node)) {
			walk(child, format, isBlock ? node : block);
		}
		if (isBlock) {
			close();
		}
	};

	for (const child of root.childNodes) {
		walk(child, {}, root);
	}
	close();

	return normalizeSegments(
		paragraphs.flatMap(({ fields, margin, runs }, index) => {
			const [first = { text: '', style: {} }, ...rest] = runs;
			const start: TextSegment = {
				...fields,
				...first,
				style: margin === undefined ? first.style : { ...first.style, paragraphMarginLeft: margin },
			};
			return [...(index > 0 ? [paragraphBreak()] : []), start, ...rest];
		}),
	);
}

/** Whether nothing follows `node` in its line. */
function endsBlock(node: Node, block: HTMLElement): boolean {
	for (let at: Node | null = node; at && at !== block; at = at.parentNode) {
		for (let next = at.nextSibling; next; next = next.nextSibling) {
			if (next.nodeType !== Node.TEXT_NODE || next.textContent) {
				return false;
			}
		}
	}
	return true;
}

/* ------------------------------------------------------------------ */
/*  Segments -> editor HTML (for contentEditable innerHTML)            */
/* ------------------------------------------------------------------ */

function runCss(style: TextStyle): string[] {
	const css: string[] = [];
	if (style.bold) {
		css.push('font-weight:700');
	}
	if (style.italic) {
		css.push('font-style:italic');
	}
	const decoration = [style.underline && 'underline', style.strikethrough && 'line-through'];
	if (decoration.some(Boolean)) {
		css.push(`text-decoration:${decoration.filter(Boolean).join(' ')}`);
	}
	if (style.baseline) {
		css.push(`vertical-align:${style.baseline > 0 ? 'super' : 'sub'}`);
	}
	if (style.color && isCssValueSafe(style.color)) {
		css.push(`color:${style.color}`);
	}
	if (style.fontSize && Number.isFinite(Number(style.fontSize))) {
		css.push(`font-size:${Number(style.fontSize)}px`);
	}
	if (style.fontFamily && isCssValueSafe(style.fontFamily)) {
		css.push(`font-family:${style.fontFamily}`);
	}
	return css;
}

const MARKER =
	'<span data-notes-marker style="margin-right:6px;color:#9ca3af" contenteditable="false">';

/** @param token Names the runs and paragraphs for {@link seedNotesEditor}. */
export function segmentsToEditorHtml(segments: TextSegment[], token?: string): string {
	const normalized = normalizeSegments(segments);
	let numbered = 0;
	let index = 0;

	return segmentsToParagraphs(normalized)
		.map((para) => {
			numbered = para.bulletType === 'numbered' ? numbered + 1 : 0;
			const attributes = token ? [`data-para="${token}:${index}"`] : [];
			const count = index;
			// Every segment is named by its place in the normalized list; a break takes one too.
			while (normalized[index] && !normalized[index]!.isParagraphBreak) {
				index += 1;
			}
			const runs = normalized.slice(count, index);
			index += 1;

			const runsHtml = runs
				.map((segment, position) => {
					const name = token ? ` data-run="${token}:${count + position}"` : '';
					if (segment.isLineBreak) {
						return `<br${name}>${position === runs.length - 1 ? '<br>' : ''}`;
					}
					const css = runCss(segment.style);
					const maths = notesEquationMarkup(segment);
					const text = maths || escapeHtml(segment.text);
					const locked = `${segment.fieldType || segment.equationXml ? ' contenteditable="false"' : ''}${maths && ' data-equation'}`;
					const link = resolveHyperlinkHref(segment.style.hyperlink);
					if (link) {
						const href = escapeHtml(link);
						const look = escapeHtml(
							[...css, 'color:#4a9eff', 'text-decoration:underline', 'cursor:pointer'].join(';'),
						);
						return `<a href="${href}" style="${look}" data-hyperlink="${href}"${name}${locked}>${text}</a>`;
					}
					const look = css.length > 0 ? ` style="${escapeHtml(css.join(';'))}"` : '';
					return `<span${look}${name}${locked}>${text}</span>`;
				})
				.join('');

			if (para.bulletType !== 'none') {
				attributes.push(`data-bullet-type="${para.bulletType}"`);
			}
			if (para.indentLevel > 0) {
				attributes.push(
					`data-indent-level="${para.indentLevel}"`,
					`style="padding-left:${para.indentLevel * INDENT_PX}px"`,
				);
			}
			const marker =
				para.bulletType === 'none'
					? ''
					: `${MARKER}${para.bulletType === 'bullet' ? '•' : `${numbered}.`}</span>`;
			const attrs = attributes.length > 0 ? ` ${attributes.join(' ')}` : '';
			return `<div${attrs}>${marker}${runsHtml || '<br />'}</div>`;
		})
		.join('');
}
