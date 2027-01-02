import type { VisioParagraph, VisioText, VisioTextRun } from 'ooxml-core/visio';
import { runBaselineShift } from 'ooxml-core/visio/ui';
import { visioFontStack } from './font-stack';
import { mixedFontRise } from './paragraph-layout';
import { safeColor } from './render-svg';
import { measureBrowserText, measureVerticalText } from './text-layout';

/**
 * The text of a shape as an editable element shows it: a block for each paragraph and in it a span
 * for each run. The characters of the blocks, with a line break between them, are the text.
 */

/** What a block was painted from, to leave the ones that did not change alone. */
const painted = new WeakMap<Element, string>();

type Style = Record<string, string>;
const css = (style: Style): string =>
	Object.entries(style)
		.filter(([, value]) => value)
		.map(([name, value]) => `${name}:${value}`)
		.join(';');

function runStyle(run: VisioTextRun, scale: number): Style {
	const size = run.fontSize * scale;
	const lines = [
		run.underline || run.doubleUnderline ? 'underline' : '',
		run.strikethrough || run.doubleStrikethrough ? 'line-through' : '',
		run.overline ? 'overline' : '',
	].filter(Boolean);
	const small = run.position ? (run.positionSize ?? 0.65) : 1;
	const opacity = run.opacity ?? 1;
	const color = safeColor(run.color);
	return {
		'font-family': visioFontStack(run.fontFamily, run.fallbackFont),
		'font-size': `${size * small}px`,
		color: opacity < 1 ? `color-mix(in srgb, ${color} ${opacity * 100}%, transparent)` : color,
		'font-weight': run.bold ? 'bold' : 'normal',
		'font-style': run.italic ? 'italic' : 'normal',
		'text-decoration-line': lines.join(' '),
		'text-decoration-style': run.doubleUnderline || run.doubleStrikethrough ? 'double' : '',
		'letter-spacing': run.letterSpacing ? `${run.letterSpacing * scale}px` : '',
		// Spaces are made wider or narrower in their place: a line can break at them.
		'word-spacing': run.fontScale
			? `${measureBrowserText(' ', { ...run, letterSpacing: 0, fontScale: 1 }) * (run.fontScale - 1) * scale}px`
			: '',
		'vertical-align': run.position ? `${-runBaselineShift(run) * scale}px` : '',
		'text-transform':
			run.textCase === 'all-caps'
				? 'uppercase'
				: run.textCase === 'initial-caps'
					? 'capitalize'
					: '',
		'font-variant-caps': run.textCase === 'small-caps' ? 'small-caps' : '',
	};
}

function paragraphStyle(paragraph: VisioParagraph, text: VisioText, scale: number, rise: number) {
	const { direction, horizontalAlign: align, lineSpacing: spacing } = paragraph;
	const px = (inches: number) => (inches ? `${inches * scale}px` : '');
	return {
		direction,
		// Left is where a line starts: the right side of right-to-left text.
		'text-align':
			align === 'distributed'
				? 'justify'
				: align === 'left'
					? 'start'
					: align === 'right'
						? 'end'
						: align,
		'line-height': !spacing.value
			? ''
			: spacing.kind === 'exact'
				? `${spacing.value * scale}px`
				: String(spacing.value * rise),
		'padding-inline': `${px(paragraph.indentLeft) || 0} ${px(paragraph.indentRight) || 0}`,
		'text-indent': px(paragraph.indentFirst),
		'margin-block': `${px(paragraph.spaceBefore) || 0} ${px(paragraph.spaceAfter) || 0}`,
		'tab-size': px(text.defaultTabStop ?? 0.5),
	};
}

/** The bullet stands in front of the text without being a part of it. */
function bulletOf(
	{ bullet, indentFirst }: VisioParagraph,
	scale: number,
	stretch: string,
): HTMLElement | undefined {
	if (!bullet) return undefined;
	const mark = document.createElement('span');
	mark.className = 'bullet';
	mark.contentEditable = 'false';
	mark.setAttribute('aria-hidden', 'true');
	mark.dataset.bullet = bullet.glyph?.text ?? bullet.text;
	const gap = bullet.offset || Math.max(0, -indentFirst) || bullet.fontSize;
	mark.style.cssText = css({
		'font-family': visioFontStack(bullet.glyph?.fontFamily ?? bullet.fontFamily),
		'font-size': `${bullet.fontSize * scale}px`,
		'min-width': `${gap * scale}px`,
		'--bullet-stretch': stretch,
	});
	return mark;
}

/** One paragraph as markup-free data; equal data is painted the same. */
interface Block {
	key: string;
	paragraph: VisioParagraph;
	spans: Span[];
	/** Whether its letters are made wider or narrower; else they are shown as they are. */
	stretches: boolean;
}
interface Span {
	style: string;
	text: string;
	/** The format of letters that are made wider or narrower. */
	stretched?: VisioTextRun;
}

/** A word, or one character of a script that breaks lines anywhere. */
const PIECES =
	/\s+|[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]|[^\s\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]+/gu;
/** Characters of a text that are stretched: each word is measured and an element of its own. */
const MAX_STRETCHED = 20_000;
/** An element between right-to-left words would end up in another order. */
const RIGHT_TO_LEFT = /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}]/u;

const stretchOf = (run: VisioTextRun | undefined, vertical: boolean | undefined): string =>
	run?.fontScale ? `scale(${vertical ? `1,${run.fontScale}` : `${run.fontScale},1`})` : '';

/**
 * The words of a run with a character scale. CSS makes the letters wider only where they are, so each
 * word gets the room that they take then.
 */
function stretchedWords(
	run: VisioTextRun,
	content: string,
	text: VisioText,
	scale: number,
): Node[] {
	const measure = text.vertical ? measureVerticalText : measureBrowserText;
	const { fontScale = 1, letterSpacing = 0 } = run;
	return (content.match(PIECES) ?? []).map((piece) => {
		if (!piece.trim()) return document.createTextNode(piece);
		const word = document.createElement('span');
		const room = measure(piece, run);
		const spacing = letterSpacing / fontScale;
		word.style.cssText = css({
			display: 'inline-block',
			'text-indent': '0',
			'text-decoration': 'inherit',
			'letter-spacing': letterSpacing ? `${spacing * scale}px` : '',
			'margin-inline': `${((room - room / fontScale) / 2) * scale}px`,
			transform: stretchOf(run, text.vertical),
		});
		word.textContent = piece;
		return word;
	});
}

function blocksOf(text: VisioText, scale: number): Block[] {
	const rise = mixedFontRise(text);
	const blocks: Block[] = [];
	const paragraphs = text.paragraphs ?? [];
	const styles = text.runs.map((run) => css(runStyle(run, scale)));
	const scaled = text.runs.reduce((sum, own) => sum + (own.fontScale ? own.text.length : 0), 0);
	let run = 0;
	let runStart = 0;
	for (const paragraph of paragraphs) {
		const spans: Block['spans'] = [];
		while (run < text.runs.length && runStart + text.runs[run]!.text.length <= paragraph.start)
			if (run === text.runs.length - 1) break;
			else runStart += text.runs[run++]!.text.length;
		for (let index = run, at = runStart; index < text.runs.length; index++) {
			const own = text.runs[index]!.text;
			if (at > paragraph.end || (at === paragraph.end && spans.length)) break;
			const part = own.slice(Math.max(0, paragraph.start - at), Math.max(0, paragraph.end - at));
			const last = spans.at(-1);
			if (last && last.style === styles[index]) last.text += part;
			else if (part || (!spans.length && at + own.length >= paragraph.end))
				spans.push({
					style: styles[index]!,
					text: part,
					...(text.runs[index]!.fontScale && { stretched: { ...text.runs[index]!, text: '' } }),
				});
			at += own.length;
		}
		if (spans.length > 1 && !spans[0]!.text) spans.shift();
		const style = css(paragraphStyle(paragraph, text, scale, rise));
		const stretches =
			scaled > 0 && scaled <= MAX_STRETCHED && !spans.some((span) => RIGHT_TO_LEFT.test(span.text));
		blocks.push({
			key: JSON.stringify([style, paragraph.bullet, spans, stretches]),
			paragraph,
			spans,
			stretches,
		});
	}
	return blocks;
}

function elementOf(block: Block, text: VisioText, scale: number, rise: number): HTMLElement {
	const element = document.createElement('div');
	element.style.cssText = css(paragraphStyle(block.paragraph, text, scale, rise));
	const bullet = bulletOf(
		block.paragraph,
		scale,
		stretchOf(block.spans[0]?.stretched, text.vertical),
	);
	if (bullet) element.append(bullet);
	for (const { style, text: content, stretched } of block.spans) {
		const span = document.createElement('span');
		span.style.cssText = style;
		if (content && stretched && block.stretches)
			span.append(...stretchedWords(stretched, content, text, scale));
		else {
			if (stretched) span.style.wordSpacing = '';
			// A line without characters is as high as its format makes it.
			span.append(content || document.createElement('br'));
		}
		element.append(span);
	}
	painted.set(element, block.key);
	return element;
}

/**
 * Show `text` in `box`, with `scale` pixels to an inch. Paragraphs that stay the same are kept. Whether
 * any was not.
 */
export function paintText(box: HTMLElement, text: VisioText, scale: number): boolean {
	const blocks = blocksOf(text, scale);
	const old = Array.from(box.children);
	const same = (element: Element | undefined, block: Block | undefined) =>
		!!element && !!block && painted.get(element) === block.key;
	if (box.childNodes.length !== old.length) {
		// Something else than our paragraphs came in: start again.
		box.replaceChildren();
		old.length = 0;
	}
	let start = 0;
	while (start < old.length && same(old[start], blocks[start])) start++;
	let end = 0;
	while (
		end < old.length - start &&
		end < blocks.length - start &&
		same(old.at(-1 - end), blocks.at(-1 - end))
	)
		end++;
	for (const element of old.slice(start, old.length - end)) element.remove();
	const rise = start < blocks.length - end ? mixedFontRise(text) : 1;
	const next = box.children[start] ?? null;
	for (const block of blocks.slice(start, blocks.length - end))
		box.insertBefore(elementOf(block, text, scale, rise), next);
	return start + end < Math.max(old.length, blocks.length);
}

/** Paint every paragraph again next time: the browser itself changed the elements. */
export function forgetPaint(box: HTMLElement): void {
	for (const element of Array.from(box.children)) painted.delete(element);
}
