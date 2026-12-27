import type { VisioText, VisioTextRun } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import { matrix, safeColor, svgElement } from './render-svg';
import type { TextLayoutBudget } from './text-layout';
import { layoutParagraphs, type ParagraphLayout } from './paragraph-layout';
import { layoutTabbedLine } from './tab-layout';
import { runBaselineShift, runDisplaySize, runDisplayText, runSmallCaps } from './text-run-style';

/** The run spans of one row of text, with super- and subscript baseline shifts. */
function appendRuns(row: SVGElement, runs: readonly VisioTextRun[], text: VisioText): void {
	let shift = 0;
	for (const run of runs) {
		// Small caps: capitals, the lowercase letters of the run at 0.8 of its size (one span each).
		const pieces = runSmallCaps(run.text, run) ?? [
			{ text: runDisplayText(run.text, run), sizePx: 1 },
		];
		for (const piece of pieces) {
			const span = svgElement('tspan');
			span.textContent = piece.text;
			span.setAttribute('font-family', visioFontStack(run.fontFamily));
			span.setAttribute('font-size', String(runDisplaySize(run) * piece.sizePx));
			if (run.letterSpacing) span.setAttribute('letter-spacing', String(run.letterSpacing));
			// Super/subscript: relative dy moves the baseline and the next run moves it back.
			const target = runBaselineShift(run);
			if (target !== shift) span.setAttribute('dy', String(target - shift));
			shift = target;
			span.setAttribute('fill', safeColor(run.color));
			span.setAttribute('fill-opacity', String(run.opacity ?? text.opacity ?? 1));
			if (run.bold) span.setAttribute('font-weight', 'bold');
			if (run.italic) span.setAttribute('font-style', 'italic');
			if (run.underline || run.strikethrough)
				span.setAttribute(
					'text-decoration',
					run.underline
						? run.strikethrough
							? 'underline line-through'
							: 'underline'
						: 'line-through',
				);
			row.append(span);
		}
	}
}

/** One rectangle behind the whole block: as wide as its widest line, all its lines high. */
function appendBackground(
	group: SVGElement,
	text: VisioText,
	{ lines, height, top }: ParagraphLayout,
): void {
	let left = Infinity,
		right = -Infinity;
	for (const line of lines) {
		const filled = line.align === 'distributed' || (line.align === 'justify' && !line.last);
		const width = filled ? line.availableWidth : line.width;
		const x = line.x - (line.align === 'center' ? width / 2 : line.align === 'right' ? width : 0);
		left = Math.min(left, x);
		right = Math.max(right, x + width);
	}
	const rectangle = svgElement('rect');
	rectangle.setAttribute('x', String(left));
	rectangle.setAttribute('y', String(top));
	rectangle.setAttribute('width', String(right - left));
	rectangle.setAttribute('height', String(height));
	rectangle.setAttribute('fill', safeColor(text.backgroundColor!));
	rectangle.setAttribute('fill-opacity', String(text.backgroundOpacity ?? 1));
	group.append(rectangle);
}

/** Browser-font layout is approximate until compared with the licensed Visio reference corpus. */
export function renderText(
	text: VisioText,
	warnings: Set<string>,
	budget?: TextLayoutBudget,
): SVGGElement {
	const group = svgElement('g');
	group.setAttribute(
		'transform',
		`${matrix(text.transform)} translate(0 ${text.height}) scale(1 -1)`,
	);
	const bullets = svgElement('g');
	const node = svgElement('text');
	node.style.whiteSpace = 'pre';
	// Painted as measured (`measureBrowserText`): plain advances, as Visio draws text.
	node.style.fontKerning = 'none';
	node.style.fontVariantLigatures = 'none';
	node.setAttribute('font-family', visioFontStack(text.fontFamily));
	node.setAttribute('font-size', String(text.fontSize));
	node.setAttribute('fill', safeColor(text.color));
	if (text.outline) {
		node.setAttribute('stroke', safeColor(text.outline));
		node.setAttribute('stroke-width', String(1 / 72));
		node.setAttribute('stroke-linejoin', 'round');
		node.setAttribute('paint-order', 'stroke fill');
	}
	const effects = [
		text.shadow ? 'drop-shadow(1px 1px 1px #0008)' : '',
		text.glow ? 'drop-shadow(0 0 2px #ffc000)' : '',
	].filter(Boolean);
	if (effects.length) node.style.filter = effects.join(' ');
	let layout: ReturnType<typeof layoutParagraphs>;
	try {
		layout = layoutParagraphs(text, undefined, budget);
	} catch {
		warnings.add('Text was omitted because it exceeded the safe layout complexity limit.');
		return group;
	}
	const y = layout.top;
	if (text.backgroundColor) appendBackground(group, text, layout);
	for (const line of layout.lines) {
		const tabbed = layoutTabbedLine(line);
		const lineY = String(y + line.y);
		if (tabbed) {
			for (const part of tabbed) {
				const segment = svgElement('tspan');
				segment.setAttribute('x', String(part.x));
				segment.setAttribute('y', lineY);
				segment.setAttribute('direction', 'ltr');
				segment.setAttribute('text-anchor', 'start');
				appendRuns(segment, part.runs, text);
				node.append(segment);
			}
		} else {
			const row = svgElement('tspan');
			row.setAttribute('x', String(line.x));
			row.setAttribute('y', lineY);
			row.setAttribute('direction', line.direction);
			row.setAttribute('unicode-bidi', 'plaintext');
			const right = line.align === 'right';
			row.setAttribute(
				'text-anchor',
				line.align === 'center' ? 'middle' : right === (line.direction === 'rtl') ? 'start' : 'end',
			);
			if (line.align === 'justify' && !line.last) {
				const spaces = line.runs.reduce(
					(count, run) => count + (run.text.match(/\s/gu)?.length ?? 0),
					0,
				);
				if (spaces)
					row.setAttribute(
						'word-spacing',
						String(Math.max(0, (line.availableWidth - line.width) / spaces)),
					);
			}
			if (line.align === 'distributed') {
				row.setAttribute('textLength', String(line.availableWidth));
				row.setAttribute('lengthAdjust', 'spacing');
			}
			appendRuns(row, line.runs, text);
			node.append(row);
		}
		if (line.bullet) {
			const bullet = svgElement('text');
			bullet.textContent = line.bullet.text;
			bullet.setAttribute('x', String(line.bullet.x));
			bullet.setAttribute('y', String(y + line.y));
			bullet.setAttribute('font-family', visioFontStack(line.bullet.fontFamily));
			bullet.setAttribute('font-size', String(line.bullet.fontSize));
			bullet.setAttribute('fill', safeColor(text.color));
			bullet.setAttribute('fill-opacity', String(text.opacity ?? 1));
			bullets.append(bullet);
		}
	}
	warnings.add(
		'Text metrics and automatic wrapping use browser fonts; lines can break elsewhere when a font is missing.',
	);
	if (layout.overflows) warnings.add('Text exceeds its saved text-box height.');
	group.append(bullets, node);
	return group;
}
