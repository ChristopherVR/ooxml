// A mail body's HTML as printable blocks, without a DOM: the element tree (`html-tree`) styled by
// the cascade (`html-style`, `computed-style`) and turned into paragraphs of styled runs, lists,
// rules, pictures, decorated boxes and tables (`html-table`). Nothing is fetched or executed: the
// shared tokenizer drops scripts, and pictures are only named here.

import { computeStyle, type BoxState, type TextState } from './computed-style';
import type { EmailBlock, EmailHtmlFlow, EmailInline } from './html-blocks';
import { Builder } from './html-builder';
import { flexBlock } from './html-flex';
import { boxStyle, localPicture, spacing, type FlowContext } from './html-flow-style';
import { elementDeclarations, readEmailStyleSheet } from './html-style';
import { emailTable } from './html-table';
import { parseHtmlTree, type HtmlElement, type HtmlNode } from './html-tree';

export type * from './html-blocks';

export interface EmailHtmlOptions {
	/** Bounds the markup read, for hostile input; 200 000 tokens by default. */
	maxTokens?: number;
	/** The body font size in points; 11 by default. */
	fontSize?: number;
}

const BULLET = String.fromCharCode(0x2022);

const BLOCKS = new Set(
	(
		'p div section article header footer main nav aside center address figure figcaption dl dt dd ' +
		'body html form fieldset blockquote pre li ul ol h1 h2 h3 h4 h5 h6 td th tr tbody thead tfoot caption'
	).split(' '),
);

const round = (value: number) => Math.round(value * 100) / 100;

/** Walk `node` into `builder`. */
function walk(builder: Builder, node: HtmlNode, parent: TextState): void {
	if (typeof node === 'string') {
		builder.text(node, parent);
		return;
	}
	const context = builder.context;
	const { name } = node;
	const { text, box } = computeStyle(elementDeclarations(node, context.sheet), parent);
	if (box.hidden) return;
	if (box.backgroundImage && !(box.backgroundUrl && localPicture(box.backgroundUrl)))
		context.simplified.add(
			'Background pictures on the web are not downloaded; their colour is printed.',
		);
	if (name === 'a') {
		const href = node.attrs.get('href');
		if (href) text.href = href;
	}
	if (name === 'br') {
		if (/^(left|right|all|both)$/i.test(node.attrs.get('clear') ?? '')) {
			builder.flush();
			builder.clear = true;
		} else builder.inline({ kind: 'break' }, text);
		return;
	}
	if (name === 'img') {
		image(builder, node, text, box);
		return;
	}
	if (name === 'hr') {
		builder.push({
			kind: 'rule',
			...(box.background && { color: box.background }),
			...(box.height && { thickness: box.height }),
			...spacing(box),
		});
		return;
	}
	if (box.clear) builder.clear = true;
	if (name === 'table' && !box.display?.startsWith('inline')) {
		const table = emailTable(node, text, box, context, blocksOf);
		if (box.float && (table.kind === 'table' || table.kind === 'box')) {
			table.style.float = box.float;
			builder.float(table);
		} else builder.push(table);
		return;
	}
	const display = box.display;
	if (display === 'flex' || display === 'inline-flex') {
		const row = flexBlock(node, text, box, context, blocksOf);
		if (row) {
			if (box.float && (row.kind === 'box' || row.kind === 'table')) {
				row.style = { ...row.style, float: box.float };
				builder.float(row);
			} else builder.push(row);
			return;
		}
	}
	if (display === 'grid' || display === 'inline-grid')
		context.simplified.add('Grid layouts are printed as one block under another.');
	if (box.float) {
		// A floated element is a box, whatever its kind.
		const inner = new Builder(context);
		for (const child of node.children) walk(inner, child, text);
		inner.flush();
		const style = { ...boxStyle(box, text), float: box.float };
		builder.float({ kind: 'box', blocks: inner.blocks, style, ...spacing(box) });
		return;
	}
	const block = display === 'block' || (BLOCKS.has(name) && !display?.startsWith('inline'));
	if (!block) {
		walkInline(builder, node, text, box);
		return;
	}
	if (name === 'ul' || name === 'ol') {
		builder.flush();
		const start = Number.parseInt(node.attrs.get('start') ?? '1', 10);
		const pushed = builder.lists.length < 32;
		if (pushed)
			builder.lists.push({ ordered: name === 'ol', next: Number.isFinite(start) ? start : 1 });
		for (const child of node.children) walk(builder, child, text);
		builder.flush();
		if (pushed) builder.lists.pop();
		return;
	}
	const style = boxStyle(box, text);
	if (style || name === 'blockquote') {
		const inner = new Builder(context);
		inner.lists.push(...builder.lists.map((list) => ({ ...list })));
		inner.heading = builder.heading;
		for (const child of node.children) walk(inner, child, text);
		inner.flush();
		builder.push({ kind: 'box', blocks: inner.blocks, style: style ?? {}, ...spacing(box) });
		return;
	}
	builder.flush();
	const from = builder.blocks.length;
	if (name === 'li') {
		const list = builder.lists.at(-1);
		builder.marker = list?.ordered ? `${list.next++}.` : BULLET;
	}
	const heading = /^h([1-6])$/.exec(name);
	const outerHeading = builder.heading;
	if (heading) builder.heading = Number(heading[1]);
	for (const child of node.children) walk(builder, child, text);
	if (name === 'li' && builder.marker) builder.paragraph(text);
	builder.flush();
	builder.marker = undefined;
	builder.heading = outerHeading;
	// Floats keep their own margins: the element's go to the blocks that flow.
	const added = builder.blocks.slice(from).filter((block) => !floats(block));
	const { spaceBefore, spaceAfter } = spacing(box);
	const first = added[0];
	const last = added.at(-1);
	if (first && spaceBefore) first.spaceBefore = Math.max(first.spaceBefore ?? 0, spaceBefore);
	if (last && spaceAfter) last.spaceAfter = Math.max(last.spaceAfter ?? 0, spaceAfter);
}

const floats = (block: EmailBlock) =>
	(block.kind === 'box' || block.kind === 'table') && block.style.float !== undefined;

function image(builder: Builder, node: HtmlElement, text: TextState, box: BoxState): void {
	const src = node.attrs.get('src') ?? '';
	const alt = node.attrs.get('alt');
	const px = (value: number | undefined) => (value ? round(value / 0.75) : undefined);
	const width = box.width && 'pt' in box.width ? px(box.width.pt) : undefined;
	const height = px(box.height);
	const picture: EmailInline = {
		kind: 'image',
		src,
		...(alt && { alt }),
		...(width && { width }),
		...(height && { height }),
	};
	if (box.float) {
		const [top, right, bottom, left] = box.margin.map((side) =>
			typeof side === 'number' ? round(Math.min(Math.max(side, 0), 500)) : 0,
		) as [number, number, number, number];
		builder.float({
			kind: 'box',
			blocks: [{ kind: 'paragraph', inlines: [picture], indent: 0 }],
			style: {
				float: box.float,
				...(left && { marginLeft: left }),
				...(right && { marginRight: right }),
			},
			...(top && { spaceBefore: top }),
			...(bottom && { spaceAfter: bottom }),
		});
		return;
	}
	builder.emitSpace();
	builder.inline(picture, text);
}

/** An inline element: its children join the paragraph, padded and painted with its background. */
function walkInline(builder: Builder, node: HtmlElement, text: TextState, box: BoxState): void {
	const background = box.background;
	if (!background) {
		for (const child of node.children) walk(builder, child, text);
		return;
	}
	const pad = Math.min(Math.max(box.padding[0], box.padding[2]), 100);
	const own: TextState = { ...text, background, backgroundPad: pad };
	const space = (width: number) => {
		if (width > 0) builder.inline({ kind: 'space', width, background, backgroundPad: pad }, own);
	};
	builder.emitSpace();
	space(Math.min(box.padding[3], 200));
	for (const child of node.children) walk(builder, child, own);
	space(Math.min(box.padding[1], 200));
}

/** The blocks of `nodes` in a new container (a table cell). */
export function blocksOf(nodes: readonly HtmlNode[], text: TextState, context: FlowContext) {
	const builder = new Builder(context);
	for (const node of nodes) walk(builder, node, text);
	builder.flush();
	return builder.blocks;
}

/** The printable blocks of an HTML mail body (a number is `maxTokens`, as in 2.10). */
export function emailHtmlBlocks(
	html: string,
	settings: EmailHtmlOptions | number = {},
): EmailHtmlFlow {
	const options = typeof settings === 'number' ? { maxTokens: settings } : settings;
	const base = Math.min(Math.max(options.fontSize ?? 11, 4), 72);
	const sheet = readEmailStyleSheet(html);
	const context: FlowContext = { sheet, simplified: new Set(), base, tables: 0, cells: 0 };
	if (sheet.skipped)
		context.simplified.add('Style rules with descendant or state selectors are not applied.');
	const root = parseHtmlTree(html, options.maxTokens);
	const text: TextState = {
		size: base,
		families: [],
		bold: false,
		italic: false,
		underline: false,
		strike: false,
		pre: false,
	};
	const blocks = blocksOf(root.children, text, context);
	if (sheet.limited)
		context.simplified.add('The style sheet is too large: some of its rules are not applied.');
	return { blocks, simplified: [...context.simplified] };
}

/** A plain-text body as paragraphs: one per line, blank lines kept. */
export function emailTextBlocks(text: string): EmailBlock[] {
	return text.split(/\r\n|\r|\n/).map((line) => ({
		kind: 'paragraph' as const,
		inlines: line ? [{ kind: 'text' as const, text: line.replace(/\t/g, '    ') }] : [],
		indent: 0,
		preformatted: true,
	}));
}
