/**
 * converted-text.ts: Convert to SmartArt while somebody else types in the text box.
 *
 * The room keeps the text of the box, where everybody's letters arrive as always, and the diagram
 * knows which text it was made of (`sourceText`). What differs between the two is brought into its
 * items, the same way for everybody. Whoever writes the diagram next writes the result.
 */
import {
	addDiagramNodeAfter,
	addDiagramNodeBefore,
	addDiagramNodeBelow,
	removeDiagramNode,
} from '../../../../diagram/edit/node-ops';
import type { PptxSmartArtData, PptxSmartArtNode, TextSegment } from '../../../index';
import { textSmartArtNodeText } from '../../../core/utils/smartart-builtin-layouts/text-runs';
import { groupSegmentParagraphs } from '../bullet-toggle';
import { matchParagraphs } from '../collaboration-paragraphs';
import { rebaseTextSegments } from '../collaboration-rebase-text';

/** As many as one conversion takes, and the letters of all of them. */
const MAX_PARAGRAPHS = 300;
const MAX_LETTERS = 100_000;
const MAX_ITEMS = 2000;
const MAX_LEVEL = 8;

type Source = NonNullable<PptxSmartArtData['sourceText']>[number];
type Content = Pick<PptxSmartArtNode, 'text' | 'paragraphs'>;
interface Paragraph extends Content {
	level: number;
}

function isSource(value: unknown): value is Source[] {
	return (
		Array.isArray(value) &&
		value.length <= MAX_PARAGRAPHS &&
		value.every((item) => typeof item?.id === 'string' && typeof item.text === 'string')
	);
}

/** The paragraphs that become items, as `textSmartArtData` reads them. */
function paragraphsOf(segments: readonly TextSegment[]): Paragraph[] {
	const words = segments.filter(({ text }) => text.trim() !== '');
	const colour = words[0]?.style?.color;
	// A new text box writes its own colour on every run; that one is not a choice for these words.
	const isOfBox = words.every(({ style }) => style?.color === colour && !style?.colorRef);
	return groupSegmentParagraphs(segments).flatMap(({ marker, content }) => {
		const runs = content.map(({ text, style, isLineBreak }) => ({
			text: isLineBreak ? ' ' : text,
			style: isOfBox ? { ...style, color: undefined } : style,
		}));
		const item = textSmartArtNodeText(runs.map(({ text }) => text).join(''), runs);
		const level = (marker ?? content[0])?.paragraphLevel;
		return item.text
			? [{ ...item, level: Math.min(MAX_LEVEL, Math.max(0, Math.trunc(Number(level)) || 0)) }]
			: [];
	});
}

/** What `mine` and `theirs` made of `base`, or undefined when both changed the same word. */
function merged(base: string, mine: string, theirs: string): string | undefined {
	let isLost = false;
	const [old, own, room] = [base, mine, theirs].map((text) => [{ text, style: {} }]);
	const result = rebaseTextSegments(old!, own!, room!, {
		wins: 'room',
		onLost: () => (isLost = true),
	});
	return isLost ? undefined : result.map(({ text }) => text).join('');
}

/** `data` with what was typed since in the text it was made of, whose segments are `typed` now. */
export function withTypedText(
	data: PptxSmartArtData,
	typed: readonly TextSegment[],
): PptxSmartArtData {
	const source: unknown = data.sourceText;
	if (!isSource(source) || !Array.isArray(data.nodes) || data.nodes.length > MAX_ITEMS) {
		return data;
	}
	const now = paragraphsOf(typed);
	const letters = [...source, ...now].reduce((sum, { text }) => sum + text.length, 0);
	// A diagram always has an item, so a box that was emptied says nothing about it.
	if (now.length === 0 || now.length > MAX_PARAGRAPHS || letters > MAX_LETTERS) {
		return data;
	}
	if (now.length === source.length && now.every(({ text }, at) => text === source[at]!.text)) {
		return data;
	}
	let next = data;
	const sourceText: Source[] = [];
	let last: { id: string; level: number } | undefined;
	const nodeOf = (id: string | undefined): PptxSmartArtNode | undefined =>
		next.nodes.find((node) => node.id === id);
	const setNode = (id: string, { text, paragraphs }: Content): void => {
		const nodes = next.nodes.map((node) => {
			if (node.id !== id) {
				return node;
			}
			const { paragraphs: _old, ...rest } = node;
			return { ...rest, text, ...(paragraphs && { paragraphs }) };
		});
		next = { ...next, nodes };
	};
	const follow = (id: string, { text, level }: Paragraph): void => {
		sourceText.push({ id, text });
		last = { id, level };
	};
	const add = (item: Paragraph): void => {
		// Everybody gives it the same id.
		let id = `${last?.id ?? next.nodes[0]?.id ?? 'text'}+`;
		const taken = new Set(next.nodes.map((node) => node.id));
		while (taken.has(id)) {
			id += '+';
		}
		const options = { createModelId: () => id };
		const child = next.nodes.find(({ parentId }) => last && parentId === last.id);
		if (!last) {
			next = addDiagramNodeBefore(next, item.text, next.nodes[0]?.id, options);
		} else if (item.level > last.level) {
			next = child
				? addDiagramNodeBefore(next, item.text, child.id, options)
				: addDiagramNodeBelow(next, last.id, item.text, options);
		} else {
			let sibling = last.id;
			for (let level = last.level; level > item.level; level--) {
				sibling = nodeOf(nodeOf(sibling)?.parentId)?.id ?? sibling;
			}
			next = addDiagramNodeAfter(next, item.text, sibling, options);
		}
		setNode(id, item);
		follow(id, item);
	};
	const change = (from: Source, item: Paragraph): void => {
		const node = nodeOf(from.id);
		if (from.text === item.text || node?.text === item.text) {
			follow(from.id, item);
			return;
		}
		const text = node && merged(from.text, node.text, item.text);
		if (text === undefined) {
			// The item went, or has another word there: both stay.
			add(item);
			return;
		}
		setNode(from.id, text === item.text ? item : { text });
		follow(from.id, item);
	};
	let [at, place] = [0, 0];
	const end = { from: source.length, fromEnd: source.length, to: now.length, toEnd: now.length };
	const texts = [source, now].map((items) => items.map(({ text }) => text));
	for (const match of [...matchParagraphs(texts[0]!, texts[1]!), end]) {
		for (; at < match.from; at++) {
			const { id, text } = source[at]!;
			// Unless somebody changed the item since.
			if (next.nodes.length > 1 && nodeOf(id)?.text === text) {
				next = removeDiagramNode(next, id);
			}
		}
		while (place < match.to) {
			add(now[place++]!);
		}
		while (at < match.fromEnd && place < match.toEnd) {
			change(source[at++]!, now[place++]!);
		}
	}
	return next === data
		? { ...data, sourceText }
		: { ...next, sourceText, drawingDirty: true, drawingShapes: [] };
}
