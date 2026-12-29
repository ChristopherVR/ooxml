// @vitest-environment happy-dom
import type { TextPptxElement, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { attachInlineListController } from './inline-list-controller';
import type { InlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';

const AFTER = [20, 15, 10];
const open: InlineListController[] = [];
afterEach(() => {
	open.splice(0).forEach((controller) => controller.dispose());
	document.body.replaceChildren();
});

/** One paragraph per text, each with a level, spacing, alignment and indent of its own. */
function mount(...texts: string[]) {
	const element: TextPptxElement = {
		id: 'target',
		type: 'text',
		x: 0,
		y: 0,
		width: 400,
		height: 300,
		paragraphIndents: texts.map((_, index) => ({ marginLeft: 10 * (index + 1) })),
		textSegments: texts.flatMap((text, index): TextSegment[] => [
			...(index ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
			{
				text,
				style: { fontSize: 20 + index },
				bulletInfo: { char: '•◆■'[index] },
				paragraphLevel: index,
				paragraphProperties: {
					paragraphSpacingAfter: AFTER[index],
					align: (['left', 'center', 'right'] as const)[index],
				},
				endParaRunProperties: { '@_lang': `x-${index}` },
			},
		]),
	};
	const root = document.createElement('div');
	document.body.append(root);
	const seed = createInlineListSeed(element)!;
	initializeInlineListDom(root, seed);
	const controller = attachInlineListController(root, seed);
	open.push(controller);
	const blocks = [...root.children] as HTMLElement[];
	return { root, controller, blocks };
}

/** The text and format of each paragraph a commit would write now. */
function paragraphs(controller: InlineListController) {
	const read = controller.read();
	if (read.kind !== 'supported') {
		throw new Error(read.reason);
	}
	const { textSegments = [], paragraphIndents } = read.snapshot;
	return textSegments
		.filter((segment) => !segment.isParagraphBreak)
		.map((segment, index) => ({
			text: segment.text,
			bullet: segment.bulletInfo?.char,
			level: segment.paragraphLevel,
			after: segment.paragraphProperties?.paragraphSpacingAfter,
			align: segment.paragraphProperties?.align,
			language: segment.endParaRunProperties?.['@_lang'],
			left: paragraphIndents?.[index]?.marginLeft,
		}));
}
const authored = (text: string, index: number) => ({
	text,
	bullet: '•◆■'[index],
	level: index,
	after: AFTER[index],
	align: ['left', 'center', 'right'][index],
	language: `x-${index}`,
	left: 10 * (index + 1),
});

type Boundary = [node: Node, offset: number];
const textIn = (block: Element) => block.querySelector('span')!.firstChild!;

function send(root: HTMLElement, name: string, inputType: string, target?: [Boundary, Boundary]) {
	const event = new InputEvent(name, { bubbles: true, inputType });
	if (target) {
		const range = document.createRange();
		range.setStart(...target[0]);
		range.setEnd(...target[1]);
		Object.defineProperty(event, 'getTargetRanges', { value: () => [range] });
	}
	root.dispatchEvent(event);
}

/** What Chromium does to the blocks: the later text moves into the first, unmarked. */
function join(root: HTMLElement, first: Element, last: Element, kept = ''): () => void {
	const nodes = [...root.childNodes];
	const content = [first, last].map((block) => [...block.childNodes]);
	const moved = document.createElement('span');
	moved.textContent = last.textContent;
	const from = nodes.indexOf(first as HTMLElement);
	for (const block of nodes.slice(from + 1, nodes.indexOf(last as HTMLElement) + 1)) {
		block.remove();
	}
	first.replaceChildren(...(kept ? [document.createTextNode(kept)] : []));
	first.append(last.textContent ? moved : document.createElement('br'));
	return () => {
		first.replaceChildren(...content[0]);
		last.replaceChildren(...content[1]);
		root.replaceChildren(...nodes);
	};
}

describe('the paragraph a deletion in a list editor leaves', () => {
	it.each(['deleteContentForward', 'deleteContentBackward', 'deleteByCut', 'deleteByDrag'])(
		'is the later one with its own format, from start to start, by %s',
		(inputType) => {
			const { root, controller, blocks } = mount('First', 'Middle', 'Last');
			send(root, 'beforeinput', inputType, [
				[textIn(blocks[0]), 0],
				[blocks[2], 0],
			]);
			join(root, blocks[0], blocks[2]);
			send(root, 'input', inputType);
			expect(paragraphs(controller)).toStrictEqual([authored('Last', 2)]);
		},
	);

	it('shows that format while the box is still being edited', () => {
		const { root, blocks } = mount('First', 'Last');
		const rule = () =>
			/nth-child\(1\) \{(?<style>[^}]*)\}/u.exec(
				document.head.querySelector('style[data-pptx-list-presentation]')!.textContent!,
			)?.groups?.style;
		// The space after and the left indent; the last paragraph of a box has no space after.
		expect(rule()).toContain('margin: 0px 0px 20px 10px');
		send(root, 'beforeinput', 'deleteContentForward', [
			[textIn(blocks[0]), 0],
			[blocks[1], 0],
		]);
		join(root, blocks[0], blocks[1]);
		send(root, 'input', 'deleteContentForward');
		expect(rule()).toContain('margin: 0px 0px 0px 20px');
	});

	it('is the later one when no target range is reported and the text is selected', () => {
		const { root, controller, blocks } = mount('First', 'Last');
		// Selected backwards.
		window.getSelection()!.setBaseAndExtent(textIn(blocks[1]), 0, textIn(blocks[0]), 0);
		send(root, 'beforeinput', 'deleteByCut');
		join(root, blocks[0], blocks[1]);
		send(root, 'input', 'deleteByCut');
		expect(paragraphs(controller)).toStrictEqual([authored('Last', 1)]);
	});

	it.each([
		['deleteContentForward', 0],
		['deleteContentBackward', 1],
	] as const)('is the one below an empty paragraph, by %s at a caret', (inputType, at) => {
		const { root, controller, blocks } = mount('', 'Last');
		const caret: Node = at ? textIn(blocks[1]) : blocks[0].querySelector('span')!;
		window.getSelection()!.setBaseAndExtent(caret, 0, caret, 0);
		send(root, 'beforeinput', inputType);
		join(root, blocks[0], blocks[1]);
		send(root, 'input', inputType);
		expect(paragraphs(controller)).toStrictEqual([authored('Last', 1)]);
	});

	it.each([
		['starts', 2, 0, 'Fi'],
		['ends', 0, 2, ''],
	] as const)('is the first one when the deletion %s inside a paragraph', (_, from, to, kept) => {
		const { root, controller, blocks } = mount('First', 'Last');
		send(root, 'beforeinput', 'deleteContentForward', [
			[textIn(blocks[0]), from],
			[textIn(blocks[1]), to],
		]);
		textIn(blocks[1]).nodeValue = 'Last'.slice(to);
		join(root, blocks[0], blocks[1], kept);
		send(root, 'input', 'deleteContentForward');
		const [left] = paragraphs(controller);
		expect(left).toMatchObject({ bullet: '•', level: 0, after: 20, align: 'left', left: 10 });
	});

	it('follows Undo and Redo of the browser through two deletions', () => {
		const { root, controller, blocks } = mount('First', 'Middle', 'Last');
		const all = ['First', 'Middle', 'Last'].map(authored);
		const undo: (() => void)[] = [];
		const remove = (block: HTMLElement, inputType: string) => {
			send(root, 'beforeinput', inputType, [
				[blocks[0].firstChild!, 0],
				[block, 0],
			]);
			undo.push(join(root, blocks[0], block));
			send(root, 'input', inputType);
		};
		remove(blocks[1], 'deleteContentForward');
		remove(blocks[2], 'deleteContentForward');
		expect(paragraphs(controller)).toStrictEqual([all[2]]);

		const back = (expected: unknown) => {
			send(root, 'beforeinput', 'historyUndo');
			undo.pop()!();
			send(root, 'input', 'historyUndo');
			expect(paragraphs(controller)).toMatchObject(expected as object[]);
		};
		back([{ ...all[1] }, { ...all[2] }]);
		back(all);
		send(root, 'beforeinput', 'historyRedo');
		undo.push(join(root, blocks[0], blocks[1]));
		send(root, 'input', 'historyRedo');
		expect(paragraphs(controller)).toMatchObject([all[1], all[2]]);
		back(all);
	});

	it('forgets an undone deletion once another edit joins the same paragraphs', () => {
		const { root, controller, blocks } = mount('First', 'Last');
		send(root, 'beforeinput', 'deleteContentForward', [
			[textIn(blocks[0]), 0],
			[blocks[1], 0],
		]);
		const undo = join(root, blocks[0], blocks[1]);
		send(root, 'input', 'deleteContentForward');
		send(root, 'beforeinput', 'historyUndo');
		undo();
		send(root, 'input', 'historyUndo');
		send(root, 'beforeinput', 'deleteContentBackward', [
			[textIn(blocks[0]), 5],
			[blocks[1], 0],
		]);
		join(root, blocks[0], blocks[1], 'First');
		send(root, 'input', 'deleteContentBackward');
		expect(paragraphs(controller)[0]).toMatchObject({ bullet: '•', level: 0, after: 20 });
	});
});

// What Chromium leaves when a paragraph is dragged to the end of another one.
describe('a block the browser made', () => {
	it('takes the format of the paragraph before it', () => {
		const { root, controller, blocks } = mount('One', 'Two', 'Three');
		blocks[2]!.append(blocks[0]!.firstChild!);
		blocks[0]!.remove();
		const added = document.createElement('div');
		added.innerHTML = '<span><br></span>';
		root.append(added);
		expect(paragraphs(controller).map(({ text, level }) => [text, level])).toEqual([
			['Two', 1],
			['Three', 2],
			// The dragged run, now part of that paragraph.
			['One', undefined],
			['', 2],
		]);
	});
});
