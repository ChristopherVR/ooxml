/** Home tab text commands on a selection of several elements, over the real element operations. */
import {
	applyRibbonGalleryItem,
	describeFontSizeStep,
	elementBulletKind,
	textFontSizePtToPx,
} from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';
import { computed, ref, shallowRef } from 'vue';

import { useEditorOperations } from './useEditorOperations';
import { useRibbonActions } from './useRibbonActions';
import { dispatchRibbonGalleryResult } from './useRibbonGalleryHost';

const box = (id: string, sizePt: number, extra: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'text',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: id,
		textStyle: { fontSize: textFontSizePtToPx(sizePt) },
		textSegments: [{ text: id, style: { fontSize: textFontSizePtToPx(sizePt) } }],
		...extra,
	}) as unknown as PptxElement;

const table = {
	id: 't',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 50,
	tableData: {
		columnWidths: [1],
		rows: [{ height: 20, cells: [{ text: 'cell', style: { fontSize: 12 } }] }],
	},
} as unknown as PptxElement;

/** Title, caption, a locked box and a table, all selected. */
const elements = (): PptxElement[] => [
	box('a', 44),
	box('b', 18),
	box('locked', 10, { locks: { noMove: true } }),
	table,
];

/** Bold, and the size in points, of the text of each element as it is painted. */
const read = (list: readonly PptxElement[]): unknown[] =>
	list.map((element) => {
		if (element.type === 'table') {
			const style = element.tableData?.rows[0]?.cells[0]?.style;
			return [Boolean(style?.bold), style?.fontSize];
		}
		const style = hasTextProperties(element) ? element.textSegments?.[0]?.style : undefined;
		return [Boolean(style?.bold), Math.round((style?.fontSize ?? 0) * 0.75)];
	});

const bold = [
	[true, 44],
	[true, 18],
	[false, 10],
	[true, 12],
];

/** The list kind and the text of each element. */
const lists = (list: readonly PptxElement[]): unknown[] =>
	list.map((element) =>
		hasTextProperties(element)
			? [elementBulletKind(element), element.text]
			: element.type === 'table' && element.tableData?.rows[0]?.cells[0]?.text,
	);
const bulleted = [['bullet', 'a'], ['bullet', 'b'], ['none', 'locked'], 'cell'];
const upper = [['none', 'A'], ['none', 'B'], ['none', 'locked'], 'CELL'];

function setup(ids = ['a', 'b', 'locked', 't']) {
	const slides = shallowRef<PptxSlide[]>([
		{ id: 's1', rId: 'r1', slideNumber: 1, elements: elements() },
	]);
	const pushHistory = vi.fn();
	const activeSlideIndex = ref(0);
	const selectedElementIds = ref(ids);
	const activeSlide = computed(() => slides.value[0]);
	const selectedElements = computed(() =>
		ids.flatMap((id) => activeSlide.value?.elements.find((el) => el.id === id) ?? []),
	);
	const ops = useEditorOperations({ slides, activeSlideIndex, selectedElementIds, pushHistory });
	const actions = useRibbonActions({
		canEdit: () => true,
		presenting: ref(false),
		showMasterView: ref(false),
		tableSelection: ref(null),
		selectedElements,
		selectedElementIds,
		activeSlide,
		activeSlideIndex,
		slides,
		pushHistory,
		ops,
	});
	const pickBullet = (id: string) =>
		dispatchRibbonGalleryResult(
			applyRibbonGalleryItem('bullets', id, { element: selectedElements.value[0]! })!,
			{ ...ops, selectedElements: () => selectedElements.value, applyTheme: vi.fn() },
		);
	return { actions, pushHistory, pickBullet, list: () => slides.value[0]!.elements };
}

it('formats every unlocked selected element, as one undo step', () => {
	const { actions, pushHistory, list } = setup();
	actions.ribbonUpdateTextStyle({ bold: true });
	expect(read(list())).toEqual(bold);
	expect(pushHistory).toHaveBeenCalledOnce();
});

it('steps each size from its own, from a table too', () => {
	const { actions, list } = setup();
	const update = { fontSize: textFontSizePtToPx(46) };
	actions.ribbonUpdateTextStyle(describeFontSizeStep(update, (pt) => pt + 2));
	expect(read(list())).toEqual([
		[false, 46],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
	const other = setup(['t', 'b']);
	other.actions.ribbonUpdateTextStyle(describeFontSizeStep({ fontSize: 14 }, (pt) => pt + 2));
	expect(read(other.list())).toEqual([
		[false, 44],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
});

it('lists every unlocked selected box and changes the case of all text, one undo step each', () => {
	const { actions, pushHistory, list } = setup();
	actions.ribbonUpdateTextStyle({ listType: 'bullet' });
	expect(lists(list())).toEqual(bulleted);
	expect(pushHistory).toHaveBeenCalledOnce();
	const other = setup();
	other.actions.ribbonUpdateTextCase('upper');
	expect(lists(other.list())).toEqual(upper);
	expect(other.pushHistory).toHaveBeenCalledOnce();
	const cells = setup(['t', 'b']);
	cells.actions.ribbonUpdateTextCase('upper');
	expect(lists(cells.list())).toEqual([['none', 'a'], ['none', 'B'], ['none', 'locked'], 'CELL']);
});

it('gives a pick of the Bullet library to every selected box', () => {
	const { pickBullet, pushHistory, list } = setup();
	pickBullet('arrow');
	expect(lists(list())).toEqual(bulleted);
	expect(pushHistory).toHaveBeenCalledOnce();
});

it('formats only the text being typed', () => {
	const { actions, list } = setup(['a', 'b']);
	const caption = list()[1];
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.textContent = 'a';
	document.body.append(surface);
	actions.ribbonUpdateTextStyle({ bold: true });
	actions.ribbonUpdateTextStyle({ listType: 'bullet' });
	actions.ribbonUpdateTextCase('upper');
	surface.remove();
	expect(list()[1]).toBe(caption);
});
