/**
 * A copy of an object shares the object's markup until a save writes it. The save must leave two
 * shapes in the file, each in its own place under its own ids, and whatever named the original (a
 * connector, an effect, a group's own connector) must name what it did before.
 */
import { readFileSync } from 'node:fs';

import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { cloneElement, duplicateElement, duplicateSlide, PptxHandler } from '../../index';
import type { PptxElement, PptxSlide } from '../../index';
import { duplicateElementById } from '../../editor/render/element-operations';
import { preparePackageSlides } from '../../editor/render/collaboration-sync';
import { must } from '../../test-support/access';
import {
	creationId,
	linkedShapesDeck,
	savedShapes,
	type SavedShape,
} from '../helpers/linked-shapes-deck';
import { joinRoom } from '../helpers/package-collaboration';

const handlers: PptxHandler[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});

async function open(bytes: Uint8Array<ArrayBuffer>) {
	const handler = new PptxHandler();
	handlers.push(handler);
	const { slides, slideMasters } = await handler.load(bytes.slice().buffer);
	return { handler, slides, slideMasters };
}
const named = (elements: readonly PptxElement[], name: string) =>
	must(
		elements.find((element) => element.name === name),
		name,
	);
const withElements = (slides: PptxSlide[], change: (elements: PptxElement[]) => PptxElement[]) => [
	{ ...slides[0]!, elements: change(slides[0]!.elements), isDirty: true },
	...slides.slice(1),
];

/** The two ways the editors copy an object in place. */
const WAYS: Array<[string, (elements: PptxElement[], name: string) => PptxElement[]]> = [
	[
		'duplicateElement',
		(elements, name) => {
			const copy = duplicateElement(named(elements, name));
			copy.x += 20;
			copy.y += 20;
			return [...elements, copy];
		},
	],
	[
		'duplicateElementById',
		(elements, name) => [
			...duplicateElementById(elements, named(elements, name).id, 'the-copy', 20),
		],
	],
];
/** The same edit, saved by one person and by somebody in a room, before and after it came around. */
const PLACES: Array<
	[string, (slides: PptxSlide[], bytes: Uint8Array, edit: Edit) => PptxSlide[], boolean]
> = [
	['alone', (slides, _bytes, edit) => edit(slides), false],
	[
		'in a room, by the person who made the copy',
		(slides, bytes, edit) => edit(room(slides, bytes)),
		true,
	],
	[
		'in a room, by somebody else',
		(slides, bytes, edit) => room(edit(packaged(slides, bytes))),
		true,
	],
];
type Edit = (slides: PptxSlide[]) => PptxSlide[];
function packaged(slides: PptxSlide[], bytes: Uint8Array): PptxSlide[] {
	const seed = preparePackageSlides(slides, bytes, 1e6);
	if (typeof seed === 'string') throw new Error(seed);
	return seed;
}
function room(slides: PptxSlide[], bytes?: Uint8Array): PptxSlide[] {
	const [doc, other] = [new Y.Doc(), new Y.Doc()];
	const shared = joinRoom(bytes ? packaged(slides, bytes) : slides, doc, other).slides;
	doc.destroy();
	other.destroy();
	return shared;
}

/** No two shapes with one id, a fallback aside: it repeats the id of the shape it stands for. */
function expectOwnIds(shapes: SavedShape[]) {
	const shown = shapes.filter(({ name }) => !name.endsWith('for old readers'));
	expect(new Set(shown.map(({ id }) => id)).size).toBe(shown.length);
	expect(new Set(shown.map((shape) => shape.creationId)).size).toBe(shown.length);
	for (const shape of shown) expect(shape.creationId).toMatch(/^\{[0-9A-F-]{36}\}$/u);
}

describe.each(WAYS)('a copy made with %s', (_way, duplicate) => {
	describe.each(PLACES)('saved %s', (_place, share, sharedSession) => {
		const saveCopyOf = async (name: string, animated?: number) => {
			const bytes = await linkedShapesDeck(animated);
			const { handler, slides } = await open(bytes);
			const edited = share(slides, bytes, (all) =>
				withElements(all, (elements) => duplicate(elements, name)),
			);
			const save = () => handler.save(edited, { sharedSession });
			return { first: await savedShapes(await save()), save };
		};
		const both = (shapes: SavedShape[], name: string) =>
			shapes.filter((shape) => shape.name === name);

		it('is a shape of its own, and the original keeps its connector and effect', async () => {
			const { first } = await saveCopyOf('A');
			const [original, copy] = both(first.shapes, 'A');
			expect(original).toStrictEqual({
				id: '2',
				name: 'A',
				creationId: creationId(2),
				at: [10, 10],
			});
			expect(copy?.at).toStrictEqual([30, 30]);
			expectOwnIds(first.shapes);
			expect(both(first.shapes, 'Link')[0]?.ends).toStrictEqual(['2', '3']);
			expect(new Set(first.effects)).toStrictEqual(new Set(['2']));
		});

		it('of a connector is attached to the same shapes', async () => {
			const { first } = await saveCopyOf('Link');
			const [original, copy] = both(first.shapes, 'Link');
			expect(original?.at).toStrictEqual([110, 30]);
			expect(copy?.at).toStrictEqual([130, 50]);
			expect([original?.ends, copy?.ends]).toStrictEqual([
				['2', '3'],
				['2', '3'],
			]);
			expectOwnIds(first.shapes);
		});

		it('of a group has members of its own, joined to each other', async () => {
			const { first } = await saveCopyOf('G');
			expectOwnIds(first.shapes);
			const [originalLink, copiedLink] = both(first.shapes, 'GLink');
			const copied = (name: string) => both(first.shapes, name)[1]?.id;
			expect(originalLink?.ends).toStrictEqual(['6', '7']);
			expect(copiedLink?.ends).toStrictEqual([copied('GA'), copied('GB')]);
			expect(both(first.shapes, 'G').map(({ at }) => at)).toStrictEqual([
				[10, 200],
				[30, 220],
			]);
		});

		it('is the same after another save', async () => {
			const { first, save } = await saveCopyOf('G');
			const again = await savedShapes(await save());
			expect(again.shapes.map(({ at }) => at)).toStrictEqual(first.shapes.map(({ at }) => at));
			expectOwnIds(again.shapes);
			expect(again.effects).toStrictEqual(first.effects);
		});
	});

	it('of a shape with a fallback has a fallback of its own', async () => {
		const { handler, slides } = await open(await linkedShapesDeck(9));
		const edited = withElements(slides, (elements) => duplicate(elements, 'New'));
		const first = await savedShapes(await handler.save(edited));
		expectOwnIds(first.shapes);
		expect(first.xml.match(/<mc:AlternateContent/gu)).toHaveLength(2);
		const shown = first.shapes.filter(({ name }) => name === 'New');
		expect(shown.map(({ at }) => at)).toStrictEqual([
			[500, 10],
			[520, 30],
		]);
		expect(
			first.shapes.filter(({ name }) => name === 'New for old readers').map(({ id }) => id),
		).toStrictEqual(shown.map(({ id }) => id));
		expect(shown[0]?.id).toBe('9');
		expect(new Set(first.effects)).toStrictEqual(new Set(['9']));
	});
});

/** An application may copy an object itself, and leave everything but its editor id as it was. */
const OWN_WAYS: Array<[string, (element: PptxElement) => PptxElement]> = [
	['cloneElement', cloneElement],
	['a spread', (element) => ({ ...element })],
	['structuredClone', (element) => structuredClone(element)],
];
describe.each(OWN_WAYS)('a copy that an application makes with %s', (_way, copyOf) => {
	it.each(PLACES)('is an object of its own, saved %s', async (_place, share, sharedSession) => {
		for (const name of ['A', 'G']) {
			const bytes = await linkedShapesDeck();
			const { handler, slides } = await open(bytes);
			const edited = share(slides, bytes, (all) =>
				withElements(all, (elements) => {
					const original = named(elements, name);
					const { x, y } = original;
					return [...elements, { ...copyOf(original), id: 'the-copy', x: x + 20, y: y + 20 }];
				}),
			);
			for (const _save of [1, 2]) {
				const { shapes, effects } = await savedShapes(
					await handler.save(
						edited.map((slide) => ({ ...slide, isDirty: true })),
						{ sharedSession },
					),
				);
				expectOwnIds(shapes);
				const [original, copy] = shapes.filter((shape) => shape.name === name);
				expect(copy?.at).toStrictEqual(original?.at.map((value) => value + 20));
				expect(original?.id).toBe(name === 'A' ? '2' : '5');
				expect(shapes.find((shape) => shape.name === 'Link')?.ends).toStrictEqual(['2', '3']);
				expect(shapes.find((shape) => shape.name === 'GLink')?.ends).toStrictEqual(['6', '7']);
				expect(new Set(effects)).toStrictEqual(new Set(['2']));
			}
		}
	});
});

describe('a copy on a slide master or a layout', () => {
	it.each(['master', 'layout'] as const)('is an object of its own on the %s', async (kind) => {
		const fixture = new URL('../fixtures/e2e/template-editing.pptx', import.meta.url);
		const { handler, slides, slideMasters } = await open(Uint8Array.from(readFileSync(fixture)));
		const master = must(slideMasters?.[0]);
		const name = kind === 'master' ? 'MasterLogo' : 'LayoutLogo';
		const has = (elements: readonly PptxElement[] | undefined) =>
			elements?.some((element) => element.name === name) ?? false;
		const layout = master.layouts?.find(({ elements }) => has(elements));
		const target = kind === 'master' ? master : must(layout);
		const original = named(target.elements ?? [], name);
		const copy = duplicateElement(original);
		copy.x += 20;
		copy.y += 20;
		const elements = [...(target.elements ?? []), copy];
		const saved = await handler.save(
			slides,
			kind === 'master'
				? { slideMasters: [{ ...master, elements }] }
				: { slideLayouts: [{ ...must(layout), elements }] },
		);
		const shown = (await savedShapes(saved, target.path)).shapes.filter(
			(shape) => shape.name === name,
		);
		const at = [Math.round(original.x), Math.round(original.y)];
		expect(shown.map((shape) => shape.at)).toStrictEqual([at, at.map((value) => value + 20)]);
		expect(shown[0]?.id).not.toBe(shown[1]?.id);
	});
});

describe('the markup of a slide that is saved', () => {
	it('gives an object back what it was when the edit and the copy are undone', async () => {
		const { handler, slides } = await open(await linkedShapesDeck(9));
		const before = await savedShapes(await handler.save(withElements(slides, (all) => all)));
		const edited = withElements(slides, (elements) => {
			const original = named(elements, 'New');
			const copy = duplicateElement(original);
			copy.x += 20;
			return [
				...elements.map((element) => (element === original ? { ...element, x: 7 } : element)),
				copy,
			];
		});
		expect((await savedShapes(await handler.save(edited))).shapes).toHaveLength(
			before.shapes.length + 2,
		);
		const undone = await savedShapes(await handler.save(withElements(slides, (all) => all)));
		expect(undone.shapes).toStrictEqual(before.shapes);
		expect(undone.effects).toStrictEqual(before.effects);
	});

	it('is not copied for a slide that is not written', async () => {
		const { handler, slides } = await open(await linkedShapesDeck());
		const markup = slides[0]!.elements.map(({ rawXml }) => rawXml);
		await handler.save(slides);
		expect(slides[0]!.elements.map(({ rawXml }) => rawXml)).toStrictEqual(markup);
		for (const [index, { rawXml }] of slides[0]!.elements.entries())
			expect(rawXml).toBe(markup[index]);
	});
});

describe('a duplicated slide', () => {
	it('keeps its own effects and connectors, and leaves the markup of the first alone', async () => {
		const { handler, slides } = await open(await linkedShapesDeck());
		const copy = duplicateSlide(slides[0]!, 2);
		const moved = { ...copy, elements: copy.elements.map((element) => ({ ...element, y: 400 })) };
		const markup = JSON.stringify(slides[0]!.elements.map(({ rawXml }) => rawXml));
		const saved = await handler.save([slides[0]!, moved]);
		const [first, second] = [
			await savedShapes(saved),
			await savedShapes(saved, 'ppt/slides/slide2.xml'),
		];
		expect(JSON.stringify(slides[0]!.elements.map(({ rawXml }) => rawXml))).toBe(markup);
		expect(second.shapes.map(({ id, name, ends }) => ({ id, name, ends }))).toStrictEqual(
			first.shapes.map(({ id, name, ends }) => ({ id, name, ends })),
		);
		expect(second.effects).toStrictEqual(first.effects);
		expect(first.shapes[0]?.at).toStrictEqual([10, 10]);
		expect(second.shapes[0]?.at[1]).toBe(400);
	});
});

describe('a group copied directly while keeping member ids', () => {
	it('attaches the copied group connector to the copied group shapes, not the original', async () => {
		const { handler, slides } = await open(await linkedShapesDeck());
		const originalGroup = slides[0]!.elements.find((e) => e.type === 'group');
		expect(originalGroup?.type).toBe('group');
		if (originalGroup?.type !== 'group') return;

		// Simulate an application copying the group itself (`{ ...group, id }`) without renewing member ids.
		const copiedGroup = {
			...originalGroup,
			id: 'copied-group-direct',
			x: originalGroup.x + 40,
			y: originalGroup.y + 40,
		};
		const saved = await handler.save(
			withElements(slides, (elements) => [...elements, copiedGroup]),
		);
		const { shapes } = await savedShapes(saved);
		const connectors = shapes.filter((s) => s.ends !== undefined);
		const inGroup = shapes.filter((s) => s.name === 'GA' || s.name === 'GB');
		// Both original and copied groups have their own GA/GB shapes and connectors.
		expect(inGroup).toHaveLength(4);
		expect(connectors).toHaveLength(3); // 1 top-level + 2 inside the two groups
		const groupConnectors = connectors.filter((c) => c.name === 'GLink');
		expect(groupConnectors).toHaveLength(2);
		const [firstConn, secondConn] = groupConnectors;
		// Each group's connector connects its own two shapes, with distinct shape ids.
		expect(firstConn!.ends![0]).not.toBe(secondConn!.ends![0]);
		expect(firstConn!.ends![1]).not.toBe(secondConn!.ends![1]);
		const ids = new Set(inGroup.map((s) => s.id));
		expect(ids.has(firstConn!.ends![0])).toBe(true);
		expect(ids.has(firstConn!.ends![1])).toBe(true);
		expect(ids.has(secondConn!.ends![0])).toBe(true);
		expect(ids.has(secondConn!.ends![1])).toBe(true);
	});
});
