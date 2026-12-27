// @vitest-environment jsdom
// Edit Wrap Points: the outline itself, and its corners as buttons over the picture.
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { PicturePlacement } from 'ooxml-core/docx';
import { everyStory, openPackage, openStory, setUpEditors } from './__fixtures__/picture-stories';
import { runArrange } from './arrange-controller';
import { setPictureWrap } from './picture-format-commands';
import {
	addWrapPoint,
	moveWrapPoint,
	nearestWrapLine,
	pointAt,
	removeWrapPoint,
	shownPoints,
	withWrapPoints,
	wrapPointsOf,
} from './wrap-points';
import { endWrapPoints } from './wrap-points-mode';

setUpEditors();
afterEach(() => {
	endWrapPoints();
	vi.restoreAllMocks();
});

const BOX = { xPx: 10, yPx: 20, widthPx: 200, heightPx: 100 };
const TRIANGLE = [
	{ x: 0.5, y: 0 },
	{ x: 0, y: 1 },
	{ x: 1, y: 1 },
];

describe('the outline of the wrap points', () => {
	it('is that of the file without its closing point, or the corners of the drawing', () => {
		const wrapPolygon = { vertices: [...TRIANGLE, TRIANGLE[0]!], leftPx: 5, rightPx: 6 };
		expect(wrapPointsOf({ wrap: 'tight', wrapPolygon })).toEqual(TRIANGLE);
		// Three points that nothing closes are a triangle too.
		expect(
			wrapPointsOf({ wrap: 'tight', wrapPolygon: { ...wrapPolygon, vertices: TRIANGLE } }),
		).toEqual(TRIANGLE);
		expect(wrapPointsOf({ wrap: 'tight' })).toEqual([
			{ x: 0, y: 0 },
			{ x: 0, y: 1 },
			{ x: 1, y: 1 },
			{ x: 1, y: 0 },
		]);
	});

	it('is flipped and turned with the drawing, on the screen and back', () => {
		expect(shownPoints(BOX, TRIANGLE, {})[0]).toEqual({ x: 110, y: 20 });
		expect(shownPoints(BOX, TRIANGLE, { flipV: true })[0]).toEqual({ x: 110, y: 120 });
		const turn = { rotation: 90, flipH: true };
		const [top] = shownPoints(BOX, TRIANGLE, turn);
		expect(top!.x).toBeCloseTo(160);
		expect(top!.y).toBeCloseTo(70);
		for (const [index, at] of shownPoints(BOX, TRIANGLE, turn).entries()) {
			const back = pointAt(BOX, at, turn);
			expect(back.x).toBeCloseTo(TRIANGLE[index]!.x);
			expect(back.y).toBeCloseTo(TRIANGLE[index]!.y);
		}
	});

	it('is closed again and keeps the distances of the text', () => {
		const placement: PicturePlacement = {
			wrap: 'tight',
			wrapSidesPx: { left: 16, right: 12 },
			effectExtentPx: { left: 4, top: 0, right: 0, bottom: 0 },
		};
		expect(withWrapPoints(placement, TRIANGLE)).toEqual({
			...placement,
			wrapPolygon: { vertices: [...TRIANGLE, TRIANGLE[0]], leftPx: 12, rightPx: 12 },
		});
	});

	it('gains, moves and loses points, down to a triangle', () => {
		expect(addWrapPoint(TRIANGLE, 2)).toEqual([...TRIANGLE, { x: 0.75, y: 0.5 }]);
		expect(moveWrapPoint(TRIANGLE, 1, { x: -9, y: 0.5 })[1]).toEqual({ x: -4, y: 0.5 });
		expect(removeWrapPoint(TRIANGLE, 0)).toEqual(TRIANGLE);
		expect(removeWrapPoint(addWrapPoint(TRIANGLE, 0), 1)).toEqual(TRIANGLE);
		expect(nearestWrapLine(TRIANGLE, { x: 0.5, y: 0.95 }, BOX)).toBe(1);
		expect(nearestWrapLine(TRIANGLE, { x: 0.8, y: 0.5 }, BOX)).toBe(2);
	});
});

/** The picture of the header, or of the body, floating and with its wrap points shown. */
async function editing(place: 'body' | 'header', wrap: 'square' | 'through') {
	const opened = await openPackage(await everyStory());
	const view = place === 'body' ? opened.core.view! : openStory(opened, 'header');
	// A page is inside the editor's shadow root, where a story stays open for the wrap points.
	if (place === 'header') {
		const page = document.createElement('div');
		page.className = 'dve-print-page';
		page.append(document.body.lastElementChild!);
		opened.root.append(page);
	}
	let pos = -1;
	view.state.doc.descendants((node, at) => {
		if (pos < 0 && node.type.name === 'image') pos = at;
	});
	opened.select(0, view);
	setPictureWrap(view, wrap);
	runArrange(opened.core, view, { key: 'wrap', value: 'points' });
	const root = view.dom.getRootNode() as ShadowRoot;
	const points = () => [...root.querySelectorAll<HTMLButtonElement>('.dve-wrap-point')];
	await vi.waitFor(() => expect(points()).toHaveLength(4));
	const placement = () =>
		JSON.parse(String(view.state.doc.nodeAt(pos)!.attrs.placement)) as PicturePlacement;
	const key = (name: string, init: KeyboardEventInit = {}) =>
		root.activeElement!.dispatchEvent(
			new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true, ...init }),
		);
	return { ...opened, view, root, points, placement, key };
}

describe('Edit Wrap Points', () => {
	it('turns another wrapping into Tight and edits its points by keyboard', async () => {
		const { root, points, placement, key } = await editing('body', 'square');
		expect(placement().wrap).toBe('tight');
		const group = root.querySelector('.dve-wrap-points')!;
		expect(group.getAttribute('role')).toBe('group');
		expect(group.getAttribute('aria-label')).toBe('Edit Wrap Points');
		expect(root.activeElement?.getAttribute('aria-label')).toBe('Wrap point 1 of 4');
		key('Tab');
		expect(root.activeElement).toBe(points()[1]);
		key('Insert');
		expect(points()).toHaveLength(5);
		expect(root.activeElement?.getAttribute('aria-label')).toBe('Wrap point 3 of 5');
		expect(placement().wrapPolygon?.vertices[2]).toEqual({ x: 0.5, y: 1 });
		key('ArrowDown');
		expect(placement().wrapPolygon!.vertices[2]!.y).toBeGreaterThan(1);
		key('Delete');
		key('Delete');
		key('Delete');
		expect(points()).toHaveLength(3);
		expect(placement().wrapPolygon?.vertices).toHaveLength(4);
		key('Escape');
		expect(points()).toHaveLength(0);
	});

	it('does not start on an outline with more points than anybody could edit', async () => {
		const { core, view, points, placement } = await editing('body', 'through');
		const pos = view.state.selection.from;
		const give = (count: number) => {
			const vertices = Array.from({ length: count }, (_, at) => ({ x: at % 2, y: at / count }));
			const next = { ...placement(), wrapPolygon: { vertices, leftPx: 12, rightPx: 12 } };
			endWrapPoints();
			view.dispatch(view.state.tr.setNodeAttribute(pos, 'placement', JSON.stringify(next)));
			runArrange(core, view, { key: 'wrap', value: 'points' });
		};
		give(1001);
		await new Promise((resolve) => setTimeout(resolve));
		expect(points()).toHaveLength(0);
		give(40);
		await vi.waitFor(() => expect(points()).toHaveLength(40));
	});

	it('keeps Through, undoes each change by itself and saves the points of a header', async () => {
		const { core, points, placement, key, save } = await editing('header', 'through');
		expect(placement().wrap).toBe('through');
		key('Insert');
		key('ArrowLeft', { ctrlKey: true });
		const moved = placement().wrapPolygon!.vertices[1];
		key('ArrowLeft', { ctrlKey: true });
		expect(placement().wrapPolygon!.vertices[1]).not.toEqual(moved);
		key('z', { ctrlKey: true });
		expect(placement().wrapPolygon!.vertices[1]).toEqual(moved);
		expect(points()).toHaveLength(5);
		key('Escape');
		core.parts.closeOpenStory(false);
		const xml = await (await save()).zip.file('word/header1.xml')!.async('string');
		expect(xml).toMatch(
			/<wp:wrapThrough [^>]*><wp:wrapPolygon edited="1"><wp:start x="0" y="0"\/>/,
		);
		expect(xml.match(/<wp:lineTo /g)).toHaveLength(5);
	});
});
