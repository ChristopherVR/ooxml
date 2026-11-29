import { describe, expect, it } from 'vitest';
import type { VisioPage, VisioShape } from '../model';
import {
	connectorsFromShape,
	connectorsToShape,
	hasLockedLayer,
	subShapeEntry,
	topShapeById,
	uniqueTopShape,
} from './page-shape-index';

function makeShape(id: string, extra: Partial<VisioShape> = {}): VisioShape {
	return {
		id,
		name: `Shape ${id}`,
		kind: 'shape',
		width: 1,
		height: 1,
		transform: [1, 0, 0, 1, 0, 0],
		geometry: [],
		style: {
			fill: '#ffffff',
			fillOpacity: 1,
			lineColor: '#000000',
			lineWidth: 0.01,
			lineOpacity: 1,
			linePattern: 1,
		},
		text: {
			plainText: '',
			runs: [],
			width: 1,
			height: 1,
			transform: [1, 0, 0, 1, 0, 0],
			horizontalAlign: 'center',
			verticalAlign: 'middle',
			fontFamily: 'Arial',
			fontSize: 0.1667,
			color: '#000000',
		},
		hidden: false,
		children: [],
		...extra,
	} as unknown as VisioShape;
}

function makePage(shapes: VisioShape[]): VisioPage {
	return {
		id: '0',
		name: 'Page-1',
		width: 11,
		height: 8.5,
		shapes,
		connectors: [
			{ fromShapeId: 'c1', fromCell: 'BeginX', toShapeId: '1', toCell: 'PinX' },
			{ fromShapeId: 'c1', fromCell: 'EndX', toShapeId: '2', toCell: 'PinX' },
		],
		layers: [
			{ id: '0', name: 'Open', visible: true, print: true, locked: false },
			{ id: '1', name: 'Locked', visible: true, print: true, locked: true },
		],
	} as unknown as VisioPage;
}

describe('pageShapeIndex', () => {
	it('resolves unique top-level shapes, duplicates, sub-shapes, layers and connectors', () => {
		const sub = makeShape('10');
		const group = makeShape('1', { kind: 'group', children: [sub] });
		const dupA = makeShape('dup');
		const dupB = makeShape('dup');
		const locked = makeShape('2', { layerIds: ['1'] });
		const unlocked = makeShape('3', { layerIds: ['0'] });
		const page = makePage([group, dupA, dupB, locked, unlocked]);

		expect(uniqueTopShape(page, '1')).toBe(group);
		expect(uniqueTopShape(page, 'dup')).toBeUndefined();
		expect(topShapeById(page, 'dup')).toBe(dupA);
		expect(subShapeEntry(page, '1')).toBeUndefined();
		expect(subShapeEntry(page, '10')).toEqual({ top: group, node: sub });
		expect(hasLockedLayer(page, locked)).toBe(true);
		expect(hasLockedLayer(page, unlocked)).toBe(false);
		expect(connectorsFromShape(page, 'c1')).toHaveLength(2);
		expect(connectorsToShape(page, '1')).toHaveLength(1);
		expect(connectorsToShape(page, '3')).toHaveLength(0);
	});

	it('rebuilds automatically when page.shapes is mutated or replaced', () => {
		const a = makeShape('1');
		const b = makeShape('2');
		const page = makePage([a, b]);
		expect(uniqueTopShape(page, '2')).toBe(b);
		page.shapes.splice(1, 1);
		expect(uniqueTopShape(page, '2')).toBeUndefined();
		const c = makeShape('3');
		page.shapes = [a, c];
		expect(uniqueTopShape(page, '3')).toBe(c);
	});
});
