import * as THREE from 'three';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import type { SmartArt3DLightModel } from '../render/smartart-3d-lighting';
import type { SmartArt3DMesh, SmartArt3DTextBlock } from '../render/smartart-3d-types';
import type { Disposable } from './flat-mesh-object';
import { buildTextPlane } from './flat-mesh-object';
import { buildLitTextObject } from './lit-text-object';

const QUARTER = Math.PI / 2;

function mesh(block: Partial<SmartArt3DTextBlock>): SmartArt3DMesh {
	return {
		position: { x: 5, y: 5, z: 0 },
		textBlock: {
			lines: [{ text: 'Side', dy: 0 }],
			x: 15,
			y: 25,
			z: 1,
			maxWidth: 100,
			maxHeight: 40,
			color: '#336699',
			fontSize: 12,
			...block,
		},
	} as SmartArt3DMesh;
}

const LIGHT = { tint: [1, 1, 1] } as unknown as SmartArt3DLightModel;

/** The label planes both builders add for `block`: the flat one, then the lit ones. */
function planes(block: Partial<SmartArt3DTextBlock>): THREE.Object3D[] {
	const disposables: Disposable[] = [];
	const [flat, lit] = [new THREE.Group(), new THREE.Group()];
	buildTextPlane(THREE, mesh(block), flat, disposables);
	buildLitTextObject(THREE, mesh(block), lit, LIGHT, disposables);
	for (const entry of disposables) entry.dispose();
	return [...flat.children, ...lit.children];
}

describe('the label of a 3D SmartArt shape', () => {
	beforeEach(() => {
		const context = {
			measureText: () => ({ width: 40 }),
			clearRect: () => undefined,
			fillText: () => undefined,
		};
		vi.stubGlobal('document', {
			createElement: () => ({ width: 0, height: 0, getContext: () => context }),
		});
	});
	afterEach(() => {
		vi.unstubAllGlobals();
	});

	it('turns about its own centre, extruded or not', () => {
		const flatAndLit = planes({ rotation: QUARTER });
		expect(flatAndLit).toHaveLength(2);
		const extruded = planes({ rotation: QUARTER, extrusion: 3 });
		expect(extruded.length).toBeGreaterThan(2);
		for (const plane of [...flatAndLit, ...extruded]) {
			expect(plane.rotation.z).toBeCloseTo(QUARTER, 6);
			expect([plane.position.x, plane.position.y]).toEqual([10, 20]);
		}
	});

	it('is upright without a turn', () => {
		for (const plane of planes({})) expect(plane.rotation.z).toBe(0);
	});
});
