// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { ImageObject } from 'ooxml-core/xlsx';
import { pictureHas3d, shapeHasBevel } from './drawings';
import { paintPicture3d, pictureCameraCss, shapeBevelLighting } from './picture-3d';

const picture = (extra: Partial<ImageObject>): ImageObject => ({
	kind: 'image',
	anchor: { from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 } },
	partName: 'xl/media/image1.png',
	contentType: 'image/png',
	...extra,
});

describe('Picture Style 3-D in the grid', () => {
	it('lights a bevel and projects a perspective preset on one face', () => {
		const node = document.createElement('div');
		const surface = document.createElement('div');
		node.append(surface);
		const image = picture({
			scene3d: {
				cameraPreset: 'perspectiveRelaxed',
				lightRigType: 'threePt',
				lightRigDirection: 't',
			},
			shape3d: { bevelTopType: 'circle', bevelTopWidth: 101600, bevelTopHeight: 101600 },
		});
		expect(pictureHas3d(image)).toBe(true);
		expect(paintPicture3d(node, image, { w: 200, h: 120 }, 1)).toEqual({
			camera: true,
			bevel: true,
		});
		const face = node.querySelector<HTMLElement>('.xg-pic3d');
		expect(face?.firstElementChild).toBe(surface);
		expect(face?.style.transform).toMatch(/matrix3d|rotate/);
		// Browsers quote the URL when they serialise it; jsdom may not.
		const id = /^url\("?#(bevel-light-xlsx-picture-\d+)"?\)$/.exec(face?.style.filter ?? '')?.[1];
		expect(id).toBeDefined();
		expect(node.querySelector(`filter[id="${id}"] feSpecularLighting`)).not.toBeNull();
	});

	it('turns an explicit 3-D rotation and leaves face-on cameras flat', () => {
		expect(
			pictureCameraCss(
				picture({ scene3d: { cameraPreset: 'orthographicFront', cameraRotY: 1200000 } }),
				{ w: 100, h: 100 },
			),
		).toBeDefined();
		expect(
			pictureCameraCss(picture({ scene3d: { cameraPreset: 'orthographicFront' } }), {
				w: 100,
				h: 100,
			}),
		).toBeUndefined();
		expect(pictureHas3d(picture({ shape3d: { bevelTopType: 'none' } }))).toBe(false);
		expect(pictureHas3d(picture({}))).toBe(false);
	});

	it('lights the bevels of shapes, also inside a group', () => {
		const shape = { bevelTopType: 'circle', bevelTopWidth: 76200, bevelTopHeight: 76200 };
		const frame = { x: 0, y: 0, width: 1, height: 1 };
		const member = { kind: 'shape' as const, frame, geometry: 'rect', shape3d: shape };
		expect(shapeHasBevel(member)).toBe(true);
		expect(shapeHasBevel({ kind: 'group', frame, geometry: 'group', children: [member] })).toBe(
			true,
		);
		expect(shapeHasBevel({ ...member, shape3d: { bevelTopType: 'none' } })).toBe(false);
		const lit = shapeBevelLighting('g0', shape, undefined);
		expect(lit?.filterMarkup).toContain('feSpecularLighting');
		expect(lit?.cssReference).toBe('url(#bevel-light-xlsx-shape-g0)');
	});
});
