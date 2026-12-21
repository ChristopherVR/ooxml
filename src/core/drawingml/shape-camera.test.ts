import { describe, expect, it } from 'vitest';
import { resolveShapeCamera } from './shape-camera';
import { PANEL_DEPTH_SKEW_MAP } from './panel-depth-skew';

describe('the camera of one shape', () => {
	it('leaves a face-on shape alone', () => {
		expect(resolveShapeCamera(undefined)).toBeUndefined();
		expect(
			resolveShapeCamera({
				cameraPreset: 'orthographicFront',
				cameraRotX: 0,
				cameraRotY: 0,
				cameraRotZ: 0,
			}),
		).toBeUndefined();
	});

	it('turns an authored rotation as a parallel projection', () => {
		const camera = resolveShapeCamera({
			cameraPreset: 'orthographicFront',
			cameraRotY: 60 * 60000,
		})!;
		expect(camera.face[0]).toBeCloseTo(0.5, 6);
		expect(camera.face[3]).toBeCloseTo(1, 6);
		expect(Math.abs(camera.depth[0])).toBeCloseTo(Math.sin(Math.PI / 3), 6);
		expect(camera.depth[1]).toBeCloseTo(0, 6);
	});

	it('takes an isometric depth from its measured face, on the side PowerPoint shows', () => {
		for (const preset of ['isometricLeftDown', 'isometricRightUp', 'isometricTopUp']) {
			const { face, depth } = resolveShapeCamera({ cameraPreset: preset })!;
			// Isometric: every axis is foreshortened to the same length.
			expect(Math.hypot(depth[0], depth[1])).toBeCloseTo(Math.hypot(face[0], face[1]), 1);
			const side = PANEL_DEPTH_SKEW_MAP[preset]!;
			expect(depth[0] * side.dx + depth[1] * side.dy).toBeGreaterThan(0);
		}
	});

	it('keeps the face of an oblique camera and moves its back along both measured sides', () => {
		const camera = resolveShapeCamera({ cameraPreset: 'obliqueTopLeft' })!;
		expect(camera.face).toEqual([1, 0, 0, 1]);
		expect(camera.depth).toEqual([-0.213042, -0.221356]);
	});
});
