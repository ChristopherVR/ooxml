/**
 * The camera of a single shape's `a:scene3d` as a flat drawing needs it: one affine map of the
 * face about its centre and the screen direction its depth runs in. Built from the measured preset
 * homographies, the measured depth directions and the SmartArt scene camera; SVG groups and PDF
 * matrices are affine, so a perspective camera is its best fit at the centre of the shape (no
 * convergence of far edges). DOM-free.
 */
import {
	DIAGRAM_SCENE_CAMERA_PRESETS,
	projectDiagramScenePoint,
	resolveDiagramSceneCamera,
} from '../diagram/scene-camera';
import { getCameraHomography, isIdentityHomography, type Homography3 } from './camera-homography';
import {
	getMeasuredPanelDepthSkew,
	PANEL_DEPTH_SKEW_MAP,
	type PanelDepthSkewEntry,
} from './panel-depth-skew';
import type { DrawingScene3D } from './text-3d-model';

export interface ShapeCamera {
	/** `a b c d` of the face's affine map about the shape's centre (y down). */
	face: readonly [number, number, number, number];
	/** Screen offset of the back of the shape per unit of depth. */
	depth: readonly [number, number];
}

const FLAT = [1, 0, 0, 1] as const;

/** The scene camera's local map: differences around the centre, at the shape's own size. */
function sceneCamera(scene: DrawingScene3D): ShapeCamera | undefined {
	const camera = resolveDiagramSceneCamera(scene);
	if (!camera) return undefined;
	const centre = { x: 0, y: 0 };
	const at = (x: number, y: number, z: number) =>
		projectDiagramScenePoint(camera, centre, { x, y, z });
	const difference = (x: number, y: number, z: number): [number, number] => {
		const [a, b] = [at(x, y, z), at(-x, -y, -z)];
		return [(a.x - b.x) / 2, (a.y - b.y) / 2];
	};
	return {
		face: [...difference(1, 0, 0), ...difference(0, 1, 0)],
		depth: difference(0, 0, -1),
	};
}

/** Whether a homography has no perspective divide (the isometric presets). */
const isParallel = (h: Homography3) => Math.abs(h[6]) < 0.02 && Math.abs(h[7]) < 0.02;

/** The homography's linear part at the centre of the unit square. */
function linearPart(h: Homography3): [number, number, number, number] {
	const [a, b, c, d, e, f, g, k] = h;
	const w = g / 2 + k / 2 + 1;
	const x = (a / 2 + b / 2 + c) / w;
	const y = (d / 2 + e / 2 + f) / w;
	return [(a - x * g) / w, (d - y * g) / w, (b - x * k) / w, (e - y * k) / w];
}

/**
 * The depth direction of a parallel camera. Its face is the first two columns of a rotation, which
 * fixes the third column but for its sign; the measured side panels give that.
 */
function parallelDepth(
	[a, b, c, d]: readonly [number, number, number, number],
	toward: readonly [number, number],
): [number, number] {
	const x = Math.sqrt(Math.max(0, 1 - a * a - c * c));
	const y = Math.sqrt(Math.max(0, 1 - b * b - d * d)) * (a * b + c * d > 0 ? -1 : 1);
	const sign = x * toward[0] + y * toward[1] < 0 ? -1 : 1;
	return [x * sign, y * sign];
}

/**
 * The camera of a shape's scene, or `undefined` when the shape is seen face-on with its depth
 * hidden behind it. Without an authored rotation the measured preset is used.
 */
export function resolveShapeCamera(scene: DrawingScene3D | undefined): ShapeCamera | undefined {
	if (!scene) return undefined;
	const preset = scene.cameraPreset ?? 'orthographicFront';
	const { cameraRotX, cameraRotY, cameraRotZ, cameraZoom, ...rest } = scene;
	if (cameraRotX || cameraRotY || cameraRotZ) return sceneCamera(scene);
	// Writers repeat a camera's zero rotation, which keeps the preset's own pose.
	const posed = { ...rest, ...(cameraZoom === undefined ? {} : { cameraZoom }) };
	const homography = getCameraHomography(preset);
	if (!homography || Object.hasOwn(DIAGRAM_SCENE_CAMERA_PRESETS, preset)) {
		// Isometric poses have a measured face and depth; the rest of the table is a fitted lens.
		if (!homography || !isParallel(homography)) return sceneCamera(posed);
	}
	const zoom = cameraZoom && cameraZoom > 0 ? (cameraZoom > 10 ? cameraZoom / 1e5 : cameraZoom) : 1;
	const flat = isIdentityHomography(homography);
	const linear = flat ? FLAT : linearPart(homography);
	const measured = getMeasuredPanelDepthSkew(preset);
	let depth: readonly [number, number] = measured ? [measured.dx, measured.dy] : [0, 0];
	if (measured && flat) {
		// An oblique camera's two sides are each measured along their own axis: together they are
		// the direction the whole back face moves in.
		const { top, bottom, left, right }: PanelDepthSkewEntry =
			PANEL_DEPTH_SKEW_MAP[preset] ?? measured;
		const upright = top ?? bottom;
		const level = left ?? right;
		if (upright && level) depth = [level.dx, upright.dy];
	} else if (measured && isParallel(homography)) depth = parallelDepth(linear, depth);
	if (flat && zoom === 1 && !depth[0] && !depth[1]) return undefined;
	return {
		face: [linear[0] * zoom, linear[1] * zoom, linear[2] * zoom, linear[3] * zoom],
		depth: [depth[0] * zoom, depth[1] * zoom],
	};
}
