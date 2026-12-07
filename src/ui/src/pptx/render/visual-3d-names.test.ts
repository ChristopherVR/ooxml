import { describe, expect, it } from 'vitest';

import { getSmartArtBevelProfile } from './smartart-3d-bevel-profile';
import { smartArt3DRigKeyLight, smartArt3DRigSpecularLights } from './smartart-3d-light-rig';
import { resolveSmartArt3DLightModel } from './smartart-3d-lighting';
import { resolveSmartArt3DCamera } from './smartart-3d-scene-camera';
import { cell3DBevelCss } from './table-style-fill';
import { getBevelProfileHeightMap } from './visual-3d-bevel-lighting-profile';
import { getLightRigLighting, getMaterialLighting } from './visual-3d-bevel-lighting-tables';
import { getCameraHomography } from './visual-3d-camera-homography';
import { getMeasuredPanelDepthSkew } from './visual-3d-panel-depth-skew-map';
import { resolvePanelSides } from './visual-3d-panel-sides';

// A name read from the file (a:camera/@prst, a:lightRig/@rig and @dir,
// a:bevelT/@prst, a:sp3d/@prstMaterial) must not resolve to a member of Object.prototype. Each
// lookup answers the way it does for a name no table knows.
const PROTO_NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const UNKNOWN = 'notAName';

describe('SmartArt 3-D names that are Object.prototype members', () => {
	it.each(PROTO_NAMES)('bevel profile %s falls back like an unknown name', (name) => {
		expect(getSmartArtBevelProfile(name)).toStrictEqual(getSmartArtBevelProfile(UNKNOWN));
	});

	it.each(PROTO_NAMES)('rig specular lights for %s are the default highlight', (name) => {
		expect(smartArt3DRigSpecularLights(name, true)).toStrictEqual(
			smartArt3DRigSpecularLights(UNKNOWN, true),
		);
	});

	it.each(PROTO_NAMES)('rig key light for %s is undefined under a scene camera', (name) => {
		expect(smartArt3DRigKeyLight(name, true)).toBeUndefined();
	});

	it.each(PROTO_NAMES)('light model for rig %s equals an unknown rig (perspective)', (name) => {
		const model = resolveSmartArt3DLightModel(
			{ rig: name, direction: 't', revDeg: 0 },
			undefined,
			true,
		);
		expect(model).toStrictEqual(
			resolveSmartArt3DLightModel({ rig: UNKNOWN, direction: 't', revDeg: 0 }, undefined, true),
		);
		expect(model.tint).toStrictEqual([1, 1, 1]);
		expect(model.highlights.every((h) => Number.isFinite(h.weight))).toBe(true);
	});

	it.each(PROTO_NAMES)('light model for rig %s equals an unknown rig (parallel view)', (name) => {
		const model = resolveSmartArt3DLightModel({ rig: name, direction: 't', revDeg: 0 }, undefined);
		expect(model).toStrictEqual(
			resolveSmartArt3DLightModel({ rig: UNKNOWN, direction: 't', revDeg: 0 }, undefined),
		);
		expect(model.tint).toStrictEqual([1, 1, 1]);
	});

	it.each(PROTO_NAMES)('scene camera preset %s equals an unknown preset', (name) => {
		expect(resolveSmartArt3DCamera({ cameraPreset: name })).toStrictEqual(
			resolveSmartArt3DCamera({ cameraPreset: UNKNOWN }),
		);
	});
});

describe('table cell 3-D light direction that is an Object.prototype member', () => {
	it.each(PROTO_NAMES)('cell3DBevelCss with dir %s equals an unknown dir', (name) => {
		const css = cell3DBevelCss({ lightRigDirection: name });
		expect(css).toStrictEqual(cell3DBevelCss({ lightRigDirection: UNKNOWN }));
		expect(css.boxShadow).not.toContain('NaN');
	});
});

describe('shape 3-D bevel lighting names that are Object.prototype members', () => {
	it.each(PROTO_NAMES)('material %s equals an unknown material', (name) => {
		expect(getMaterialLighting(name)).toStrictEqual(getMaterialLighting(UNKNOWN));
	});

	it.each(PROTO_NAMES)('bevel type %s equals an unknown bevel type', (name) => {
		expect(getBevelProfileHeightMap(name)).toStrictEqual(getBevelProfileHeightMap(UNKNOWN));
	});

	it.each(PROTO_NAMES)('light rig %s equals an unknown rig', (name) => {
		expect(getLightRigLighting(name)).toStrictEqual(getLightRigLighting(UNKNOWN));
	});
});

describe('shape 3-D camera preset names that are Object.prototype members', () => {
	it.each(PROTO_NAMES)('homography for %s is undefined', (name) => {
		expect(getCameraHomography(name)).toBeUndefined();
	});

	it.each(PROTO_NAMES)('measured depth skew for %s is undefined', (name) => {
		expect(getMeasuredPanelDepthSkew(name)).toBeUndefined();
		expect(getMeasuredPanelDepthSkew(name, 'top')).toBeUndefined();
	});

	it.each(PROTO_NAMES)('panel sides for preset %s equal an unknown preset', (name) => {
		expect(resolvePanelSides(name, undefined)).toStrictEqual(resolvePanelSides(UNKNOWN, undefined));
		expect(resolvePanelSides(name, undefined)).toBeUndefined();
	});

	it.each(PROTO_NAMES)(
		'panel sides for an oblique-family suffix %s equal an unknown suffix',
		(name) => {
			for (const prefix of ['oblique', 'legacyOblique', 'legacyPerspective']) {
				expect(resolvePanelSides(prefix + name, undefined)).toStrictEqual(
					resolvePanelSides(prefix + UNKNOWN, undefined),
				);
			}
		},
	);
});
