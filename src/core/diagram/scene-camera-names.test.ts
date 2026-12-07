import { describe, expect, it } from 'vitest';

import { resolveDiagramSceneCamera } from './scene-camera';

// `a:camera/@prst` is read from the file and looked up in plain tables.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('scene camera presets that name Object.prototype members', () => {
	it.each(NAMES)('resolves %s like an unknown preset', (name) => {
		expect(resolveDiagramSceneCamera({ cameraPreset: name })).toStrictEqual(
			resolveDiagramSceneCamera({ cameraPreset: 'notAName' }),
		);
	});
});
