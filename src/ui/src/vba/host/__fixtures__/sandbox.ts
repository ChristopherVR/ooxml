// The page `scripts/vba-sandbox-check.mjs` loads: the run host's parts on `globalThis.vbaSandbox`.
import { VbaHostObjects, VbaRunner } from 'ooxml-core/vba/run';
import { createVbaSandboxChannel } from '../index';

declare global {
	var vbaSandbox: {
		VbaRunner: typeof VbaRunner;
		VbaHostObjects: typeof VbaHostObjects;
		createVbaSandboxChannel: typeof createVbaSandboxChannel;
	};
}

globalThis.vbaSandbox = { VbaRunner, VbaHostObjects, createVbaSandboxChannel };
