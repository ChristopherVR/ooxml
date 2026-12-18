// @vitest-fresh-modules
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { expect, it, vi } from 'vitest';

import { canCollect, closedEditorsAlive } from '../../../../../../src/ui/closed-editors.mjs';
import { createPptxViewer } from './PptxViewer';

const deck = new Uint8Array(
	readFileSync(resolve(process.cwd(), '../../../../e2e/pptx/fixtures/connector-arrows.pptx')),
);

it.skipIf(!canCollect()).each([true, false])(
	'frees destroyed viewers (readOnly: %s)',
	{ timeout: 300_000 },
	async (readOnly) => {
		const alive = await closedEditorsAlive(async () => {
			const container = document.createElement('div');
			document.body.append(container);
			const viewer = createPptxViewer(container, { readOnly });
			await viewer.loadFile(deck.slice());
			await vi.waitFor(
				() => expect(container.querySelectorAll('marker').length).toBeGreaterThan(1),
				20_000,
			);
			viewer.destroy();
			container.remove();
			return viewer;
		});
		expect(alive).toBe(0);
	},
);
