// @vitest-environment happy-dom
// @vitest-fresh-modules
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';

import { canCollect, closedEditorsAlive } from '../../../../../../src/ui/closed-editors.mjs';
import { PowerPointViewer } from '../index';

const deck = new Uint8Array(
	readFileSync(resolve(process.cwd(), '../../../../e2e/pptx/fixtures/connector-arrows.pptx')),
);

afterEach(() => vi.unstubAllGlobals());

// React DOM keeps the last root whose effects updated it (`rootWithPassiveNestedUpdates`) until
// another root takes its place, so one closed viewer may stay; a second one would be our leak.
it.skipIf(!canCollect()).each([false, true])(
	'frees unmounted viewers (canEdit: %s)',
	{ timeout: 300_000 },
	async (canEdit) => {
		vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
		const alive = await closedEditorsAlive(
			async () => {
				const container = document.createElement('div');
				document.body.append(container);
				const root = createRoot(container);
				const content = deck.slice();
				await act(async () => {
					root.render(<PowerPointViewer content={content} canEdit={canEdit} />);
				});
				await vi.waitFor(async () => {
					await act(async () => {
						await new Promise((done) => setTimeout(done, 20));
					});
					expect(container.querySelectorAll('marker').length).toBeGreaterThan(1);
				}, 20_000);
				await act(async () => root.unmount());
				container.remove();
				return content;
			},
			{ allowed: 1 },
		);
		expect(alive).toBeLessThanOrEqual(1);
	},
);
