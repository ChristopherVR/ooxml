/** A real mounting of each viewer, with its ordinary slide edits, undo and load gates. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { installSessionStore } from '../../../../../src/ui/src/pptx/render/__fixtures__/session-store';
import { isRecoveredPresentation } from '../../../../../src/ui/src/pptx/render/autosave-recovery';
import {
	rememberSessionDeck,
	restoreSessionDeck,
} from '../../../../../src/ui/src/pptx/render/session-restore';
import { holdPresentationParse, longPresentation, LONG_DECK } from './progressive-load.mjs';

// The viewer saves and opens a deck of 48 slides here, and shared CI machines take many times as long
// as a desktop for it. Only a viewer that never gets there should fail, so the limits are wide.
export function describeProgressiveRecovery({ mount, settle, Handler }) {
	describe('progressive session recovery', () => {
		let viewer;
		let held;

		beforeEach(() => {
			// The viewers remember the user's AutoSave switch between mounts.
			localStorage.clear();
			installSessionStore();
		});

		afterEach(async () => {
			held?.release();
			await viewer?.unmount();
			viewer = undefined;
			vi.restoreAllMocks();
			vi.unstubAllGlobals();
			sessionStorage.clear();
			localStorage.clear();
		});

		const opening = () => viewer.root.querySelector('[data-pptx-loading-slides]');
		const first = () => viewer.api()?.getElements(0).at(-1);
		async function until(test) {
			await vi.waitFor(
				async () => {
					await settle();
					const ready = await test();

					expect(ready, test.toString()).toBeTruthy();
				},
				{ timeout: 30_000 },
			);
		}

		async function edit(autosave) {
			const content = await longPresentation(Handler);
			const fileName = 'long.pptx';
			await rememberSessionDeck(fileName, content);
			held = holdPresentationParse(Handler);
			viewer = await mount({
				content,
				fileName,
				filePath: fileName,
				googleFonts: false,
				canEdit: true,
				autosave,
			});
			await until(() => Boolean(opening()) && Boolean(first()));
			await held.entered;
			const before = first().x;
			await viewer.api().updateElement(first().id, { x: 123 });
			await until(() => first().x === 123);
			return before;
		}

		it('restores the last edit after undo, finishes loading and keeps it unsaved', async () => {
			const before = await edit(true);
			await until(async () => isRecoveredPresentation((await restoreSessionDeck())?.data));
			const firstWrite = await restoreSessionDeck();
			await viewer.api().updateElement(first().id, { x: 321 });
			await until(() => first().x === 321);
			await until(async () => (await restoreSessionDeck()).timestamp > firstWrite.timestamp);
			const secondWrite = await restoreSessionDeck();
			await viewer.api().undo();
			await until(() => first().x === 123);
			await until(async () => (await restoreSessionDeck()).timestamp > secondWrite.timestamp);

			expect(first().x).not.toBe(before);

			const { fileName, data } = await restoreSessionDeck();
			held.release();
			await until(() => !opening());
			await viewer.unmount();
			viewer = undefined;
			await rememberSessionDeck(fileName, data);
			viewer = await mount({
				content: data,
				fileName,
				filePath: fileName,
				googleFonts: false,
				canEdit: true,
				autosave: true,
			});
			await until(() => !opening() && viewer.api()?.getSlideCount() === LONG_DECK);

			expect(first().x).toBe(123);
			expect(
				viewer
					.api()
					.getElements(LONG_DECK - 1)
					.at(-1).text,
			).toBe(`Slide ${LONG_DECK}`);
			expect(viewer.api().isDirty()).toBeTruthy();
		}, 90_000);

		it('keeps just the original when the host disabled AutoRecover', async () => {
			await edit(false);
			held.fail();
			await until(() => Boolean(viewer.root.querySelector('[data-pptx-deck-incomplete]')));
			await new Promise((resolve) => {
				setTimeout(resolve, 250);
			});
			const original = await restoreSessionDeck();

			expect(original.fileName).toBe('long.pptx');
			expect(isRecoveredPresentation(original.data)).toBeFalsy();
			expect(viewer.api().isDirty()).toBeTruthy();
		}, 90_000);
	});
}
