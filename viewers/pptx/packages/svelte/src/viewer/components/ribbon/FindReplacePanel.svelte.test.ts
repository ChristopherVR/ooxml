import { createProgressiveDeckController, pendingSlide } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, expect, it } from 'vitest';

import { FindReplaceState } from '../../editor/editor-find-replace.svelte';
import FindReplacePanel from './FindReplacePanel.svelte';

let cleanup: (() => void) | undefined;
afterEach(() => {
	cleanup?.();
	cleanup = undefined;
});

it('says that slides are still loading, and turns Replace All into its own cancel', () => {
	const controller = createProgressiveDeckController(2);
	const findReplace = new FindReplaceState({
		getSlides: () => [
			{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [], notes: '' },
			pendingSlide(1),
		],
		commitSlides: () => {},
		progressiveDeck: () => controller,
	});
	findReplace.query = 'foo';
	findReplace.toggle();
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(FindReplacePanel, { target, props: { findReplace, editable: true } });
	cleanup = () => {
		unmount(instance);
		target.remove();
	};
	flushSync();
	const button = (key: keyof typeof translationsEn) =>
		target.querySelector<HTMLButtonElement>(`[aria-label="${translationsEn[key]}"]`);
	expect(target.textContent).toContain(translationsEn['pptx.findReplace.slidesLoading']);
	button('pptx.findReplace.replaceAllMatches')!.click();
	flushSync();
	expect(target.textContent).toContain(translationsEn['pptx.findReplace.replaceAllWaiting']);
	button('pptx.findReplace.cancelReplaceAll')!.click();
	flushSync();
	expect(findReplace.progress.replaceAllWaiting).toBeFalsy();
	expect(button('pptx.findReplace.replaceAllMatches')).not.toBeNull();
});
