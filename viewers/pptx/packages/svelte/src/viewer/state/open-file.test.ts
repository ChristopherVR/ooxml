import { NEW_WHILE_SHARED_TOAST } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createNewPresentation } from './open-file';

function setup(shared: boolean) {
	const order: string[] = [];
	const deps = {
		editor: { setSlides: vi.fn(() => void order.push('slides')) },
		autosave: { releaseDocument: vi.fn(() => void order.push('release')) },
		startNew: vi.fn(() => void order.push('new')),
		isShared: () => shared,
		notify: vi.fn(),
	};
	createNewPresentation(deps)('blank');
	return { deps, order };
}

describe('createNewPresentation', () => {
	it('lets go of the old document before its slides change', () => {
		expect(setup(false).order).toEqual(['release', 'new', 'slides']);
	});

	it('only says why not in a shared session', () => {
		const { deps, order } = setup(true);
		expect(order).toEqual([]);
		expect(deps.notify).toHaveBeenCalledExactlyOnceWith(NEW_WHILE_SHARED_TOAST);
	});
});
