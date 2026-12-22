import { NEW_WHILE_SHARED_TOAST } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createNewPresentation } from './open-file';

function setup(shared: boolean, override?: (templateId: string) => void) {
	const order: string[] = [];
	const deps = {
		getOverride: () => override,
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

	it('leaves New to a host that opens it itself, also in a shared session', () => {
		const override = vi.fn();
		const { deps, order } = setup(true, override);
		expect(override).toHaveBeenCalledExactlyOnceWith('blank');
		expect(order).toEqual([]);
		expect(deps.notify).not.toHaveBeenCalled();
	});

	it('only says why not in a shared session', () => {
		const { deps, order } = setup(true);
		expect(order).toEqual([]);
		expect(deps.notify).toHaveBeenCalledExactlyOnceWith(NEW_WHILE_SHARED_TOAST);
	});
});
