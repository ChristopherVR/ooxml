// @vitest-environment jsdom
import type { CloudFileProvider } from 'ooxml-core/embedding';
import { afterEach, expect, it, vi } from 'vitest';

import { LOAD_FAILURE_WORDS } from './load-failure-words';
import { defineOpenPlaces, type OfficeUiOpenPlaces } from './open-places';

/** The browser's code is not reachable until `online`. */
const { load } = vi.hoisted(() => ({ load: vi.fn() }));
vi.mock('../lazy-module', () => ({
	lazyModule: () => async (use: (module: unknown) => void, failed?: (cause: unknown) => void) => {
		try {
			use(await load());
		} catch (cause) {
			failed?.(cause);
		}
	},
}));

defineOpenPlaces();

const provider: CloudFileProvider = {
	id: 'onedrive',
	label: 'OneDrive',
	account: () => null,
	signIn: async () => ({ name: 'Ada' }),
	list: async () => ({ entries: [] }),
	open: async () => {
		throw new Error('not used');
	},
};
const settled = () => new Promise((resolve) => setTimeout(resolve));

async function mount(locale?: string) {
	const element = document.createElement('office-ui-open-places') as OfficeUiOpenPlaces;
	Object.assign(element, { providers: [provider], selected: 'onedrive', locale });
	document.body.append(element);
	await settled();
	const find = (selector: string) => element.shadowRoot!.querySelector<HTMLElement>(selector);
	return { element, find };
}

afterEach(() => {
	document.body.replaceChildren();
	load.mockReset();
});

it('says that the files cannot be shown, and shows them once they can', async () => {
	load.mockRejectedValue(new Error('offline'));
	const { element, find } = await mount();
	const message = 'Your files could not be shown. Check your connection.';
	expect(find('.failed [role=alert]')!.textContent).toBe(message);
	expect(find('office-ui-cloud-files')).toBeNull();
	const calls = load.mock.calls.length;
	element.labels = {};
	await settled();
	expect(load).toHaveBeenCalledTimes(calls);

	// The text goes and comes back, so that a second failure is announced too.
	let fail!: (cause: Error) => void;
	load.mockReturnValueOnce(new Promise((_resolve, reject) => (fail = reject)));
	find('.failed button')!.click();
	await element.updateComplete;
	expect(find('.failed [role=alert]')!.textContent).toBe('');
	fail(new Error('offline'));
	await settled();
	expect(find('.failed [role=alert]')!.textContent).toBe(message);

	load.mockResolvedValue({ defineCloudFiles: vi.fn() });
	find('.failed button')!.focus();
	find('.failed button')!.click();
	await settled();
	expect(find('.failed')).toBeNull();
	expect(find('office-ui-cloud-files')).not.toBeNull();
	expect(element.shadowRoot!.activeElement).toBe(find('[data-place=onedrive]'));
});

it("says so in the host's language, although the other words did not load either", async () => {
	load.mockRejectedValue(new Error('offline'));
	const { element, find } = await mount('de-DE');
	expect(find('.failed [role=alert]')!.textContent).toBe(LOAD_FAILURE_WORDS.de.unavailable);
	expect(find('.failed button')!.textContent).toBe(LOAD_FAILURE_WORDS.de.retry);
	element.labels = { unavailable: 'Nicht da.' };
	await settled();
	expect(find('.failed [role=alert]')!.textContent).toBe('Nicht da.');
});
