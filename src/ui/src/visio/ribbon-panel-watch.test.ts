import { afterEach, expect, it, vi } from 'vitest';
import { mountViewer } from './binding';
import { ribbonPanelPending } from './ribbon';

afterEach(() => document.body.replaceChildren());

it('builds the tabs chosen in code while the viewer is detached and after it is back', async () => {
	const host = document.createElement('div');
	document.body.append(host);
	const { element } = mountViewer(host, {});
	const ribbon = element.shadowRoot!.querySelector('office-ui-ribbon') as HTMLElement & {
		selected: string;
	};
	const pending = (tab: string) =>
		ribbonPanelPending(ribbon.querySelector(`[data-ribbon-tab="${tab}"]`)!);
	expect(pending('view')).toBe(true);
	expect(pending('insert')).toBe(true);
	element.remove();
	ribbon.selected = 'view';
	host.append(element);
	await vi.waitFor(() => expect(pending('view')).toBe(false));
	expect(pending('insert')).toBe(true);
	ribbon.selected = 'insert';
	await vi.waitFor(() => expect(pending('insert')).toBe(false));
});
