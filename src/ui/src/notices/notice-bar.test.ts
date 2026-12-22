import { afterEach, expect, it, vi } from 'vitest';
import type { OfficeUiMessageBar } from './message-bar';
import { clearNoticeBar, showNoticeBar } from './notice-bar';

afterEach(() => document.body.replaceChildren());

const slot = () => document.body.appendChild(document.createElement('div'));
const bars = (parent: Element) => [
	...parent.querySelectorAll<OfficeUiMessageBar>('office-ui-message-bar'),
];

it('shows its text after the live region, once, until it is closed', async () => {
	const parent = slot();
	showNoticeBar(parent, 'Left out', 'Close');
	const [bar] = bars(parent);
	expect(bar!.state.message).toBe('');
	await vi.waitFor(() => expect(bar!.state.message).toBe('Left out'));
	showNoticeBar(parent, 'Left out again', 'Close');
	expect(bars(parent)).toEqual([bar]);
	expect(bar!.state.message).toBe('Left out again');
	await bar!.updateComplete;
	bar!.shadowRoot!.querySelector<HTMLElement>('.close')!.click();
	expect(bars(parent)).toEqual([]);
	showNoticeBar(parent, 'Left out', 'Close');
	expect(bars(parent)).toHaveLength(1);
	clearNoticeBar(parent);
	expect(bars(parent)).toEqual([]);
});
