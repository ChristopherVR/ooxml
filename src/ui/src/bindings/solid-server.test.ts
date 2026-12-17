// @vitest-environment node
import { describe, expect, it, vi } from 'vitest';

// The workspace test setup points Solid at its browser build; a server renders with this one.
vi.mock('solid-js', () => vi.importActual('../../node_modules/solid-js/dist/server.js'));
vi.mock('solid-js/web', () => vi.importActual('../../node_modules/solid-js/web/dist/server.js'));

describe('createSolidBinding on the server', () => {
	it('renders the empty host instead of touching the DOM', async () => {
		const { renderToString } = await import('solid-js/web');
		const { createSolidBinding } = await import('./solid');
		const mount = vi.fn();
		const Editor = createSolidBinding<{ class?: string }, object, object>({
			handle: {} as never,
			mount,
			options: () => ({}),
		});
		const html = renderToString(() => Editor({ class: 'sheet' }) as unknown as string);
		expect(html).toMatch(/^<div data-hk="[^"]*" class="sheet"><\/div>$/);
		expect(mount).not.toHaveBeenCalled();
	});

	it('renders no class attribute when the prop is unset', async () => {
		const { renderToString } = await import('solid-js/web');
		const { createSolidBinding } = await import('./solid');
		const Editor = createSolidBinding<{ class?: string }, object, object>({
			handle: {} as never,
			mount: vi.fn(),
			options: () => ({}),
		});
		expect(renderToString(() => Editor({}) as unknown as string)).toMatch(
			/^<div data-hk="[^"]*"><\/div>$/,
		);
	});

	it('renders the host style and attributes escaped, skipping unsafe names', async () => {
		const { renderToString } = await import('solid-js/web');
		const { createSolidBinding } = await import('./solid');
		type Props = { class?: string; label?: string };
		const Editor = createSolidBinding<Props, object, object>({
			handle: {} as never,
			mount: vi.fn(),
			options: () => ({}),
			host: (props) => ({
				style: { height: '40px', width: undefined },
				attributes: { 'aria-label': props.label, 'on"x': 'y', title: undefined },
			}),
		});
		const html = renderToString(
			() => Editor({ class: 'a"b', label: 'Q&A <doc>' }) as unknown as string,
		);
		expect(html).toMatch(
			/^<div data-hk="[^"]*" class="a&quot;b" style="height:40px" aria-label="Q&amp;A <doc>"><\/div>$/,
		);
	});
});
