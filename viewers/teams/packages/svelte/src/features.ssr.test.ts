import { render } from 'svelte/server';
import { expect, it } from 'vitest';
import Page from './features.fixture.svelte';

it('renders the workspace, the hooks and the defaults on a server', async () => {
	expect(typeof document).toBe('undefined');
	const initial = {
		show: true,
		props: { workspaceId: 'acme' },
		defaults: { locale: 'de', theme: 'dark' as const },
		assistant: {},
	};
	const { body } = await render(Page, { props: { initial } });
	expect(body).toContain('<output>off 0 0</output>');
	expect(body).toContain('<div style="display:contents"></div>');
});
