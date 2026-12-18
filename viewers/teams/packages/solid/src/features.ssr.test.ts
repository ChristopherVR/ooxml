import { createComponent } from 'solid-js';
import { renderToString } from 'solid-js/web';
import { expect, it } from 'vitest';
import {
	OfficeDefaultsProvider,
	Teams,
	createTeamsAssistant,
	createTeamsCollaboration,
	useOfficeDefaults,
} from './index';

it('renders the workspace, the hooks and the provider on a server', () => {
	expect(typeof document).toBe('undefined');
	const html = renderToString(() =>
		createComponent(OfficeDefaultsProvider, {
			locale: 'de',
			theme: 'dark',
			get children() {
				const presence = createTeamsCollaboration(() => undefined);
				const { state } = createTeamsAssistant(() => undefined);
				const text = `${useOfficeDefaults()().locale} ${presence().status} ${state().pending.length}`;
				return [createComponent(Teams, { workspaceId: 'acme' }), text];
			},
		}),
	);
	expect(html).toMatch(/^<div [^>]*><\/div>de off 0$/u);
});
