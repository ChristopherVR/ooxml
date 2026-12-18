import { createElement, createRef } from 'react';
import { renderToString } from 'react-dom/server';
import { expect, it } from 'vitest';
import {
	OfficeDefaultsProvider,
	Teams,
	useOfficeDefaults,
	useTeamsAssistant,
	useTeamsCollaboration,
	type TeamsHandle,
} from './index';

it('renders the workspace, the hooks and the provider on a server', () => {
	expect(typeof document).toBe('undefined');
	function Status() {
		const teams = createRef<TeamsHandle>();
		const { status } = useTeamsCollaboration(teams);
		const { pending } = useTeamsAssistant(teams);
		return `${useOfficeDefaults().locale} ${status} ${pending.length}`;
	}
	const html = renderToString(
		createElement(
			OfficeDefaultsProvider,
			{ locale: 'de', theme: 'dark' },
			createElement(Teams, { workspaceId: 'acme' }),
			createElement(Status),
		),
	);
	expect(html).toBe('<div style="display:contents"></div>de off 0');
});
