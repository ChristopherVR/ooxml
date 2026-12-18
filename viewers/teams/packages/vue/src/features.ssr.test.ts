import { createSSRApp, h, ref } from 'vue';
import { renderToString } from 'vue/server-renderer';
import { expect, it } from 'vitest';
import {
	OfficeDefaultsProvider,
	Teams,
	useOfficeDefaults,
	useTeamsAssistant,
	useTeamsCollaboration,
	type TeamsHandle,
} from './index';

it('renders the workspace, the hooks and the provider on a server', async () => {
	expect(typeof document).toBe('undefined');
	const Status = {
		setup() {
			const teams = ref<TeamsHandle>();
			const presence = useTeamsCollaboration(teams);
			const { state } = useTeamsAssistant(teams);
			const defaults = useOfficeDefaults();
			return () =>
				`${defaults.value.locale} ${presence.value.status} ${state.value.pending.length}`;
		},
	};
	const app = createSSRApp(() =>
		h(OfficeDefaultsProvider, { locale: 'de', theme: 'dark' }, () => [
			h(Teams, { workspaceId: 'acme' }),
			h(Status),
		]),
	);
	expect(await renderToString(app)).toBe('<!--[--><div></div>de off 0<!--]-->');
});
