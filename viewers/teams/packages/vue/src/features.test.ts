import { createApp, h, ref, shallowRef } from 'vue';
import {
	describeTeamsFeatures,
	type PageState,
} from '../../web-component/src/test-support/features';
import {
	OfficeDefaultsProvider,
	Teams,
	useTeamsAssistant,
	useTeamsCollaboration,
	type TeamsHandle,
} from './index';

describeTeamsFeatures('Vue', (host, initial) => {
	const state = shallowRef<PageState>(initial);
	let presence!: ReturnType<typeof useTeamsCollaboration>;
	let assistant!: ReturnType<typeof useTeamsAssistant>;
	const app = createApp({
		setup() {
			const teams = ref<TeamsHandle>();
			presence = useTeamsCollaboration(teams);
			assistant = useTeamsAssistant(teams, () => state.value.assistant);
			const workspace = () =>
				state.value.show ? h(Teams, { ref: teams, ...state.value.props }) : null;
			return () =>
				state.value.defaults
					? h(OfficeDefaultsProvider, { ...state.value.defaults } as object, workspace)
					: workspace();
		},
	});
	app.mount(host);
	return {
		set: (patch) => void (state.value = { ...state.value, ...patch }),
		presence: () => presence.value,
		assistant: () => ({ ...assistant, state: assistant.state.value }),
		unmount: () => app.unmount(),
	};
});
