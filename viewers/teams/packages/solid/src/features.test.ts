import { createComponent, createMemo, createSignal, mergeProps, type JSX } from 'solid-js';
import { render } from 'solid-js/web';
import {
	describeTeamsFeatures,
	type PageState,
} from '../../web-component/src/test-support/features';
import {
	OfficeDefaultsProvider,
	Teams,
	createTeamsAssistant,
	createTeamsCollaboration,
	type TeamsHandle,
} from './index';

describeTeamsFeatures('Solid', (host, initial) => {
	const [state, setState] = createSignal<PageState>(initial);
	let presence!: ReturnType<typeof createTeamsCollaboration>;
	let assistant!: ReturnType<typeof createTeamsAssistant>;
	const dispose = render(() => {
		const [teams, setTeams] = createSignal<TeamsHandle>();
		presence = createTeamsCollaboration(teams);
		assistant = createTeamsAssistant(teams, () => state().assistant);
		const visible = createMemo(() => state().show);
		const ref = (handle: TeamsHandle) => void setTeams(() => handle);
		const workspace = () =>
			createMemo(() =>
				visible()
					? createComponent(
							Teams,
							mergeProps(() => state().props, { ref }),
						)
					: null,
			) as unknown as JSX.Element;
		return initial.defaults
			? createComponent(
					OfficeDefaultsProvider,
					mergeProps(
						{
							get theme() {
								return state().defaults?.theme;
							},
							get locale() {
								return state().defaults?.locale;
							},
							get themeColors() {
								return state().defaults?.themeColors;
							},
						},
						{
							get children() {
								return workspace();
							},
						},
					),
				)
			: workspace();
	}, host);
	return {
		set: (patch) => void setState((current) => ({ ...current, ...patch })),
		presence: () => presence(),
		assistant: () => ({ ...assistant, state: assistant.state() }),
		unmount: dispose,
	};
});
