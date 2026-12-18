import { StrictMode, createElement, useRef, type ReactElement } from 'react';
import { createRoot } from 'react-dom/client';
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

describeTeamsFeatures('React', (host, initial) => {
	let state = initial;
	let presence!: ReturnType<typeof useTeamsCollaboration>;
	let assistant!: ReturnType<typeof useTeamsAssistant>;
	function Page({ show, props, assistant: options }: PageState) {
		const teams = useRef<TeamsHandle>(null);
		presence = useTeamsCollaboration(teams);
		assistant = useTeamsAssistant(teams, options);
		return show ? createElement(Teams, { ...props, ref: teams }) : null;
	}
	const root = createRoot(host);
	const draw = () => {
		const page: ReactElement = createElement(Page, state);
		const { defaults } = state;
		root.render(
			createElement(
				StrictMode,
				null,
				defaults ? createElement(OfficeDefaultsProvider, defaults, page) : page,
			),
		);
	};
	draw();
	return {
		set(patch) {
			state = { ...state, ...patch };
			draw();
		},
		presence: () => presence,
		assistant: () => ({ ...assistant, state: assistant }),
		unmount: () => root.unmount(),
	};
});
