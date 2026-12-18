import { attachState, type StateStore } from 'ooxml-ui/bindings';
import { createElementState } from 'ooxml-ui/bindings/element-state';
import {
	TEAMS_STATE,
	mountTeamsElement,
	type MountedTeamsElement,
	type TeamsElementProps,
	type TeamsState,
} from 'teams-viewer';

// The raw store, the element itself and the building blocks, for your own UI or plain
// `<teams-app>` markup: the private `teams-viewer` package is inlined into this one when it is
// built, so re-export what users need.
export {
	TeamsApp,
	createTeams,
	defineTeamsApp,
	teamsStateSource,
	type TeamsClient,
	type TeamsClientChangeDetail,
	type TeamsClientOptions,
	type TeamsElementProps,
	type TeamsErrorDetail,
	type TeamsHandle,
	type TeamsProps,
	type TeamsState,
	type TeamsStateSource,
	type TeamsStatusDetail,
} from 'teams-viewer';
export {
	TEAMS_BLOCKS,
	createTeamsBlocks,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from 'teams-viewer/blocks';

/**
 * What `mountTeams` returns: the `TeamsHandle` (`element`, `client`, `getState`, `subscribe`,
 * `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, ...) plus `update` and
 * `destroy`.
 */
export interface MountedTeams extends MountedTeamsElement {
	/**
	 * The shared state store (`subscribe`, `getSnapshot`), the one every framework's state hook
	 * reads: the workspace on screen, `null` while no client runs and after `destroy()`.
	 */
	readonly state: StateStore<TeamsState | null>;
}

/** Create a `<teams-app>` inside `container` and keep it in sync with `props`. */
export function mountTeams(container: HTMLElement, props: TeamsElementProps = {}): MountedTeams {
	const mounted = mountTeamsElement(container, props);
	const state = createElementState(mounted.element, TEAMS_STATE);
	const destroy = mounted.destroy;
	return attachState(
		Object.assign(mounted, {
			state: state.store,
			destroy() {
				state.dispose();
				destroy();
			},
		}),
		state.store,
	);
}
