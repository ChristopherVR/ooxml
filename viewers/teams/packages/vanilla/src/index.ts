import { mountTeamsElement, type MountedTeamsElement, type TeamsElementProps } from 'teams-viewer';

// The raw store, the element itself and the building blocks, for your own UI or plain
// `<teams-app>` markup: the private `teams-viewer` package is inlined into this one when it is
// built, so re-export what users need.
export {
	TEAMS_BLOCKS,
	TeamsApp,
	createTeams,
	createTeamsBlocks,
	defineTeamsApp,
	teamsStateSource,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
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

/**
 * What `mountTeams` returns: the `TeamsHandle` (`element`, `client`, `getState`, `subscribe`,
 * `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, ...) plus `update` and
 * `destroy`.
 */
export interface MountedTeams extends MountedTeamsElement {}

/** Create a `<teams-app>` inside `container` and keep it in sync with `props`. */
export function mountTeams(container: HTMLElement, props: TeamsElementProps = {}): MountedTeams {
	return mountTeamsElement(container, props);
}
