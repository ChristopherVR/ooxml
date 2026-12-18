// Teams is a shared workspace by nature: there is no room to join beside it, so it gets no
// `join` / `leave` (its handle has `connect` and `disconnect`). What a host's status chip or people
// list needs is in its state already; this picks it out under the editors' names.
import type { PersonView, TeamsState } from 'ooxml-core/teams';

export interface TeamsCollaborationState {
	/** The workspace is open (a client runs); false before mount, signed out or disconnected. */
	active: boolean;
	status: TeamsState['status'] | 'off';
	/** `local`: windows of this browser only. */
	mode: TeamsState['mode'] | undefined;
	people: readonly PersonView[];
	/** Everybody online but this window. */
	peers: readonly PersonView[];
	role: 'moderator' | 'member' | undefined;
	/** A newer app wrote the workspace, so this one reads it only. */
	readOnly: boolean;
}

const OFF: TeamsCollaborationState = Object.freeze({
	active: false,
	status: 'off',
	mode: undefined,
	people: [],
	peers: [],
	role: undefined,
	readOnly: false,
});
/** One result per state snapshot (those are immutable), so a store keeps its identity. */
const known = new WeakMap<TeamsState, TeamsCollaborationState>();

/** Presence and connection of a Teams state snapshot (`useTeamsState`, `handle.getState()`). */
export function teamsCollaboration(state: TeamsState | null | undefined): TeamsCollaborationState {
	if (!state) return OFF;
	let view = known.get(state);
	if (!view) {
		view = {
			active: true,
			status: state.status,
			mode: state.mode,
			people: state.people,
			peers: state.people.filter((person) => !person.self),
			role: state.moderator ? 'moderator' : 'member',
			readOnly: state.schema.state !== 'ok',
		};
		known.set(state, view);
	}
	return view;
}
