import { optionNames, svelteHandlerName } from 'ooxml-ui/bindings';
import { NO_DEFAULTS, resolveDefaults, type OfficeDefaults } from 'ooxml-ui/bindings/defaults';
import {
	TEAMS_CONTRACT,
	TEAMS_DEFAULT_RULES,
	pickTeamsProps,
	type TeamsElementProps,
	type TeamsHandle,
	type TeamsProps,
	type TeamsState,
} from 'teams-viewer';

type Handlers = Pick<TeamsProps, ReturnType<typeof optionNames>[number] & keyof TeamsProps>;

/** Svelte's lower-case callback props: `onready`, `onopenfile`, `onerror`, ... */
export type TeamsSvelteCallbacks = {
	[K in keyof Handlers as Lowercase<K & string>]?: Handlers[K];
};

/** The props of `Teams.svelte`: the shared props, `class`, and callbacks in either spelling. */
export type TeamsSvelteProps = TeamsElementProps &
	TeamsSvelteCallbacks & {
		class?: string | undefined;
		/** Bound to the `TeamsHandle` once mounted: `<Teams bind:handle />`. */
		handle?: TeamsHandle | undefined;
		/** Bound to the workspace state on screen: `<Teams bind:state />`. */
		state?: TeamsState | null | undefined;
	};

/** What `bind:this` gives: the handle as functions (Svelte components export functions). */
export interface TeamsSvelteExports {
	getHandle(): TeamsHandle | undefined;
	/** A Svelte store of the state: `$store`, or `fromStore(store).current` with runes. */
	getStateStore(): { subscribe(run: (state: TeamsState | null) => void): () => void };
	getClient(): TeamsHandle['client'];
	getElement(): TeamsHandle['element'] | undefined;
	getState: TeamsHandle['getState'];
	subscribe: TeamsHandle['subscribe'];
	connect: TeamsHandle['connect'];
	disconnect: TeamsHandle['disconnect'];
	selectChannel: TeamsHandle['selectChannel'];
	send: TeamsHandle['send'];
	startCall: TeamsHandle['startCall'];
	leaveCall: TeamsHandle['leaveCall'];
	previewContent: TeamsHandle['previewContent'];
	focus: TeamsHandle['focus'];
}

/**
 * The binding options of `Teams.svelte`: the shared props plus every handler, read from the
 * Svelte spelling (`onopenfile`) or the shared one (`onOpenFile`), with the locale and theme of
 * `defaults` where the host gives none.
 */
export function svelteTeamsOptions(
	props: TeamsSvelteProps,
	defaults: OfficeDefaults = NO_DEFAULTS,
): TeamsElementProps {
	const source = props as Record<string, unknown>;
	const options: Record<string, unknown> = {
		...pickTeamsProps({ ...props, className: props.class ?? props.className }),
	};
	for (const option of optionNames(TEAMS_CONTRACT))
		options[option] = source[option] ?? source[svelteHandlerName(option)];
	return resolveDefaults(options as TeamsElementProps, defaults, TEAMS_DEFAULT_RULES);
}
