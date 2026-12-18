import {
	defineComponent,
	h,
	onBeforeUnmount,
	onScopeDispose,
	shallowRef,
	toValue,
	watch,
	type MaybeRefOrGetter,
	type PropType,
	type ShallowRef,
} from 'vue';
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { followStore, optionNames, pickProps, syncClassName } from 'ooxml-ui/bindings';
import { defineVueBinding } from 'ooxml-ui/bindings/vue';
import {
	TEAMS_CONTRACT,
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	createTeams,
	mountTeamsElement,
	teamsStateStore,
	type FileEmbeds,
	type FileOpeners,
	type FileUploader,
	type MountedTeamsElement,
	type TeamsClient,
	type TeamsClientOptions,
	type TeamsElementProps,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';
import {
	createTeamsBlocks,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from 'teams-viewer/blocks';

export type {
	TeamsClient,
	TeamsClientChangeDetail,
	TeamsClientOptions,
	TeamsErrorDetail,
	TeamsHandle,
	TeamsProps,
	TeamsState,
	TeamsStateSource,
	TeamsStatusDetail,
} from 'teams-viewer';
export type { TeamsBlockKind, TeamsBlockOptions, TeamsBlockSource } from 'teams-viewer/blocks';

/**
 * Vue puts a fallthrough `class` on the host `<div>`; mirror it onto the element, where every
 * binding puts the host class. The host has an inline `display: contents`, so the class lays out
 * nothing there, and inherited properties reach the element the same way.
 */
function mirrorClass(host: HTMLElement, mounted: MountedTeamsElement): MountedTeamsElement {
	let applied: string | undefined;
	const sync = (): void => {
		const value = host.getAttribute('class') || undefined;
		syncClassName(mounted.element, applied, value);
		applied = value;
	};
	const observer = new MutationObserver(sync);
	observer.observe(host, { attributes: true, attributeFilter: ['class'] });
	sync();
	const destroy = mounted.destroy;
	mounted.destroy = () => {
		observer.disconnect();
		destroy();
	};
	return mounted;
}

/** `onOpenFile` is emitted as `open-file`, `onError` as `error`, and so on. */
const emitName = (option: string): string =>
	option.slice(2).replace(/[A-Z]/gu, (c, at: number) => (at ? '-' : '') + c.toLowerCase());

/**
 * `<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="cfg" @open-file="..." />`: the
 * full UI. The template ref is a `TeamsHandle` (`client`, `getState`, `subscribe`,
 * `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`). `class`
 * falls through and is mirrored onto `<teams-app>`, where every binding puts the host class; the
 * host `<div>` has no box (`display: contents`).
 */
export const Teams = defineVueBinding({
	name: 'Teams',
	props: {
		workspaceId: String,
		userName: String,
		userId: String,
		/** Display language: de, es, fr, zh-CN or en (the default). */
		locale: String,
		config: Object as PropType<TeamsServerConfig | null>,
		uploadFile: Function as PropType<FileUploader>,
		openers: Object as PropType<FileOpeners>,
		embeds: Object as PropType<FileEmbeds>,
	},
	contract: TEAMS_CONTRACT,
	emits: optionNames(TEAMS_CONTRACT).map(emitName),
	handle: TEAMS_HANDLE,
	handleOptions: { ...TEAMS_HANDLE_OPTIONS, lenientGetters: true },
	mount(host, options) {
		host.style.display = 'contents';
		return mirrorClass(host, mountTeamsElement(host, options));
	},
	options: (props, emit) => {
		const handlers: Record<string, (...args: unknown[]) => void> = {};
		for (const option of optionNames(TEAMS_CONTRACT))
			handlers[option] = (...args) => emit(emitName(option), ...args);
		// `pickProps` keeps an explicit `null` config; undefined values mean "not provided".
		return { ...pickProps<TeamsElementProps>(TEAMS_CONTRACT, props, true), ...handlers };
	},
});

/** A client, a `Teams` template ref (the handle), or a ref or getter of either. */
export type TeamsStateInput = MaybeRefOrGetter<TeamsStateSource | null | undefined>;

/**
 * The state of a client or of a mounted `<Teams>` (pass its template ref) as a shallow ref that
 * always holds the latest snapshot. With a template ref it follows every client the element
 * starts; it re-subscribes when the input changes and stops with the scope.
 *
 *   const teams = ref<TeamsHandle>();   // <Teams ref="teams" ... />
 *   const state = useTeamsState(teams);
 */
export function useTeamsState(input: TeamsStateInput): ShallowRef<TeamsState | null> {
	const state = shallowRef<TeamsState | null>(null);
	let off = (): void => {};
	watch(
		() => toValue(input),
		(source) => {
			off();
			// A `Teams` handle carries the binding's shared state store; a client is its own source.
			off = followStore(teamsStateStore(source), (value) => (state.value = value ?? null));
		},
		{ immediate: true, flush: 'post' },
	);
	onScopeDispose(() => off());
	return state;
}

/**
 * The raw composable: a client for `options` (a value, ref or getter), recreated when it changes
 * and destroyed with the scope. `state` is a shallow ref that always holds the latest snapshot.
 *
 *   const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
 */
export function useTeams(options: MaybeRefOrGetter<TeamsClientOptions | null>): {
	client: ShallowRef<TeamsClient | null>;
	state: ShallowRef<TeamsState | null>;
} {
	const client = shallowRef<TeamsClient | null>(null);
	const state = shallowRef<TeamsState | null>(null);
	let off = (): void => {};
	const stop = (): void => {
		off();
		client.value?.destroy();
		client.value = null;
		state.value = null;
	};
	watch(
		() => toValue(options),
		(opts) => {
			stop();
			if (!opts) return;
			const created = createTeams(opts);
			client.value = created;
			state.value = created.getState();
			off = created.subscribe(() => (state.value = created.getState()));
		},
		{ immediate: true },
	);
	onScopeDispose(stop);
	return { client, state };
}

/**
 * The standalone pieces of the app (channel list, messages, composer, pre-join, call controls,
 * call stage) over a client or a mounted `<Teams>` template ref. Render each with
 * `<TeamsBlock :blocks="blocks" kind="channels" />` or `:ref="blocks.ref('channels')"`.
 */
export function useTeamsBuildingBlocks(
	input: MaybeRefOrGetter<TeamsBlockSource | null | undefined>,
	options: MaybeRefOrGetter<TeamsBlockOptions> = {},
) {
	// Annotated, so the published declarations do not name the private module it comes from.
	const blocks: TeamsBlocks = createTeamsBlocks(null, toValue(options));
	watch(
		() => toValue(input),
		(source) => blocks.setSource(source ?? null),
		{ immediate: true, flush: 'post' },
	);
	watch(
		() => toValue(options),
		(next) => blocks.update(next),
		{ deep: true },
	);
	onScopeDispose(() => blocks.destroy());
	const state = useTeamsState(input as TeamsStateInput);
	return {
		blocks,
		ref: blocks.ref,
		state,
		/** The live client of the source. */
		client: (): TeamsClient | null => {
			const source = toValue(input);
			return !source ? null : 'element' in source ? source.client : source;
		},
	};
}

/** One building block in a `<div>`: `<TeamsBlock :blocks="blocks" kind="composer" />`. */
export const TeamsBlock = defineComponent({
	name: 'TeamsBlock',
	props: {
		blocks: {
			type: Object as PropType<{ ref: (kind: TeamsBlockKind) => unknown }>,
			required: true,
		},
		kind: { type: String as PropType<TeamsBlockKind>, required: true },
	},
	setup(props) {
		const host = shallowRef<HTMLElement | null>(null);
		let release = (): void => {};
		watch(
			[host, () => props.kind, () => props.blocks],
			([node, kind, blocks]) => {
				release();
				release = () => {};
				if (!node) return;
				const ref = blocks.ref(kind) as (host: HTMLElement | null) => void;
				ref(node);
				release = () => ref(null);
			},
			{ flush: 'post' },
		);
		onBeforeUnmount(() => release());
		return () => h('div', { ref: host });
	},
});
