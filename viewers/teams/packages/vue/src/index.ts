import {
	computed,
	defineComponent,
	h,
	onBeforeUnmount,
	onScopeDispose,
	shallowRef,
	toValue,
	watch,
	type ComputedRef,
	type MaybeRefOrGetter,
	type PropType,
	type ShallowRef,
} from 'vue';
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { followStore, optionNames, pickProps, syncClassName } from 'ooxml-ui/bindings';
import type {
	AssistantBridge,
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/vue';
import { teamsCollaboration, type TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/vue';
import { defineVueBinding } from 'ooxml-ui/bindings/vue';
import {
	TEAMS_CONTRACT,
	TEAMS_DEFAULT_RULES,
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
	type TeamsProps,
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
export type { TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/vue';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
export {
	OfficeDefaultsProvider,
	provideOfficeDefaults,
	useOfficeDefaults,
} from 'ooxml-ui/bindings/defaults/vue';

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

const TeamsBinding = defineVueBinding({
	name: 'Teams',
	props: {
		workspaceId: String,
		userName: String,
		userId: String,
		/** Display language: de, es, fr, zh-CN, ja, ko or en (the default). */
		locale: String,
		/** Wins over the theme the person saved, which applies again once this is undefined. */
		theme: String as PropType<TeamsProps['theme']>,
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

/**
 * `<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="cfg" @open-file="..." />`: the
 * full UI. The template ref is a `TeamsHandle` (`client`, `getState`, `subscribe`,
 * `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`). `class`
 * falls through and is mirrored onto `<teams-app>`, where every binding puts the host class; the
 * host `<div>` has no box (`display: contents`). `OfficeDefaultsProvider` or
 * `provideOfficeDefaults` above supplies `locale` and `theme` where the prop is left out; Teams has
 * no colour option, so it ignores the provider's `themeColors`.
 */
export const Teams = withOfficeDefaults(TeamsBinding, TEAMS_DEFAULT_RULES);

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
 * Who is here and the connection, for a status chip or people list outside the app: `status`,
 * `mode`, `people`, `peers` (everybody but this window), `role` and `readOnly`. Pass what
 * `useTeamsState` takes. It is read-only: a workspace is shared by nature, so there is no room to
 * join or leave (the handle has `connect` and `disconnect`). `status` is `off` while no client runs.
 *
 *   const presence = useTeamsCollaboration(teams);   // {{ presence.status }}
 */
export function useTeamsCollaboration(
	input: TeamsStateInput,
): ComputedRef<TeamsCollaborationState> {
	const state = useTeamsState(input);
	return computed(() => teamsCollaboration(state.value));
}

/**
 * Bring your own assistant: `describe()` gives your model the tools to list channels, read messages
 * and draft a message, `call()` runs what it asks for. A draft waits in `state.value.pending` until
 * a person calls `approve(id)`, in every `mode`: nothing is ever posted by itself. Pass the template
 * ref of a mounted `<Teams>` or a client, and the options as a ref or getter to change them live.
 * The end of the scope rejects what is pending. It makes no request of its own and needs the policy
 * feature `teamsContext` when you pass a `policy`.
 *
 *   const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
 */
export function useTeamsAssistant(
	input: MaybeRefOrGetter<TeamsBlockSource | null | undefined>,
	options?: MaybeRefOrGetter<EditorAssistantOptions>,
): AssistantCommands & {
	readonly state: Readonly<ShallowRef<AssistantState>>;
	readonly bridge: AssistantBridge;
} {
	return useEditorAssistant('teams', input, options);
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
