// The assistant bridge: a host's own assistant reads and edits the editors on the page through the
// document tools of `ooxml-core/automation`, and a person decides about each edit. It makes no
// request, knows no model and shows no chat: the host sends `describe()` to its model, hands each
// tool call to `call()` and renders `pending`. The tools load on first use (`hosts.ts`).
import { aiFeatureEnabled, aiWriteMode } from 'ooxml-core/ai';
import type { LiveEditorElement } from 'ooxml-core/automation';
import type { TeamsClient } from 'ooxml-core/teams';
import { createElementFollower } from '../follow/index';
import { createBridgeHosts } from './hosts';
import type {
	AssistantBridge,
	AssistantFormat,
	AssistantOptions,
	AssistantSeat,
	AssistantState,
	PendingEdit,
} from './types';

const asError = (cause: unknown) => (cause instanceof Error ? cause : new Error(String(cause)));
const isClient = (target: unknown): target is TeamsClient =>
	typeof target === 'object' && target !== null && 'getState' in target && 'workspace' in target;

/**
 * What the options say now, worked out once per `configure`: a host may hand over an object it goes
 * on changing (a reactive proxy), and an edit must be decided by the mode the state shows.
 */
const settingsOf = ({ policy, mode, tools }: AssistantOptions) => ({
	mode: aiWriteMode(policy, mode),
	enabled: policy?.enabled ?? true,
	teams: !policy || aiFeatureEnabled(policy, 'teamsContext'),
	tools,
});

export function createAssistantBridge(initial: AssistantOptions = {}): AssistantBridge {
	const listeners = new Set<() => void>();
	const seats = new Map<string, { format: AssistantFormat; mounted: boolean }>();
	const decisions = new Map<string, (accepted: boolean) => void>();
	let settings = settingsOf(initial);
	let edits = 0;
	let state: AssistantState = {
		targets: [],
		pending: [],
		mode: settings.mode,
		running: 0,
		error: undefined,
	};

	function set(patch: Partial<AssistantState>): void {
		const changed = (Object.keys(patch) as (keyof AssistantState)[]).some(
			(key) => patch[key] !== state[key],
		);
		if (!changed) return;
		state = { ...state, ...patch };
		for (const listener of [...listeners]) listener();
	}
	function decide(id: string, accepted: boolean): boolean {
		const decided = decisions.get(id);
		if (!decided) return false;
		decisions.delete(id);
		set({ pending: state.pending.filter((edit) => edit.id !== id) });
		decided(accepted);
		return true;
	}
	function rejectAll(matches: (edit: PendingEdit) => boolean): void {
		for (const edit of state.pending.filter(matches)) decide(edit.id, false);
	}

	const hosts = createBridgeHosts({
		tools: () => settings.tools,
		allowEdits: () => settings.enabled && settings.mode !== 'read-only',
		review: (proposal) => {
			const seat = seats.get(proposal.target);
			// Unmounted, or turned read-only, while the tool ran.
			if (!seat?.mounted || settings.mode === 'read-only') return false;
			if (settings.mode === 'auto' && seat.format !== 'teams') return true;
			const edit: PendingEdit = { ...proposal, id: `edit-${++edits}`, format: seat.format };
			return new Promise<boolean>((resolve) => {
				decisions.set(edit.id, resolve);
				set({ pending: [...state.pending, edit] });
			});
		},
	});

	function open(id: string, format: AssistantFormat): AssistantSeat {
		if (seats.has(id)) throw new Error(`An editor is already open in the assistant as "${id}".`);
		const seat = { format, mounted: false };
		seats.set(id, seat);
		let unregister: (() => void) | undefined;
		const register = (subject: object): (() => void) =>
			format === 'teams'
				? hosts.addTeams(id, () =>
						isClient(subject) ? subject : (subject as { client?: TeamsClient | null }).client,
					)
				: hosts.addDocument(id, format, subject as LiveEditorElement);
		/** The editor (or Teams client) came, went or was replaced. */
		const show = (subject: object | undefined) => {
			// What a person has not decided yet was about the editor that is going.
			rejectAll((edit) => edit.target === id);
			unregister?.();
			unregister = subject && register(subject);
			seat.mounted = subject !== undefined;
			const shown = [...seats].filter(([, entry]) => entry.mounted);
			set({ targets: shown.map(([key, entry]) => ({ id: key, format: entry.format })) });
		};
		const follower = createElementFollower<object>(show);
		/** A raw Teams client a host followed: it has no element. */
		let client: TeamsClient | undefined;
		const follow = (target: unknown) => {
			const next = format === 'teams' && isClient(target) ? target : undefined;
			if (next && next === client) return;
			if (client) show((client = undefined));
			follower.follow(next ? null : target);
			if (next) show((client = next));
		};
		return {
			follow,
			release() {
				if (seats.get(id) !== seat) return;
				follow(null);
				seats.delete(id);
			},
		};
	}

	return {
		subscribe(onChange) {
			listeners.add(onChange);
			return () => void listeners.delete(onChange);
		},
		getSnapshot: () => state,
		configure(next) {
			settings = settingsOf(next);
			if (settings.mode === 'read-only') rejectAll(() => true);
			set({ mode: settings.mode });
		},
		open,
		async describe() {
			if (!settings.enabled) return [];
			const formats = new Set(state.targets.map((target) => target.format));
			if (!settings.teams) formats.delete('teams');
			return hosts.describe(formats);
		},
		async call(name, call) {
			set({ running: state.running + 1 });
			try {
				if (!settings.enabled) throw new Error('The assistant is off in this workspace.');
				const teams = seats.get(call?.target)?.format === 'teams';
				if (teams && !settings.teams)
					throw new Error('Teams content is not available to the assistant in this workspace.');
				const result = await hosts.call(teams, name, call);
				set({ error: undefined });
				return result;
			} catch (cause) {
				const error = asError(cause);
				set({ error });
				throw error;
			} finally {
				set({ running: state.running - 1 });
			}
		},
		approve: (id) => decide(id, true),
		reject: (id) => decide(id, false),
	};
}
