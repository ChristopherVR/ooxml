// One editor's assistant, as every framework's hook drives it: its own bridge, or a place in a
// bridge the host shares between several editors.
import type { FollowController } from '../follow/index';
import { createAssistantBridge } from './bridge';
import type {
	AssistantBridge,
	AssistantCommands,
	AssistantFormat,
	AssistantOptions,
	AssistantSeat,
	AssistantState,
} from './types';

export interface EditorAssistantOptions extends AssistantOptions {
	/** The document's id, which every tool call names. Default the format. */
	readonly id?: string | undefined;
	/**
	 * A bridge shared by several editors (`createAssistantBridge()`), so one chat spans them. Its own
	 * `configure` then decides `mode`, `policy` and `tools`, not these options.
	 */
	readonly bridge?: AssistantBridge | undefined;
}

/**
 * A copy of the options that reads every one of them, the policy's included. Framework hooks call it
 * where reads are tracked, so a change inside a reactive object (`$state`, `createStore`,
 * `reactive`) is followed like a new object, and nothing reads the host's object later.
 */
export function readAssistantOptions(options: EditorAssistantOptions): EditorAssistantOptions {
	const { policy } = options;
	return {
		...options,
		policy: policy && { ...policy, features: { ...policy.features } },
	};
}

export interface EditorAssistant extends FollowController<AssistantState>, AssistantCommands {
	/** The bridge in use. */
	readonly bridge: AssistantBridge;
	/** Applies new options; another id or bridge moves the editor there. */
	update(options: EditorAssistantOptions): void;
}

export function createEditorAssistant(
	format: AssistantFormat,
	initial: EditorAssistantOptions = {},
): EditorAssistant {
	const listeners = new Set<() => void>();
	let options = readAssistantOptions(initial);
	let own: AssistantBridge | undefined;
	const bridgeOf = () => options.bridge ?? (own ??= createAssistantBridge(options));
	let bridge = bridgeOf();
	let following = false;
	let target: unknown;
	let seat: AssistantSeat | undefined;
	let stop: (() => void) | undefined;
	const idOf = () => options.id ?? format;

	const notify = () => {
		for (const listener of [...listeners]) listener();
	};
	function close(): void {
		seat?.release();
		stop?.();
		seat = stop = undefined;
	}
	function open(): void {
		seat = bridge.open(idOf(), format);
		stop = bridge.subscribe(notify);
		seat.follow(target);
		notify();
	}

	return {
		get bridge() {
			return bridge;
		},
		subscribe(onChange) {
			listeners.add(onChange);
			return () => void listeners.delete(onChange);
		},
		getSnapshot: () => bridge.getSnapshot(),
		update(next) {
			const id = idOf();
			options = readAssistantOptions(next);
			const moved = bridgeOf() !== bridge || idOf() !== id;
			if (moved && seat) close();
			bridge = bridgeOf();
			if (bridge === own) own.configure(options);
			if (moved && following) open();
		},
		follow(next) {
			target = next;
			following = true;
			if (seat) seat.follow(next);
			else open();
		},
		release() {
			following = false;
			target = undefined;
			close();
		},
		describe: () => bridge.describe(),
		call: (name, call) => bridge.call(name, call),
		approve: (id) => bridge.approve(id),
		reject: (id) => bridge.reject(id),
	};
}
